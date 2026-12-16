"""Enhanced mapping resolution; no migration execution or export authority.

Map assignments use the unchanged General Migration planner. Static assignments
are resolved against real template columns and merged without invented source
columns. All findings remain blocking where appropriate.
"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass

from core.general_migration.column_mapper import (
    build_column_mapping_plan, build_header_index, build_position_index,
    create_finding, normalize_header, resolve_column_reference,
)
from core.general_migration.models import (
    CellData, ColumnDefinition, ColumnMapping, GeneralMigrationConfig,
    MappingData, MappingStatus, ResolvedColumnMapping, SourceData,
    TemplateData, ValidationFinding, ValidationSeverity,
    validate_column_structure, validate_excel_row, validate_findings,
)
from core.static_value_mapping.mapping_types import StaticValueMappingError
from core.static_value_mapping.models import EnhancedMappingConfig, EnhancedMappingData
from core.static_value_mapping.value_safety import (
    strict_static_cells_equal, validate_all_static_assignments,
    validate_static_value,
)

MAPPING_ENGINE_VERSION = "1.0.0"


class EnhancedMappingResolutionError(StaticValueMappingError):
    """Invalid enhanced resolution input or structure."""


BLOCKING_STATUSES = frozenset({
    MappingStatus.CONFLICTING, MappingStatus.INVALID,
    MappingStatus.AMBIGUOUS_SOURCE, MappingStatus.AMBIGUOUS_DESTINATION,
    MappingStatus.MISSING_DESTINATION,
})


@dataclass(frozen=True, slots=True, eq=False)
class EnhancedResolvedColumn:
    destination_column: ColumnDefinition
    source_column: ColumnDefinition | None
    status: MappingStatus
    mapping_excel_rows: tuple[int, ...] = ()
    details: str = ""
    static_cell: CellData | None = None

    # Typed cell equality is required; Python normally equates 0 and False.
    __hash__ = None

    def __post_init__(self):
        if self.static_cell is None:
            # Reuse the exact legacy structural validation for Map/unresolved.
            ResolvedColumnMapping(
                self.destination_column, self.source_column, self.status,
                self.mapping_excel_rows, self.details,
            )
            return
        if (not isinstance(self.destination_column, ColumnDefinition)
                or not self.destination_column.has_header
                or self.source_column is not None
                or self.status is not MappingStatus.MAPPED
                or not isinstance(self.details, str)
                or not isinstance(self.mapping_excel_rows, tuple)
                or not self.mapping_excel_rows):
            raise EnhancedMappingResolutionError("Invalid resolved static assignment.")
        previous = 0
        for row in self.mapping_excel_rows:
            validate_excel_row(row)
            if row <= previous:
                raise EnhancedMappingResolutionError("Invalid static mapping row order.")
            previous = row
        validate_static_value(self.static_cell)

    @classmethod
    def from_standard(cls, column: ResolvedColumnMapping):
        return cls(column.destination_column, column.source_column, column.status,
                   column.mapping_excel_rows, column.details)

    @property
    def is_mapped(self) -> bool:
        """True only for a resolved source-column assignment."""
        return self.status is MappingStatus.MAPPED and self.source_column is not None

    @property
    def is_static(self) -> bool:
        return self.static_cell is not None

    @property
    def is_authorized(self) -> bool:
        return self.is_mapped or self.is_static

    def __eq__(self, other):
        if not isinstance(other, EnhancedResolvedColumn):
            return NotImplemented
        if (self.destination_column, self.source_column, self.status,
                self.mapping_excel_rows, self.details) != (
                other.destination_column, other.source_column, other.status,
                other.mapping_excel_rows, other.details):
            return False
        if self.static_cell is None or other.static_cell is None:
            return self.static_cell is None and other.static_cell is None
        return strict_static_cells_equal(self.static_cell, other.static_cell)


@dataclass(frozen=True, slots=True)
class EnhancedMappingPlan:
    columns: tuple[EnhancedResolvedColumn, ...]
    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self):
        if not isinstance(self.columns, tuple) or not all(
            isinstance(item, EnhancedResolvedColumn) for item in self.columns
        ):
            raise EnhancedMappingResolutionError("Invalid enhanced plan columns.")
        validate_column_structure(tuple(item.destination_column for item in self.columns))
        validate_findings(self.findings)

    @property
    def total_columns(self):
        return len(self.columns)

    @property
    def mapped_columns(self):
        return sum(item.is_mapped for item in self.columns)

    @property
    def static_columns(self):
        return sum(item.is_static for item in self.columns)

    @property
    def authorized_columns(self):
        return self.mapped_columns + self.static_columns

    @property
    def unmapped_columns(self):
        return self.total_columns - self.authorized_columns

    @property
    def can_process(self):
        return (self.authorized_columns > 0
                and not any(item.status in BLOCKING_STATUSES for item in self.columns)
                and not any(f.severity is ValidationSeverity.ERROR for f in self.findings))


def build_enhanced_mapping_plan(
    source: SourceData,
    template: TemplateData,
    mapping: EnhancedMappingData,
    config: EnhancedMappingConfig,
) -> EnhancedMappingPlan:
    """Resolve Map/Static assignments without changing any original data.

    The returned plan is only a resolution result, not export authorization.
    Independent verification against original inputs remains mandatory.
    """
    if not isinstance(source, SourceData) or not isinstance(template, TemplateData):
        raise EnhancedMappingResolutionError("Invalid source or template data.")
    if not isinstance(mapping, EnhancedMappingData) or not isinstance(config, EnhancedMappingConfig):
        raise EnhancedMappingResolutionError("Invalid enhanced mapping inputs.")

    validate_all_static_assignments(mapping)
    standard_config = GeneralMigrationConfig(
        mapping_source_column=config.mapping_source_column,
        mapping_destination_column=config.mapping_destination_column,
        case_sensitive_headers=config.case_sensitive_headers,
        trim_header_whitespace=config.trim_header_whitespace,
        overwrite_existing_template_data=False,
        block_missing_source_columns=config.block_missing_source_columns,
    )
    standard_data = MappingData(
        reference=mapping.reference,
        mappings=tuple(
            ColumnMapping(row.mapping_excel_row, row.source_column_name,
                          row.destination_column_name, row.source_excel_column,
                          row.destination_excel_column)
            for row in mapping.mappings if row.is_source_mapping
        ),
    )
    base = build_column_mapping_plan(source, template, standard_data, standard_config)

    # Map-only enhanced plans preserve legacy columns, statuses and findings.
    if not mapping.has_static_mappings:
        return EnhancedMappingPlan(tuple(EnhancedResolvedColumn.from_standard(c)
                                         for c in base.columns), base.findings)

    headers = build_header_index(template.columns, standard_config)
    positions = build_position_index(template.columns)
    statics = defaultdict(list)
    ambiguous = defaultdict(set)
    findings = list(base.findings)
    for row in mapping.mappings:
        if not row.is_static_mapping:
            continue
        resolution = resolve_column_reference(
            column_name=row.destination_column_name,
            excel_column=row.destination_excel_column,
            header_index=headers, position_index=positions, config=standard_config,
            missing_status=MappingStatus.MISSING_DESTINATION,
            ambiguous_status=MappingStatus.AMBIGUOUS_DESTINATION,
        )
        if resolution.resolved:
            statics[resolution.column.excel_column].append(row)
            continue
        if resolution.status is MappingStatus.AMBIGUOUS_DESTINATION:
            code = "AMBIGUOUS_TEMPLATE_COLUMN"
            key = normalize_header(row.destination_column_name, standard_config)
            for column in headers.get(key, ()):
                ambiguous[column.excel_column].add(row.mapping_excel_row)
        elif resolution.status is MappingStatus.MISSING_DESTINATION:
            code = "MISSING_TEMPLATE_COLUMN"
        else:
            code = "INVALID_TEMPLATE_REFERENCE"
        findings.append(create_finding(
            ValidationSeverity.ERROR, code,
            f"Mapping workbook row {row.mapping_excel_row}: {resolution.details}",
            recommendation="Correct the ERPNext template column reference.",
        ))

    result = []
    overridden = set()
    for original in base.columns:
        destination = original.destination_column
        position = destination.excel_column
        candidates = statics.get(position, ())
        ambiguous_rows = ambiguous.get(position, set())
        if not candidates and not ambiguous_rows:
            result.append(EnhancedResolvedColumn.from_standard(original))
            continue
        overridden.add(position)
        rows = tuple(sorted(set(original.mapping_excel_rows)
                            | {row.mapping_excel_row for row in candidates}
                            | ambiguous_rows))
        if ambiguous_rows or original.status is MappingStatus.AMBIGUOUS_DESTINATION:
            result.append(EnhancedResolvedColumn(destination, None,
                MappingStatus.AMBIGUOUS_DESTINATION, rows,
                "An ambiguous mapping references this template column."))
            continue

        # Even an explicitly blank or missing Map reference is an assignment.
        # Never silently replace it with a Static assignment.
        first = candidates[0].static_cell
        conflict = bool(original.mapping_excel_rows) or any(
            not strict_static_cells_equal(first, row.static_cell)
            for row in candidates[1:]
        )
        if conflict:
            findings.append(create_finding(
                ValidationSeverity.ERROR, "CONFLICTING_COLUMN_MAPPING",
                "Multiple conflicting Map or Static assignments exist for the same template column.",
                destination_column=destination,
                recommendation="Keep only one intended assignment for this column.",
            ))
            result.append(EnhancedResolvedColumn(destination, None,
                MappingStatus.CONFLICTING, rows, "Conflicting assignments detected."))
            continue

        if len(candidates) > 1:
            findings.append(create_finding(
                ValidationSeverity.INFO, "DUPLICATE_IDENTICAL_STATIC_MAPPING",
                "Identical repeated static assignments were consolidated.",
                destination_column=destination,
            ))
        result.append(EnhancedResolvedColumn(destination, None, MappingStatus.MAPPED,
            rows, "Static value assignment resolved.", first))

    # Remove obsolete legacy informational findings only for replaced columns.
    # Preserve all legacy errors and warnings, including existing template data.
    obsolete_info = {"UNMAPPED_TEMPLATE_COLUMN", "EXPLICIT_UNMAPPED_COLUMN",
                     "DUPLICATE_IDENTICAL_MAPPING"}
    findings = [f for f in findings if not (
        f.severity is ValidationSeverity.INFO and f.code in obsolete_info
        and f.destination_excel_column in overridden
    )]
    # Recalculate the global no-valid-mapping condition after static resolution.
    findings = [f for f in findings if f.code != "NO_VALID_COLUMN_MAPPINGS"]
    if not any(c.is_authorized for c in result):
        findings.append(create_finding(
            ValidationSeverity.ERROR, "NO_VALID_COLUMN_MAPPINGS",
            "No valid Map or Static assignments were found.",
            recommendation="Verify the mapping workbook references and values.",
        ))
    plan = EnhancedMappingPlan(tuple(result), tuple(findings))
    if tuple(c.destination_column for c in plan.columns) != template.columns:
        raise EnhancedMappingResolutionError("Template column structure changed.")
    return plan
