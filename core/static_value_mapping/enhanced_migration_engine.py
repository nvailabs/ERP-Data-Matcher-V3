"""In-memory enhanced migration. Never authorizes export."""
from __future__ import annotations

from dataclasses import dataclass
from core.general_migration.models import (
    SourceData, TemplateData, WorkbookReference, WorkbookRole,
    MigratedRecord, ValidationFinding, validate_findings,
)
from core.general_migration.migration_engine import (
    BLANK_CELL, validate_output_size, build_source_position_index,
    validate_mapped_source_values, transfer_source_record,
    build_processing_findings,
)
from core.static_value_mapping.mapping_types import StaticValueMappingError
from core.static_value_mapping.models import EnhancedMappingData, EnhancedMappingConfig
from core.static_value_mapping.mapping_engine import (
    EnhancedMappingPlan, build_enhanced_mapping_plan,
)

MIGRATION_ENGINE_VERSION = "1.0.0"


class EnhancedMigrationProcessingError(StaticValueMappingError):
    """Invalid enhanced migration inputs or output structure."""


@dataclass(frozen=True, slots=True, eq=False)
class EnhancedMigrationResult:
    """Unverified result; separate from the legacy exportable result model."""
    source_reference: WorkbookReference
    template_reference: WorkbookReference
    mapping_reference: WorkbookReference
    mapping_plan: EnhancedMappingPlan
    records: tuple[MigratedRecord, ...]
    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self):
        for reference, role in (
            (self.source_reference, WorkbookRole.SOURCE),
            (self.template_reference, WorkbookRole.TEMPLATE),
            (self.mapping_reference, WorkbookRole.MAPPING),
        ):
            if not isinstance(reference, WorkbookReference) or reference.role is not role:
                raise EnhancedMigrationProcessingError("Invalid workbook reference.")
        if not isinstance(self.mapping_plan, EnhancedMappingPlan) or not self.mapping_plan.can_process:
            raise EnhancedMigrationProcessingError("Invalid or blocked mapping plan.")
        if not isinstance(self.records, tuple) or not self.records:
            raise EnhancedMigrationProcessingError("Nonempty ordered records required.")
        validate_findings(self.findings)
        previous = self.source_reference.data_start_row - 1
        for index, record in enumerate(self.records):
            if not isinstance(record, MigratedRecord):
                raise EnhancedMigrationProcessingError("Invalid migrated record.")
            if (record.source_excel_row <= previous or
                record.destination_excel_row != self.template_reference.data_start_row + index or
                record.column_count != self.mapping_plan.total_columns):
                raise EnhancedMigrationProcessingError("Invalid output record structure.")
            previous = record.source_excel_row
            for cell, assignment in zip(record.cells, self.mapping_plan.columns, strict=True):
                if cell.is_protected or (not assignment.is_authorized and not cell.is_blank):
                    raise EnhancedMigrationProcessingError("Protected or unauthorized output cell.")

    @property
    def can_export(self):
        return False

    @property
    def total_records(self):
        return len(self.records)

    @property
    def total_columns(self):
        return self.mapping_plan.total_columns

    @property
    def mapped_columns(self):
        return self.mapping_plan.mapped_columns

    @property
    def static_columns(self):
        return self.mapping_plan.static_columns

    @property
    def unmapped_columns(self):
        return self.mapping_plan.unmapped_columns

    def summary(self):
        """Count actual nonblank cells, not assumed static repetitions."""
        mapped = static = 0
        for record in self.records:
            for cell, assignment in zip(record.cells, self.mapping_plan.columns, strict=True):
                if not cell.is_blank:
                    mapped += int(assignment.is_mapped)
                    static += int(assignment.is_static)
        return {
            "total_records": self.total_records,
            "total_columns": self.total_columns,
            "mapped_columns": self.mapped_columns,
            "static_columns": self.static_columns,
            "unmapped_columns": self.unmapped_columns,
            "populated_mapped_cells": mapped,
            "populated_static_cells": static,
            "populated_cells": mapped + static,
            "blank_cells": self.total_records * self.total_columns - mapped - static,
            "can_export": False,
        }


def execute_enhanced_migration(source: SourceData, template: TemplateData,
                               mapping: EnhancedMappingData,
                               config: EnhancedMappingConfig) -> EnhancedMigrationResult:
    """Rebuild the plan from inputs and execute only authorized assignments.

    Completely blank source records keep their mapped blank cell metadata,
    but receive no static assignments. Map-only transfers use legacy logic.
    Final Excel compatibility and independent verification are separate gates.
    """
    if not isinstance(source, SourceData) or not isinstance(template, TemplateData):
        raise EnhancedMigrationProcessingError("Invalid source or template data.")
    if not isinstance(mapping, EnhancedMappingData) or not isinstance(config, EnhancedMappingConfig):
        raise EnhancedMigrationProcessingError("Invalid mapping or configuration.")
    if not source.records:
        raise EnhancedMigrationProcessingError("Source workbook contains no records.")
    if template.has_existing_data:
        raise EnhancedMigrationProcessingError("ERPNext template contains existing data.")
    validate_output_size(source, template)
    plan = build_enhanced_mapping_plan(source, template, mapping, config)
    if not plan.can_process:
        raise EnhancedMigrationProcessingError("Enhanced mapping plan is blocked. Review mapping findings.")
    if tuple(c.destination_column for c in plan.columns) != template.columns:
        raise EnhancedMigrationProcessingError("Template column structure changed.")
    index = build_source_position_index(source)
    positions = []
    statics = []
    for destination_index, assignment in enumerate(plan.columns):
        position = None
        if assignment.is_mapped:
            position = index.get(assignment.source_column.excel_column)
            if position is None or source.columns[position] != assignment.source_column:
                raise EnhancedMigrationProcessingError("Invalid resolved source column.")
        elif assignment.is_static:
            statics.append((destination_index, assignment.static_cell))
        positions.append(position)
    positions = tuple(positions)
    validate_mapped_source_values(source, positions)
    records = []
    for offset, original in enumerate(source.records):
        record = transfer_source_record(original, template.reference.data_start_row + offset, positions)
        if statics and not all(cell.is_blank for cell in original.cells):
            cells = list(record.cells)
            for destination_index, constant in statics:
                cells[destination_index] = constant
            record = MigratedRecord(record.source_excel_row, record.destination_excel_row, tuple(cells))
        records.append(record)
    records = tuple(records)
    if tuple(r.source_excel_row for r in records) != source.source_excel_rows:
        raise EnhancedMigrationProcessingError("Source row sequence changed.")
    return EnhancedMigrationResult(source.reference, template.reference, mapping.reference,
                                   plan, records, build_processing_findings(source, records))
