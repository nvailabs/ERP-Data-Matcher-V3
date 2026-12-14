
"""
ERP Data Migration Assistant - Data Comparison Column Mapper.

Version: 1.0.0

Responsibilities:
    - Resolve old-to-new column relationships.
    - Validate primary transaction comparison keys.
    - Validate secondary item matching keys.
    - Validate additional line identity columns.
    - Detect duplicate and conflicting mappings.
    - Preserve original mapping row references.
    - Validate field comparison rules.
    - Authorize Voucher Comparison aggregation preferences.
    - Report unresolved mappings without silently ignoring them.

This module does not modify source records, execute
comparisons, calculate totals or write Excel files.

Both Sheet Comparison and Voucher Comparison use
the same mapping authorization logic.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from typing import Iterable

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookRole,
    WorkbookData,
    ColumnDefinition,
    ColumnMapping,
    MappingData,
    ColumnPair,
    FieldComparisonRule,
    ComparisonConfig,
    MappingStatus,
    ValidationSeverity,
    ValidationFinding,
    ResolvedColumnMapping,
    ColumnMappingPlan,
    AggregationMethod,
)


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

COLUMN_MAPPER_VERSION = "1.0.0"


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class ColumnMappingError(DataComparisonError):
    """Raised when column mapping cannot be authorized."""


# ==========================================================
# 3. INTERNAL COLUMN RESOLUTION MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnResolution:

    column: ColumnDefinition | None = None

    missing: bool = False

    ambiguous: bool = False

    invalid: bool = False

    details: str = ""

    @property
    def is_resolved(self) -> bool:

        return (
            self.column is not None
            and not self.missing
            and not self.ambiguous
            and not self.invalid
        )


# ==========================================================
# 4. HEADER NORMALIZATION
# ==========================================================

def normalize_header(
    value: str,
    case_sensitive: bool = True,
    trim_whitespace: bool = False,
) -> str:
    """
    Normalize a header for matching only.

    Original workbook header values are never changed.
    """

    if not isinstance(value, str):

        raise ColumnMappingError(
            "Column header must be text."
        )

    if trim_whitespace:

        value = value.strip()

    if not case_sensitive:

        value = value.casefold()

    return value


def normalize_configured_header(
    value: str,
    config: ComparisonConfig,
) -> str:

    return normalize_header(
        value=value,
        case_sensitive=config.case_sensitive_headers,
        trim_whitespace=config.trim_header_whitespace,
    )


# ==========================================================
# 5. INPUT MODEL VALIDATION
# ==========================================================

def validate_mapping_inputs(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
) -> None:

    if not isinstance(old_data, WorkbookData):

        raise ColumnMappingError(
            "Invalid old workbook data."
        )

    if not isinstance(new_data, WorkbookData):

        raise ColumnMappingError(
            "Invalid new workbook data."
        )

    if not isinstance(mapping_data, MappingData):

        raise ColumnMappingError(
            "Invalid mapping workbook data."
        )

    if not isinstance(config, ComparisonConfig):

        raise ColumnMappingError(
            "Invalid comparison configuration."
        )

    if old_data.reference.role != WorkbookRole.OLD:

        raise ColumnMappingError(
            "Old workbook must have the OLD role."
        )

    if new_data.reference.role != WorkbookRole.NEW:

        raise ColumnMappingError(
            "New workbook must have the NEW role."
        )

    if mapping_data.reference.role != WorkbookRole.MAPPING:

        raise ColumnMappingError(
            "Mapping workbook must have the MAPPING role."
        )


# ==========================================================
# 6. WORKBOOK COLUMN INDEX
# ==========================================================

def build_column_position_index(
    workbook: WorkbookData,
) -> dict[int, ColumnDefinition]:

    return {
        column.excel_column: column
        for column in workbook.columns
    }


def build_header_index(
    workbook: WorkbookData,
    config: ComparisonConfig,
) -> dict[str, tuple[ColumnDefinition, ...]]:
    """
    Build an occurrence-aware index of worksheet headers.

    Duplicate headers are retained and are not
    automatically resolved to the first occurrence.
    """

    index = defaultdict(list)

    for column in workbook.columns:

        if not column.has_header:

            continue

        normalized = normalize_configured_header(
            column.name,
            config,
        )

        if not normalized:

            continue

        index[normalized].append(column)

    return {
        name: tuple(columns)
        for name, columns in index.items()
    }


# ==========================================================
# 7. COLUMN REFERENCE RESOLUTION
# ==========================================================

def resolve_column_reference(
    column_name: str,
    explicit_position: int | None,
    position_index: dict[int, ColumnDefinition],
    header_index: dict[str, tuple[ColumnDefinition, ...]],
    config: ComparisonConfig,
) -> ColumnResolution:
    """
    Resolve one column reference.

    If a physical column is explicitly selected,
    its header must also agree with the mapping reference.

    Otherwise, the mapped header must uniquely identify
    exactly one worksheet column.
    """

    if not isinstance(column_name, str):

        return ColumnResolution(
            invalid=True,
            details="Column reference must be text.",
        )

    if not column_name.strip():

        return ColumnResolution(
            invalid=True,
            details="Column reference is empty.",
        )

    normalized_name = normalize_configured_header(
        column_name,
        config,
    )

    if explicit_position is not None:

        column = position_index.get(
            explicit_position
        )

        if column is None:

            return ColumnResolution(
                missing=True,
                details=(
                    "Explicit physical column "
                    "does not exist."
                ),
            )

        actual_name = normalize_configured_header(
            column.name,
            config,
        )

        if actual_name != normalized_name:

            return ColumnResolution(
                column=column,
                invalid=True,
                details=(
                    "Explicit column position does not "
                    "match the requested header."
                ),
            )

        return ColumnResolution(
            column=column,
        )

    candidates = header_index.get(
        normalized_name,
        (),
    )

    if not candidates:

        return ColumnResolution(
            missing=True,
            details="Mapped column was not found.",
        )

    if len(candidates) > 1:

        positions = ", ".join(
            str(column.excel_column)
            for column in candidates
        )

        return ColumnResolution(
            ambiguous=True,
            details=(
                "Header matches multiple physical "
                f"columns: {positions}."
            ),
        )

    return ColumnResolution(
        column=candidates[0],
    )


# ==========================================================
# 8. CONFIGURED IDENTITY COLUMN PAIRS
# ==========================================================

def get_identity_column_pairs(
    config: ComparisonConfig,
) -> tuple[tuple[str, ColumnPair], ...]:

    identities = [
        ("Primary comparison key", config.primary_key),
    ]

    if config.item_key is not None:

        identities.append(
            ("Secondary item key", config.item_key)
        )

    for index, pair in enumerate(
        config.line_identity_columns,
        start=1,
    ):

        identities.append(
            (
                f"Additional line identity {index}",
                pair,
            )
        )

    return tuple(identities)


def get_pair_key(
    pair: ColumnPair,
) -> tuple[int, int]:

    return (
        pair.old_excel_column,
        pair.new_excel_column,
    )


def validate_identity_columns(
    old_index: dict[int, ColumnDefinition],
    new_index: dict[int, ColumnDefinition],
    config: ComparisonConfig,
) -> tuple[ValidationFinding, ...]:

    findings = []

    for label, pair in get_identity_column_pairs(
        config
    ):

        old_column = old_index.get(
            pair.old_excel_column
        )

        new_column = new_index.get(
            pair.new_excel_column
        )

        if old_column is None:

            findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.ERROR,
                    code="MISSING_OLD_IDENTITY_COLUMN",
                    message=(
                        f"{label}: selected old column "
                        "does not exist."
                    ),
                    old_excel_column=(
                        pair.old_excel_column
                    ),
                    recommendation=(
                        "Select an available old "
                        "workbook column."
                    ),
                )
            )

        if new_column is None:

            findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.ERROR,
                    code="MISSING_NEW_IDENTITY_COLUMN",
                    message=(
                        f"{label}: selected new column "
                        "does not exist."
                    ),
                    new_excel_column=(
                        pair.new_excel_column
                    ),
                    recommendation=(
                        "Select an available new "
                        "workbook column."
                    ),
                )
            )

    return tuple(findings)


# ==========================================================
# 9. FIELD COMPARISON RULE INDEX
# ==========================================================

def build_field_rule_index(
    config: ComparisonConfig,
) -> dict[tuple[int, int], FieldComparisonRule]:

    return {
        get_pair_key(rule.column_pair): rule
        for rule in config.field_rules
    }


def build_identity_pair_index(
    config: ComparisonConfig,
) -> dict[tuple[int, int], ColumnPair]:

    return {
        get_pair_key(pair): pair

        for _, pair in get_identity_column_pairs(
            config
        )
    }


def get_effective_field_rule(
    old_column: ColumnDefinition,
    new_column: ColumnDefinition,
    configured_rules: dict[
        tuple[int, int],
        FieldComparisonRule,
    ],
    identity_pairs: dict[
        tuple[int, int],
        ColumnPair,
    ],
) -> FieldComparisonRule:
    """
    Use the explicitly configured field rule when present.

    Identity fields inherit their selected comparison
    type when no explicit field rule is provided.

    Other fields default to exact comparison with
    zero tolerance and no aggregation.
    """

    key = (
        old_column.excel_column,
        new_column.excel_column,
    )

    if key in configured_rules:

        return configured_rules[key]

    pair = identity_pairs.get(
        key,
        ColumnPair(
            old_excel_column=key[0],
            new_excel_column=key[1],
        ),
    )

    return FieldComparisonRule(
        column_pair=pair,
    )


# ==========================================================
# 10. RESOLVE INDIVIDUAL MAPPING ENTRY
# ==========================================================

def resolve_mapping_entry(
    mapping: ColumnMapping,
    old_positions: dict[int, ColumnDefinition],
    new_positions: dict[int, ColumnDefinition],
    old_headers: dict[
        str,
        tuple[ColumnDefinition, ...],
    ],
    new_headers: dict[
        str,
        tuple[ColumnDefinition, ...],
    ],
    configured_rules: dict[
        tuple[int, int],
        FieldComparisonRule,
    ],
    identity_pairs: dict[
        tuple[int, int],
        ColumnPair,
    ],
    config: ComparisonConfig,
) -> tuple[
    ResolvedColumnMapping,
    tuple[ValidationFinding, ...],
]:

    old_resolution = resolve_column_reference(
        column_name=mapping.old_column_name,
        explicit_position=mapping.old_excel_column,
        position_index=old_positions,
        header_index=old_headers,
        config=config,
    )

    new_resolution = resolve_column_reference(
        column_name=mapping.new_column_name,
        explicit_position=mapping.new_excel_column,
        position_index=new_positions,
        header_index=new_headers,
        config=config,
    )

    findings = []

    old_column = old_resolution.column

    new_column = new_resolution.column

    old_position = (
        old_column.excel_column
        if old_column is not None
        else mapping.old_excel_column
    )

    new_position = (
        new_column.excel_column
        if new_column is not None
        else mapping.new_excel_column
    )

    def add_finding(
        severity,
        code,
        message,
        recommendation,
    ):

        findings.append(
            ValidationFinding(
                severity=severity,
                code=code,
                message=message,
                old_excel_column=old_position,
                new_excel_column=new_position,
                mapping_excel_row=(
                    mapping.mapping_excel_row
                ),
                recommendation=recommendation,
            )
        )

    if old_resolution.invalid:

        add_finding(
            ValidationSeverity.ERROR,
            "INVALID_OLD_COLUMN_REFERENCE",
            old_resolution.details,
            "Correct the old mapping column reference.",
        )

    if new_resolution.invalid:

        add_finding(
            ValidationSeverity.ERROR,
            "INVALID_NEW_COLUMN_REFERENCE",
            new_resolution.details,
            "Correct the new mapping column reference.",
        )

    if old_resolution.ambiguous:

        add_finding(
            ValidationSeverity.ERROR,
            "AMBIGUOUS_OLD_COLUMN",
            old_resolution.details,
            "Select the exact old physical column.",
        )

    if new_resolution.ambiguous:

        add_finding(
            ValidationSeverity.ERROR,
            "AMBIGUOUS_NEW_COLUMN",
            new_resolution.details,
            "Select the exact new physical column.",
        )

    if old_resolution.missing:

        add_finding(
            ValidationSeverity.WARNING,
            "MISSING_OLD_COLUMN",
            old_resolution.details,
            "Verify the old workbook and mapping header.",
        )

    if new_resolution.missing:

        add_finding(
            ValidationSeverity.WARNING,
            "MISSING_NEW_COLUMN",
            new_resolution.details,
            "Verify the new workbook and mapping header.",
        )

    # Structural invalidity and ambiguity have priority
    # over missing-column warnings.

    if old_resolution.invalid or new_resolution.invalid:

        status = MappingStatus.INVALID

    elif old_resolution.ambiguous:

        status = MappingStatus.AMBIGUOUS_OLD_COLUMN

    elif new_resolution.ambiguous:

        status = MappingStatus.AMBIGUOUS_NEW_COLUMN

    elif old_resolution.missing:

        status = MappingStatus.MISSING_OLD_COLUMN

    elif new_resolution.missing:

        status = MappingStatus.MISSING_NEW_COLUMN

    elif (
        old_resolution.is_resolved
        and new_resolution.is_resolved
    ):

        status = MappingStatus.RESOLVED

    else:

        status = MappingStatus.INVALID

    if status == MappingStatus.RESOLVED:

        rule = get_effective_field_rule(
            old_column=old_column,
            new_column=new_column,
            configured_rules=configured_rules,
            identity_pairs=identity_pairs,
        )

        return (
            ResolvedColumnMapping(
                mapping=mapping,
                status=status,
                old_column=old_column,
                new_column=new_column,
                rule=rule,
                details="Column relationship resolved.",
            ),
            tuple(findings),
        )

    details = "; ".join(
        detail
        for detail in (
            old_resolution.details,
            new_resolution.details,
        )
        if detail
    )

    return (
        ResolvedColumnMapping(
            mapping=mapping,
            status=status,
            old_column=old_column,
            new_column=new_column,
            details=details,
        ),
        tuple(findings),
    )


# ==========================================================
# 11. CONFLICTING MAPPING DETECTION
# ==========================================================

def detect_conflicting_mappings(
    candidates: tuple[ResolvedColumnMapping, ...],
) -> tuple[
    tuple[ResolvedColumnMapping, ...],
    tuple[ValidationFinding, ...],
]:
    """
    Detect incompatible one-to-many and many-to-one
    relationships.

    Repeated identical pairs are not conflicts.

    All conflicting original mapping entries are retained
    and marked as unauthorized.
    """

    old_to_new = defaultdict(set)

    new_to_old = defaultdict(set)

    for candidate in candidates:

        if not candidate.is_resolved:

            continue

        old_position = (
            candidate.old_column.excel_column
        )

        new_position = (
            candidate.new_column.excel_column
        )

        old_to_new[old_position].add(
            new_position
        )

        new_to_old[new_position].add(
            old_position
        )

    conflicting_old = {
        position

        for position, targets in old_to_new.items()

        if len(targets) > 1
    }

    conflicting_new = {
        position

        for position, sources in new_to_old.items()

        if len(sources) > 1
    }

    result = []

    findings = []

    for candidate in candidates:

        if not candidate.is_resolved:

            result.append(candidate)

            continue

        old_position = (
            candidate.old_column.excel_column
        )

        new_position = (
            candidate.new_column.excel_column
        )

        if (
            old_position not in conflicting_old
            and new_position not in conflicting_new
        ):

            result.append(candidate)

            continue

        details = []

        if old_position in conflicting_old:

            details.append(
                "Old column maps to multiple "
                "new columns."
            )

        if new_position in conflicting_new:

            details.append(
                "New column maps to multiple "
                "old columns."
            )

        message = " ".join(details)

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.ERROR,
                code="CONFLICTING_COLUMN_MAPPING",
                message=message,
                old_excel_column=old_position,
                new_excel_column=new_position,
                mapping_excel_row=(
                    candidate.mapping.mapping_excel_row
                ),
                recommendation=(
                    "Correct the conflicting "
                    "mapping relationships."
                ),
            )
        )

        result.append(
            ResolvedColumnMapping(
                mapping=candidate.mapping,
                status=MappingStatus.CONFLICTING,
                old_column=candidate.old_column,
                new_column=candidate.new_column,
                details=message,
            )
        )

    return (
        tuple(result),
        tuple(findings),
    )


# ==========================================================
# 12. IDENTICAL DUPLICATE MAPPING HANDLING
# ==========================================================

def consolidate_duplicate_mappings(
    candidates: tuple[ResolvedColumnMapping, ...],
) -> tuple[
    tuple[ResolvedColumnMapping, ...],
    tuple[ValidationFinding, ...],
]:
    """
    Compare identical resolved column pairs only once.

    Every repeated mapping entry receives an information
    finding containing its original mapping row.

    No original workbook business records are removed.
    The original MappingData object remains unchanged.
    """

    accepted_pairs = {}

    result = []

    findings = []

    for candidate in candidates:

        if not candidate.is_resolved:

            result.append(candidate)

            continue

        key = (
            candidate.old_column.excel_column,
            candidate.new_column.excel_column,
        )

        previous = accepted_pairs.get(key)

        if previous is None:

            accepted_pairs[key] = candidate

            result.append(candidate)

            continue

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.INFO,
                code="DUPLICATE_MAPPING_ENTRY",
                message=(
                    "Identical column relationship "
                    "already defined at mapping row "
                    f"{previous.mapping.mapping_excel_row}. "
                    "The field will be compared once."
                ),
                old_excel_column=key[0],
                new_excel_column=key[1],
                mapping_excel_row=(
                    candidate.mapping.mapping_excel_row
                ),
                recommendation=(
                    "Optional: remove the repeated "
                    "relationship from the mapping workbook."
                ),
            )
        )

    return (
        tuple(result),
        tuple(findings),
    )


# ==========================================================
# 13. IDENTITY AND MAPPING CONSISTENCY
# ==========================================================

def validate_identity_mapping_consistency(
    mappings: tuple[ResolvedColumnMapping, ...],
    config: ComparisonConfig,
) -> tuple[ValidationFinding, ...]:

    findings = []

    identity_by_old = {}

    identity_by_new = {}

    for label, pair in get_identity_column_pairs(
        config
    ):

        identity_by_old[
            pair.old_excel_column
        ] = (label, pair)

        identity_by_new[
            pair.new_excel_column
        ] = (label, pair)

    for mapping in mappings:

        if not mapping.is_resolved:

            continue

        old_position = (
            mapping.old_column.excel_column
        )

        new_position = (
            mapping.new_column.excel_column
        )

        pair_key = (
            old_position,
            new_position,
        )

        applicable = []

        if old_position in identity_by_old:

            applicable.append(
                identity_by_old[old_position]
            )

        if new_position in identity_by_new:

            selected = identity_by_new[
                new_position
            ]

            if selected not in applicable:

                applicable.append(selected)

        for label, identity_pair in applicable:

            if (
                get_pair_key(identity_pair)
                != pair_key
            ):

                findings.append(
                    ValidationFinding(
                        severity=(
                            ValidationSeverity.ERROR
                        ),
                        code=(
                            "IDENTITY_MAPPING_CONFLICT"
                        ),
                        message=(
                            f"{label} conflicts with "
                            "a mapped column relationship."
                        ),
                        old_excel_column=old_position,
                        new_excel_column=new_position,
                        mapping_excel_row=(
                            mapping.mapping.mapping_excel_row
                        ),
                        recommendation=(
                            "Align the selected identity "
                            "columns with the mapping."
                        ),
                    )
                )

                continue

            if (
                mapping.rule.comparison_type
                != identity_pair.comparison_type
            ):

                findings.append(
                    ValidationFinding(
                        severity=(
                            ValidationSeverity.ERROR
                        ),
                        code=(
                            "IDENTITY_COMPARISON_TYPE_CONFLICT"
                        ),
                        message=(
                            f"{label} uses a different "
                            "comparison type from its "
                            "mapped field rule."
                        ),
                        old_excel_column=old_position,
                        new_excel_column=new_position,
                        mapping_excel_row=(
                            mapping.mapping.mapping_excel_row
                        ),
                        recommendation=(
                            "Use consistent comparison "
                            "types for identity fields."
                        ),
                    )
                )

            if mapping.rule.numeric_tolerance != 0:

                findings.append(
                    ValidationFinding(
                        severity=(
                            ValidationSeverity.ERROR
                        ),
                        code=(
                            "IDENTITY_TOLERANCE_NOT_ALLOWED"
                        ),
                        message=(
                            f"{label} cannot use "
                            "approximate numeric matching."
                        ),
                        old_excel_column=old_position,
                        new_excel_column=new_position,
                        mapping_excel_row=(
                            mapping.mapping.mapping_excel_row
                        ),
                        recommendation=(
                            "Set identity field tolerance "
                            "to zero."
                        ),
                    )
                )

            if (
                mapping.rule.aggregation_method
                != AggregationMethod.NONE
            ):

                findings.append(
                    ValidationFinding(
                        severity=(
                            ValidationSeverity.ERROR
                        ),
                        code=(
                            "IDENTITY_AGGREGATION_NOT_ALLOWED"
                        ),
                        message=(
                            f"{label} cannot be used "
                            "as an aggregate field."
                        ),
                        old_excel_column=old_position,
                        new_excel_column=new_position,
                        mapping_excel_row=(
                            mapping.mapping.mapping_excel_row
                        ),
                        recommendation=(
                            "Remove aggregation from "
                            "identity fields."
                        ),
                    )
                )

    return tuple(findings)


# ==========================================================
# 14. CONFIGURED FIELD RULE VALIDATION
# ==========================================================

def validate_configured_field_rules(
    mappings: tuple[ResolvedColumnMapping, ...],
    config: ComparisonConfig,
    old_positions: dict[int, ColumnDefinition],
    new_positions: dict[int, ColumnDefinition],
) -> tuple[ValidationFinding, ...]:

    findings = []

    authorized_pairs = {
        (
            mapping.old_column.excel_column,
            mapping.new_column.excel_column,
        )

        for mapping in mappings

        if mapping.is_resolved
    }

    for rule in config.field_rules:

        pair = rule.column_pair

        key = get_pair_key(pair)

        if (
            pair.old_excel_column
            not in old_positions
            or pair.new_excel_column
            not in new_positions
        ):

            findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.ERROR,
                    code="INVALID_FIELD_RULE_COLUMN",
                    message=(
                        "Configured field rule refers "
                        "to an unavailable column."
                    ),
                    old_excel_column=(
                        pair.old_excel_column
                    ),
                    new_excel_column=(
                        pair.new_excel_column
                    ),
                    recommendation=(
                        "Select valid old and new columns."
                    ),
                )
            )

            continue

        if key not in authorized_pairs:

            findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.ERROR,
                    code="UNAUTHORIZED_FIELD_RULE",
                    message=(
                        "Configured field rule does not "
                        "correspond to a resolved mapping."
                    ),
                    old_excel_column=(
                        pair.old_excel_column
                    ),
                    new_excel_column=(
                        pair.new_excel_column
                    ),
                    recommendation=(
                        "Correct the mapping or remove "
                        "the unrelated field rule."
                    ),
                )
            )

    return tuple(findings)


# ==========================================================
# 15. COMPLETE COLUMN MAPPING PLAN
# ==========================================================

def build_column_mapping_plan(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
) -> ColumnMappingPlan:
    """
    Resolve and validate all comparison relationships.

    Missing mapped columns are retained as unresolved
    entries. They do not qualify as successful matches.

    Invalid references, conflicting relationships and
    ambiguous columns block comparison.
    """

    validate_mapping_inputs(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    old_positions = build_column_position_index(
        old_data
    )

    new_positions = build_column_position_index(
        new_data
    )

    old_headers = build_header_index(
        old_data,
        config,
    )

    new_headers = build_header_index(
        new_data,
        config,
    )

    configured_rules = build_field_rule_index(
        config
    )

    identity_pairs = build_identity_pair_index(
        config
    )

    findings = list(
        validate_identity_columns(
            old_positions,
            new_positions,
            config,
        )
    )

    candidates = []

    for mapping in mapping_data.mappings:

        resolved, entry_findings = (
            resolve_mapping_entry(
                mapping=mapping,
                old_positions=old_positions,
                new_positions=new_positions,
                old_headers=old_headers,
                new_headers=new_headers,
                configured_rules=configured_rules,
                identity_pairs=identity_pairs,
                config=config,
            )
        )

        candidates.append(resolved)

        findings.extend(entry_findings)

    # Detect conflicts before consolidating identical
    # duplicates so conflicting entries cannot disappear.

    conflict_checked, conflict_findings = (
        detect_conflicting_mappings(
            tuple(candidates)
        )
    )

    findings.extend(conflict_findings)

    mappings, duplicate_findings = (
        consolidate_duplicate_mappings(
            conflict_checked
        )
    )

    findings.extend(duplicate_findings)

    findings.extend(
        validate_identity_mapping_consistency(
            mappings,
            config,
        )
    )

    findings.extend(
        validate_configured_field_rules(
            mappings,
            config,
            old_positions,
            new_positions,
        )
    )

    if not any(
        mapping.is_resolved
        for mapping in mappings
    ):

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.ERROR,
                code="NO_RESOLVED_MAPPINGS",
                message=(
                    "No authorized mapped fields "
                    "are available for comparison."
                ),
                recommendation=(
                    "Provide at least one valid "
                    "column relationship."
                ),
            )
        )

    # Aggregation preferences are retained when
    # switching to Sheet Comparison, but they are
    # never active in that mode.

    if config.is_sheet_comparison:

        if any(
            mapping.is_resolved
            and mapping.rule.aggregation_method
            != AggregationMethod.NONE

            for mapping in mappings
        ):

            findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.INFO,
                    code="SHEET_AGGREGATION_DISABLED",
                    message=(
                        "Voucher aggregation preferences "
                        "are retained but disabled "
                        "in Sheet Comparison."
                    ),
                )
            )

    plan = ColumnMappingPlan(
        mappings=mappings,
        findings=tuple(findings),
    )

    verify_mapping_row_coverage(
        mapping_data,
        plan,
    )

    return plan


# ==========================================================
# 16. ORIGINAL MAPPING ROW COVERAGE
# ==========================================================

def verify_mapping_row_coverage(
    mapping_data: MappingData,
    plan: ColumnMappingPlan,
) -> None:
    """
    Account for every original mapping entry.

    A row must appear either in the mapping plan or
    as a documented identical duplicate.
    """

    expected_rows = {
        mapping.mapping_excel_row
        for mapping in mapping_data.mappings
    }

    retained_rows = [
        mapping.mapping.mapping_excel_row
        for mapping in plan.mappings
    ]

    duplicate_rows = [
        finding.mapping_excel_row

        for finding in plan.findings

        if finding.code
        == "DUPLICATE_MAPPING_ENTRY"
    ]

    accounted_rows = (
        retained_rows
        + duplicate_rows
    )

    if len(accounted_rows) != len(
        set(accounted_rows)
    ):

        raise ColumnMappingError(
            "A mapping row has been accounted "
            "for more than once."
        )

    if set(accounted_rows) != expected_rows:

        raise ColumnMappingError(
            "Original mapping row coverage "
            "could not be verified."
        )


# ==========================================================
# 17. MAPPING PLAN AUTHORIZATION
# ==========================================================

def authorize_mapping_plan(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
    plan: ColumnMappingPlan | None = None,
    require_all_mappings: bool = False,
) -> ColumnMappingPlan:
    """
    Independently rebuild the mapping plan before use.

    Missing mappings may permit a partial comparison
    for diagnostic purposes.

    The complete result cannot be classified as fully
    matched while unresolved mapped fields remain.
    """

    if type(require_all_mappings) is not bool:

        raise ColumnMappingError(
            "Strict mapping indicator must be boolean."
        )

    rebuilt = build_column_mapping_plan(
        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,
        config=config,
    )

    if plan is not None:

        if not isinstance(
            plan,
            ColumnMappingPlan,
        ):

            raise ColumnMappingError(
                "Invalid existing mapping plan."
            )

        if plan != rebuilt:

            raise ColumnMappingError(
                "Mapping plan no longer agrees "
                "with the original inputs "
                "and configuration."
            )

    if not rebuilt.can_compare:

        raise ColumnMappingError(
            "Comparison is blocked by unresolved "
            "mapping configuration errors."
        )

    if (
        require_all_mappings
        and rebuilt.unresolved_count > 0
    ):

        raise ColumnMappingError(
            "Strict comparison requires every "
            "mapping relationship to be resolved."
        )

    return rebuilt


# ==========================================================
# 18. AUTHORIZED FIELD RULES
# ==========================================================

def get_authorized_field_rules(
    plan: ColumnMappingPlan,
) -> tuple[FieldComparisonRule, ...]:

    if not isinstance(
        plan,
        ColumnMappingPlan,
    ):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    if not plan.can_compare:

        raise ColumnMappingError(
            "Field rules cannot be authorized "
            "from a blocked mapping plan."
        )

    return tuple(
        mapping.rule

        for mapping in plan.mappings

        if mapping.is_resolved
    )


def get_active_aggregation_rules(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
    plan: ColumnMappingPlan,
) -> tuple[FieldComparisonRule, ...]:
    """
    Return authorized active aggregation rules.

    Sheet Comparison always returns an empty tuple,
    even when Voucher aggregation preferences exist.

    The plan is rebuilt before returning active rules.
    """

    authorized = authorize_mapping_plan(
        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,
        config=config,
        plan=plan,
    )

    if not config.is_voucher_comparison:

        return ()

    return tuple(
        rule

        for rule in get_authorized_field_rules(
            authorized
        )

        if rule.aggregation_method
        != AggregationMethod.NONE
    )


# ==========================================================
# 19. MAPPING SUMMARY
# ==========================================================

def get_mapping_plan_summary(
    plan: ColumnMappingPlan,
) -> dict[str, object]:

    if not isinstance(
        plan,
        ColumnMappingPlan,
    ):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    status_counts = {
        status.value: 0
        for status in MappingStatus
    }

    for mapping in plan.mappings:

        status_counts[
            mapping.status.value
        ] += 1

    duplicate_count = sum(
        finding.code == "DUPLICATE_MAPPING_ENTRY"
        for finding in plan.findings
    )

    warning_count = sum(
        finding.severity
        == ValidationSeverity.WARNING

        for finding in plan.findings
    )

    information_count = sum(
        finding.severity
        == ValidationSeverity.INFO

        for finding in plan.findings
    )

    return {
        "column_mapper_version":
            COLUMN_MAPPER_VERSION,

        "original_mapping_entries":
            plan.total_mappings + duplicate_count,

        "unique_mapping_entries":
            plan.total_mappings,

        "resolved_mappings":
            plan.resolved_count,

        "unresolved_mappings":
            plan.unresolved_count,

        "duplicate_mapping_entries":
            duplicate_count,

        "missing_old_columns":
            status_counts[
                MappingStatus.MISSING_OLD_COLUMN.value
            ],

        "missing_new_columns":
            status_counts[
                MappingStatus.MISSING_NEW_COLUMN.value
            ],

        "ambiguous_old_columns":
            status_counts[
                MappingStatus.AMBIGUOUS_OLD_COLUMN.value
            ],

        "ambiguous_new_columns":
            status_counts[
                MappingStatus.AMBIGUOUS_NEW_COLUMN.value
            ],

        "conflicting_mappings":
            status_counts[
                MappingStatus.CONFLICTING.value
            ],

        "invalid_mappings":
            status_counts[
                MappingStatus.INVALID.value
            ],

        "validation_errors":
            plan.error_count,

        "validation_warnings":
            warning_count,

        "validation_information":
            information_count,

        "all_mappings_resolved":
            (
                plan.can_compare
                and plan.unresolved_count == 0
            ),

        "can_compare":
            plan.can_compare,

        "status_counts":
            status_counts,
    }


# ==========================================================
# 20. MAPPING PREVIEW
# ==========================================================

def get_mapping_plan_preview(
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> tuple[dict[str, object], ...]:
    """
    Generate UI/report metadata without copying
    original business cell values.
    """

    if not isinstance(
        plan,
        ColumnMappingPlan,
    ):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise ColumnMappingError(
            "Invalid comparison configuration."
        )

    duplicate_rows = defaultdict(list)

    for finding in plan.findings:

        if finding.code == "DUPLICATE_MAPPING_ENTRY":

            key = (
                finding.old_excel_column,
                finding.new_excel_column,
            )

            duplicate_rows[key].append(
                finding.mapping_excel_row
            )

    rows = []

    for mapping in plan.mappings:

        old_position = (
            mapping.old_column.excel_column

            if mapping.old_column is not None

            else mapping.mapping.old_excel_column
        )

        new_position = (
            mapping.new_column.excel_column

            if mapping.new_column is not None

            else mapping.mapping.new_excel_column
        )

        key = (
            old_position,
            new_position,
        )

        original_rows = (
            mapping.mapping.mapping_excel_row,
        )

        if mapping.is_resolved:

            original_rows += tuple(
                duplicate_rows.get(
                    key,
                    (),
                )
            )

        configured_aggregation = (
            mapping.rule.aggregation_method

            if mapping.rule is not None

            else AggregationMethod.NONE
        )

        active_aggregation = (
            configured_aggregation

            if (
                config.is_voucher_comparison
                and plan.can_compare
            )

            else AggregationMethod.NONE
        )

        rows.append(
            {
                "Mapping Row":
                    mapping.mapping.mapping_excel_row,

                "Original Mapping Rows":
                    original_rows,

                "Old Column Reference":
                    mapping.mapping.old_column_name,

                "New Column Reference":
                    mapping.mapping.new_column_name,

                "Old Excel Column":
                    old_position,

                "New Excel Column":
                    new_position,

                "Resolved Old Header":
                    (
                        mapping.old_column.name

                        if mapping.old_column is not None

                        else ""
                    ),

                "Resolved New Header":
                    (
                        mapping.new_column.name

                        if mapping.new_column is not None

                        else ""
                    ),

                "Mapping Status":
                    mapping.status.value,

                "Comparison Type":
                    (
                        mapping.rule.comparison_type.value

                        if mapping.rule is not None

                        else ""
                    ),

                "Numeric Tolerance":
                    (
                        str(mapping.rule.numeric_tolerance)

                        if mapping.rule is not None

                        else ""
                    ),

                "Configured Aggregation":
                    configured_aggregation.value,

                "Active Aggregation":
                    active_aggregation.value,

                "Details":
                    mapping.details,
            }
        )

    return tuple(rows)


# ==========================================================
# 21. VALIDATION FINDINGS PREVIEW
# ==========================================================

def get_mapping_findings_preview(
    plan: ColumnMappingPlan,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        plan,
        ColumnMappingPlan,
    ):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    return tuple(
        {
            "Severity":
                finding.severity.value,

            "Code":
                finding.code,

            "Message":
                finding.message,

            "Mapping Row":
                finding.mapping_excel_row,

            "Old Excel Column":
                finding.old_excel_column,

            "New Excel Column":
                finding.new_excel_column,

            "Recommendation":
                finding.recommendation,
        }

        for finding in plan.findings
    )


# ==========================================================
# 22. AVAILABLE IDENTITY COLUMN OPTIONS
# ==========================================================

def get_comparison_column_options(
    workbook: WorkbookData,
) -> tuple[dict[str, object], ...]:
    """
    Provide physical-column-aware selector options.

    Duplicate and blank headers remain distinguishable
    using their physical Excel column numbers.
    """

    if not isinstance(
        workbook,
        WorkbookData,
    ):

        raise ColumnMappingError(
            "Invalid workbook data."
        )

    return tuple(
        {
            "excel_column":
                column.excel_column,

            "name":
                column.name,

            "label":
                (
                    f"{column.name} "
                    f"[Column {column.excel_column}]"

                    if column.has_header

                    else (
                        "(Blank Header) "
                        f"[Column {column.excel_column}]"
                    )
                ),

            "number_format":
                column.number_format,
        }

        for column in workbook.columns
    )


# ==========================================================
# 23. UNMAPPED COLUMN INFORMATION
# ==========================================================

def get_unmapped_columns(
    old_data: WorkbookData,
    new_data: WorkbookData,
    plan: ColumnMappingPlan,
) -> dict[str, tuple[ColumnDefinition, ...]]:
    """
    Identify original fields not covered by resolved
    mapping relationships.

    These fields remain available for full-row display.
    """

    old_used = {
        mapping.old_column.excel_column

        for mapping in plan.mappings

        if mapping.is_resolved
    }

    new_used = {
        mapping.new_column.excel_column

        for mapping in plan.mappings

        if mapping.is_resolved
    }

    return {
        "old": tuple(
            column

            for column in old_data.columns

            if column.excel_column not in old_used
        ),

        "new": tuple(
            column

            for column in new_data.columns

            if column.excel_column not in new_used
        ),
    }


# ==========================================================
# 24. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "COLUMN_MAPPER_VERSION",
    "ColumnMappingError",
    "ColumnResolution",
    "normalize_header",
    "build_column_position_index",
    "build_header_index",
    "resolve_column_reference",
    "get_identity_column_pairs",
    "build_column_mapping_plan",
    "verify_mapping_row_coverage",
    "authorize_mapping_plan",
    "get_authorized_field_rules",
    "get_active_aggregation_rules",
    "get_mapping_plan_summary",
    "get_mapping_plan_preview",
    "get_mapping_findings_preview",
    "get_comparison_column_options",
    "get_unmapped_columns",
]
