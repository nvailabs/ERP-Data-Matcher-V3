
"""
ERP Matcher - Mapping and Migration Engine.

Combines exact matching and mapping-based matching
into a complete, reusable Excel migration workflow.

Responsibilities:
- Dynamic column configuration
- Old-to-new mapping indexing
- Duplicate and conflicting relationship detection
- Exact-match priority
- Safe mapping fallback
- Existing destination value protection
- Formula and Excel error protection
- Original Excel row tracking
- Structured migration results

This module does not modify or save Excel workbooks.
It prepares approved cell updates for the exporter.
"""

from __future__ import annotations

import logging

from collections import Counter, defaultdict
from collections.abc import Mapping
from dataclasses import dataclass, replace
from numbers import Integral
from types import MappingProxyType
from typing import Any, Callable

import pandas as pd

from config.settings import (
    DEFAULT_OVERWRITE,
    METHOD_EXACT,
    METHOD_MAPPING,
    METHOD_NONE,
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_EXISTING,
    STATUS_MISSING_SOURCE,
    STATUS_MISSING_COMPARISON,
    STATUS_PROTECTED_FORMULA,
)

from core.excel_reader import SheetData

from core.name_matcher import (
    DEFAULT_NORMALIZATION,
    STATUS_INVALID_COMPARISON,
    STATUS_INVALID_SOURCE,
    MatchingError,
    NormalizationConfig,
    NormalizedKey,
    SourceIndex,
    build_source_index,
    find_exact_match,
    get_source_index_summary,
    is_missing_value,
    is_protected_cell,
    normalize_value,
)


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

logger = logging.getLogger("erp_matcher.mapping_engine")

STATUS_PROTECTED_ERROR = "Protected Excel Error"

STATUS_INVALID_MAPPING = "Invalid Mapping"

STATUS_INVALID_DESTINATION = "Invalid Destination Value"

MIGRATION_STATUSES = (
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_EXISTING,
    STATUS_MISSING_SOURCE,
    STATUS_MISSING_COMPARISON,
    STATUS_INVALID_COMPARISON,
    STATUS_INVALID_SOURCE,
    STATUS_PROTECTED_FORMULA,
    STATUS_PROTECTED_ERROR,
    STATUS_INVALID_MAPPING,
    STATUS_INVALID_DESTINATION,
)

ProgressCallback = Callable[[int, int], None]


# ==========================================================
# 2. CUSTOM EXCEPTION
# ==========================================================

class MappingEngineError(MatchingError):
    """User-facing mapping or migration configuration error."""


# ==========================================================
# 3. MIGRATION CONFIGURATION
# ==========================================================

@dataclass(frozen=True, slots=True)
class MigrationConfig:
    """Dynamic column selections for all three worksheets."""

    source_compare_column: str

    source_retrieve_column: str

    destination_compare_column: str

    destination_target_column: str

    mapping_old_column: str

    mapping_new_column: str

    overwrite_existing: bool = DEFAULT_OVERWRITE

    normalization: NormalizationConfig = DEFAULT_NORMALIZATION


# ==========================================================
# 4. MAPPING RECORD MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class MappingRecord:
    """Represent one valid mapping relationship."""

    excel_row: int

    old_value: Any

    new_value: Any

    old_key: NormalizedKey

    new_key: NormalizedKey


# ==========================================================
# 5. MAPPING VALIDATION ISSUE
# ==========================================================

@dataclass(frozen=True, slots=True)
class MappingIssue:
    """Describe an issue detected in the mapping worksheet."""

    excel_rows: tuple[int, ...]

    issue_type: str

    details: str

    old_value: Any = None

    new_value: Any = None


# ==========================================================
# 6. MAPPING INDEX MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class MappingIndex:
    """Indexed mapping relationships and validation metadata."""

    old_column: str

    new_column: str

    records_by_new: Mapping[
        NormalizedKey,
        tuple[MappingRecord, ...],
    ]

    records_by_old: Mapping[
        NormalizedKey,
        tuple[MappingRecord, ...],
    ]

    invalid_rows_by_new: Mapping[
        NormalizedKey,
        tuple[int, ...],
    ]

    normalization: NormalizationConfig

    total_mapping_rows: int

    valid_mapping_rows: int

    invalid_mapping_rows: tuple[int, ...]

    duplicate_relationship_rows: tuple[int, ...]

    conflicting_new_keys: frozenset[NormalizedKey]

    conflicting_old_keys: frozenset[NormalizedKey]

    issues: tuple[MappingIssue, ...]

    @property
    def unique_relationship_count(self) -> int:

        return sum(
            len({
                record.old_key
                for record in records
            })
            for records in self.records_by_new.values()
        )

    @property
    def duplicate_relationship_count(self) -> int:

        return len(self.duplicate_relationship_rows)

    @property
    def conflicting_new_key_count(self) -> int:

        return len(self.conflicting_new_keys)

    @property
    def conflicting_old_key_count(self) -> int:

        return len(self.conflicting_old_keys)


# ==========================================================
# 7. ROW-LEVEL MIGRATION RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class MigrationRowResult:
    """Complete matching outcome for one destination row."""

    destination_excel_row: int

    destination_comparison_value: Any

    original_destination_value: Any

    final_destination_value: Any

    status: str

    method: str = METHOD_NONE

    retrieved_value: Any = None

    source_comparison_value: Any = None

    source_rows: tuple[int, ...] = ()

    mapping_old_value: Any = None

    mapping_new_value: Any = None

    mapping_rows: tuple[int, ...] = ()

    source_duplicate_count: int = 0

    mapping_duplicate_count: int = 0

    destination_duplicate_count: int = 0

    destination_duplicate_rows: tuple[int, ...] = ()

    write_required: bool = False

    details: str = ""

    @property
    def is_matched(self) -> bool:

        return self.status in (
            STATUS_EXACT_MATCH,
            STATUS_MAPPING_MATCH,
        )

    @property
    def is_ambiguous(self) -> bool:

        return self.status == STATUS_AMBIGUOUS


# ==========================================================
# 8. APPROVED EXCEL CELL UPDATE
# ==========================================================

@dataclass(frozen=True, slots=True)
class CellUpdate:
    """
    Represent one approved destination cell modification.

    The exporter will consume these instructions instead
    of rebuilding the entire destination workbook.
    """

    sheet_name: str

    excel_row: int

    excel_column: int

    column_name: str

    original_value: Any

    new_value: Any

    matching_method: str

    source_rows: tuple[int, ...] = ()

    mapping_rows: tuple[int, ...] = ()


# ==========================================================
# 9. COMPLETE MIGRATION RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class MigrationResult:
    """Complete result of one migration operation."""

    config: MigrationConfig

    source_filename: str

    destination_filename: str

    mapping_filename: str

    source_sheet_name: str

    destination_sheet_name: str

    mapping_sheet_name: str

    updated_dataframe: pd.DataFrame

    row_results: tuple[MigrationRowResult, ...]

    cell_updates: tuple[CellUpdate, ...]

    source_index_summary: Mapping[str, int]

    mapping_index_summary: Mapping[str, int]

    mapping_issues: tuple[MappingIssue, ...]

    summary: Mapping[str, int]

    @property
    def total_records(self) -> int:

        return len(self.row_results)

    @property
    def total_updates(self) -> int:

        return len(self.cell_updates)

    @property
    def matched_records(self) -> int:

        return self.summary["total_matched"]

    @property
    def success_rate(self) -> float:

        if not self.total_records:

            return 0.0

        return round(
            self.matched_records
            / self.total_records
            * 100,
            2,
        )

    def preview(
        self,
        limit: int = 20,
    ) -> pd.DataFrame:
        """Return a copy of the updated data preview."""

        if type(limit) is not int or limit < 0:

            raise MappingEngineError(
                "Preview limit must be a "
                "non-negative integer."
            )

        return self.updated_dataframe.head(
            limit
        ).copy(deep=True)

    def results_by_status(
        self,
        status: str,
    ) -> tuple[MigrationRowResult, ...]:
        """Return migration results for a selected status."""

        return tuple(
            result
            for result in self.row_results
            if result.status == status
        )


# ==========================================================
# 10. WORKSHEET VALIDATION
# ==========================================================

def validate_sheet_columns(
    sheet: SheetData,
    columns: tuple[str, ...],
    role: str,
) -> None:
    """Validate worksheet data and selected columns."""

    if not isinstance(sheet, SheetData):

        raise MappingEngineError(
            f"Invalid {role} worksheet data."
        )

    frame = sheet.dataframe

    if not isinstance(frame, pd.DataFrame):

        raise MappingEngineError(
            f"Invalid {role} DataFrame."
        )

    if frame.empty:

        raise MappingEngineError(
            f"The {role} worksheet contains no records."
        )

    if not frame.columns.is_unique:

        raise MappingEngineError(
            f"The {role} worksheet contains "
            "duplicate column headers."
        )

    if not frame.index.is_unique:

        raise MappingEngineError(
            f"The {role} worksheet contains "
            "duplicate Excel row references."
        )

    if not all(
        isinstance(row, Integral)
        and not isinstance(row, bool)
        and sheet.header_row < row <= 1_048_576
        for row in frame.index
    ):

        raise MappingEngineError(
            f"The {role} worksheet contains "
            "invalid Excel row references."
        )

    positions = tuple(
        sheet.column_numbers.values()
    )

    if not all(
        isinstance(position, Integral)
        and not isinstance(position, bool)
        and 1 <= position <= 16_384
        for position in positions
    ):

        raise MappingEngineError(
            f"The {role} worksheet contains "
            "invalid Excel column positions."
        )

    if len(set(positions)) != len(positions):

        raise MappingEngineError(
            f"The {role} worksheet contains "
            "duplicate Excel column positions."
        )

    for column in columns:

        if not isinstance(column, str) or not column.strip():

            raise MappingEngineError(
                f"A required {role} column "
                "has not been selected."
            )

        if (
            column not in sheet.column_numbers
            or column not in frame.columns
        ):

            raise MappingEngineError(
                f"A selected {role} column "
                "does not exist."
            )


# ==========================================================
# 11. VALIDATE MIGRATION CONFIGURATION
# ==========================================================

def validate_migration_config(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
) -> None:
    """Validate all three worksheet selections."""

    if not isinstance(config, MigrationConfig):

        raise MappingEngineError(
            "Invalid migration configuration."
        )

    if not isinstance(
        config.normalization,
        NormalizationConfig,
    ):

        raise MappingEngineError(
            "Invalid normalization configuration."
        )

    if type(config.overwrite_existing) is not bool:

        raise MappingEngineError(
            "Overwrite configuration must be boolean."
        )

    validate_sheet_columns(
        source,
        (
            config.source_compare_column,
            config.source_retrieve_column,
        ),
        "source",
    )

    validate_sheet_columns(
        destination,
        (
            config.destination_compare_column,
            config.destination_target_column,
        ),
        "destination",
    )

    validate_sheet_columns(
        mapping,
        (
            config.mapping_old_column,
            config.mapping_new_column,
        ),
        "mapping",
    )

    # Prevent overwriting the comparison column.

    if (
        config.destination_compare_column
        == config.destination_target_column
    ):

        raise MappingEngineError(
            "Destination comparison and target "
            "columns must be different."
        )

    # Mapping must contain two independently
    # selected relationship columns.

    if (
        config.mapping_old_column
        == config.mapping_new_column
    ):

        raise MappingEngineError(
            "Mapping old and new columns "
            "must be different."
        )


# ==========================================================
# 12. BUILD MAPPING LOOKUP INDEX
# ==========================================================

def build_mapping_index(
    mapping: SheetData,
    old_column: str,
    new_column: str,
    config: NormalizationConfig = DEFAULT_NORMALIZATION,
) -> MappingIndex:
    """
    Build a bidirectional mapping lookup index.

    Primary lookup direction:
        New comparison key -> Old comparison key

    The reverse index is used to detect an old
    comparison key linked to multiple new keys.
    """

    validate_sheet_columns(
        mapping,
        (old_column, new_column),
        "mapping",
    )

    if old_column == new_column:

        raise MappingEngineError(
            "Mapping old and new columns "
            "must be different."
        )

    if not isinstance(config, NormalizationConfig):

        raise MappingEngineError(
            "Invalid normalization configuration."
        )

    records_by_new = defaultdict(list)

    records_by_old = defaultdict(list)

    invalid_rows_by_new = defaultdict(list)

    relationship_groups = defaultdict(list)

    invalid_rows: list[int] = []

    duplicate_rows: list[int] = []

    issues: list[MappingIssue] = []

    valid_count = 0

    frame = mapping.dataframe

    # ------------------------------------------------------
    # Read and normalize mapping relationships
    # ------------------------------------------------------

    for row, old_value, new_value in zip(
        frame.index,
        frame[old_column],
        frame[new_column],
    ):

        excel_row = int(row)

        old_protected = is_protected_cell(
            mapping,
            excel_row,
            old_column,
        )

        new_protected = is_protected_cell(
            mapping,
            excel_row,
            new_column,
        )

        old_key = (
            None
            if old_protected
            else normalize_value(
                old_value,
                config,
            )
        )

        new_key = (
            None
            if new_protected
            else normalize_value(
                new_value,
                config,
            )
        )

        # --------------------------------------------------
        # Missing, protected or invalid mapping values
        # --------------------------------------------------

        if old_key is None or new_key is None:

            invalid_rows.append(excel_row)

            reasons: list[str] = []

            if old_protected:

                reasons.append(
                    "Old mapping cell contains "
                    "a formula or Excel error."
                )

            elif old_key is None:

                reasons.append(
                    "Old mapping value is "
                    "missing or invalid."
                )

            if new_protected:

                reasons.append(
                    "New mapping cell contains "
                    "a formula or Excel error."
                )

            elif new_key is None:

                reasons.append(
                    "New mapping value is "
                    "missing or invalid."
                )

            # Keep invalid relationships associated
            # with a usable new key. This prevents
            # them from silently disappearing.

            if new_key is not None:

                invalid_rows_by_new[
                    new_key
                ].append(excel_row)

            issues.append(
                MappingIssue(
                    excel_rows=(excel_row,),
                    issue_type=STATUS_INVALID_MAPPING,
                    details=" ".join(reasons),
                    old_value=old_value,
                    new_value=new_value,
                )
            )

            continue

        # --------------------------------------------------
        # Create a valid relationship record
        # --------------------------------------------------

        record = MappingRecord(
            excel_row=excel_row,
            old_value=old_value,
            new_value=new_value,
            old_key=old_key,
            new_key=new_key,
        )

        records_by_new[new_key].append(record)

        records_by_old[old_key].append(record)

        relationship_groups[
            (old_key, new_key)
        ].append(record)

        valid_count += 1

    # ------------------------------------------------------
    # Detect repeated identical relationships
    # ------------------------------------------------------

    for records in relationship_groups.values():

        if len(records) <= 1:

            continue

        duplicate_rows.extend(
            record.excel_row
            for record in records[1:]
        )

        issues.append(
            MappingIssue(
                excel_rows=tuple(
                    record.excel_row
                    for record in records
                ),
                issue_type="Duplicate Mapping Relationship",
                details=(
                    "The same normalized mapping "
                    "relationship appears multiple times."
                ),
                old_value=records[0].old_value,
                new_value=records[0].new_value,
            )
        )

    # ------------------------------------------------------
    # Detect one new key linked to multiple old keys
    # ------------------------------------------------------

    conflicting_new_keys = set()

    for new_key, records in records_by_new.items():

        unique_old_keys = {
            record.old_key
            for record in records
        }

        if len(unique_old_keys) > 1:

            conflicting_new_keys.add(new_key)

            issues.append(
                MappingIssue(
                    excel_rows=tuple(
                        record.excel_row
                        for record in records
                    ),
                    issue_type="Conflicting New Mapping Key",
                    details=(
                        "One new comparison value "
                        "points to multiple old values."
                    ),
                    new_value=records[0].new_value,
                )
            )

    # ------------------------------------------------------
    # Detect one old key linked to multiple new keys
    # ------------------------------------------------------

    conflicting_old_keys = set()

    for old_key, records in records_by_old.items():

        unique_new_keys = {
            record.new_key
            for record in records
        }

        if len(unique_new_keys) > 1:

            conflicting_old_keys.add(old_key)

            issues.append(
                MappingIssue(
                    excel_rows=tuple(
                        record.excel_row
                        for record in records
                    ),
                    issue_type="Conflicting Old Mapping Key",
                    details=(
                        "One old comparison value "
                        "points to multiple new values."
                    ),
                    old_value=records[0].old_value,
                )
            )

    # ------------------------------------------------------
    # Return immutable lookup indexes
    # ------------------------------------------------------

    return MappingIndex(

        old_column=old_column,

        new_column=new_column,

        records_by_new=MappingProxyType({
            key: tuple(records)
            for key, records in records_by_new.items()
        }),

        records_by_old=MappingProxyType({
            key: tuple(records)
            for key, records in records_by_old.items()
        }),

        invalid_rows_by_new=MappingProxyType({
            key: tuple(rows)
            for key, rows in invalid_rows_by_new.items()
        }),

        normalization=config,

        total_mapping_rows=len(frame),

        valid_mapping_rows=valid_count,

        invalid_mapping_rows=tuple(
            sorted(invalid_rows)
        ),

        duplicate_relationship_rows=tuple(
            sorted(duplicate_rows)
        ),

        conflicting_new_keys=frozenset(
            conflicting_new_keys
        ),

        conflicting_old_keys=frozenset(
            conflicting_old_keys
        ),

        issues=tuple(issues),

    )


# ==========================================================
# 13. MAPPING INDEX SUMMARY
# ==========================================================

def get_mapping_index_summary(
    mapping_index: MappingIndex,
) -> dict[str, int]:
    """Return mapping relationship statistics."""

    return {

        "total_mapping_rows": (
            mapping_index.total_mapping_rows
        ),

        "valid_mapping_rows": (
            mapping_index.valid_mapping_rows
        ),

        "invalid_mapping_rows": len(
            mapping_index.invalid_mapping_rows
        ),

        "unique_relationships": (
            mapping_index.unique_relationship_count
        ),

        "unique_old_keys": len(
            mapping_index.records_by_old
        ),

        "unique_new_keys": len(
            mapping_index.records_by_new
        ),

        "duplicate_relationship_rows": (
            mapping_index.duplicate_relationship_count
        ),

        "conflicting_new_keys": (
            mapping_index.conflicting_new_key_count
        ),

        "conflicting_old_keys": (
            mapping_index.conflicting_old_key_count
        ),

        "total_mapping_issues": len(
            mapping_index.issues
        ),

    }


# ==========================================================
# 14. DESTINATION DUPLICATE INDEX
# ==========================================================

def build_destination_duplicate_index(
    destination: SheetData,
    comparison_column: str,
    config: NormalizationConfig = DEFAULT_NORMALIZATION,
) -> Mapping[NormalizedKey, tuple[int, ...]]:
    """
    Detect duplicate destination comparison values.

    Duplicate destination rows are reported but are
    not deleted, reordered or automatically rejected.
    """

    validate_sheet_columns(
        destination,
        (comparison_column,),
        "destination",
    )

    groups = defaultdict(list)

    for row, value in zip(
        destination.dataframe.index,
        destination.dataframe[comparison_column],
    ):

        excel_row = int(row)

        if is_protected_cell(
            destination,
            excel_row,
            comparison_column,
        ):

            continue

        key = normalize_value(
            value,
            config,
        )

        if key is not None:

            groups[key].append(excel_row)

    duplicates = {
        key: tuple(rows)
        for key, rows in groups.items()
        if len(rows) > 1
    }

    return MappingProxyType(duplicates)


# ==========================================================
# 15. SUCCESSFUL VALUE TRANSFER RESULT
# ==========================================================

def approve_value_transfer(
    result: MigrationRowResult,
    retrieved_value: Any,
    status: str,
    method: str,
    **metadata: Any,
) -> MigrationRowResult:
    """Create a successful row result without writing Excel."""

    from core.name_matcher import value_signature

    # Avoid unnecessary writes when an explicitly
    # permitted overwrite would produce the same value.

    original_signature = value_signature(
        result.original_destination_value
    )

    retrieved_signature = value_signature(
        retrieved_value
    )

    if retrieved_signature is None:

        raise MappingEngineError(
            "Cannot approve an invalid "
            "retrieved source value."
        )

    write_required = (
        original_signature != retrieved_signature
    )

    return replace(

        result,

        status=status,

        method=method,

        retrieved_value=retrieved_value,

        final_destination_value=(
            retrieved_value
            if write_required
            else result.original_destination_value
        ),

        write_required=write_required,

        **metadata,

    )


# ==========================================================
# 16. MAPPING-BASED MATCHING
# ==========================================================

def find_mapping_match(
    result: MigrationRowResult,
    source_index: SourceIndex,
    mapping_index: MappingIndex,
) -> MigrationRowResult:
    """
    Resolve an unmatched destination through the mapping.

    This function is called only after the exact
    matching engine permits mapping fallback.
    """

    # Prevent accidental fallback for ambiguous,
    # invalid or already matched direct results.

    if result.status != STATUS_UNMATCHED:

        return result

    if (
        source_index.normalization
        != mapping_index.normalization
    ):

        raise MappingEngineError(
            "Source and mapping normalization "
            "configurations must be identical."
        )

    key = normalize_value(

        result.destination_comparison_value,

        mapping_index.normalization,

    )

    if key is None:

        return replace(

            result,

            status=STATUS_INVALID_COMPARISON,

            details=(
                "Destination comparison value "
                "cannot be used for mapping."
            ),

        )

    records = mapping_index.records_by_new.get(
        key,
        (),
    )

    invalid_rows = (
        mapping_index.invalid_rows_by_new.get(
            key,
            (),
        )
    )

    # ------------------------------------------------------
    # Invalid mapping relationships
    # ------------------------------------------------------

    if invalid_rows:

        affected_rows = tuple(
            sorted(
                set(invalid_rows)
                | {
                    record.excel_row
                    for record in records
                }
            )
        )

        return replace(

            result,

            status=(
                STATUS_AMBIGUOUS
                if records
                else STATUS_INVALID_MAPPING
            ),

            method=METHOD_MAPPING,

            mapping_rows=affected_rows,

            details=(
                "The destination key has missing "
                "or invalid mapping relationships."
            ),

        )

    # ------------------------------------------------------
    # No available mapping
    # ------------------------------------------------------

    if not records:

        return replace(

            result,

            details=(
                "No exact source match or "
                "mapping relationship was found."
            ),

        )

    mapping_rows = tuple(
        record.excel_row
        for record in records
    )

    # ------------------------------------------------------
    # Conflicting new mapping key
    # ------------------------------------------------------

    if key in mapping_index.conflicting_new_keys:

        return replace(

            result,

            status=STATUS_AMBIGUOUS,

            method=METHOD_MAPPING,

            mapping_rows=mapping_rows,

            details=(
                "The new mapping value points "
                "to multiple old comparison values."
            ),

        )

    # All remaining records have the same
    # normalized old-to-new relationship.

    selected = records[0]

    # ------------------------------------------------------
    # Conflicting old mapping key
    # ------------------------------------------------------

    if (
        selected.old_key
        in mapping_index.conflicting_old_keys
    ):

        related_records = (
            mapping_index.records_by_old[
                selected.old_key
            ]
        )

        affected_rows = tuple(
            sorted(
                record.excel_row
                for record in related_records
            )
        )

        return replace(

            result,

            status=STATUS_AMBIGUOUS,

            method=METHOD_MAPPING,

            mapping_old_value=selected.old_value,

            mapping_new_value=selected.new_value,

            mapping_rows=affected_rows,

            details=(
                "The old mapping value points "
                "to multiple new comparison values."
            ),

        )

    # ------------------------------------------------------
    # Retrieve actual value from the source index
    # ------------------------------------------------------

    source_match = find_exact_match(

        comparison_value=selected.old_value,

        source_index=source_index,

    )

    duplicate_count = max(
        0,
        len(records) - 1,
    )

    metadata = {

        "source_comparison_value": (
            source_match.source_comparison_value
        ),

        "source_rows": source_match.source_rows,

        "source_duplicate_count": (
            source_match.duplicate_count
        ),

        "mapping_old_value": selected.old_value,

        "mapping_new_value": selected.new_value,

        "mapping_rows": mapping_rows,

        "mapping_duplicate_count": duplicate_count,

    }

    # ------------------------------------------------------
    # Successful mapping match
    # ------------------------------------------------------

    if source_match.is_matched:

        return approve_value_transfer(

            result=result,

            retrieved_value=source_match.retrieved_value,

            status=STATUS_MAPPING_MATCH,

            method=METHOD_MAPPING,

            details=(
                "Mapping relationship resolved "
                "to a valid source record. "
                + source_match.details
            ),

            **metadata,

        )

    # ------------------------------------------------------
    # Mapping exists, but source record is unavailable
    # ------------------------------------------------------

    if source_match.status == STATUS_UNMATCHED:

        return replace(

            result,

            status=STATUS_UNMATCHED,

            method=METHOD_MAPPING,

            details=(
                "A mapping relationship exists, "
                "but its old comparison value "
                "was not found in the source."
            ),

            **metadata,

        )

    # ------------------------------------------------------
    # Mapping resolves to an unsafe source result
    # ------------------------------------------------------

    return replace(

        result,

        status=source_match.status,

        method=METHOD_MAPPING,

        details=(
            "Mapping relationship found, but the "
            "source value could not be safely retrieved. "
            + source_match.details
        ),

        **metadata,

    )


# ==========================================================
# 17. PROCESS ONE DESTINATION RECORD
# ==========================================================

def process_destination_record(
    destination: SheetData,
    excel_row: int,
    comparison_value: Any,
    original_value: Any,
    config: MigrationConfig,
    source_index: SourceIndex,
    mapping_index: MappingIndex,
    duplicate_index: Mapping[
        NormalizedKey,
        tuple[int, ...],
    ],
) -> MigrationRowResult:
    """Apply destination protection and matching priority."""

    target_column_number = (
        destination.column_numbers[
            config.destination_target_column
        ]
    )

    target_coordinate = (
        excel_row,
        target_column_number,
    )

    comparison_protected = is_protected_cell(

        destination,

        excel_row,

        config.destination_compare_column,

    )

    duplicate_key = (
        None
        if comparison_protected
        else normalize_value(
            comparison_value,
            config.normalization,
        )
    )

    duplicate_rows = (
        duplicate_index.get(duplicate_key, ())
        if duplicate_key is not None
        else ()
    )

    # ------------------------------------------------------
    # Initialize a row result without modifying data
    # ------------------------------------------------------

    result = MigrationRowResult(

        destination_excel_row=excel_row,

        destination_comparison_value=(
            comparison_value
        ),

        original_destination_value=original_value,

        final_destination_value=original_value,

        status=STATUS_UNMATCHED,

        destination_duplicate_rows=duplicate_rows,

        destination_duplicate_count=max(
            0,
            len(duplicate_rows) - 1,
        ),

    )

    # ------------------------------------------------------
    # Priority 1: Protect destination formula cells
    # ------------------------------------------------------

    if target_coordinate in destination.formula_cells:

        return replace(

            result,

            status=STATUS_PROTECTED_FORMULA,

            details=(
                "The destination target contains "
                "a formula and will not be overwritten."
            ),

        )

    # ------------------------------------------------------
    # Priority 2: Protect destination Excel errors
    # ------------------------------------------------------

    if target_coordinate in destination.error_cells:

        return replace(

            result,

            status=STATUS_PROTECTED_ERROR,

            details=(
                "The destination target contains "
                "an Excel error and is protected."
            ),

        )

    # ------------------------------------------------------
    # Priority 3: Preserve existing destination values
    # ------------------------------------------------------

    if (
        not config.overwrite_existing
        and not is_missing_value(original_value)
    ):

        return replace(

            result,

            status=STATUS_EXISTING,

            details=(
                "The existing destination value "
                "has been preserved."
            ),

        )

    # Reject unsupported existing scalar values
    # even when overwriting is enabled.

    if not is_missing_value(original_value):

        from core.name_matcher import value_signature

        if value_signature(original_value) is None:

            return replace(

                result,

                status=STATUS_INVALID_DESTINATION,

                details=(
                    "The existing destination value "
                    "has an unsupported data type."
                ),

            )

    # ------------------------------------------------------
    # Priority 4: Exact matching
    # ------------------------------------------------------

    exact_match = find_exact_match(

        comparison_value=comparison_value,

        source_index=source_index,

        comparison_is_protected=(
            comparison_protected
        ),

    )

    if exact_match.is_matched:

        return approve_value_transfer(

            result=result,

            retrieved_value=(
                exact_match.retrieved_value
            ),

            status=STATUS_EXACT_MATCH,

            method=METHOD_EXACT,

            source_comparison_value=(
                exact_match.source_comparison_value
            ),

            source_rows=exact_match.source_rows,

            source_duplicate_count=(
                exact_match.duplicate_count
            ),

            details=exact_match.details,

        )

    # Preserve unsuccessful exact-match metadata.

    result = replace(

        result,

        status=exact_match.status,

        method=exact_match.method,

        source_comparison_value=(
            exact_match.source_comparison_value
        ),

        source_rows=exact_match.source_rows,

        source_duplicate_count=(
            exact_match.duplicate_count
        ),

        details=exact_match.details,

    )

    # ------------------------------------------------------
    # Priority 5: Safe mapping fallback
    # ------------------------------------------------------

    if exact_match.can_try_mapping:

        return find_mapping_match(

            result=result,

            source_index=source_index,

            mapping_index=mapping_index,

        )

    # Ambiguous, missing or invalid exact matches
    # are returned without mapping fallback.

    return result


# ==========================================================
# 18. GENERATE MIGRATION SUMMARY
# ==========================================================

def generate_migration_summary(
    row_results: tuple[MigrationRowResult, ...],
    cell_updates: tuple[CellUpdate, ...],
    duplicate_index: Mapping[
        NormalizedKey,
        tuple[int, ...],
    ],
) -> dict[str, int]:
    """Generate mutually exclusive result counts."""

    counts = Counter(
        result.status
        for result in row_results
    )

    exact = counts[STATUS_EXACT_MATCH]

    mapped = counts[STATUS_MAPPING_MATCH]

    matched = exact + mapped

    existing = counts[STATUS_EXISTING]

    protected_formulas = counts[
        STATUS_PROTECTED_FORMULA
    ]

    protected_errors = counts[
        STATUS_PROTECTED_ERROR
    ]

    protected = (
        protected_formulas
        + protected_errors
    )

    total = len(row_results)

    updated = len(cell_updates)

    duplicate_destination_rows = sum(
        len(rows)
        for rows in duplicate_index.values()
    )

    duplicate_source_matches = sum(
        result.is_matched
        and result.source_duplicate_count > 0
        for result in row_results
    )

    duplicate_mapping_matches = sum(
        result.status == STATUS_MAPPING_MATCH
        and result.mapping_duplicate_count > 0
        for result in row_results
    )

    overwrites = sum(
        not is_missing_value(
            update.original_value
        )
        for update in cell_updates
    )

    # Detect unexpected result statuses rather
    # than allowing inconsistent report totals.

    unexpected = set(counts) - set(
        MIGRATION_STATUSES
    )

    if unexpected:

        raise MappingEngineError(
            "Migration produced an unknown "
            "matching status."
        )

    if updated > matched:

        raise MappingEngineError(
            "Approved update counts are inconsistent."
        )

    summary = {

        "total_records": total,

        "exact_matches": exact,

        "mapping_matches": mapped,

        "total_matched": matched,

        "unmatched_records": counts[
            STATUS_UNMATCHED
        ],

        "ambiguous_records": counts[
            STATUS_AMBIGUOUS
        ],

        "existing_preserved": existing,

        "missing_source_values": counts[
            STATUS_MISSING_SOURCE
        ],

        "missing_comparison_values": counts[
            STATUS_MISSING_COMPARISON
        ],

        "invalid_comparison_values": counts[
            STATUS_INVALID_COMPARISON
        ],

        "invalid_source_values": counts[
            STATUS_INVALID_SOURCE
        ],

        "invalid_mapping_records": counts[
            STATUS_INVALID_MAPPING
        ],

        "invalid_destination_values": counts[
            STATUS_INVALID_DESTINATION
        ],

        "protected_formulas": protected_formulas,

        "protected_errors": protected_errors,

        "total_protected": protected,

        "updated_cells": updated,

        "overwritten_cells": overwrites,

        "filled_blank_cells": updated - overwrites,

        "matched_without_change": matched - updated,

        "unchanged_records": total - updated,

        "requires_review": (
            total
            - matched
            - existing
        ),

        "duplicate_destination_keys": len(
            duplicate_index
        ),

        "duplicate_destination_rows": (
            duplicate_destination_rows
        ),

        "additional_duplicate_destination_rows": (
            duplicate_destination_rows
            - len(duplicate_index)
        ),

        "matches_with_source_duplicates": (
            duplicate_source_matches
        ),

        "matches_with_mapping_duplicates": (
            duplicate_mapping_matches
        ),

    }

    # Verify that all mutually exclusive statuses
    # account for every destination record.

    status_total = sum(
        counts[status]
        for status in MIGRATION_STATUSES
    )

    if status_total != total:

        raise MappingEngineError(
            "Migration result totals are inconsistent."
        )

    return summary


# ==========================================================
# 19. COMPLETE MIGRATION ENGINE
# ==========================================================

def run_migration(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    progress_callback: ProgressCallback | None = None,
) -> MigrationResult:
    """
    Execute the complete Excel data migration workflow.

    Processing order:
        1. Validate configuration
        2. Build source lookup index
        3. Build mapping lookup index
        4. Detect duplicate destination keys
        5. Protect destination target cells
        6. Attempt exact matching
        7. Attempt permitted mapping fallback
        8. Prepare approved cell updates
        9. Generate structured migration results

    No Excel workbook is modified or saved.
    """

    # ------------------------------------------------------
    # Validate configuration
    # ------------------------------------------------------

    validate_migration_config(

        source=source,

        destination=destination,

        mapping=mapping,

        config=config,

    )

    if (
        progress_callback is not None
        and not callable(progress_callback)
    ):

        raise MappingEngineError(
            "Progress callback must be callable."
        )

    logger.info(
        "Migration processing started. "
        "Source rows=%d, destination rows=%d, "
        "mapping rows=%d, overwrite=%s",
        source.row_count,
        destination.row_count,
        mapping.row_count,
        config.overwrite_existing,
    )

    # ------------------------------------------------------
    # Build exact source index
    # ------------------------------------------------------

    source_index = build_source_index(

        source=source,

        comparison_column=(
            config.source_compare_column
        ),

        retrieval_column=(
            config.source_retrieve_column
        ),

        config=config.normalization,

    )

    # ------------------------------------------------------
    # Build mapping index
    # ------------------------------------------------------

    mapping_index = build_mapping_index(

        mapping=mapping,

        old_column=config.mapping_old_column,

        new_column=config.mapping_new_column,

        config=config.normalization,

    )

    # ------------------------------------------------------
    # Detect duplicate destination keys
    # ------------------------------------------------------

    duplicate_index = (
        build_destination_duplicate_index(

            destination=destination,

            comparison_column=(
                config.destination_compare_column
            ),

            config=config.normalization,

        )
    )

    # ------------------------------------------------------
    # Create an independent destination DataFrame
    # ------------------------------------------------------

    updated_frame = (
        destination.dataframe.copy(deep=True)
    )

    # Preserve native values and text identifiers
    # when inserting retrieved values.

    updated_frame[
        config.destination_target_column
    ] = updated_frame[
        config.destination_target_column
    ].astype(object)

    row_results: list[MigrationRowResult] = []

    cell_updates: list[CellUpdate] = []

    total_records = destination.row_count

    target_column_number = (
        destination.column_numbers[
            config.destination_target_column
        ]
    )

    frame = destination.dataframe

    # Initial progress notification.

    if progress_callback is not None:

        progress_callback(
            0,
            total_records,
        )

    # Limit UI progress updates to approximately
    # 100 notifications for large datasets.

    progress_interval = max(
        1,
        (total_records + 99) // 100,
    )

    # ------------------------------------------------------
    # Process every destination record
    # ------------------------------------------------------

    for processed, row_data in enumerate(

        zip(
            frame.index,
            frame[
                config.destination_compare_column
            ],
            frame[
                config.destination_target_column
            ],
        ),

        start=1,

    ):

        row, comparison_value, original_value = row_data

        excel_row = int(row)

        result = process_destination_record(

            destination=destination,

            excel_row=excel_row,

            comparison_value=comparison_value,

            original_value=original_value,

            config=config,

            source_index=source_index,

            mapping_index=mapping_index,

            duplicate_index=duplicate_index,

        )

        row_results.append(result)

        # --------------------------------------------------
        # Apply only approved updates to the copied data
        # --------------------------------------------------

        if result.write_required:

            if not result.is_matched:

                raise MappingEngineError(
                    "An unsafe cell update was blocked."
                )

            updated_frame.at[

                excel_row,

                config.destination_target_column,

            ] = result.final_destination_value

            cell_updates.append(

                CellUpdate(

                    sheet_name=(
                        destination.sheet_name
                    ),

                    excel_row=excel_row,

                    excel_column=(
                        target_column_number
                    ),

                    column_name=(
                        config.destination_target_column
                    ),

                    original_value=original_value,

                    new_value=(
                        result.final_destination_value
                    ),

                    matching_method=result.method,

                    source_rows=result.source_rows,

                    mapping_rows=result.mapping_rows,

                )

            )

        # --------------------------------------------------
        # Report progress
        # --------------------------------------------------

        if progress_callback is not None:

            if (
                processed % progress_interval == 0
                or processed == total_records
            ):

                progress_callback(

                    processed,

                    total_records,

                )

    # ------------------------------------------------------
    # Verify destination structure preservation
    # ------------------------------------------------------

    if not updated_frame.index.equals(frame.index):

        raise MappingEngineError(
            "Destination row order or references changed."
        )

    if not updated_frame.columns.equals(frame.columns):

        raise MappingEngineError(
            "Destination column order changed."
        )

    if len(row_results) != total_records:

        raise MappingEngineError(
            "Not all destination rows were processed."
        )

    # ------------------------------------------------------
    # Freeze approved updates and row-level results
    # ------------------------------------------------------

    final_rows = tuple(row_results)

    final_updates = tuple(cell_updates)

    # ------------------------------------------------------
    # Generate migration statistics
    # ------------------------------------------------------

    summary = generate_migration_summary(

        row_results=final_rows,

        cell_updates=final_updates,

        duplicate_index=duplicate_index,

    )

    source_summary = get_source_index_summary(
        source_index
    )

    mapping_summary = get_mapping_index_summary(
        mapping_index
    )

    logger.info(

        "Migration processing completed. "
        "Total=%d, exact=%d, mapping=%d, "
        "ambiguous=%d, updates=%d",

        summary["total_records"],

        summary["exact_matches"],

        summary["mapping_matches"],

        summary["ambiguous_records"],

        summary["updated_cells"],

    )

    # ------------------------------------------------------
    # Return the complete migration result
    # ------------------------------------------------------

    return MigrationResult(

        config=config,

        source_filename=source.filename,

        destination_filename=destination.filename,

        mapping_filename=mapping.filename,

        source_sheet_name=source.sheet_name,

        destination_sheet_name=(
            destination.sheet_name
        ),

        mapping_sheet_name=mapping.sheet_name,

        updated_dataframe=updated_frame,

        row_results=final_rows,

        cell_updates=final_updates,

        source_index_summary=MappingProxyType(
            source_summary
        ),

        mapping_index_summary=MappingProxyType(
            mapping_summary
        ),

        mapping_issues=mapping_index.issues,

        summary=MappingProxyType(summary),

    )
