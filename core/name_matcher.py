
"""
ERP Matcher - Exact Matching Engine.

Provides safe normalization, efficient source indexing,
duplicate detection and reliable exact matching.

This module is independent of the Streamlit interface.
"""

from __future__ import annotations

import math
import unicodedata

from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from numbers import Integral, Real
from typing import Any, TypeAlias
from types import MappingProxyType
from collections.abc import Mapping

import pandas as pd

from core.excel_reader import SheetData

from config.settings import (
    NORMALIZE_CASE,
    TRIM_WHITESPACE,
    NORMALIZE_INTERNAL_SPACES,
    METHOD_EXACT,
    METHOD_NONE,
    STATUS_EXACT_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_MISSING_SOURCE,
    STATUS_MISSING_COMPARISON,
)


# ==========================================================
# 1. ADDITIONAL MATCHING STATUSES
# ==========================================================

STATUS_INVALID_COMPARISON = "Invalid Comparison Value"

STATUS_INVALID_SOURCE = "Invalid Source Value"


# ==========================================================
# 2. TYPE DEFINITIONS
# ==========================================================

NormalizedKey: TypeAlias = tuple[str, Any]


# ==========================================================
# 3. CUSTOM EXCEPTION
# ==========================================================

class MatchingError(ValueError):
    """User-facing matching configuration error."""


# ==========================================================
# 4. NORMALIZATION CONFIGURATION
# ==========================================================

@dataclass(frozen=True, slots=True)
class NormalizationConfig:
    """
    Configuration controlling comparison normalization.

    Normalization affects comparison values only.
    Retrieved source values are not modified.
    """

    normalize_case: bool = NORMALIZE_CASE

    trim_whitespace: bool = TRIM_WHITESPACE

    normalize_internal_spaces: bool = (
        NORMALIZE_INTERNAL_SPACES
    )

    normalize_unicode: bool = True


DEFAULT_NORMALIZATION = NormalizationConfig()


# ==========================================================
# 5. SOURCE RECORD MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class SourceRecord:
    """Represent an indexed source Excel record."""

    excel_row: int

    comparison_value: Any

    retrieved_value: Any

    normalized_key: NormalizedKey

    value_is_missing: bool = False

    value_is_invalid: bool = False


# ==========================================================
# 6. MATCH RESULT MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class MatchResult:
    """Represent the result of one exact matching request."""

    comparison_value: Any

    normalized_key: NormalizedKey | None

    status: str

    method: str = METHOD_NONE

    retrieved_value: Any = None

    source_comparison_value: Any = None

    source_rows: tuple[int, ...] = ()

    duplicate_count: int = 0

    details: str = ""

    @property
    def is_matched(self) -> bool:
        """Return True only for a successful exact match."""

        return self.status == STATUS_EXACT_MATCH

    @property
    def is_ambiguous(self) -> bool:
        """Return True for conflicting source records."""

        return self.status == STATUS_AMBIGUOUS

    @property
    def can_try_mapping(self) -> bool:
        """
        Mapping fallback is permitted only when
        no exact source record was found.
        """

        return self.status == STATUS_UNMATCHED


# ==========================================================
# 7. SOURCE INDEX MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class SourceIndex:
    """Store indexed source records and validation metadata."""

    comparison_column: str

    retrieval_column: str

    records: Mapping[
        NormalizedKey,
        tuple[SourceRecord, ...],
    ]

    normalization: NormalizationConfig

    total_source_rows: int

    indexed_source_rows: int

    missing_comparison_rows: tuple[int, ...]

    invalid_comparison_rows: tuple[int, ...]

    missing_value_rows: tuple[int, ...]

    invalid_value_rows: tuple[int, ...]

    @property
    def unique_key_count(self) -> int:

        return len(self.records)

    @property
    def duplicate_key_count(self) -> int:

        return sum(
            1
            for records in self.records.values()
            if len(records) > 1
        )

    @property
    def duplicate_row_count(self) -> int:

        return sum(
            len(records) - 1
            for records in self.records.values()
            if len(records) > 1
        )


# ==========================================================
# 8. MISSING VALUE DETECTION
# ==========================================================

def is_missing_value(value: Any) -> bool:
    """
    Detect missing scalar values safely.

    Valid values such as zero and False are not missing.
    Strings such as 'NA', 'None' and 'NULL' are not
    automatically interpreted as empty values.
    """

    if value is None:

        return True

    if isinstance(value, str):

        return not value.strip()

    try:

        result = pd.isna(value)

        if getattr(result, "ndim", 0) != 0:

            return False

        return bool(result)

    except (TypeError, ValueError):

        return False


# ==========================================================
# 9. INVALID NUMERIC VALUE DETECTION
# ==========================================================

def is_invalid_number(value: Any) -> bool:
    """Detect non-finite numeric values."""

    if isinstance(value, bool):

        return False

    if isinstance(value, Decimal):

        return not value.is_finite()

    if isinstance(value, Integral):

        return False

    if isinstance(value, Real):

        try:

            return not math.isfinite(value)

        except (TypeError, ValueError, OverflowError):

            return True

    return False


# ==========================================================
# 10. TEXT NORMALIZATION
# ==========================================================

def normalize_text(
    value: str,
    config: NormalizationConfig = DEFAULT_NORMALIZATION,
) -> str:
    """
    Normalize harmless text formatting differences.

    Does not remove punctuation, leading zeros,
    company suffixes or special business identifiers.
    """

    result = value

    # Unicode NFC preserves canonical equivalence
    # without aggressive compatibility conversions.

    if config.normalize_unicode:

        result = unicodedata.normalize(
            "NFC",
            result,
        )

    # Remove leading and trailing whitespace.

    if config.trim_whitespace:

        result = result.strip()

    # Collapse consecutive internal whitespace.

    if config.normalize_internal_spaces:

        import re

        result = re.sub(
            r"(?<=\S)\s+(?=\S)",
            " ",
            result,
        )

    # Normalize uppercase and lowercase.

    if config.normalize_case:

        result = result.casefold()

    return result


# ==========================================================
# 11. SAFE VALUE NORMALIZATION
# ==========================================================

def normalize_value(
    value: Any,
    config: NormalizationConfig = DEFAULT_NORMALIZATION,
) -> NormalizedKey | None:
    """
    Convert a scalar comparison value into a hashable,
    type-aware lookup key.

    Examples:

        " ABC LLC " -> ("text", "abc llc")

        "001" -> ("text", "001")

        1 -> ("number", Decimal("1"))

        True -> ("boolean", True)

        None -> None

    Numeric and text values are intentionally distinct.
    """

    if is_missing_value(value):

        return None

    if is_invalid_number(value):

        return None

    # ------------------------------------------------------
    # Text values
    # ------------------------------------------------------

    if isinstance(value, str):

        normalized = normalize_text(
            value,
            config,
        )

        if not normalized.strip():

            return None

        return (
            "text",
            normalized,
        )

    # ------------------------------------------------------
    # Boolean values
    #
    # Must be checked before numeric values because
    # Python bool is a subclass of int.
    # ------------------------------------------------------

    if isinstance(value, bool):

        return (
            "boolean",
            value,
        )

    # ------------------------------------------------------
    # Date and time values
    # ------------------------------------------------------

    if isinstance(value, datetime):

        return (
            "datetime",
            value.isoformat(),
        )

    if isinstance(value, date):

        return (
            "date",
            value.isoformat(),
        )

    if isinstance(value, time):

        return (
            "time",
            value.isoformat(),
        )

    if isinstance(value, timedelta):

        return (
            "duration",
            value,
        )

    # ------------------------------------------------------
    # Numeric values
    # ------------------------------------------------------

    if isinstance(value, (Real, Decimal)):

        try:

            if isinstance(value, Integral):

                number = Decimal(int(value))

            else:

                number = Decimal(str(value))

            if not number.is_finite():

                return None

            return (
                "number",
                number,
            )

        except (ValueError, TypeError, ArithmeticError):

            return None

    # Unsupported values must not be converted into
    # arbitrary strings for automatic matching.

    return None


# ==========================================================
# 12. RETRIEVAL VALUE SIGNATURE
# ==========================================================

def value_signature(
    value: Any,
) -> NormalizedKey | None:
    """
    Return a strict signature for duplicate value checking.

    Unlike comparison normalization, this function
    does not ignore case or whitespace in retrieved text.

    For example:

        "ABC001" != "abc001"

        "001" != "1"

        "5522" != 5522
    """

    if is_missing_value(value):

        return None

    if is_invalid_number(value):

        return None

    if isinstance(value, str):

        return (
            "text",
            value,
        )

    strict_config = NormalizationConfig(
        normalize_case=False,
        trim_whitespace=False,
        normalize_internal_spaces=False,
        normalize_unicode=False,
    )

    return normalize_value(
        value,
        strict_config,
    )


# ==========================================================
# 13. VALIDATE COLUMN CONFIGURATION
# ==========================================================

def validate_source_columns(
    source: SheetData,
    comparison_column: str,
    retrieval_column: str,
) -> None:
    """Validate selected source comparison and value columns."""

    if not isinstance(source, SheetData):

        raise MatchingError(
            "Invalid source worksheet data."
        )

    if comparison_column not in source.column_numbers:

        raise MatchingError(
            "The selected source comparison column "
            "does not exist."
        )

    if retrieval_column not in source.column_numbers:

        raise MatchingError(
            "The selected source retrieval column "
            "does not exist."
        )

    if comparison_column not in source.dataframe.columns:

        raise MatchingError(
            "Source comparison column is missing "
            "from the worksheet data."
        )

    if retrieval_column not in source.dataframe.columns:

        raise MatchingError(
            "Source retrieval column is missing "
            "from the worksheet data."
        )

    if not source.dataframe.columns.is_unique:

        raise MatchingError(
            "Source data contains duplicate columns."
        )

    if not source.dataframe.index.is_unique:

        raise MatchingError(
            "Source data contains duplicate Excel "
            "row references."
        )

    if source.dataframe.empty:

        raise MatchingError(
            "The source worksheet contains no data."
        )

    if not all(
        isinstance(row, Integral)
        and not isinstance(row, bool)
        and row > source.header_row
        for row in source.dataframe.index
    ):

        raise MatchingError(
            "Source data contains invalid Excel "
            "row references."
        )


# ==========================================================
# 14. CHECK CELL METADATA
# ==========================================================

def is_protected_cell(
    sheet: SheetData,
    excel_row: int,
    column_name: str,
) -> bool:
    """
    Identify formula cells and Excel error cells.

    Actual cell metadata is used rather than
    guessing based on text content.
    """

    if column_name not in sheet.column_numbers:

        raise MatchingError(
            "The requested worksheet column "
            "does not exist."
        )

    column_number = sheet.column_numbers[
        column_name
    ]

    coordinate = (
        excel_row,
        column_number,
    )

    return (
        coordinate in sheet.formula_cells
        or coordinate in sheet.error_cells
    )


# ==========================================================
# 15. BUILD SOURCE LOOKUP INDEX
# ==========================================================

def build_source_index(
    source: SheetData,
    comparison_column: str,
    retrieval_column: str,
    config: NormalizationConfig = DEFAULT_NORMALIZATION,
) -> SourceIndex:
    """
    Build a dictionary-based lookup index.

    Source rows are processed only once.

    Invalid comparison values are excluded.

    Missing and invalid retrieval values are retained
    in the index so they cannot silently disappear
    during duplicate detection.
    """

    validate_source_columns(
        source,
        comparison_column,
        retrieval_column,
    )

    records: dict[
        NormalizedKey,
        list[SourceRecord],
    ] = {}

    missing_comparison_rows: list[int] = []

    invalid_comparison_rows: list[int] = []

    missing_value_rows: list[int] = []

    invalid_value_rows: list[int] = []

    indexed_rows = 0

    frame = source.dataframe

    comparison_values = frame[
        comparison_column
    ]

    retrieval_values = frame[
        retrieval_column
    ]

    # ------------------------------------------------------
    # Process source rows
    # ------------------------------------------------------

    for row, comparison_value, retrieved_value in zip(
        frame.index,
        comparison_values,
        retrieval_values,
    ):

        excel_row = int(row)

        # ----------------------------------------------
        # Validate retrieval value
        # ----------------------------------------------

        retrieval_protected = is_protected_cell(
            source,
            excel_row,
            retrieval_column,
        )

        value_is_missing = (
            not retrieval_protected
            and is_missing_value(retrieved_value)
        )

        value_is_invalid = (
            retrieval_protected
            or (
                not value_is_missing
                and value_signature(
                    retrieved_value
                ) is None
            )
        )

        if value_is_missing:

            missing_value_rows.append(
                excel_row
            )

        if value_is_invalid:

            invalid_value_rows.append(
                excel_row
            )

        # ----------------------------------------------
        # Protect formula and error comparison cells
        # ----------------------------------------------

        if is_protected_cell(
            source,
            excel_row,
            comparison_column,
        ):

            invalid_comparison_rows.append(
                excel_row
            )

            continue

        # ----------------------------------------------
        # Detect missing comparison values
        # ----------------------------------------------

        if is_missing_value(
            comparison_value
        ):

            missing_comparison_rows.append(
                excel_row
            )

            continue

        # ----------------------------------------------
        # Normalize source comparison value
        # ----------------------------------------------

        key = normalize_value(
            comparison_value,
            config,
        )

        if key is None:

            invalid_comparison_rows.append(
                excel_row
            )

            continue

        # ----------------------------------------------
        # Create source record
        # ----------------------------------------------

        record = SourceRecord(

            excel_row=excel_row,

            comparison_value=comparison_value,

            retrieved_value=retrieved_value,

            normalized_key=key,

            value_is_missing=value_is_missing,

            value_is_invalid=value_is_invalid,

        )

        # ----------------------------------------------
        # Add source record to lookup dictionary
        # ----------------------------------------------

        records.setdefault(
            key,
            [],
        ).append(record)

        indexed_rows += 1

    # ------------------------------------------------------
    # Convert index lists to immutable tuples
    # ------------------------------------------------------

    frozen_records = MappingProxyType(
        {
            key: tuple(items)
            for key, items in records.items()
        }
    )

    return SourceIndex(

        comparison_column=comparison_column,

        retrieval_column=retrieval_column,

        records=frozen_records,

        normalization=config,

        total_source_rows=len(frame),

        indexed_source_rows=indexed_rows,

        missing_comparison_rows=tuple(
            missing_comparison_rows
        ),

        invalid_comparison_rows=tuple(
            invalid_comparison_rows
        ),

        missing_value_rows=tuple(
            missing_value_rows
        ),

        invalid_value_rows=tuple(
            invalid_value_rows
        ),

    )


# ==========================================================
# 16. RESOLVE MATCHING SOURCE RECORDS
# ==========================================================

def resolve_source_records(
    comparison_value: Any,
    key: NormalizedKey,
    records: tuple[SourceRecord, ...],
) -> MatchResult:
    """
    Resolve all source records for one comparison key.

    Never select an arbitrary value from conflicting
    duplicate source records.
    """

    if not records:

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=key,

            status=STATUS_UNMATCHED,

            details="No exact source match found.",

        )

    source_rows = tuple(
        record.excel_row
        for record in records
    )

    duplicate_count = max(
        0,
        len(records) - 1,
    )

    valid_records = tuple(
        record
        for record in records
        if not record.value_is_missing
        and not record.value_is_invalid
    )

    missing_count = sum(
        record.value_is_missing
        for record in records
    )

    invalid_count = sum(
        record.value_is_invalid
        for record in records
    )

    # ------------------------------------------------------
    # All corresponding values are missing
    # ------------------------------------------------------

    if missing_count == len(records):

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=key,

            status=STATUS_MISSING_SOURCE,

            method=METHOD_EXACT,

            source_rows=source_rows,

            duplicate_count=duplicate_count,

            details=(
                "Matching source records exist, "
                "but all retrieval values are missing."
            ),

        )

    # ------------------------------------------------------
    # All corresponding values are invalid
    # ------------------------------------------------------

    if invalid_count == len(records):

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=key,

            status=STATUS_INVALID_SOURCE,

            method=METHOD_EXACT,

            source_rows=source_rows,

            duplicate_count=duplicate_count,

            details=(
                "Matching source records contain "
                "formulas, Excel errors or unsupported "
                "retrieval values."
            ),

        )

    # ------------------------------------------------------
    # Mixed valid, missing or invalid values
    # ------------------------------------------------------

    if missing_count or invalid_count:

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=key,

            status=STATUS_AMBIGUOUS,

            method=METHOD_EXACT,

            source_rows=source_rows,

            duplicate_count=duplicate_count,

            details=(
                "Matching source records contain a "
                "mixture of valid, missing or invalid "
                "retrieval values."
            ),

        )

    # ------------------------------------------------------
    # Compare retrieved values strictly
    # ------------------------------------------------------

    signatures = {
        value_signature(
            record.retrieved_value
        )
        for record in valid_records
    }

    if (
        not valid_records
        or None in signatures
    ):

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=key,

            status=STATUS_INVALID_SOURCE,

            method=METHOD_EXACT,

            source_rows=source_rows,

            duplicate_count=duplicate_count,

            details=(
                "No usable source retrieval value exists."
            ),

        )

    # ------------------------------------------------------
    # Conflicting source retrieval values
    # ------------------------------------------------------

    if len(signatures) > 1:

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=key,

            status=STATUS_AMBIGUOUS,

            method=METHOD_EXACT,

            source_rows=source_rows,

            duplicate_count=duplicate_count,

            details=(
                "Duplicate source comparison values "
                "contain conflicting retrieval values."
            ),

        )

    # ------------------------------------------------------
    # Successful exact match
    # ------------------------------------------------------

    selected = valid_records[0]

    if len(records) > 1:

        details = (
            "Exact match found. Duplicate source "
            "records contain equivalent retrieval values."
        )

    else:

        details = (
            "Unique exact source match found."
        )

    return MatchResult(

        comparison_value=comparison_value,

        normalized_key=key,

        status=STATUS_EXACT_MATCH,

        method=METHOD_EXACT,

        retrieved_value=selected.retrieved_value,

        source_comparison_value=(
            selected.comparison_value
        ),

        source_rows=source_rows,

        duplicate_count=duplicate_count,

        details=details,

    )


# ==========================================================
# 17. FIND EXACT MATCH
# ==========================================================

def find_exact_match(
    comparison_value: Any,
    source_index: SourceIndex,
    comparison_is_protected: bool = False,
) -> MatchResult:
    """
    Find an exact match using the prebuilt source index.

    Mapping fallback is allowed only if the comparison
    value is valid and no source records exist.
    """

    if not isinstance(source_index, SourceIndex):

        raise MatchingError(
            "Invalid source lookup index."
        )

    # ------------------------------------------------------
    # Protected destination comparison cell
    # ------------------------------------------------------

    if comparison_is_protected:

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=None,

            status=STATUS_INVALID_COMPARISON,

            details=(
                "Comparison cell contains a formula "
                "or Excel error."
            ),

        )

    # ------------------------------------------------------
    # Missing comparison value
    # ------------------------------------------------------

    if is_missing_value(comparison_value):

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=None,

            status=STATUS_MISSING_COMPARISON,

            details=(
                "Comparison value is missing."
            ),

        )

    # ------------------------------------------------------
    # Normalize comparison value
    # ------------------------------------------------------

    key = normalize_value(

        comparison_value,

        source_index.normalization,

    )

    if key is None:

        return MatchResult(

            comparison_value=comparison_value,

            normalized_key=None,

            status=STATUS_INVALID_COMPARISON,

            details=(
                "Comparison value has an unsupported "
                "or invalid data type."
            ),

        )

    # ------------------------------------------------------
    # Dictionary-based lookup
    # ------------------------------------------------------

    records = source_index.records.get(
        key,
        (),
    )

    # ------------------------------------------------------
    # Resolve source records
    # ------------------------------------------------------

    return resolve_source_records(

        comparison_value=comparison_value,

        key=key,

        records=records,

    )


# ==========================================================
# 18. MATCH A DESTINATION WORKSHEET ROW
# ==========================================================

def match_destination_row(
    destination: SheetData,
    excel_row: int,
    comparison_column: str,
    source_index: SourceIndex,
) -> MatchResult:
    """
    Match one destination worksheet record.

    Original Excel row coordinates are used to
    identify formula and error cells.
    """

    if not isinstance(destination, SheetData):

        raise MatchingError(
            "Invalid destination worksheet data."
        )

    if (
        comparison_column
        not in destination.column_numbers
        or comparison_column
        not in destination.dataframe.columns
    ):

        raise MatchingError(
            "Destination comparison column does not exist."
        )

    if (
        not isinstance(excel_row, Integral)
        or isinstance(excel_row, bool)
    ):

        raise MatchingError(
            "Invalid destination Excel row number."
        )

    if excel_row not in destination.dataframe.index:

        raise MatchingError(
            "Destination Excel row does not exist."
        )

    if not destination.dataframe.index.is_unique:

        raise MatchingError(
            "Destination data contains duplicate "
            "Excel row references."
        )

    if not destination.dataframe.columns.is_unique:

        raise MatchingError(
            "Destination data contains duplicate columns."
        )

    comparison_value = destination.dataframe.at[
        excel_row,
        comparison_column,
    ]

    protected = is_protected_cell(

        destination,

        excel_row,

        comparison_column,

    )

    return find_exact_match(

        comparison_value=comparison_value,

        source_index=source_index,

        comparison_is_protected=protected,

    )


# ==========================================================
# 19. SOURCE INDEX SUMMARY
# ==========================================================

def get_source_index_summary(
    source_index: SourceIndex,
) -> dict[str, int]:
    """Return source lookup statistics."""

    return {

        "total_source_rows": (
            source_index.total_source_rows
        ),

        "indexed_source_rows": (
            source_index.indexed_source_rows
        ),

        "unique_comparison_keys": (
            source_index.unique_key_count
        ),

        "duplicate_keys": (
            source_index.duplicate_key_count
        ),

        "additional_duplicate_rows": (
            source_index.duplicate_row_count
        ),

        "missing_comparison_rows": len(
            source_index.missing_comparison_rows
        ),

        "invalid_comparison_rows": len(
            source_index.invalid_comparison_rows
        ),

        "missing_source_value_rows": len(
            source_index.missing_value_rows
        ),

        "invalid_source_value_rows": len(
            source_index.invalid_value_rows
        ),

    }
