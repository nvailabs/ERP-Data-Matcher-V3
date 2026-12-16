
"""
ERP Data Matcher - Static Value Safety Validation.

Responsibilities:
    - Validate static Excel cell values.
    - Reject unsafe or unsupported constants.
    - Preserve original supported value types.
    - Identify precision-sensitive numeric values.
    - Compare static values using strict equality.
    - Reuse existing General Migration safety rules.

This module does not:
    - Read or write Excel workbooks.
    - Resolve destination columns.
    - Execute migration operations.
    - Authorize final Excel export.
    - Modify existing General Migration components.
    - Store migration data permanently.
"""

from __future__ import annotations

from dataclasses import dataclass

from core.general_migration.models import (
    CellData,
)

from core.general_migration.validator import (
    get_excel_cell_error,
    get_excel_numeric_precision_warning,
    numeric_requires_lossless_text,
    get_lossless_numeric_text,
    strict_cells_equal,
)

from core.static_value_mapping.mapping_types import (
    StaticValueMappingError,
)

from core.static_value_mapping.models import (
    EnhancedColumnMapping,
    EnhancedMappingData,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

VALUE_SAFETY_VERSION = "1.0.0"


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class StaticValueSafetyError(StaticValueMappingError):
    """Raised when a static value cannot be used safely."""


# ==========================================================
# 3. STATIC VALUE SAFETY RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class StaticValueSafetyResult:
    """
    Immutable result of static value safety validation.

    A precision warning does not authorize rounding
    or modifying the original in-memory value.

    The future exporter must independently verify
    any required lossless text representation.
    """

    is_valid: bool

    error: str | None = None

    precision_warning: str | None = None

    requires_lossless_text: bool = False

    def __post_init__(self) -> None:

        if type(self.is_valid) is not bool:

            raise StaticValueSafetyError(
                "Invalid safety result status."
            )

        if type(self.requires_lossless_text) is not bool:

            raise StaticValueSafetyError(
                "Invalid lossless text status."
            )

        for message in (
            self.error,
            self.precision_warning,
        ):

            if message is not None:

                if (
                    not isinstance(message, str)
                    or not message.strip()
                ):

                    raise StaticValueSafetyError(
                        "Invalid safety result message."
                    )

        if self.is_valid and self.error is not None:

            raise StaticValueSafetyError(
                "Valid safety result cannot contain an error."
            )

        if not self.is_valid and self.error is None:

            raise StaticValueSafetyError(
                "Invalid safety result requires an error."
            )

        if not self.is_valid and (
            self.precision_warning is not None
            or self.requires_lossless_text
        ):

            raise StaticValueSafetyError(
                "Invalid value cannot authorize "
                "numeric representation handling."
            )

        if self.requires_lossless_text != (
            self.precision_warning is not None
        ):

            raise StaticValueSafetyError(
                "Numeric precision warning and "
                "lossless representation status disagree."
            )


# ==========================================================
# 4. INSPECT STATIC CELL SAFETY
# ==========================================================

def inspect_static_value(
    cell: CellData,
) -> StaticValueSafetyResult:
    """
    Inspect a static cell without modifying its value.

    Existing General Migration Excel safety rules
    remain authoritative.

    Additional static-value policy:
        - Formula-like text beginning with "=" is
          rejected in this initial implementation.
    """

    if not isinstance(cell, CellData):

        return StaticValueSafetyResult(
            is_valid=False,
            error="Static value must be a CellData object.",
        )

    error = get_excel_cell_error(cell)

    if error is not None:

        return StaticValueSafetyResult(
            is_valid=False,
            error=error,
        )

    if (
        isinstance(cell.value, str)
        and cell.value.lstrip().startswith("=")
    ):

        return StaticValueSafetyResult(
            is_valid=False,
            error=(
                "Formula-like text is not supported "
                "as a static value."
            ),
        )

    if numeric_requires_lossless_text(cell.value):

        warning = get_excel_numeric_precision_warning(
            cell.value
        )

        return StaticValueSafetyResult(
            is_valid=True,
            precision_warning=warning,
            requires_lossless_text=True,
        )

    return StaticValueSafetyResult(
        is_valid=True,
    )


# ==========================================================
# 5. REQUIRE SAFE STATIC VALUE
# ==========================================================

def validate_static_value(
    cell: CellData,
    mapping_excel_row: int | None = None,
) -> StaticValueSafetyResult:
    """
    Require a safe static cell.

    Error messages include the mapping workbook row
    where available, but not the original cell value.
    """

    result = inspect_static_value(cell)

    if not result.is_valid:

        location = (
            f"Mapping workbook row {mapping_excel_row}: "
            if mapping_excel_row is not None
            else ""
        )

        raise StaticValueSafetyError(
            f"{location}{result.error}"
        )

    return result


# ==========================================================
# 6. VALIDATE ENHANCED MAPPING ASSIGNMENT
# ==========================================================

def validate_static_assignment(
    mapping: EnhancedColumnMapping,
) -> StaticValueSafetyResult:
    """
    Validate one static mapping relationship.

    Normal source mappings must continue through
    their existing source-value validation workflow.
    """

    if not isinstance(
        mapping,
        EnhancedColumnMapping,
    ):

        raise StaticValueSafetyError(
            "Invalid enhanced mapping assignment."
        )

    if not mapping.is_static_mapping:

        raise StaticValueSafetyError(
            "Static value validation requires "
            "a Static assignment."
        )

    if mapping.static_cell is None:

        raise StaticValueSafetyError(
            "Static assignment has no authorized cell."
        )

    return validate_static_value(
        mapping.static_cell,
        mapping_excel_row=mapping.mapping_excel_row,
    )


# ==========================================================
# 7. VALIDATE ALL STATIC ASSIGNMENTS
# ==========================================================

def validate_all_static_assignments(
    data: EnhancedMappingData,
) -> tuple[tuple[int, StaticValueSafetyResult], ...]:
    """
    Validate every static mapping relationship.

    Return results in original mapping workbook order.

    Source mapping assignments are not modified or
    processed by this function.

    Fail immediately if any static value is unsafe.
    """

    if not isinstance(data, EnhancedMappingData):

        raise StaticValueSafetyError(
            "Invalid enhanced mapping workbook data."
        )

    results = []

    for mapping in data.mappings:

        if not mapping.is_static_mapping:

            continue

        result = validate_static_assignment(
            mapping
        )

        results.append(
            (
                mapping.mapping_excel_row,
                result,
            )
        )

    return tuple(results)


# ==========================================================
# 8. STRICT STATIC VALUE COMPARISON
# ==========================================================

def strict_static_cells_equal(
    expected: CellData,
    actual: CellData,
) -> bool:
    """
    Compare two static cells without coercion.

    Distinguish:
        - Integer zero from Boolean False.
        - Integer zero from text zero.
        - Integer values from float values.
        - Blank cells from populated cells.
        - Different number-format metadata.
        - Different protected cell kinds.

    Both cells must satisfy static value safety rules.
    """

    if not isinstance(expected, CellData):

        return False

    if not isinstance(actual, CellData):

        return False

    if not inspect_static_value(expected).is_valid:

        return False

    if not inspect_static_value(actual).is_valid:

        return False

    return strict_cells_equal(
        expected,
        actual,
    )


# ==========================================================
# 9. LOSSLESS NUMERIC TEXT REPRESENTATION
# ==========================================================

def get_static_lossless_text(
    cell: CellData,
) -> str | None:
    """
    Return lossless text for precision-sensitive numbers.

    Return None when no numeric fallback is required.

    Never modify the original CellData object.

    Final Excel serialization and round-trip checks
    remain the responsibility of the future exporter.
    """

    result = validate_static_value(cell)

    if not result.requires_lossless_text:

        return None

    return get_lossless_numeric_text(
        cell.value
    )
