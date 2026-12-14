
"""
ERP Data Migration Assistant - Data Comparison Value Comparator.

Version: 1.0.0

Responsibilities:
    - Compare individual mapped cell values.
    - Perform exact numerical comparisons.
    - Preserve available original numerical precision.
    - Distinguish text, numbers, dates, booleans and blanks.
    - Protect leading-zero identifiers.
    - Generate canonical comparison identities.
    - Generate exact mapped-record signatures.
    - Report unsupported or protected values.
    - Calculate precise numeric differences.
    - Preserve complete original cell references.

This module does not modify original data, match
transaction records, calculate voucher totals or
write Excel files.

All comparison operations are performed in memory.
"""

from __future__ import annotations

import re

from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import (
    Decimal,
    DecimalException,
    InvalidOperation,
    Inexact,
    Rounded,
    localcontext,
)

from core.data_comparison.models import (
    DataComparisonError,
    CellData,
    CellKind,
    ColumnDefinition,
    ColumnMappingPlan,
    ColumnPair,
    ComparisonConfig,
    FieldComparisonRule,
    FieldDifference,
    FieldStatus,
    IdentityComponent,
    RecordIdentity,
    ResolvedColumnMapping,
    SourceRecord,
    ValueComparisonType,
    WorkbookData,
    WorkbookRole,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

VALUE_COMPARATOR_VERSION = "1.0.0"

ZERO = Decimal("0")

# Resource protection for exact decimal arithmetic.
# Values exceeding these limits are reported as
# not comparable rather than rounded or truncated.

MAX_NUMERIC_TEXT_LENGTH = 32_767

MAX_DECIMAL_DIGITS = 100_000

MAX_DECIMAL_EXPONENT = 100_000

MAX_ARITHMETIC_PRECISION = 100_000

MAX_IDENTIFIER_LENGTH = 32_767


NUMERIC_TEXT_PATTERN = re.compile(
    r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)"
    r"(?:[eE][+-]?[0-9]+)?",
    flags=re.ASCII,
)


ZERO_PADDING_PATTERN = re.compile(
    r"0{2,}",
    flags=re.ASCII,
)


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class ValueComparisonError(DataComparisonError):
    """Raised for invalid value comparison operations."""


class NotComparableError(ValueComparisonError):
    """Raised when a value cannot be compared safely."""


class IdentityValueError(ValueComparisonError):
    """Raised when a valid record identity cannot be built."""


# ==========================================================
# 3. COMPARISON OUTCOME
# ==========================================================

@dataclass(frozen=True, slots=True)
class ValueComparisonOutcome:

    status: FieldStatus

    numeric_difference: Decimal | None = None

    details: str = ""

    def __post_init__(self):

        if not isinstance(
            self.status,
            FieldStatus,
        ):

            raise ValueComparisonError(
                "Invalid field comparison status."
            )

        if self.numeric_difference is not None:

            if (
                not isinstance(
                    self.numeric_difference,
                    Decimal,
                )
                or not self.numeric_difference.is_finite()
            ):

                raise ValueComparisonError(
                    "Numeric difference must be "
                    "a finite Decimal."
                )

            if (
                self.status == FieldStatus.MATCHED
                and self.numeric_difference != ZERO
            ):

                raise ValueComparisonError(
                    "Exact numeric matches must "
                    "have zero difference."
                )

        if not isinstance(self.details, str):

            raise ValueComparisonError(
                "Comparison details must be text."
            )

    @property
    def is_matched(self) -> bool:

        return self.status == FieldStatus.MATCHED

    @property
    def requires_review(self) -> bool:

        return not self.is_matched


# ==========================================================
# 4. COMMON VALIDATION
# ==========================================================

def validate_cell(
    cell: CellData,
) -> None:

    if not isinstance(cell, CellData):

        raise ValueComparisonError(
            "Expected an original CellData object."
        )


def validate_comparison_type(
    comparison_type: ValueComparisonType,
) -> None:

    if not isinstance(
        comparison_type,
        ValueComparisonType,
    ):

        raise ValueComparisonError(
            "Invalid value comparison type."
        )


def validate_tolerance(
    tolerance: Decimal,
    comparison_type: ValueComparisonType,
) -> None:

    if (
        not isinstance(tolerance, Decimal)
        or not tolerance.is_finite()
        or tolerance < ZERO
    ):

        raise ValueComparisonError(
            "Numeric tolerance must be a finite "
            "nonnegative Decimal."
        )

    if (
        tolerance != ZERO
        and comparison_type
        != ValueComparisonType.NUMERIC
    ):

        raise ValueComparisonError(
            "Nonzero tolerance requires "
            "explicit numeric comparison."
        )

    if (
        len(tolerance.as_tuple().digits)
        > MAX_DECIMAL_DIGITS
        or abs(tolerance.as_tuple().exponent)
        > MAX_DECIMAL_EXPONENT
    ):

        raise ValueComparisonError(
            "Numeric tolerance exceeds "
            "comparison safety limits."
        )


def validate_original_cell_value(
    cell: CellData,
) -> None:

    validate_cell(cell)

    if cell.kind == CellKind.FORMULA:

        raise NotComparableError(
            "Formula cells require review. "
            "Formula results are not executed."
        )

    if cell.kind == CellKind.ERROR:

        raise NotComparableError(
            "Excel error cells cannot be "
            "automatically classified as matching."
        )

    if cell.is_numeric:

        if (
            cell.raw_numeric_text is None
            and not cell.is_finite_numeric
        ):

            raise NotComparableError(
                "Nonfinite numerical value "
                "requires review."
            )


# ==========================================================
# 5. SAFE DECIMAL VALIDATION
# ==========================================================

def validate_decimal_value(
    value: Decimal,
) -> Decimal:

    if not isinstance(value, Decimal):

        raise ValueComparisonError(
            "Expected a Decimal value."
        )

    if not value.is_finite():

        raise NotComparableError(
            "Nonfinite numbers cannot be compared."
        )

    representation = value.as_tuple()

    if len(
        representation.digits
    ) > MAX_DECIMAL_DIGITS:

        raise NotComparableError(
            "Numeric coefficient exceeds "
            "comparison safety limits."
        )

    if (
        abs(representation.exponent)
        > MAX_DECIMAL_EXPONENT
    ):

        raise NotComparableError(
            "Numeric exponent exceeds "
            "comparison safety limits."
        )

    return value


# ==========================================================
# 6. EXACT NUMERIC TEXT PARSING
# ==========================================================

def parse_numeric_text(
    value: str,
) -> Decimal:
    """
    Parse an explicitly authorized numeric string.

    No automatic whitespace trimming.
    No thousands-separator removal.
    No currency-symbol removal.
    No percentage conversion.
    No locale-dependent interpretation.
    """

    if not isinstance(value, str):

        raise ValueComparisonError(
            "Numeric text must be a string."
        )

    if (
        not value
        or len(value) > MAX_NUMERIC_TEXT_LENGTH
    ):

        raise NotComparableError(
            "Numeric text is empty or exceeds "
            "comparison safety limits."
        )

    if NUMERIC_TEXT_PATTERN.fullmatch(
        value
    ) is None:

        raise NotComparableError(
            "Text is not an unambiguous "
            "decimal number."
        )

    try:

        result = Decimal(value)

    except InvalidOperation:

        raise NotComparableError(
            "Invalid decimal representation."
        ) from None

    return validate_decimal_value(
        result
    )


# ==========================================================
# 7. ORIGINAL NUMERIC REPRESENTATION
# ==========================================================

def get_decimal_value(
    cell: CellData,
    allow_numeric_text: bool = False,
) -> Decimal:
    """
    Obtain the exact available numerical representation.

    Priority:
        1. Original stored Excel XML numeric text.
        2. Original Decimal value.
        3. Original integer value.
        4. Round-trip string representation of a float.
        5. Explicitly authorized numeric text.

    No direct Decimal(float) conversion is used.
    """

    validate_original_cell_value(
        cell
    )

    if type(allow_numeric_text) is not bool:

        raise ValueComparisonError(
            "Numeric-text authorization must be boolean."
        )

    if cell.is_blank:

        raise NotComparableError(
            "Blank cells are not numeric zero."
        )

    if type(cell.value) is bool:

        raise NotComparableError(
            "Boolean values are not numeric amounts."
        )

    if cell.is_numeric:

        if cell.raw_numeric_text is not None:

            return parse_numeric_text(
                cell.raw_numeric_text
            )

        if isinstance(
            cell.value,
            Decimal,
        ):

            return validate_decimal_value(
                cell.value
            )

        if type(cell.value) is int:

            return validate_decimal_value(
                Decimal(cell.value)
            )

        if type(cell.value) is float:

            return parse_numeric_text(
                repr(cell.value)
            )

    if (
        allow_numeric_text
        and isinstance(cell.value, str)
    ):

        return parse_numeric_text(
            cell.value
        )

    raise NotComparableError(
        "Cell does not contain an authorized "
        "numeric value."
    )


# ==========================================================
# 8. EXACT DECIMAL ARITHMETIC
# ==========================================================

def get_required_arithmetic_precision(
    first: Decimal,
    second: Decimal,
) -> int:
    """
    Calculate sufficient Decimal precision to perform
    exact subtraction without dropping digits.
    """

    validate_decimal_value(first)

    validate_decimal_value(second)

    first_tuple = first.as_tuple()

    second_tuple = second.as_tuple()

    minimum_exponent = min(
        first_tuple.exponent,
        second_tuple.exponent,
    )

    maximum_adjusted = max(
        first.adjusted(),
        second.adjusted(),
        0,
    )

    required_precision = max(
        len(first_tuple.digits),
        len(second_tuple.digits),
        maximum_adjusted - minimum_exponent + 2,
        2,
    )

    if (
        required_precision
        > MAX_ARITHMETIC_PRECISION
    ):

        raise NotComparableError(
            "Exact decimal arithmetic exceeds "
            "comparison safety limits."
        )

    return required_precision


def exact_decimal_difference(
    old_value: Decimal,
    new_value: Decimal,
) -> Decimal:
    """
    Return new value minus old value.

    Decimal context precision is expanded as required.
    Arithmetic is rejected if rounding is detected.
    """

    required_precision = (
        get_required_arithmetic_precision(
            old_value,
            new_value,
        )
    )

    try:

        with localcontext() as context:

            context.prec = required_precision

            context.Emax = (
                MAX_DECIMAL_EXPONENT
                + MAX_DECIMAL_DIGITS
                + 10
            )

            context.Emin = -context.Emax

            context.clamp = 0

            context.traps[Inexact] = True

            context.traps[Rounded] = True

            difference = (
                new_value - old_value
            )

    except DecimalException:

        raise NotComparableError(
            "Exact numeric difference could not "
            "be calculated without rounding."
        ) from None

    if not difference.is_finite():

        raise NotComparableError(
            "Calculated difference is not finite."
        )

    return difference


# ==========================================================
# 9. CANONICAL DECIMAL REPRESENTATION
# ==========================================================

def canonical_decimal_text(
    value: Decimal,
) -> str:
    """
    Generate a context-independent numeric identity.

    Numerically equivalent representations produce
    the same canonical string.

    Examples:
        100
        100.00
        1E+2

    All produce:
        1E2

    Decimal.normalize() is intentionally avoided
    because it may apply the active Decimal context.
    """

    validate_decimal_value(value)

    if value.is_zero():

        return "0"

    representation = value.as_tuple()

    digits = list(
        representation.digits
    )

    exponent = representation.exponent

    while (
        len(digits) > 1
        and digits[-1] == 0
    ):

        digits.pop()

        exponent += 1

    coefficient = "".join(
        str(digit)
        for digit in digits
    )

    sign = (
        "-"
        if representation.sign
        else ""
    )

    return (
        f"{sign}{coefficient}E{exponent}"
    )


# ==========================================================
# 10. ZERO-PADDED IDENTIFIER PRESERVATION
# ==========================================================

def get_zero_padded_identifier(
    cell: CellData,
) -> str | None:
    """
    Interpret simple Excel zero-padding formats
    when building an exact identifier.

    Example:
        original number: 110
        number format: 00000

    effective identifier:
        "00110"

    Complex display formats are not guessed.

    Original cell values are never modified.
    """

    validate_original_cell_value(cell)

    if not cell.is_numeric:

        return None

    number_format = cell.number_format

    if ZERO_PADDING_PATTERN.fullmatch(
        number_format
    ) is None:

        return None

    width = len(number_format)

    if width > MAX_IDENTIFIER_LENGTH:

        raise NotComparableError(
            "Identifier format exceeds safety limits."
        )

    value = get_decimal_value(cell)

    if value < ZERO:

        return None

    if value != value.to_integral_value():

        return None

    required_width = max(
        width,
        value.adjusted() + 1,
        1,
    )

    if required_width > MAX_IDENTIFIER_LENGTH:

        raise NotComparableError(
            "Formatted identifier exceeds safety limits."
        )

    if value.is_zero():

        integer_text = "0"

    else:

        integer_text = format(
            value,
            ".0f",
        )

    return integer_text.zfill(
        width
    )


# ==========================================================
# 11. DATE AND TIME CANONICAL VALUES
# ==========================================================

def get_temporal_component(
    value,
) -> IdentityComponent:
    """
    Preserve distinctions between date, datetime,
    time and duration.

    Timezone-aware values require an explicit policy
    and are not automatically converted.
    """

    if type(value) is datetime:

        if value.tzinfo is not None:

            raise NotComparableError(
                "Timezone-aware datetime "
                "requires review."
            )

        return (
            "datetime",
            (
                value.isoformat(
                    timespec="microseconds"
                )
                + f"|fold={value.fold}"
            ),
        )

    if type(value) is date:

        return (
            "date",
            value.isoformat(),
        )

    if type(value) is time:

        if value.tzinfo is not None:

            raise NotComparableError(
                "Timezone-aware time requires review."
            )

        return (
            "time",
            (
                value.isoformat(
                    timespec="microseconds"
                )
                + f"|fold={value.fold}"
            ),
        )

    if type(value) is timedelta:

        microseconds = (
            (
                value.days * 86_400
                + value.seconds
            ) * 1_000_000
            + value.microseconds
        )

        return (
            "duration",
            str(microseconds),
        )

    raise NotComparableError(
        "Cell does not contain a supported "
        "date or time value."
    )


# ==========================================================
# 12. EXACT CELL COMPONENT
# ==========================================================

def get_exact_component(
    cell: CellData,
    identifier: bool = False,
) -> IdentityComponent:
    """
    Build a typed canonical component.

    Ordinary numbers compare by exact numerical
    value, not by their Python numeric type.

    Text, Boolean and temporal values remain
    distinct from numbers.
    """

    validate_original_cell_value(cell)

    if type(identifier) is not bool:

        raise ValueComparisonError(
            "Identifier indicator must be boolean."
        )

    if cell.is_blank:

        return (
            "blank",
            "",
        )

    if identifier and cell.is_numeric:

        padded_identifier = (
            get_zero_padded_identifier(cell)
        )

        if padded_identifier is not None:

            return (
                "text",
                padded_identifier,
            )

    if cell.is_numeric:

        return (
            "numeric",
            canonical_decimal_text(
                get_decimal_value(cell)
            ),
        )

    if isinstance(cell.value, str):

        return (
            "text",
            cell.value,
        )

    if type(cell.value) is bool:

        return (
            "boolean",
            (
                "true"
                if cell.value
                else "false"
            ),
        )

    if type(cell.value) in (
        date,
        datetime,
        time,
        timedelta,
    ):

        return get_temporal_component(
            cell.value
        )

    raise NotComparableError(
        "Unsupported original value type."
    )


# ==========================================================
# 13. CONFIGURED CANONICAL COMPONENT
# ==========================================================

def get_comparison_component(
    cell: CellData,
    comparison_type: ValueComparisonType = (
        ValueComparisonType.EXACT
    ),
    identifier: bool = False,
) -> IdentityComponent:

    validate_comparison_type(
        comparison_type
    )

    validate_original_cell_value(cell)

    if cell.is_blank:

        return (
            "blank",
            "",
        )

    if (
        comparison_type
        == ValueComparisonType.EXACT
    ):

        return get_exact_component(
            cell,
            identifier=identifier,
        )

    if (
        comparison_type
        == ValueComparisonType.NUMERIC
    ):

        value = get_decimal_value(
            cell,
            allow_numeric_text=True,
        )

        return (
            "numeric",
            canonical_decimal_text(value),
        )

    if (
        comparison_type
        == ValueComparisonType.TEXT
    ):

        if not isinstance(cell.value, str):

            raise NotComparableError(
                "Text comparison requires "
                "original text values."
            )

        return (
            "text",
            cell.value,
        )

    if (
        comparison_type
        == ValueComparisonType.BOOLEAN
    ):

        if type(cell.value) is not bool:

            raise NotComparableError(
                "Boolean comparison requires "
                "Boolean values."
            )

        return (
            "boolean",
            (
                "true"
                if cell.value
                else "false"
            ),
        )

    if (
        comparison_type
        == ValueComparisonType.DATE_TIME
    ):

        return get_temporal_component(
            cell.value
        )

    raise ValueComparisonError(
        "Unsupported comparison type."
    )


# ==========================================================
# 14. NUMERIC VALUE COMPARISON
# ==========================================================

def compare_numeric_cells(
    old_cell: CellData,
    new_cell: CellData,
    tolerance: Decimal = ZERO,
    allow_numeric_text: bool = False,
) -> ValueComparisonOutcome:

    validate_tolerance(
        tolerance,
        ValueComparisonType.NUMERIC,
    )

    old_number = get_decimal_value(
        old_cell,
        allow_numeric_text=allow_numeric_text,
    )

    new_number = get_decimal_value(
        new_cell,
        allow_numeric_text=allow_numeric_text,
    )

    if old_number == new_number:

        return ValueComparisonOutcome(
            status=FieldStatus.MATCHED,
            numeric_difference=ZERO,
            details="Exact numeric values match.",
        )

    difference = exact_decimal_difference(
        old_value=old_number,
        new_value=new_number,
    )

    # copy_abs avoids applying Decimal context
    # precision during absolute-value conversion.

    if (
        tolerance > ZERO
        and difference.copy_abs() <= tolerance
    ):

        return ValueComparisonOutcome(
            status=FieldStatus.WITHIN_TOLERANCE,
            numeric_difference=difference,
            details=(
                "Numeric values differ but fall "
                "within the explicitly configured "
                "tolerance."
            ),
        )

    return ValueComparisonOutcome(
        status=FieldStatus.MISMATCHED,
        numeric_difference=difference,
        details="Exact numeric values differ.",
    )


# ==========================================================
# 15. COMPLETE INDIVIDUAL CELL COMPARISON
# ==========================================================

def compare_cells(
    old_cell: CellData,
    new_cell: CellData,
    comparison_type: ValueComparisonType = (
        ValueComparisonType.EXACT
    ),
    numeric_tolerance: Decimal = ZERO,
    identifier: bool = False,
) -> ValueComparisonOutcome:
    """
    Compare two original cell values.

    Original data and formatting remain unchanged.

    Invalid data values are represented as
    NOT_COMPARABLE rather than silently matched.
    """

    validate_cell(old_cell)

    validate_cell(new_cell)

    validate_comparison_type(
        comparison_type
    )

    validate_tolerance(
        numeric_tolerance,
        comparison_type,
    )

    if type(identifier) is not bool:

        raise ValueComparisonError(
            "Identifier indicator must be boolean."
        )

    if identifier and numeric_tolerance != ZERO:

        raise ValueComparisonError(
            "Record identities require "
            "zero numeric tolerance."
        )

    try:

        validate_original_cell_value(
            old_cell
        )

        validate_original_cell_value(
            new_cell
        )

        # Validate numeric representations even
        # when the opposite cell is blank or text.

        if old_cell.is_numeric:

            get_decimal_value(old_cell)

        if new_cell.is_numeric:

            get_decimal_value(new_cell)

        if (
            old_cell.is_blank
            and new_cell.is_blank
        ):

            return ValueComparisonOutcome(
                status=FieldStatus.MATCHED,
                details="Both original cells are blank.",
            )

        if (
            old_cell.is_blank
            or new_cell.is_blank
        ):

            # Validate the nonblank value under
            # the selected comparison policy.

            nonblank = (
                new_cell
                if old_cell.is_blank
                else old_cell
            )

            get_comparison_component(
                nonblank,
                comparison_type,
                identifier=identifier,
            )

            return ValueComparisonOutcome(
                status=FieldStatus.MISMATCHED,
                details=(
                    "One original cell is blank "
                    "and the other contains a value."
                ),
            )

        if (
            comparison_type
            == ValueComparisonType.NUMERIC
        ):

            return compare_numeric_cells(
                old_cell=old_cell,
                new_cell=new_cell,
                tolerance=numeric_tolerance,
                allow_numeric_text=True,
            )

        old_component = (
            get_comparison_component(
                old_cell,
                comparison_type,
                identifier=identifier,
            )
        )

        new_component = (
            get_comparison_component(
                new_cell,
                comparison_type,
                identifier=identifier,
            )
        )

        if (
            old_component[0] == "numeric"
            and new_component[0] == "numeric"
        ):

            return compare_numeric_cells(
                old_cell,
                new_cell,
                tolerance=ZERO,
                allow_numeric_text=False,
            )

        if old_component == new_component:

            return ValueComparisonOutcome(
                status=FieldStatus.MATCHED,
                details="Exact original values match.",
            )

        if (
            old_component[0]
            != new_component[0]
        ):

            return ValueComparisonOutcome(
                status=FieldStatus.MISMATCHED,
                details="Original value types differ.",
            )

        return ValueComparisonOutcome(
            status=FieldStatus.MISMATCHED,
            details="Original cell values differ.",
        )

    except NotComparableError as error:

        return ValueComparisonOutcome(
            status=FieldStatus.NOT_COMPARABLE,
            details=str(error),
        )


# ==========================================================
# 16. RECORD IDENTITY COMPONENT
# ==========================================================

def build_identity_component(
    cell: CellData,
    comparison_type: ValueComparisonType = (
        ValueComparisonType.EXACT
    ),
) -> IdentityComponent:
    """
    Build an exact record identity component.

    Blank and empty identifiers cannot identify
    a transaction or item.

    No fuzzy matching or numeric tolerance is used.
    """

    validate_cell(cell)

    validate_comparison_type(
        comparison_type
    )

    if cell.is_blank:

        raise IdentityValueError(
            "Blank cell cannot identify a record."
        )

    if (
        isinstance(cell.value, str)
        and not cell.value.strip()
    ):

        raise IdentityValueError(
            "Empty or whitespace-only text "
            "cannot identify a record."
        )

    try:

        component = get_comparison_component(
            cell,
            comparison_type,
            identifier=True,
        )

    except NotComparableError as error:

        raise IdentityValueError(
            str(error)
        ) from None

    if len(component[1]) > MAX_IDENTIFIER_LENGTH:

        raise IdentityValueError(
            "Record identity exceeds safety limits."
        )

    return component


# ==========================================================
# 17. COMPOSITE RECORD IDENTITIES
# ==========================================================

def build_record_identity(
    cells: tuple[CellData, ...],
    comparison_types: tuple[
        ValueComparisonType,
        ...,
    ],
) -> RecordIdentity:
    """
    Build a composite identity using the selected
    primary, item or additional line fields.

    Typed tuple components avoid delimiter collisions.
    """

    if not isinstance(cells, tuple):

        raise ValueComparisonError(
            "Identity cells must be a tuple."
        )

    if not isinstance(
        comparison_types,
        tuple,
    ):

        raise ValueComparisonError(
            "Identity comparison types "
            "must be a tuple."
        )

    if not cells:

        raise IdentityValueError(
            "At least one identity cell is required."
        )

    if len(cells) != len(comparison_types):

        raise ValueComparisonError(
            "Identity cell and comparison type "
            "counts do not match."
        )

    return tuple(
        build_identity_component(
            cell,
            comparison_type,
        )

        for cell, comparison_type in zip(
            cells,
            comparison_types,
            strict=True,
        )
    )


# ==========================================================
# 18. ORIGINAL RECORD ACCESS
# ==========================================================

def validate_record_context(
    workbook: WorkbookData,
    record: SourceRecord,
    expected_role: WorkbookRole,
) -> None:

    if not isinstance(
        workbook,
        WorkbookData,
    ):

        raise ValueComparisonError(
            "Invalid comparison workbook data."
        )

    if not isinstance(
        record,
        SourceRecord,
    ):

        raise ValueComparisonError(
            "Invalid original source record."
        )

    if workbook.reference.role != expected_role:

        raise ValueComparisonError(
            "Workbook has an incorrect "
            "comparison role."
        )

    if record.column_count != workbook.column_count:

        raise ValueComparisonError(
            "Original record width does not "
            "match workbook columns."
        )

    if (
        record.excel_row
        < workbook.reference.data_start_row
    ):

        raise ValueComparisonError(
            "Original record is outside "
            "the workbook data boundary."
        )


def get_record_cell(
    workbook: WorkbookData,
    record: SourceRecord,
    excel_column: int,
) -> CellData:

    if not isinstance(
        workbook,
        WorkbookData,
    ):

        raise ValueComparisonError(
            "Invalid original workbook."
        )

    if not isinstance(
        record,
        SourceRecord,
    ):

        raise ValueComparisonError(
            "Invalid source record."
        )

    return workbook.get_cell(
        record,
        excel_column,
    )


# ==========================================================
# 19. IDENTITY FROM PHYSICAL COLUMN PAIRS
# ==========================================================

def build_identity_from_columns(
    workbook: WorkbookData,
    record: SourceRecord,
    column_pairs: tuple[ColumnPair, ...],
) -> RecordIdentity:
    """
    Build identity components using the correct
    old or new physical column positions.

    Used by the future record grouping module.
    """

    if not isinstance(
        workbook,
        WorkbookData,
    ):

        raise ValueComparisonError(
            "Invalid identity workbook."
        )

    role = workbook.reference.role

    if role not in (
        WorkbookRole.OLD,
        WorkbookRole.NEW,
    ):

        raise ValueComparisonError(
            "Mapping workbooks cannot contain "
            "comparison identities."
        )

    validate_record_context(
        workbook,
        record,
        role,
    )

    if (
        not isinstance(column_pairs, tuple)
        or not all(
            isinstance(pair, ColumnPair)
            for pair in column_pairs
        )
    ):

        raise ValueComparisonError(
            "Invalid identity column pairs."
        )

    if not column_pairs:

        raise IdentityValueError(
            "At least one identity column "
            "pair is required."
        )

    cells = []

    comparison_types = []

    for pair in column_pairs:

        position = (
            pair.old_excel_column

            if role == WorkbookRole.OLD

            else pair.new_excel_column
        )

        cells.append(
            get_record_cell(
                workbook,
                record,
                position,
            )
        )

        comparison_types.append(
            pair.comparison_type
        )

    return build_record_identity(
        cells=tuple(cells),
        comparison_types=tuple(
            comparison_types
        ),
    )


# ==========================================================
# 20. CONFIGURED IDENTITY PAIR KEYS
# ==========================================================

def get_identity_pair_keys(
    config: ComparisonConfig | None,
) -> frozenset[tuple[int, int]]:

    if config is None:

        return frozenset()

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise ValueComparisonError(
            "Invalid comparison configuration."
        )

    pairs = [
        config.primary_key,
    ]

    if config.item_key is not None:

        pairs.append(
            config.item_key
        )

    pairs.extend(
        config.line_identity_columns
    )

    return frozenset(
        (
            pair.old_excel_column,
            pair.new_excel_column,
        )

        for pair in pairs
    )


# ==========================================================
# 21. MAPPED FIELD COMPARISON
# ==========================================================

def compare_mapped_field(
    old_cell: CellData,
    new_cell: CellData,
    mapping: ResolvedColumnMapping,
    identifier: bool = False,
) -> FieldDifference:
    """
    Compare one authorized mapped field and retain
    both original cells and column references.
    """

    if not isinstance(
        mapping,
        ResolvedColumnMapping,
    ):

        raise ValueComparisonError(
            "Invalid resolved mapping."
        )

    if not mapping.is_resolved:

        raise ValueComparisonError(
            "Unresolved mappings cannot authorize "
            "individual field comparison."
        )

    if not isinstance(
        mapping.rule,
        FieldComparisonRule,
    ):

        raise ValueComparisonError(
            "Mapped field has no authorized "
            "comparison rule."
        )

    outcome = compare_cells(
        old_cell=old_cell,
        new_cell=new_cell,
        comparison_type=(
            mapping.rule.comparison_type
        ),
        numeric_tolerance=(
            mapping.rule.numeric_tolerance
        ),
        identifier=identifier,
    )

    return FieldDifference(
        old_column=mapping.old_column,
        new_column=mapping.new_column,
        old_cell=old_cell,
        new_cell=new_cell,
        status=outcome.status,
        numeric_difference=(
            outcome.numeric_difference
        ),
        details=outcome.details,
    )


# ==========================================================
# 22. AUTHORIZED MAPPING STRUCTURE
# ==========================================================

def get_resolved_field_mappings(
    plan: ColumnMappingPlan,
) -> tuple[ResolvedColumnMapping, ...]:

    if not isinstance(
        plan,
        ColumnMappingPlan,
    ):

        raise ValueComparisonError(
            "Invalid column mapping plan."
        )

    if not plan.can_compare:

        raise ValueComparisonError(
            "Blocked mapping plan cannot "
            "authorize value comparison."
        )

    mappings = tuple(
        mapping

        for mapping in plan.mappings

        if mapping.is_resolved
    )

    if not mappings:

        raise ValueComparisonError(
            "No authorized mapped fields "
            "are available."
        )

    return mappings


def verify_mapping_column(
    workbook: WorkbookData,
    expected_column: ColumnDefinition,
) -> None:

    actual_column = workbook.get_column(
        expected_column.excel_column
    )

    if actual_column != expected_column:

        raise ValueComparisonError(
            "Mapped column does not match "
            "the original workbook definition."
        )


# ==========================================================
# 23. COMPARE ALL AUTHORIZED MAPPED FIELDS
# ==========================================================

def compare_record_fields(
    old_data: WorkbookData,
    new_data: WorkbookData,
    old_record: SourceRecord,
    new_record: SourceRecord,
    plan: ColumnMappingPlan,
    config: ComparisonConfig | None = None,
) -> tuple[FieldDifference, ...]:
    """
    Compare all resolved mapped fields for a supplied
    old and new record pair.

    This function does not decide whether the two
    records are corresponding transaction items.

    Record pairing is the responsibility of the
    future item matching engine.

    Unmapped fields never produce differences here.
    """

    validate_record_context(
        old_data,
        old_record,
        WorkbookRole.OLD,
    )

    validate_record_context(
        new_data,
        new_record,
        WorkbookRole.NEW,
    )

    mappings = get_resolved_field_mappings(
        plan
    )

    identity_pairs = get_identity_pair_keys(
        config
    )

    differences = []

    for mapping in mappings:

        verify_mapping_column(
            old_data,
            mapping.old_column,
        )

        verify_mapping_column(
            new_data,
            mapping.new_column,
        )

        old_position = (
            mapping.old_column.excel_column
        )

        new_position = (
            mapping.new_column.excel_column
        )

        old_cell = get_record_cell(
            old_data,
            old_record,
            old_position,
        )

        new_cell = get_record_cell(
            new_data,
            new_record,
            new_position,
        )

        differences.append(
            compare_mapped_field(
                old_cell=old_cell,
                new_cell=new_cell,
                mapping=mapping,
                identifier=(
                    (
                        old_position,
                        new_position,
                    ) in identity_pairs
                ),
            )
        )

    return tuple(differences)


# ==========================================================
# 24. EXACT RECORD SIGNATURE
# ==========================================================

def build_record_signature(
    workbook: WorkbookData,
    record: SourceRecord,
    plan: ColumnMappingPlan,
    config: ComparisonConfig | None = None,
) -> RecordIdentity:
    """
    Build an exact signature from resolved mapped
    fields in mapping-plan order.

    The same authorized mapping plan must be used
    on both sides.

    Exact signatures do not use numeric tolerance.

    Formula cells, Excel errors and unsupported
    values cannot produce a successful signature.

    Duplicate signatures are intentionally allowed.
    Physical row identity remains separate.
    """

    if not isinstance(
        workbook,
        WorkbookData,
    ):

        raise ValueComparisonError(
            "Invalid signature workbook."
        )

    role = workbook.reference.role

    if role not in (
        WorkbookRole.OLD,
        WorkbookRole.NEW,
    ):

        raise ValueComparisonError(
            "Mapping workbook cannot produce "
            "a record signature."
        )

    validate_record_context(
        workbook,
        record,
        role,
    )

    mappings = get_resolved_field_mappings(
        plan
    )

    identity_pairs = get_identity_pair_keys(
        config
    )

    components = []

    for mapping in mappings:

        column = (
            mapping.old_column

            if role == WorkbookRole.OLD

            else mapping.new_column
        )

        verify_mapping_column(
            workbook,
            column,
        )

        cell = get_record_cell(
            workbook,
            record,
            column.excel_column,
        )

        pair_key = (
            mapping.old_column.excel_column,
            mapping.new_column.excel_column,
        )

        component = get_comparison_component(
            cell=cell,
            comparison_type=(
                mapping.rule.comparison_type
            ),
            identifier=(
                pair_key in identity_pairs
            ),
        )

        components.append(component)

    return tuple(components)


# ==========================================================
# 25. FIELD COMPARISON SUMMARY
# ==========================================================

def summarize_field_comparisons(
    fields: tuple[FieldDifference, ...],
) -> dict[str, object]:

    if (
        not isinstance(fields, tuple)
        or not all(
            isinstance(field, FieldDifference)
            for field in fields
        )
    ):

        raise ValueComparisonError(
            "Invalid field comparison collection."
        )

    pairs = tuple(
        (
            field.old_column.excel_column,
            field.new_column.excel_column,
        )

        for field in fields
    )

    if len(set(pairs)) != len(pairs):

        raise ValueComparisonError(
            "Duplicate field comparisons "
            "cannot be summarized."
        )

    matched = sum(
        field.status == FieldStatus.MATCHED
        for field in fields
    )

    mismatched = sum(
        field.status == FieldStatus.MISMATCHED
        for field in fields
    )

    within_tolerance = sum(
        field.status == FieldStatus.WITHIN_TOLERANCE
        for field in fields
    )

    not_comparable = sum(
        field.status == FieldStatus.NOT_COMPARABLE
        for field in fields
    )

    return {
        "total_fields":
            len(fields),

        "matched_fields":
            matched,

        "mismatched_fields":
            mismatched,

        "within_tolerance_fields":
            within_tolerance,

        "not_comparable_fields":
            not_comparable,

        "total_differences":
            len(fields) - matched,

        "all_fields_matched":
            bool(fields)
            and matched == len(fields),
    }


# ==========================================================
# 26. FIELD DIFFERENCE PREVIEW
# ==========================================================

def get_field_difference_preview(
    fields: tuple[FieldDifference, ...],
    differences_only: bool = True,
) -> tuple[dict[str, object], ...]:
    """
    Prepare comparison metadata and original values
    for the future UI and report modules.

    Numeric differences are represented as strings
    to avoid converting exact Decimals into floats.
    """

    summarize_field_comparisons(
        fields
    )

    if type(differences_only) is not bool:

        raise ValueComparisonError(
            "Differences-only indicator "
            "must be boolean."
        )

    result = []

    for field in fields:

        if (
            differences_only
            and field.is_matched
        ):

            continue

        result.append(
            {
                "Old Column":
                    field.old_column.name,

                "New Column":
                    field.new_column.name,

                "Old Excel Column":
                    field.old_column.excel_column,

                "New Excel Column":
                    field.new_column.excel_column,

                "Old Value":
                    field.old_cell.value,

                "New Value":
                    field.new_cell.value,

                "Old Cell Kind":
                    field.old_cell.kind.value,

                "New Cell Kind":
                    field.new_cell.kind.value,

                "Old Number Format":
                    field.old_cell.number_format,

                "New Number Format":
                    field.new_cell.number_format,

                "Old Raw Numeric Value":
                    field.old_cell.raw_numeric_text,

                "New Raw Numeric Value":
                    field.new_cell.raw_numeric_text,

                "Numeric Difference":
                    (
                        str(field.numeric_difference)

                        if field.numeric_difference
                        is not None

                        else None
                    ),

                "Status":
                    field.status.value,

                "Details":
                    field.details,
            }
        )

    return tuple(result)


# ==========================================================
# 27. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "VALUE_COMPARATOR_VERSION",
    "MAX_NUMERIC_TEXT_LENGTH",
    "MAX_DECIMAL_DIGITS",
    "MAX_DECIMAL_EXPONENT",
    "MAX_ARITHMETIC_PRECISION",
    "MAX_IDENTIFIER_LENGTH",
    "ValueComparisonError",
    "NotComparableError",
    "IdentityValueError",
    "ValueComparisonOutcome",
    "parse_numeric_text",
    "get_decimal_value",
    "exact_decimal_difference",
    "canonical_decimal_text",
    "get_zero_padded_identifier",
    "get_exact_component",
    "get_comparison_component",
    "compare_numeric_cells",
    "compare_cells",
    "build_identity_component",
    "build_record_identity",
    "build_identity_from_columns",
    "compare_mapped_field",
    "compare_record_fields",
    "build_record_signature",
    "summarize_field_comparisons",
    "get_field_difference_preview",
]
