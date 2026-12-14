
"""
ERP Data Migration Assistant - Data Comparison Aggregation Engine.

Version: 1.0.0

Responsibilities:
    - Enforce Voucher-only configurable aggregation.
    - Authorize aggregate fields through the mapping file.
    - Calculate precision-safe SUM and COUNT values.
    - Verify CONSISTENT_VALUE document-level values.
    - Preserve missing-versus-zero distinctions.
    - Include every original selected voucher occurrence.
    - Retain missing, extra and ambiguous source records.
    - Preserve individual item comparison results.
    - Verify aggregate source row coverage.

The engine does not:
    - Aggregate financial values in Sheet Comparison.
    - Infer aggregation rules from column names.
    - Deduplicate original source records.
    - Evaluate formulas.
    - Silently convert missing amounts to zero.
    - Modify original source cells.
    - Override individual item matching results.
    - Calculate implicit grand-total formulas.
    - Write files or maintain permanent history.

All processing is performed in memory.
"""

from __future__ import annotations

from dataclasses import dataclass, replace
from decimal import (
    Decimal,
    Context,
    DecimalException,
    InvalidOperation,
    Inexact,
    Rounded,
    Overflow,
    Underflow,
    Clamped,
    localcontext,
)
from enum import Enum
import re

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookData,
    MappingData,
    ComparisonConfig,
    ColumnMappingPlan,
    ColumnDefinition,
    FieldComparisonRule,
    CellData,
    WorkbookRole,
    ValueComparisonType,
    AggregationMethod,
    FieldStatus,
    AggregateResult,
    TransactionComparison,
    RecordIdentity,
)

from core.data_comparison.column_mapper import (
    authorize_mapping_plan,
)

from core.data_comparison.value_comparator import (
    IdentityValueError,
    build_identity_component,
)

from core.data_comparison.record_grouping import (
    TransactionGroup,
    select_transaction_pairs,
)

from core.data_comparison.item_matcher import (
    ItemMatchingResult,
    match_selected_transactions,
    authorize_record_grouping,
    verify_complete_matching_coverage,
)


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

AGGREGATION_ENGINE_VERSION = "1.0.0"

MAX_NUMERIC_TEXT_LENGTH = 20_000

MAX_DECIMAL_DIGITS = 10_000

MAX_ABSOLUTE_EXPONENT = 10_000

MAX_ARITHMETIC_PRECISION = 40_000

DEFAULT_ZERO = Decimal("0")

NUMERIC_PATTERN = re.compile(
    r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)"
    r"(?:[eE][+-]?[0-9]+)?"
)


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class AggregationError(DataComparisonError):
    """Raised when aggregation cannot proceed safely."""


class AggregationIntegrityError(AggregationError):
    """Raised when aggregation coverage is inconsistent."""


class AggregateValueError(AggregationError):
    """Raised when an aggregate input is unsupported."""


class AggregateArithmeticError(AggregationError):
    """Raised when exact arithmetic cannot be certified."""


# ==========================================================
# 3. AGGREGATE SIDE STATUS
# ==========================================================

class AggregateSideStatus(str, Enum):

    VALID = "Valid"

    ABSENT_TRANSACTION = "Absent Transaction"

    MISSING_VALUE = "Missing Value"

    INVALID_VALUE = "Invalid Value"

    INCONSISTENT_VALUE = "Inconsistent Value"

    ARITHMETIC_ERROR = "Arithmetic Error"


# ==========================================================
# 4. ORIGINAL SOURCE COVERAGE AUDIT
# ==========================================================

@dataclass(frozen=True, slots=True)
class AggregateSideAudit:
    """
    Audit information for one workbook side and one
    configured aggregate field.

    Every original selected voucher record is examined.

    A contributing row is a row containing a valid
    nonmissing value accepted by the aggregation method.

    Contributing rows do not necessarily establish a
    complete aggregate when other rows are invalid
    or required values are missing.
    """

    role: WorkbookRole

    method: AggregationMethod

    status: AggregateSideStatus

    value: object = None

    comparison_key: tuple[str, str] | None = None

    examined_rows: tuple[int, ...] = ()

    contributing_rows: tuple[int, ...] = ()

    missing_rows: tuple[int, ...] = ()

    invalid_rows: tuple[int, ...] = ()

    details: str = ""

    @property
    def is_valid(self) -> bool:

        return self.status == AggregateSideStatus.VALID

    @property
    def examined_count(self) -> int:

        return len(self.examined_rows)

    @property
    def contributing_count(self) -> int:

        return len(self.contributing_rows)

    @property
    def missing_count(self) -> int:

        return len(self.missing_rows)

    @property
    def invalid_count(self) -> int:

        return len(self.invalid_rows)


# ==========================================================
# 5. FIELD AND TRANSACTION AUDIT STRUCTURES
# ==========================================================

@dataclass(frozen=True, slots=True)
class AggregateFieldAudit:

    identity: RecordIdentity

    old_column: ColumnDefinition

    new_column: ColumnDefinition

    method: AggregationMethod

    old_audit: AggregateSideAudit

    new_audit: AggregateSideAudit

    result: AggregateResult


@dataclass(frozen=True, slots=True)
class TransactionAggregationAudit:

    identity: RecordIdentity

    fields: tuple[AggregateFieldAudit, ...] = ()


# ==========================================================
# 6. COMPLETE AGGREGATION ENGINE RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class AggregationEngineResult:
    """
    Original item matching results remain available
    independently of aggregate comparisons.

    The transactions collection contains the original
    item comparisons with aggregate results attached.
    """

    item_matching_result: ItemMatchingResult

    transactions: tuple[TransactionComparison, ...]

    transaction_audits: tuple[
        TransactionAggregationAudit, ...
    ]

    @property
    def config(self) -> ComparisonConfig:

        return self.item_matching_result.config

    @property
    def mapping_plan(self) -> ColumnMappingPlan:

        return self.item_matching_result.mapping_plan

    @property
    def transaction_count(self) -> int:

        return len(self.transactions)

    @property
    def aggregates(self) -> tuple[AggregateResult, ...]:

        return tuple(
            aggregate

            for transaction in self.transactions

            for aggregate in transaction.aggregates
        )

    @property
    def aggregate_count(self) -> int:

        return sum(
            len(transaction.aggregates)

            for transaction in self.transactions
        )

    @property
    def aggregation_enabled(self) -> bool:

        return self.config.is_voucher_comparison

    @property
    def aggregation_performed(self) -> bool:

        return self.aggregate_count > 0

    def count_by_status(
        self,
        status: FieldStatus,
    ) -> int:

        if not isinstance(status, FieldStatus):

            raise AggregationError(
                "Invalid aggregate comparison status."
            )

        return sum(
            aggregate.status == status

            for transaction in self.transactions

            for aggregate in transaction.aggregates
        )

    @property
    def matched_count(self) -> int:

        return self.count_by_status(
            FieldStatus.MATCHED
        )

    @property
    def mismatched_count(self) -> int:

        return self.count_by_status(
            FieldStatus.MISMATCHED
        )

    @property
    def within_tolerance_count(self) -> int:

        return self.count_by_status(
            FieldStatus.WITHIN_TOLERANCE
        )

    @property
    def not_comparable_count(self) -> int:

        return self.count_by_status(
            FieldStatus.NOT_COMPARABLE
        )


# ==========================================================
# 7. DECIMAL VALUE SAFETY VALIDATION
# ==========================================================

def validate_decimal_value(
    value: Decimal,
) -> Decimal:
    """
    Validate finite Decimal values without rounding.

    Safety limits prevent excessively large coefficients
    or exponents from causing uncontrolled arithmetic.
    """

    if not isinstance(value, Decimal):

        raise AggregateValueError(
            "Aggregate numerical value must be Decimal."
        )

    if not value.is_finite():

        raise AggregateValueError(
            "Nonfinite aggregate numerical value."
        )

    parts = value.as_tuple()

    if len(parts.digits) > MAX_DECIMAL_DIGITS:

        raise AggregateValueError(
            "Numerical coefficient exceeds safety limit."
        )

    if abs(parts.exponent) > MAX_ABSOLUTE_EXPONENT:

        raise AggregateValueError(
            "Numerical exponent exceeds safety limit."
        )

    if (
        not value.is_zero()
        and abs(value.adjusted()) > (
            MAX_ABSOLUTE_EXPONENT
            + MAX_DECIMAL_DIGITS
        )
    ):

        raise AggregateValueError(
            "Numerical magnitude exceeds safety limit."
        )

    return value


# ==========================================================
# 8. ORIGINAL NUMERICAL VALUE EXTRACTION
# ==========================================================

def extract_numeric_value(
    cell: CellData,
) -> Decimal:
    """
    Extract an exact numerical aggregate input.

    Priority:
        1. Original raw XML numeric representation.
        2. Original Decimal or integer value.
        3. String representation of a finite float.
        4. Strict numeric text.

    Boolean values are never treated as quantities.

    No thousands-separator removal, currency conversion,
    implicit rounding or formula evaluation is performed.
    """

    if not isinstance(cell, CellData):

        raise AggregateValueError(
            "Invalid original cell model."
        )

    if cell.is_protected:

        raise AggregateValueError(
            "Protected formula or Excel error."
        )

    if is_missing_aggregate_cell(cell):

        raise AggregateValueError(
            "Missing numerical value."
        )

    value = cell.value

    if type(value) is bool:

        raise AggregateValueError(
            "Boolean values are not aggregate numbers."
        )

    if cell.raw_numeric_text is not None:

        text = cell.raw_numeric_text

    elif isinstance(value, Decimal):

        return validate_decimal_value(value)

    elif type(value) is int:

        # Avoid converting extremely large integers
        # into uncontrolled decimal coefficients.

        if value.bit_length() > MAX_DECIMAL_DIGITS * 4:

            raise AggregateValueError(
                "Integer exceeds numerical safety limit."
            )

        return validate_decimal_value(
            Decimal(value)
        )

    elif type(value) is float:

        text = str(value)

    elif isinstance(value, str):

        text = value

    else:

        raise AggregateValueError(
            "Unsupported numerical aggregate input."
        )

    if len(text) > MAX_NUMERIC_TEXT_LENGTH:

        raise AggregateValueError(
            "Numeric text exceeds safety limit."
        )

    if NUMERIC_PATTERN.fullmatch(text) is None:

        raise AggregateValueError(
            "Invalid or unsupported numeric text."
        )

    try:

        number = Decimal(text)

    except (
        InvalidOperation,
        ValueError,
        OverflowError,
    ) as error:

        raise AggregateValueError(
            "Numeric text cannot be converted safely."
        ) from error

    return validate_decimal_value(number)


# ==========================================================
# 9. PRECISION REQUIREMENTS FOR EXACT ARITHMETIC
# ==========================================================

def calculate_required_precision(
    values: tuple[Decimal, ...],
) -> int:
    """
    Determine the precision needed to sum finite
    Decimal values without discarding any digits.

    Precision covers:
        - Highest numerical magnitude.
        - Smallest source exponent.
        - Potential carry digits from multiple values.
    """

    if not values:

        return 28

    for value in values:

        validate_decimal_value(value)

    minimum_exponent = min(
        value.as_tuple().exponent
        for value in values
    )

    highest_position = max(
        value.adjusted()
        if not value.is_zero()
        else value.as_tuple().exponent

        for value in values
    )

    carry_digits = len(
        str(len(values))
    )

    required = max(
        28,
        highest_position
        - minimum_exponent
        + carry_digits
        + 3,
    )

    if required > MAX_ARITHMETIC_PRECISION:

        raise AggregateArithmeticError(
            "Exact arithmetic precision exceeds "
            "the configured safety limit."
        )

    return required


def build_exact_arithmetic_context(
    precision: int,
) -> Context:

    if (
        type(precision) is not int
        or precision < 1
        or precision > MAX_ARITHMETIC_PRECISION
    ):

        raise AggregateArithmeticError(
            "Invalid exact arithmetic precision."
        )

    return Context(
        prec=precision,

        Emin=-MAX_ARITHMETIC_PRECISION,

        Emax=MAX_ARITHMETIC_PRECISION,

        traps=[
            InvalidOperation,
            Inexact,
            Rounded,
            Overflow,
            Underflow,
            Clamped,
        ],
    )


# ==========================================================
# 10. EXACT DECIMAL SUM AND DIFFERENCE
# ==========================================================

def exact_decimal_sum(
    values: tuple[Decimal, ...],
) -> Decimal:
    """
    Sum numerical values without depending on the
    caller's active Decimal precision.

    Any inexact or rounded operation is rejected.

    Empty arithmetic input is rejected. A missing
    financial value must not become a numerical zero.
    """

    if not isinstance(values, tuple):

        raise AggregateArithmeticError(
            "Exact numerical values must be a tuple."
        )

    if not values:

        raise AggregateArithmeticError(
            "Cannot calculate an empty numerical total."
        )

    precision = calculate_required_precision(
        values
    )

    context = build_exact_arithmetic_context(
        precision
    )

    try:

        with localcontext(context):

            total = values[0]

            for value in values[1:]:

                total = total + value

    except DecimalException as error:

        raise AggregateArithmeticError(
            "Exact numerical total could not be calculated."
        ) from error

    return validate_decimal_value(total)


def exact_decimal_difference(
    old_value: Decimal,
    new_value: Decimal,
) -> Decimal:
    """
    Calculate New - Old exactly.

    copy_negate does not apply the active Decimal
    context, unlike ordinary unary negation.
    """

    validate_decimal_value(old_value)

    validate_decimal_value(new_value)

    return exact_decimal_sum(
        (
            new_value,
            old_value.copy_negate(),
        )
    )


# ==========================================================
# 11. MISSING AND COUNTABLE CELL CLASSIFICATION
# ==========================================================

def is_missing_aggregate_cell(
    cell: CellData,
) -> bool:
    """
    Blank, explicit empty text and whitespace-only
    text are considered missing aggregate inputs.

    Protected formula and error values are invalid,
    not missing.
    """

    if cell.is_protected:

        return False

    return (
        cell.is_blank
        or (
            isinstance(cell.value, str)
            and not cell.value.strip()
        )
    )


def validate_countable_cell(
    cell: CellData,
) -> None:
    """
    COUNT counts present valid values.

    It does not calculate a distinct-value count.

    Numeric zero and Boolean False are present values.
    Protected values and nonfinite numerical values
    make the count uncertifiable.
    """

    if cell.is_protected:

        raise AggregateValueError(
            "Protected cell cannot contribute to COUNT."
        )

    if is_missing_aggregate_cell(cell):

        raise AggregateValueError(
            "Missing cell cannot contribute to COUNT."
        )

    if cell.is_numeric:

        extract_numeric_value(cell)


# ==========================================================
# 12. CONSISTENT_VALUE REPRESENTATION
# ==========================================================

def get_consistent_value(
    cell: CellData,
    comparison_type: ValueComparisonType,
) -> tuple[
    tuple[str, str],
    object,
]:
    """
    Extract a canonical comparison key and display value.

    Explicit NUMERIC comparison uses precision-safe
    numeric extraction.

    Other comparison types reuse the existing Value
    Comparator's typed identity semantics.

    Exact equality, not numeric tolerance, is required
    between repeated document values on the same side.
    """

    if cell.is_protected:

        raise AggregateValueError(
            "Protected document-level value."
        )

    if is_missing_aggregate_cell(cell):

        raise AggregateValueError(
            "Missing document-level value."
        )

    if comparison_type == ValueComparisonType.NUMERIC:

        number = extract_numeric_value(
            cell
        )

        # Use a context-independent canonical numeric
        # representation for comparison.

        key = canonical_decimal_key(
            number
        )

        return (
            key,
            number,
        )

    try:

        key = build_identity_component(
            cell,
            comparison_type,
        )

    except IdentityValueError as error:

        raise AggregateValueError(
            "Document-level value cannot be compared safely."
        ) from error

    if key[0] == "numeric":

        # Preserve the original raw numerical precision
        # instead of relying on a parsed Excel float.

        number = extract_numeric_value(
            cell
        )

        return (
            canonical_decimal_key(number),
            number,
        )

    if key[0] == "text":

        return (
            key,
            key[1],
        )

    return (
        key,
        cell.value,
    )


def canonical_decimal_key(
    value: Decimal,
) -> tuple[str, str]:
    """
    Canonical numerical key without Decimal.normalize().

    Decimal.normalize() can round under a low active
    precision context, so trailing coefficient zeros
    are removed manually.
    """

    validate_decimal_value(value)

    if value.is_zero():

        return (
            "numeric",
            "0",
        )

    parts = value.as_tuple()

    digits = list(parts.digits)

    exponent = parts.exponent

    while len(digits) > 1 and digits[-1] == 0:

        digits.pop()

        exponent += 1

    coefficient = "".join(
        str(digit)
        for digit in digits
    )

    if parts.sign:

        coefficient = "-" + coefficient

    return (
        "numeric",
        f"{coefficient}E{exponent}",
    )


# ==========================================================
# 13. AUTHORIZED AGGREGATION RULES
# ==========================================================

def get_configured_aggregation_rules(
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> tuple[FieldComparisonRule, ...]:
    """
    Obtain configured aggregate rules from an already
    authorized mapping plan.

    Sheet Comparison always returns no active rules.
    """

    if not isinstance(plan, ColumnMappingPlan):

        raise AggregationError(
            "Invalid aggregation mapping plan."
        )

    if not isinstance(config, ComparisonConfig):

        raise AggregationError(
            "Invalid aggregation configuration."
        )

    if not plan.can_compare:

        raise AggregationError(
            "Blocked mapping plan cannot be aggregated."
        )

    if config.is_sheet_comparison:

        return ()

    if not config.is_voucher_comparison:

        raise AggregationError(
            "Unsupported aggregation comparison mode."
        )

    result = []

    for mapping in plan.mappings:

        if not mapping.is_resolved:

            continue

        rule = mapping.rule

        if rule.aggregation_method == AggregationMethod.NONE:

            continue

        if rule.aggregation_method not in (
            AggregationMethod.SUM,
            AggregationMethod.COUNT,
            AggregationMethod.CONSISTENT_VALUE,
        ):

            raise AggregationError(
                "Unsupported configured aggregation method."
            )

        if (
            rule.aggregation_method == AggregationMethod.SUM
            and rule.comparison_type != ValueComparisonType.NUMERIC
        ):

            raise AggregationError(
                "SUM requires a numeric comparison rule."
            )

        result.append(rule)

    return tuple(result)


# ==========================================================
# 14. PHYSICAL SOURCE COLUMN ACCESS
# ==========================================================

def get_source_column_position(
    workbook: WorkbookData,
    rule: FieldComparisonRule,
) -> int:

    if workbook.reference.role == WorkbookRole.OLD:

        return rule.column_pair.old_excel_column

    if workbook.reference.role == WorkbookRole.NEW:

        return rule.column_pair.new_excel_column

    raise AggregationError(
        "Unsupported aggregate workbook role."
    )


# ==========================================================
# 15. VERIFY SIDE AUDIT ROW COVERAGE
# ==========================================================

def verify_side_audit_coverage(
    audit: AggregateSideAudit,
    expected_rows: tuple[int, ...],
) -> None:
    """
    Each examined source row must belong to exactly
    one aggregate input classification:

        - Contributing.
        - Missing.
        - Invalid.
    """

    if not isinstance(audit, AggregateSideAudit):

        raise AggregationIntegrityError(
            "Invalid aggregate side audit."
        )

    if audit.examined_rows != expected_rows:

        raise AggregationIntegrityError(
            "Aggregate examined row coverage is incomplete "
            "or incorrectly ordered."
        )

    examined = set(audit.examined_rows)

    contributing = set(audit.contributing_rows)

    missing = set(audit.missing_rows)

    invalid = set(audit.invalid_rows)

    for rows in (
        audit.examined_rows,
        audit.contributing_rows,
        audit.missing_rows,
        audit.invalid_rows,
    ):

        if len(rows) != len(set(rows)):

            raise AggregationIntegrityError(
                "Original aggregate source row reused."
            )

    if (
        contributing & missing
        or contributing & invalid
        or missing & invalid
    ):

        raise AggregationIntegrityError(
            "Aggregate input classifications overlap."
        )

    if (
        contributing
        | missing
        | invalid
    ) != examined:

        raise AggregationIntegrityError(
            "Aggregate input row accounting is incomplete."
        )

    if not expected_rows:

        if (
            audit.status
            != AggregateSideStatus.ABSENT_TRANSACTION
        ):

            raise AggregationIntegrityError(
                "Absent transaction has an invalid audit status."
            )

    elif (
        audit.status
        == AggregateSideStatus.ABSENT_TRANSACTION
    ):

        raise AggregationIntegrityError(
            "Present transaction marked as absent."
        )

    if audit.is_valid:

        if audit.value is None:

            raise AggregationIntegrityError(
                "Valid aggregate has no value."
            )

        if audit.comparison_key is None:

            raise AggregationIntegrityError(
                "Valid aggregate has no comparison key."
            )

        if audit.invalid_rows:

            raise AggregationIntegrityError(
                "Valid aggregate contains invalid inputs."
            )

        if audit.method == AggregationMethod.SUM:

            if audit.missing_rows:

                raise AggregationIntegrityError(
                    "Valid SUM contains missing inputs."
                )

            if not audit.contributing_rows:

                raise AggregationIntegrityError(
                    "Valid SUM has no contributors."
                )

        if audit.method == AggregationMethod.COUNT:

            if audit.value != Decimal(
                audit.contributing_count
            ):

                raise AggregationIntegrityError(
                    "COUNT differs from contributing row count."
                )

        if audit.method == AggregationMethod.CONSISTENT_VALUE:

            if not audit.contributing_rows:

                raise AggregationIntegrityError(
                    "Valid consistent value has no contributors."
                )

    elif (
        audit.value is not None
        or audit.comparison_key is not None
    ):

        raise AggregationIntegrityError(
            "Uncertified aggregate contains a certified value."
        )


# ==========================================================
# 16. CALCULATE ONE WORKBOOK SIDE
# ==========================================================

def calculate_aggregate_side(
    workbook: WorkbookData,
    group: TransactionGroup | None,
    rule: FieldComparisonRule,
) -> AggregateSideAudit:
    """
    Calculate one aggregate from original selected
    source records.

    Every occurrence is examined independently.

    SUM:
        All selected rows must contain valid numerical
        values. Missing values prevent certification.

    COUNT:
        Count present valid values. Missing values are
        excluded. Protected or invalid values prevent
        certification.

    CONSISTENT_VALUE:
        Ignore missing continuation values. Require
        at least one valid value and exact consistency
        among all supplied values.
    """

    if not isinstance(workbook, WorkbookData):

        raise AggregationError(
            "Invalid original aggregate workbook."
        )

    if not isinstance(rule, FieldComparisonRule):

        raise AggregationError(
            "Invalid configured aggregate rule."
        )

    role = workbook.reference.role

    method = rule.aggregation_method

    if method not in (
        AggregationMethod.SUM,
        AggregationMethod.COUNT,
        AggregationMethod.CONSISTENT_VALUE,
    ):

        raise AggregationError(
            "No active aggregation method."
        )

    if (
        method == AggregationMethod.SUM
        and rule.comparison_type != ValueComparisonType.NUMERIC
    ):

        raise AggregationError(
            "SUM requires a numeric comparison rule."
        )

    position = get_source_column_position(
        workbook,
        rule,
    )

    column_index = workbook.get_column_index(
        position
    )

    if group is None:

        audit = AggregateSideAudit(
            role=role,
            method=method,
            status=(
                AggregateSideStatus.ABSENT_TRANSACTION
            ),
            details=(
                "Selected transaction is absent "
                "from this workbook."
            ),
        )

        verify_side_audit_coverage(
            audit,
            (),
        )

        return audit

    if not isinstance(group, TransactionGroup):

        raise AggregationError(
            "Invalid original aggregate transaction group."
        )

    if group.role != role:

        raise AggregationIntegrityError(
            "Aggregate transaction role differs "
            "from its workbook."
        )

    examined = []

    contributing = []

    missing = []

    invalid = []

    numeric_values = []

    consistent_key = None

    consistent_value = None

    conflicting_value = False

    for assignment in group.records:

        if assignment.role != role:

            raise AggregationIntegrityError(
                "Aggregate source record has incorrect role."
            )

        if not assignment.is_assigned:

            raise AggregationIntegrityError(
                "Unassigned source record cannot "
                "contribute to a selected voucher."
            )

        if assignment.primary_identity != group.identity:

            raise AggregationIntegrityError(
                "Aggregate source record belongs "
                "to a different transaction."
            )

        row = assignment.excel_row

        examined.append(row)

        cell = assignment.record.cells[
            column_index
        ]

        if is_missing_aggregate_cell(cell):

            missing.append(row)

            continue

        try:

            if method == AggregationMethod.SUM:

                number = extract_numeric_value(
                    cell
                )

                numeric_values.append(number)

            elif method == AggregationMethod.COUNT:

                validate_countable_cell(
                    cell
                )

            elif (
                method
                == AggregationMethod.CONSISTENT_VALUE
            ):

                key, value = get_consistent_value(
                    cell,
                    rule.comparison_type,
                )

                if consistent_key is None:

                    consistent_key = key

                    consistent_value = value

                elif key != consistent_key:

                    conflicting_value = True

        except AggregateValueError:

            invalid.append(row)

        else:

            contributing.append(row)

    status = AggregateSideStatus.VALID

    value = None

    comparison_key = None

    details = ""

    if invalid:

        status = AggregateSideStatus.INVALID_VALUE

        details = (
            "One or more original aggregate inputs "
            "contain invalid or protected values."
        )

    elif method == AggregationMethod.SUM:

        if missing or not contributing:

            status = AggregateSideStatus.MISSING_VALUE

            details = (
                "Complete SUM cannot be certified "
                "because required values are missing."
            )

        else:

            try:

                value = exact_decimal_sum(
                    tuple(numeric_values)
                )

                comparison_key = canonical_decimal_key(
                    value
                )

            except (
                AggregateArithmeticError,
                AggregateValueError,
            ):

                status = (
                    AggregateSideStatus.ARITHMETIC_ERROR
                )

                value = None

                comparison_key = None

                details = (
                    "Exact SUM exceeds safe numerical "
                    "arithmetic limits."
                )

    elif method == AggregationMethod.COUNT:

        value = Decimal(
            len(contributing)
        )

        comparison_key = canonical_decimal_key(
            value
        )

        details = (
            "Count of present valid source occurrences."
        )

    elif method == AggregationMethod.CONSISTENT_VALUE:

        if not contributing:

            status = AggregateSideStatus.MISSING_VALUE

            details = (
                "No valid document-level value supplied."
            )

        elif conflicting_value:

            status = (
                AggregateSideStatus.INCONSISTENT_VALUE
            )

            details = (
                "Repeated original document-level "
                "values are inconsistent."
            )

        else:

            value = consistent_value

            comparison_key = consistent_key

            details = (
                "All supplied document-level values "
                "are exactly consistent."
            )

    audit = AggregateSideAudit(
        role=role,

        method=method,

        status=status,

        value=value,

        comparison_key=comparison_key,

        examined_rows=tuple(examined),

        contributing_rows=tuple(contributing),

        missing_rows=tuple(missing),

        invalid_rows=tuple(invalid),

        details=details,
    )

    verify_side_audit_coverage(
        audit,
        group.excel_rows,
    )

    return audit


# ==========================================================
# 17. AGGREGATE TOLERANCE POLICY
# ==========================================================

def get_effective_aggregate_tolerance(
    rule: FieldComparisonRule,
) -> Decimal:
    """
    SUM uses the configured numeric tolerance.

    Numeric CONSISTENT_VALUE may use tolerance when
    comparing the final old and new document values.

    Repeated values within each workbook must still
    agree exactly.

    COUNT always uses zero tolerance because its
    result represents a discrete occurrence count.
    """

    if rule.aggregation_method == AggregationMethod.COUNT:

        return DEFAULT_ZERO

    if rule.comparison_type != ValueComparisonType.NUMERIC:

        return DEFAULT_ZERO

    return rule.numeric_tolerance


# ==========================================================
# 18. COMPARE OLD AND NEW AGGREGATE VALUES
# ==========================================================

def compare_aggregate_sides(
    old_column: ColumnDefinition,
    new_column: ColumnDefinition,
    rule: FieldComparisonRule,
    old_audit: AggregateSideAudit,
    new_audit: AggregateSideAudit,
) -> AggregateResult:

    if old_audit.role != WorkbookRole.OLD:

        raise AggregationIntegrityError(
            "Old aggregate audit has incorrect role."
        )

    if new_audit.role != WorkbookRole.NEW:

        raise AggregationIntegrityError(
            "New aggregate audit has incorrect role."
        )

    method = rule.aggregation_method

    if (
        old_audit.method != method
        or new_audit.method != method
    ):

        raise AggregationIntegrityError(
            "Aggregate audit methods are inconsistent."
        )

    difference = None

    if not old_audit.is_valid or not new_audit.is_valid:

        status = FieldStatus.NOT_COMPARABLE

        details = (
            f"Old aggregate: {old_audit.status.value}; "
            f"New aggregate: {new_audit.status.value}. "
            "A complete comparison cannot be certified."
        )

    elif (
        old_audit.comparison_key[0] == "numeric"
        and new_audit.comparison_key[0] == "numeric"
    ):

        try:

            difference = exact_decimal_difference(
                old_audit.value,
                new_audit.value,
            )

            tolerance = get_effective_aggregate_tolerance(
                rule
            )

            validate_decimal_value(tolerance)

        except (
            AggregateArithmeticError,
            AggregateValueError,
        ):

            status = FieldStatus.NOT_COMPARABLE

            difference = None

            details = (
                "Exact aggregate difference exceeds "
                "safe numerical arithmetic limits."
            )

        else:

            if difference.is_zero():

                status = FieldStatus.MATCHED

                details = (
                    "Exact aggregate numerical values match."
                )

            elif difference.copy_abs() <= tolerance:

                status = FieldStatus.WITHIN_TOLERANCE

                details = (
                    "Aggregate difference is within the "
                    "explicitly configured numeric tolerance."
                )

            else:

                status = FieldStatus.MISMATCHED

                details = (
                    "Aggregate numerical values differ."
                )

    elif (
        old_audit.comparison_key
        == new_audit.comparison_key
    ):

        status = FieldStatus.MATCHED

        details = (
            "Consistent typed document-level values match."
        )

    else:

        status = FieldStatus.MISMATCHED

        details = (
            "Consistent typed document-level values differ."
        )

    return AggregateResult(
        old_column=old_column,

        new_column=new_column,

        method=method,

        old_value=old_audit.value,

        new_value=new_audit.value,

        status=status,

        difference=difference,

        old_contributing_records=(
            old_audit.contributing_count
        ),

        new_contributing_records=(
            new_audit.contributing_count
        ),

        details=details,
    )


# ==========================================================
# 19. AUTHORIZE ORIGINAL ITEM MATCHING RESULTS
# ==========================================================

def authorize_aggregation_inputs(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
    matching_result: ItemMatchingResult | None = None,
    plan: ColumnMappingPlan | None = None,
    require_all_mappings: bool = False,
) -> ItemMatchingResult:
    """
    Obtain original matching results and freshly
    authorize the mapping and grouping.

    A supplied matching result must belong to the
    current original workbook objects and configuration.
    """

    if type(require_all_mappings) is not bool:

        raise AggregationError(
            "Mapping completeness flag must be Boolean."
        )

    if not isinstance(old_data, WorkbookData):

        raise AggregationError(
            "Invalid old original workbook."
        )

    if not isinstance(new_data, WorkbookData):

        raise AggregationError(
            "Invalid new original workbook."
        )

    if not isinstance(mapping_data, MappingData):

        raise AggregationError(
            "Invalid original mapping workbook."
        )

    if not isinstance(config, ComparisonConfig):

        raise AggregationError(
            "Invalid aggregation comparison configuration."
        )

    if matching_result is None:

        return match_selected_transactions(
            old_data=old_data,
            new_data=new_data,
            mapping_data=mapping_data,
            config=config,
            plan=plan,
            require_all_mappings=require_all_mappings,
        )

    if not isinstance(
        matching_result,
        ItemMatchingResult,
    ):

        raise AggregationError(
            "Invalid supplied item matching result."
        )

    if matching_result.config != config:

        raise AggregationError(
            "Supplied matching configuration is stale."
        )

    if (
        matching_result.grouping.old_result.workbook
        is not old_data
        or
        matching_result.grouping.new_result.workbook
        is not new_data
    ):

        raise AggregationError(
            "Supplied matching result belongs to "
            "different original workbook objects."
        )

    authorized_plan = authorize_mapping_plan(
        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,
        config=config,
        plan=matching_result.mapping_plan,
        require_all_mappings=require_all_mappings,
    )

    if plan is not None:

        if plan != authorized_plan:

            raise AggregationError(
                "Supplied aggregate mapping plan is stale."
            )

    authorize_record_grouping(
        old_data=old_data,
        new_data=new_data,
        config=config,
        grouping=matching_result.grouping,
    )

    verify_complete_matching_coverage(
        matching_result
    )

    return matching_result


# ==========================================================
# 20. PUBLIC AGGREGATION ENGINE ENTRY POINT
# ==========================================================

def build_aggregation_result(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
    matching_result: ItemMatchingResult | None = None,
    plan: ColumnMappingPlan | None = None,
    require_all_mappings: bool = False,
) -> AggregationEngineResult:
    """
    Build configured aggregate results from original
    selected voucher records.

    The original ItemMatchingResult is preserved.

    Sheet Comparison:
        No aggregate value calculations.

    Voucher Comparison:
        Calculate only authorized configured aggregates
        for the selected transaction.
    """

    matching = authorize_aggregation_inputs(
        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,
        config=config,
        matching_result=matching_result,
        plan=plan,
        require_all_mappings=require_all_mappings,
    )

    authorized_plan = matching.mapping_plan

    rules = get_configured_aggregation_rules(
        authorized_plan,
        config,
    )

    # Sheet Comparison and Voucher Comparison without
    # configured aggregation rules do not perform any
    # aggregate numerical calculations.

    if not rules:

        result = AggregationEngineResult(
            item_matching_result=matching,

            transactions=matching.transactions,

            transaction_audits=tuple(
                TransactionAggregationAudit(
                    identity=transaction.identity,
                    fields=(),
                )

                for transaction in matching.transactions
            ),
        )

        verify_aggregation_coverage(
            result
        )

        return result

    selected_pairs = select_transaction_pairs(
        matching.grouping,
        config,
    )

    mapping_index = {
        (
            mapping.old_column.excel_column,
            mapping.new_column.excel_column,
        ): mapping

        for mapping in authorized_plan.mappings

        if mapping.is_resolved
    }

    transactions = []

    transaction_audits = []

    for pair, original_transaction in zip(
        selected_pairs,
        matching.transactions,
        strict=True,
    ):

        if pair.identity != original_transaction.identity:

            raise AggregationIntegrityError(
                "Aggregate transaction scope differs "
                "from original item matching scope."
            )

        aggregates = []

        field_audits = []

        for rule in rules:

            key = (
                rule.column_pair.old_excel_column,
                rule.column_pair.new_excel_column,
            )

            mapping = mapping_index.get(key)

            if mapping is None:

                raise AggregationIntegrityError(
                    "Aggregate rule has no authorized mapping."
                )

            old_audit = calculate_aggregate_side(
                old_data,
                pair.old_group,
                rule,
            )

            new_audit = calculate_aggregate_side(
                new_data,
                pair.new_group,
                rule,
            )

            aggregate = compare_aggregate_sides(
                old_column=mapping.old_column,
                new_column=mapping.new_column,
                rule=rule,
                old_audit=old_audit,
                new_audit=new_audit,
            )

            aggregates.append(
                aggregate
            )

            field_audits.append(
                AggregateFieldAudit(
                    identity=pair.identity,

                    old_column=mapping.old_column,

                    new_column=mapping.new_column,

                    method=rule.aggregation_method,

                    old_audit=old_audit,

                    new_audit=new_audit,

                    result=aggregate,
                )
            )

        # Preserve all original matching results.
        # Only attach configured aggregate comparisons.

        transaction = replace(
            original_transaction,
            aggregates=tuple(aggregates),
        )

        transactions.append(
            transaction
        )

        transaction_audits.append(
            TransactionAggregationAudit(
                identity=pair.identity,
                fields=tuple(field_audits),
            )
        )

    result = AggregationEngineResult(
        item_matching_result=matching,

        transactions=tuple(transactions),

        transaction_audits=tuple(transaction_audits),
    )

    verify_aggregation_coverage(
        result
    )

    return result


# ==========================================================
# 21. COMPLETE AGGREGATION COVERAGE VERIFICATION
# ==========================================================

def verify_aggregation_coverage(
    result: AggregationEngineResult,
) -> None:
    """
    Verify:
        - Original matching results remain unchanged.
        - Transaction scope remains unchanged.
        - Every configured aggregate is represented.
        - No unauthorized aggregates exist.
        - Every selected source row is examined.
        - No source row is reused within one field.
        - Aggregate contributor counts are consistent.

    This is structural verification, not independent
    financial certification. Phase 11 will independently
    reconstruct and verify comparison results.
    """

    if not isinstance(
        result,
        AggregationEngineResult,
    ):

        raise AggregationIntegrityError(
            "Invalid complete aggregation result."
        )

    matching = result.item_matching_result

    verify_complete_matching_coverage(
        matching
    )

    rules = get_configured_aggregation_rules(
        matching.mapping_plan,
        matching.config,
    )

    selected_pairs = select_transaction_pairs(
        matching.grouping,
        matching.config,
    )

    if not (
        len(result.transactions)
        == len(matching.transactions)
        == len(result.transaction_audits)
        == len(selected_pairs)
    ):

        raise AggregationIntegrityError(
            "Aggregation transaction coverage is incomplete."
        )

    mapping_index = {
        (
            mapping.old_column.excel_column,
            mapping.new_column.excel_column,
        ): mapping

        for mapping in matching.mapping_plan.mappings

        if mapping.is_resolved
    }

    expected_keys = tuple(
        (
            rule.column_pair.old_excel_column,
            rule.column_pair.new_excel_column,
            rule.aggregation_method,
        )

        for rule in rules
    )

    for pair, original, transaction, audit in zip(
        selected_pairs,
        matching.transactions,
        result.transactions,
        result.transaction_audits,
        strict=True,
    ):

        if not (
            pair.identity
            == original.identity
            == transaction.identity
            == audit.identity
        ):

            raise AggregationIntegrityError(
                "Aggregation transaction identity is inconsistent."
            )

        if original.aggregates:

            raise AggregationIntegrityError(
                "Original Item Matcher result contains aggregates."
            )

        if (
            transaction.record_matches
            is not original.record_matches
        ):

            raise AggregationIntegrityError(
                "Aggregation modified original item matching results."
            )

        if transaction.findings != original.findings:

            raise AggregationIntegrityError(
                "Aggregation modified original matching findings."
            )

        actual_keys = tuple(
            (
                aggregate.old_column.excel_column,
                aggregate.new_column.excel_column,
                aggregate.method,
            )

            for aggregate in transaction.aggregates
        )

        if actual_keys != expected_keys:

            raise AggregationIntegrityError(
                "Aggregate field coverage or ordering "
                "is inconsistent with authorized rules."
            )

        if len(audit.fields) != len(rules):

            raise AggregationIntegrityError(
                "Aggregate field audit coverage is incomplete."
            )

        old_rows = (
            pair.old_group.excel_rows

            if pair.old_group is not None

            else ()
        )

        new_rows = (
            pair.new_group.excel_rows

            if pair.new_group is not None

            else ()
        )

        for rule, aggregate, field_audit in zip(
            rules,
            transaction.aggregates,
            audit.fields,
            strict=True,
        ):

            mapping_key = (
                rule.column_pair.old_excel_column,
                rule.column_pair.new_excel_column,
            )

            mapping = mapping_index[
                mapping_key
            ]

            if (
                aggregate.old_column != mapping.old_column
                or aggregate.new_column != mapping.new_column
            ):

                raise AggregationIntegrityError(
                    "Aggregate columns differ from "
                    "authorized mapped columns."
                )

            if (
                field_audit.identity != pair.identity
                or field_audit.old_column != aggregate.old_column
                or field_audit.new_column != aggregate.new_column
                or field_audit.method != rule.aggregation_method
                or field_audit.result is not aggregate
            ):

                raise AggregationIntegrityError(
                    "Aggregate field audit is inconsistent."
                )

            old_audit = field_audit.old_audit

            new_audit = field_audit.new_audit

            if (
                old_audit.role != WorkbookRole.OLD
                or new_audit.role != WorkbookRole.NEW
            ):

                raise AggregationIntegrityError(
                    "Aggregate audit workbook roles differ."
                )

            if (
                old_audit.method != rule.aggregation_method
                or new_audit.method != rule.aggregation_method
            ):

                raise AggregationIntegrityError(
                    "Aggregate audit methods differ."
                )

            verify_side_audit_coverage(
                old_audit,
                old_rows,
            )

            verify_side_audit_coverage(
                new_audit,
                new_rows,
            )

            if (
                aggregate.old_contributing_records
                != old_audit.contributing_count
                or aggregate.new_contributing_records
                != new_audit.contributing_count
            ):

                raise AggregationIntegrityError(
                    "Aggregate contributor counts differ "
                    "from original row audits."
                )

            if (
                aggregate.old_value != old_audit.value
                or aggregate.new_value != new_audit.value
            ):

                raise AggregationIntegrityError(
                    "Aggregate values differ from side audits."
                )

            # Recheck the final comparison decision
            # using the recorded side audit values.

            expected_aggregate = compare_aggregate_sides(
                old_column=mapping.old_column,
                new_column=mapping.new_column,
                rule=rule,
                old_audit=old_audit,
                new_audit=new_audit,
            )

            if aggregate != expected_aggregate:

                raise AggregationIntegrityError(
                    "Aggregate comparison decision is inconsistent."
                )

    if result.config.is_sheet_comparison:

        if result.aggregate_count != 0:

            raise AggregationIntegrityError(
                "Sheet Comparison performed aggregation."
            )

    if (
        matching.old_accounted_records
        != matching.grouping.old_result.original_record_count
        or
        matching.new_accounted_records
        != matching.grouping.new_result.original_record_count
    ):

        raise AggregationIntegrityError(
            "Original workbook coverage is incomplete."
        )


# ==========================================================
# 22. COMPLETE AGGREGATION SUMMARY
# ==========================================================

def get_aggregation_summary(
    result: AggregationEngineResult,
) -> dict[str, object]:

    if not isinstance(
        result,
        AggregationEngineResult,
    ):

        raise AggregationError(
            "Invalid complete aggregation result."
        )

    matching = result.item_matching_result

    return {
        "aggregation_engine_version":
            AGGREGATION_ENGINE_VERSION,

        "comparison_mode":
            result.config.mode.value,

        "aggregation_enabled":
            result.aggregation_enabled,

        "aggregation_performed":
            result.aggregation_performed,

        "transactions":
            result.transaction_count,

        "aggregate_fields":
            result.aggregate_count,

        "matched_aggregates":
            result.matched_count,

        "mismatched_aggregates":
            result.mismatched_count,

        "within_tolerance_aggregates":
            result.within_tolerance_count,

        "not_comparable_aggregates":
            result.not_comparable_count,

        "matched_items":
            matching.matched_count,

        "mismatched_items":
            matching.mismatched_count,

        "within_tolerance_items":
            matching.within_tolerance_count,

        "not_comparable_items":
            matching.not_comparable_count,

        "missing_items":
            matching.missing_count,

        "extra_items":
            matching.extra_count,

        "ambiguous_items":
            matching.ambiguous_count,

        "unresolved_mappings":
            result.mapping_plan.unresolved_count,

        "old_compared_records":
            matching.old_compared_records,

        "new_compared_records":
            matching.new_compared_records,

        "old_unselected_records":
            matching.old_unselected_records,

        "new_unselected_records":
            matching.new_unselected_records,

        "old_unassigned_records":
            len(matching.old_unassigned_records),

        "new_unassigned_records":
            len(matching.new_unassigned_records),

        "old_accounted_records":
            matching.old_accounted_records,

        "new_accounted_records":
            matching.new_accounted_records,
    }


# ==========================================================
# 23. AGGREGATE RESULT PREVIEW
# ==========================================================

def get_aggregate_preview(
    result: AggregationEngineResult,
    differences_only: bool = False,
) -> tuple[dict[str, object], ...]:
    """
    Preserve exact numerical values as Decimal objects.

    Display formatting and Excel export representation
    are handled by later components.
    """

    if not isinstance(
        result,
        AggregationEngineResult,
    ):

        raise AggregationError(
            "Invalid complete aggregation result."
        )

    if type(differences_only) is not bool:

        raise AggregationError(
            "Differences-only flag must be Boolean."
        )

    preview = []

    for transaction in result.transactions:

        for aggregate in transaction.aggregates:

            if (
                differences_only
                and aggregate.status == FieldStatus.MATCHED
            ):

                continue

            preview.append(
                {
                    "Transaction Identity":
                        transaction.identity,

                    "Old Field":
                        aggregate.old_column.name,

                    "New Field":
                        aggregate.new_column.name,

                    "Old Excel Column":
                        aggregate.old_column.excel_column,

                    "New Excel Column":
                        aggregate.new_column.excel_column,

                    "Aggregation Method":
                        aggregate.method.value,

                    "Old Value":
                        aggregate.old_value,

                    "New Value":
                        aggregate.new_value,

                    "Difference":
                        aggregate.difference,

                    "Status":
                        aggregate.status.value,

                    "Old Contributing Records":
                        aggregate.old_contributing_records,

                    "New Contributing Records":
                        aggregate.new_contributing_records,

                    "Details":
                        aggregate.details,
                }
            )

    return tuple(preview)


# ==========================================================
# 24. AGGREGATE INPUT AUDIT PREVIEW
# ==========================================================

def get_aggregate_audit_preview(
    result: AggregationEngineResult,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        result,
        AggregationEngineResult,
    ):

        raise AggregationError(
            "Invalid complete aggregation result."
        )

    preview = []

    for transaction in result.transaction_audits:

        for field in transaction.fields:

            for audit, column in (
                (
                    field.old_audit,
                    field.old_column,
                ),
                (
                    field.new_audit,
                    field.new_column,
                ),
            ):

                preview.append(
                    {
                        "Transaction Identity":
                            transaction.identity,

                        "Workbook Role":
                            audit.role.value,

                        "Field":
                            column.name,

                        "Excel Column":
                            column.excel_column,

                        "Aggregation Method":
                            audit.method.value,

                        "Status":
                            audit.status.value,

                        "Certified Value":
                            audit.value,

                        "Examined Records":
                            audit.examined_count,

                        "Contributing Records":
                            audit.contributing_count,

                        "Missing Records":
                            audit.missing_count,

                        "Invalid Records":
                            audit.invalid_count,

                        "Examined Excel Rows":
                            audit.examined_rows,

                        "Contributing Excel Rows":
                            audit.contributing_rows,

                        "Missing Excel Rows":
                            audit.missing_rows,

                        "Invalid Excel Rows":
                            audit.invalid_rows,

                        "Details":
                            audit.details,
                    }
                )

    return tuple(preview)


# ==========================================================
# 25. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "AGGREGATION_ENGINE_VERSION",
    "MAX_NUMERIC_TEXT_LENGTH",
    "MAX_DECIMAL_DIGITS",
    "MAX_ABSOLUTE_EXPONENT",
    "MAX_ARITHMETIC_PRECISION",
    "AggregationError",
    "AggregationIntegrityError",
    "AggregateValueError",
    "AggregateArithmeticError",
    "AggregateSideStatus",
    "AggregateSideAudit",
    "AggregateFieldAudit",
    "TransactionAggregationAudit",
    "AggregationEngineResult",
    "validate_decimal_value",
    "extract_numeric_value",
    "calculate_required_precision",
    "exact_decimal_sum",
    "exact_decimal_difference",
    "canonical_decimal_key",
    "get_configured_aggregation_rules",
    "calculate_aggregate_side",
    "compare_aggregate_sides",
    "verify_side_audit_coverage",
    "authorize_aggregation_inputs",
    "build_aggregation_result",
    "verify_aggregation_coverage",
    "get_aggregation_summary",
    "get_aggregate_preview",
    "get_aggregate_audit_preview",
]
