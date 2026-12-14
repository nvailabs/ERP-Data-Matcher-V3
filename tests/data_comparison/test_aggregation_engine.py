
"""
Permanent automated tests for the Data Comparison Aggregation Engine.

Version: 1.0.0

Coverage:
    - Voucher-only configurable aggregation.
    - Sheet Comparison aggregation exclusion.
    - Precision-safe SUM and difference calculations.
    - COUNT occurrence policy.
    - CONSISTENT_VALUE document-level policy.
    - Missing-versus-zero distinctions.
    - Protected formulas and Excel errors.
    - Numerical safety limits.
    - Original XML numerical precision.
    - Decimal context isolation.
    - Mapping authorization.
    - Authoritative inheritance configuration.
    - Independent item matching and aggregate results.
    - Complete original source row coverage.
    - Structural audit integrity.
    - Original workbook protection.
    - Permanent 20,000-original-record workload.

All fixtures use synthetic in-memory workbooks.
No confidential ERP data is required.
"""

from dataclasses import replace
from decimal import (
    Decimal,
    localcontext,
    getcontext,
    ROUND_DOWN,
    ROUND_UP,
    Inexact,
    Rounded,
)
from io import BytesIO
from itertools import permutations
from time import perf_counter
from types import SimpleNamespace

import pytest

from openpyxl import Workbook

import core.data_comparison.aggregation_engine as engine

from core.data_comparison.models import (
    DataComparisonError,
    CellData,
    CellKind,
    ColumnPair,
    ColumnMappingPlan,
    ComparisonConfig,
    ComparisonMode,
    ValueComparisonType,
    FieldComparisonRule,
    AggregationMethod,
    AggregateResult,
    FieldStatus,
    WorkbookRole,
    TransactionComparison,
)

from core.data_comparison.excel_reader import (
    read_old_workbook,
    read_new_workbook,
    read_mapping_workbook,
    calculate_fingerprint,
)

from core.data_comparison.column_mapper import (
    build_column_mapping_plan,
)

from core.data_comparison.item_matcher import (
    match_selected_transactions,
)

from core.data_comparison.aggregation_engine import (
    AGGREGATION_ENGINE_VERSION,
    AggregationError,
    AggregationIntegrityError,
    AggregateValueError,
    AggregateArithmeticError,
    AggregateSideStatus,
    AggregateSideAudit,
    AggregateFieldAudit,
    TransactionAggregationAudit,
    AggregationEngineResult,
    validate_decimal_value,
    extract_numeric_value,
    calculate_required_precision,
    exact_decimal_sum,
    exact_decimal_difference,
    canonical_decimal_key,
    get_configured_aggregation_rules,
    calculate_aggregate_side,
    compare_aggregate_sides,
    verify_side_audit_coverage,
    authorize_aggregation_inputs,
    build_aggregation_result,
    verify_aggregation_coverage,
    get_aggregation_summary,
    get_aggregate_preview,
    get_aggregate_audit_preview,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

D = Decimal

ZERO = D("0")

SUM = AggregationMethod.SUM

COUNT = AggregationMethod.COUNT

CONSISTENT = AggregationMethod.CONSISTENT_VALUE

NONE = AggregationMethod.NONE

EXACT = ValueComparisonType.EXACT

NUMERIC = ValueComparisonType.NUMERIC

TEXT = ValueComparisonType.TEXT

BOOLEAN = ValueComparisonType.BOOLEAN

MATCHED = FieldStatus.MATCHED

MISMATCHED = FieldStatus.MISMATCHED

WITHIN_TOLERANCE = FieldStatus.WITHIN_TOLERANCE

NOT_COMPARABLE = FieldStatus.NOT_COMPARABLE

VALID = AggregateSideStatus.VALID

ABSENT = AggregateSideStatus.ABSENT_TRANSACTION

MISSING = AggregateSideStatus.MISSING_VALUE

INVALID = AggregateSideStatus.INVALID_VALUE

INCONSISTENT = AggregateSideStatus.INCONSISTENT_VALUE

ARITHMETIC_ERROR = AggregateSideStatus.ARITHMETIC_ERROR

HEADERS = [
    "ID",
    "Item",
    "Value",
    "Remarks",
]


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def make_workbook(rows, sheet_name="Data"):
    """Create a synthetic workbook entirely in memory."""

    workbook = Workbook()

    worksheet = workbook.active

    worksheet.title = sheet_name

    stream = BytesIO()

    try:

        for row in rows:
            worksheet.append(row)

        workbook.save(stream)

        return stream.getvalue()

    finally:

        workbook.close()
        stream.close()


def identity(value):

    return (("text", value),)


def make_mapping(rows):

    return read_mapping_workbook(
        make_workbook(
            [
                ["Old", "New"],
                *rows,
            ]
        ),
        "mapping.xlsx",
        "Data",
    )


def make_rows(values):

    return [
        [
            "PO-1",
            f"ITEM-{index}",
            value,
            f"Synthetic row {index}",
        ]

        for index, value in enumerate(values)
    ]


def make_case(
    old_values,
    new_values,
    *,
    method=SUM,
    comparison_type=NUMERIC,
    tolerance=ZERO,
    mode=ComparisonMode.VOUCHER,
    selected="PO-1",
    old_rows=None,
    new_rows=None,
    mapping_rows=None,
    inherit_old=False,
    inherit_new=False,
    execute=True,
):

    if old_rows is None:

        old_rows = make_rows(old_values)

    if new_rows is None:

        new_rows = make_rows(new_values)

    if mapping_rows is None:

        mapping_rows = [
            ["Value", "Value"],
        ]

    old_content = make_workbook(
        [
            HEADERS,
            *old_rows,
        ]
    )

    new_content = make_workbook(
        [
            HEADERS,
            *new_rows,
        ]
    )

    mapping_content = make_workbook(
        [
            ["Old", "New"],
            *mapping_rows,
        ]
    )

    old_data = read_old_workbook(
        old_content,
        "old.xlsx",
        "Data",
    )

    new_data = read_new_workbook(
        new_content,
        "new.xlsx",
        "Data",
    )

    mapping_data = read_mapping_workbook(
        mapping_content,
        "mapping.xlsx",
        "Data",
    )

    config = ComparisonConfig(
        mode=mode,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        selected_identity=(
            identity(selected)

            if mode == ComparisonMode.VOUCHER

            else None
        ),

        field_rules=(
            FieldComparisonRule(
                column_pair=ColumnPair(
                    3,
                    3,
                    comparison_type,
                ),

                numeric_tolerance=tolerance,

                aggregation_method=method,
            ),
        ),

        inherit_old_parent_id=inherit_old,

        inherit_new_parent_id=inherit_new,
    )

    result = None

    if execute:

        result = build_aggregation_result(
            old_data,
            new_data,
            mapping_data,
            config,
        )

    return SimpleNamespace(
        old_content=old_content,
        new_content=new_content,
        mapping_content=mapping_content,

        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,

        config=config,
        result=result,
    )


def execute_case(case, **changes):

    arguments = {
        "old_data": case.old_data,
        "new_data": case.new_data,
        "mapping_data": case.mapping_data,
        "config": case.config,
    }

    arguments.update(changes)

    return build_aggregation_result(
        **arguments
    )


def get_aggregate(result, field_name=None):

    if field_name is None:

        assert len(result.aggregates) == 1

        return result.aggregates[0]

    return next(
        aggregate

        for aggregate in result.aggregates

        if aggregate.old_column.name == field_name
    )


def get_field_audit(result, field_name=None):

    fields = tuple(
        field

        for transaction in result.transaction_audits

        for field in transaction.fields
    )

    if field_name is None:

        assert len(fields) == 1

        return fields[0]

    return next(
        field

        for field in fields

        if field.old_column.name == field_name
    )


def get_side_audit(result, role, field_name=None):

    field = get_field_audit(
        result,
        field_name,
    )

    if role == WorkbookRole.OLD:

        return field.old_audit

    if role == WorkbookRole.NEW:

        return field.new_audit

    raise AssertionError("Unexpected test workbook role.")


def replace_original_cell(
    workbook,
    excel_row,
    excel_column,
    replacement_cell,
):
    """Create a separate synthetic immutable workbook model."""

    column_index = workbook.get_column_index(
        excel_column
    )

    records = []

    found = False

    for record in workbook.records:

        if record.excel_row == excel_row:

            cells = list(record.cells)

            cells[column_index] = replacement_cell

            record = replace(
                record,
                cells=tuple(cells),
            )

            found = True

        records.append(record)

    assert found

    return replace(
        workbook,
        records=tuple(records),
    )


def assert_complete_side_coverage(audit):

    examined = set(audit.examined_rows)

    contributing = set(audit.contributing_rows)

    missing = set(audit.missing_rows)

    invalid = set(audit.invalid_rows)

    assert len(examined) == audit.examined_count

    assert len(contributing) == audit.contributing_count

    assert len(missing) == audit.missing_count

    assert len(invalid) == audit.invalid_count

    assert contributing.isdisjoint(missing)

    assert contributing.isdisjoint(invalid)

    assert missing.isdisjoint(invalid)

    assert (
        contributing | missing | invalid
    ) == examined

    assert verify_side_audit_coverage(
        audit,
        audit.examined_rows,
    ) is None


def assert_complete_coverage(
    result,
    old_count,
    new_count,
):

    matching = result.item_matching_result

    assert matching.old_accounted_records == old_count

    assert matching.new_accounted_records == new_count

    for transaction in result.transaction_audits:

        for field in transaction.fields:

            assert_complete_side_coverage(
                field.old_audit
            )

            assert_complete_side_coverage(
                field.new_audit
            )

    assert verify_aggregation_coverage(
        result
    ) is None


# ==========================================================
# 3. SHARED SYNTHETIC ERP INTEGRATION FIXTURE
# ==========================================================

@pytest.fixture(scope="module")
def sample():

    old_content = make_workbook(
        [
            [
                "po_no",
                "item_code",
                "qty",
                "amount",
                "document_total",
                "remarks",
            ],

            ["00110", "A", 10, 1000, 3500, "Old A1"],
            ["00110", "A", 10, 1000, 3500, "Old A2"],
            ["00110", "B", 20, 1000, 3500, "Old B"],
            ["00110", "C", 5, 500, 3500, "Old C"],
            ["00110", "D", 0, 0, 3500, "Missing D"],

            ["00111", "X", 100, 99999, 99999, "Other"],

            [None, "ORPHAN", 500, 77777, 77777, "Orphan"],
        ]
    )

    new_content = make_workbook(
        [
            [
                "Quantity",
                "Item Code",
                "Purchase Order ID",
                "Grand Total",
                "Item Amount",
                "Description",
            ],

            [7, "C", "00110", 3700, 700, "Updated C"],
            [10, "A", None, None, 1000, "New A1"],
            [0, "E", None, None, 0, "Extra E"],
            [10, "A", None, None, 1000, "New A2"],
            [20, "B", None, None, 1000, "New B"],

            [200, "X", "00111", 88888, 88888, "Other"],

            [None, None, None, None, None, None],

            [600, "ORPHAN", None, 66666, 66666, "Orphan"],
        ]
    )

    mapping_content = make_workbook(
        [
            ["Old", "New"],
            ["qty", "Quantity"],
            ["amount", "Item Amount"],
            ["document_total", "Grand Total"],
        ]
    )

    old_data = read_old_workbook(
        old_content,
        "old.xlsx",
        "Data",
    )

    new_data = read_new_workbook(
        new_content,
        "new.xlsx",
        "Data",
    )

    mapping_data = read_mapping_workbook(
        mapping_content,
        "mapping.xlsx",
        "Data",
    )

    config = ComparisonConfig(
        mode=ComparisonMode.VOUCHER,

        primary_key=ColumnPair(1, 3),

        item_key=ColumnPair(2, 2),

        selected_identity=identity("00110"),

        inherit_new_parent_id=True,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 1, NUMERIC),
                aggregation_method=SUM,
            ),

            FieldComparisonRule(
                ColumnPair(4, 5, NUMERIC),
                aggregation_method=SUM,
            ),

            FieldComparisonRule(
                ColumnPair(5, 4, NUMERIC),
                aggregation_method=CONSISTENT,
            ),
        ),
    )

    plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    matching = match_selected_transactions(
        old_data,
        new_data,
        mapping_data,
        config,
        plan=plan,
    )

    result = build_aggregation_result(
        old_data,
        new_data,
        mapping_data,
        config,
        matching_result=matching,
        plan=plan,
    )

    sheet_config = replace(
        config,
        mode=ComparisonMode.SHEET,
        selected_identity=None,
    )

    return SimpleNamespace(
        old_content=old_content,
        new_content=new_content,
        mapping_content=mapping_content,

        old_hash=calculate_fingerprint(old_content),
        new_hash=calculate_fingerprint(new_content),
        mapping_hash=calculate_fingerprint(mapping_content),

        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,

        config=config,
        sheet_config=sheet_config,

        plan=plan,
        matching=matching,
        result=result,
    )


def execute_sample(sample, **changes):

    arguments = {
        "old_data": sample.old_data,
        "new_data": sample.new_data,
        "mapping_data": sample.mapping_data,
        "config": sample.config,
        "matching_result": sample.matching,
        "plan": sample.plan,
    }

    arguments.update(changes)

    return build_aggregation_result(
        **arguments
    )


# ==========================================================
# 4. MODULE AND RESULT VALIDATION
# ==========================================================

def test_aggregation_engine_version():

    assert AGGREGATION_ENGINE_VERSION == "1.0.0"


def test_result_model_type(sample):

    assert isinstance(
        sample.result,
        AggregationEngineResult,
    )


def test_original_matching_result_retained(sample):

    assert sample.result.item_matching_result is sample.matching


def test_original_comparison_configuration_retained(sample):

    assert sample.result.config == sample.config


def test_authorized_mapping_plan_retained(sample):

    assert sample.result.mapping_plan == sample.plan


def test_existing_aggregate_model_used(sample):

    assert all(
        isinstance(aggregate, AggregateResult)

        for aggregate in sample.result.aggregates
    )


def test_existing_transaction_model_used(sample):

    assert all(
        isinstance(transaction, TransactionComparison)

        for transaction in sample.result.transactions
    )


def test_transaction_audit_models(sample):

    assert isinstance(
        sample.result.transaction_audits[0],
        TransactionAggregationAudit,
    )

    assert all(
        isinstance(field, AggregateFieldAudit)

        for field in sample.result.transaction_audits[0].fields
    )


@pytest.mark.parametrize(
    "status,expected",
    [
        (MATCHED, 0),
        (MISMATCHED, 3),
        (WITHIN_TOLERANCE, 0),
        (NOT_COMPARABLE, 0),
    ],
)
def test_aggregate_status_counts(sample, status, expected):

    assert sample.result.count_by_status(
        status
    ) == expected


@pytest.mark.parametrize(
    "status",
    [
        None,
        "Matched",
        "Mismatched",
        0,
        True,
        [],
    ],
)
def test_invalid_aggregate_status_rejected(sample, status):

    with pytest.raises(AggregationError):

        sample.result.count_by_status(status)


# ==========================================================
# 5. MAIN VOUCHER AGGREGATION RESULTS
# ==========================================================

@pytest.mark.parametrize(
    "field_name,old_value,new_value,difference,method",
    [
        ("qty", "45", "47", "2", SUM),
        ("amount", "3500", "3700", "200", SUM),
        (
            "document_total",
            "3500",
            "3700",
            "200",
            CONSISTENT,
        ),
    ],
)
def test_main_voucher_aggregate_values(
    sample,
    field_name,
    old_value,
    new_value,
    difference,
    method,
):

    aggregate = get_aggregate(
        sample.result,
        field_name,
    )

    assert aggregate.old_value == D(old_value)

    assert aggregate.new_value == D(new_value)

    assert aggregate.difference == D(difference)

    assert aggregate.method == method

    assert aggregate.status == MISMATCHED


def test_only_selected_voucher_aggregated(sample):

    assert sample.result.transaction_count == 1

    assert sample.result.transactions[0].identity == (
        identity("00110")
    )

    assert sample.result.aggregate_count == 3


def test_main_voucher_complete_original_coverage(sample):

    assert_complete_coverage(
        sample.result,
        7,
        8,
    )


@pytest.mark.parametrize(
    "field_name",
    [
        "qty",
        "amount",
        "document_total",
    ],
)
def test_main_voucher_every_source_row_examined(
    sample,
    field_name,
):

    audit = get_field_audit(
        sample.result,
        field_name,
    )

    assert audit.old_audit.examined_rows == (
        2, 3, 4, 5, 6
    )

    assert audit.new_audit.examined_rows == (
        2, 3, 4, 5, 6
    )


def test_document_total_blank_continuation_audit(sample):

    audit = get_field_audit(
        sample.result,
        "document_total",
    )

    assert audit.old_audit.contributing_count == 5

    assert audit.new_audit.contributing_rows == (2,)

    assert audit.new_audit.missing_rows == (
        3, 4, 5, 6
    )


def test_dynamic_mapped_column_positions(sample):

    aggregate = get_aggregate(
        sample.result,
        "amount",
    )

    assert aggregate.old_column.excel_column == 4

    assert aggregate.new_column.excel_column == 5


# ==========================================================
# 6. SHEET COMPARISON AGGREGATION EXCLUSION
# ==========================================================

def test_sheet_comparison_never_calculates_aggregates(
    sample,
    monkeypatch,
):

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Sheet Comparison attempted aggregate calculation."
        )

    monkeypatch.setattr(
        engine,
        "calculate_aggregate_side",
        forbidden,
    )

    result = execute_sample(
        sample,
        config=sample.sheet_config,
        matching_result=None,
        plan=None,
    )

    assert result.aggregate_count == 0

    assert not result.aggregation_enabled

    assert not result.aggregation_performed

    assert result.transaction_count == 2

    assert all(
        transaction.aggregates == ()

        for transaction in result.transactions
    )

    assert_complete_coverage(result, 7, 8)


def test_sheet_preserves_configured_aggregation_preferences(
    sample,
):

    result = execute_sample(
        sample,
        config=sample.sheet_config,
        matching_result=None,
        plan=None,
    )

    assert result.config.field_rules == (
        sample.config.field_rules
    )

    assert get_configured_aggregation_rules(
        result.mapping_plan,
        result.config,
    ) == ()


def test_sheet_aggregation_audits_are_empty(sample):

    result = execute_sample(
        sample,
        config=sample.sheet_config,
        matching_result=None,
        plan=None,
    )

    assert len(result.transaction_audits) == 2

    assert all(
        audit.fields == ()

        for audit in result.transaction_audits
    )


def test_sheet_aggregate_previews_are_empty(sample):

    result = execute_sample(
        sample,
        config=sample.sheet_config,
        matching_result=None,
        plan=None,
    )

    assert get_aggregate_preview(result) == ()

    assert get_aggregate_audit_preview(result) == ()


def test_voucher_with_none_method_does_not_aggregate(
    monkeypatch,
):

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Inactive aggregation rule was executed."
        )

    monkeypatch.setattr(
        engine,
        "calculate_aggregate_side",
        forbidden,
    )

    case = make_case(
        [100],
        [100],
        method=NONE,
    )

    assert case.result.aggregation_enabled

    assert not case.result.aggregation_performed

    assert case.result.aggregate_count == 0


# ==========================================================
# 7. EXACT DECIMAL VALUE VALIDATION
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        D("0"),
        D("-0"),
        D("100"),
        D("-100"),
        D("0.00000000000000000001"),
        D("123456789012345678901234567890"),
        D("1E+10000"),
        D("1E-10000"),
    ],
)
def test_finite_decimal_values_accepted(value):

    assert validate_decimal_value(value) is value


@pytest.mark.parametrize(
    "value",
    [
        None,
        100,
        100.0,
        "100",
        True,
        D("NaN"),
        D("sNaN"),
        D("Infinity"),
        D("-Infinity"),
        D("1E+10001"),
        D("1E-10001"),
    ],
)
def test_invalid_or_unsafe_decimal_values_rejected(value):

    with pytest.raises(AggregateValueError):

        validate_decimal_value(value)


def test_decimal_coefficient_safety_limit():

    value = D(
        "9" * (engine.MAX_DECIMAL_DIGITS + 1)
    )

    with pytest.raises(AggregateValueError):

        validate_decimal_value(value)


def test_decimal_coefficient_boundary():

    value = D(
        "9" * engine.MAX_DECIMAL_DIGITS
    )

    assert validate_decimal_value(value) == value


# ==========================================================
# 8. EXACT NUMERICAL CELL EXTRACTION
# ==========================================================

@pytest.mark.parametrize(
    "value,expected",
    [
        (0, "0"),
        (100, "100"),
        (-100, "-100"),
        (100.25, "100.25"),
        (D("100.0000"), "100.0000"),
        ("100.00", "100.00"),
        ("00110", "110"),
        ("+100", "100"),
        ("-100.25", "-100.25"),
        (".25", "0.25"),
        ("100.", "100"),
        ("1E+2", "100"),
        ("1e-5", "0.00001"),
        ("-0", "-0"),
    ],
)
def test_numeric_cell_extraction(value, expected):

    actual = extract_numeric_value(
        CellData(value)
    )

    assert isinstance(actual, Decimal)

    assert actual == D(expected)


@pytest.mark.parametrize(
    "value",
    [
        None,
        "",
        " ",
        "\t",
        True,
        False,
        "INVALID",
        "1,000",
        "1 000",
        "AED 100",
        "$100",
        "100 ",
        " 100",
        "10%",
        "1_000",
        "1e",
        ".",
        "+",
        "NaN",
        "Infinity",
        float("inf"),
        float("-inf"),
        D("NaN"),
    ],
)
def test_invalid_numeric_cell_extraction(value):

    with pytest.raises(AggregateValueError):

        extract_numeric_value(
            CellData(value)
        )


@pytest.mark.parametrize(
    "cell",
    [
        CellData("=1+1", CellKind.FORMULA),
        CellData("=A2", CellKind.FORMULA),
        CellData("#N/A", CellKind.ERROR),
        CellData("#VALUE!", CellKind.ERROR),
    ],
)
def test_protected_cell_extraction_rejected(cell):

    with pytest.raises(AggregateValueError):

        extract_numeric_value(cell)


def test_raw_xml_numeric_precision_has_priority():

    cell = CellData(
        1250.1234567890123,

        raw_numeric_text=(
            "1250.12345678901234567"
        ),
    )

    assert extract_numeric_value(cell) == D(
        "1250.12345678901234567"
    )

    assert cell.value == 1250.1234567890123


def test_numeric_text_length_limit(monkeypatch):

    monkeypatch.setattr(
        engine,
        "MAX_NUMERIC_TEXT_LENGTH",
        5,
    )

    with pytest.raises(AggregateValueError):

        extract_numeric_value(
            CellData("123456")
        )


def test_numeric_text_length_boundary(monkeypatch):

    monkeypatch.setattr(
        engine,
        "MAX_NUMERIC_TEXT_LENGTH",
        5,
    )

    assert extract_numeric_value(
        CellData("12345")
    ) == D("12345")


def test_extremely_large_integer_rejected():

    cell = CellData(
        1 << (engine.MAX_DECIMAL_DIGITS * 4 + 1)
    )

    with pytest.raises(AggregateValueError):

        extract_numeric_value(cell)


def test_invalid_cell_model_rejected():

    with pytest.raises(AggregateValueError):

        extract_numeric_value(None)


# ==========================================================
# 9. CANONICAL DECIMAL KEY
# ==========================================================

@pytest.mark.parametrize(
    "first,second",
    [
        ("100", "100.00"),
        ("100", "1E+2"),
        ("0", "-0.000"),
        ("0.0010", "1E-3"),
        ("-100", "-100.000"),
        ("123.45600", "123.456"),
    ],
)
def test_equivalent_decimal_keys(first, second):

    assert canonical_decimal_key(
        D(first)
    ) == canonical_decimal_key(
        D(second)
    )


@pytest.mark.parametrize(
    "first,second",
    [
        ("100", "100.00000000000000000001"),
        ("0", "0.00000000000000000001"),
        ("100", "-100"),
        ("1", "10"),
        ("1E-100", "1E-101"),
    ],
)
def test_distinct_decimal_keys(first, second):

    assert canonical_decimal_key(
        D(first)
    ) != canonical_decimal_key(
        D(second)
    )


def test_decimal_key_independent_of_active_precision():

    value = D(
        "12345678901234567890."
        "12345678901234567890"
    )

    expected = canonical_decimal_key(value)

    with localcontext() as context:

        context.prec = 3

        assert canonical_decimal_key(value) == expected

        assert context.prec == 3


# ==========================================================
# 10. EXACT DECIMAL SUM
# ==========================================================

@pytest.mark.parametrize(
    "values,expected",
    [
        (("0",), "0"),
        (("100",), "100"),
        (("100", "200"), "300"),
        (("0.1", "0.2"), "0.3"),
        (("100", "-100"), "0"),
        (("-100", "-200"), "-300"),
        (("0", "0", "0"), "0"),
        (("999999999", "1"), "1000000000"),
        (
            ("100000000000000000000", "0.0000000001"),
            "100000000000000000000.0000000001",
        ),
    ],
)
def test_exact_decimal_sums(values, expected):

    numbers = tuple(
        D(value)
        for value in values
    )

    result = exact_decimal_sum(numbers)

    assert isinstance(result, Decimal)

    assert result == D(expected)


@pytest.mark.parametrize(
    "precision",
    [1, 3, 10, 28, 50],
)
def test_exact_sum_under_different_context_precisions(
    precision,
):

    first = D(
        "12345678901234567890."
        "12345678901234567890"
    )

    second = D("1E-20")

    expected = D(
        "12345678901234567890."
        "12345678901234567891"
    )

    with localcontext() as context:

        context.prec = precision

        assert exact_decimal_sum(
            (first, second)
        ) == expected

        assert context.prec == precision


@pytest.mark.parametrize(
    "order",
    list(permutations(range(3))),
)
def test_exact_sum_order_independence(order):

    values = (
        D("100000000000000000000"),
        D("0.00000000000000000001"),
        D("-100000000000000000000"),
    )

    with localcontext() as context:

        context.prec = 3

        assert exact_decimal_sum(
            tuple(values[index] for index in order)
        ) == D("1E-20")


@pytest.mark.parametrize(
    "values",
    [
        (),
        [],
        [D("100")],
        None,
        "100",
    ],
)
def test_invalid_sum_collection_rejected(values):

    with pytest.raises(AggregateArithmeticError):

        exact_decimal_sum(values)


@pytest.mark.parametrize(
    "value",
    [
        D("NaN"),
        D("Infinity"),
        D("1E+10001"),
        "100",
        100,
    ],
)
def test_invalid_sum_operand_rejected(value):

    with pytest.raises(AggregateValueError):

        exact_decimal_sum(
            (D("100"), value)
        )


# ==========================================================
# 11. EXACT DECIMAL DIFFERENCE
# ==========================================================

@pytest.mark.parametrize(
    "old_value,new_value,expected",
    [
        ("100", "100", "0"),
        ("100", "120", "20"),
        ("120", "100", "-20"),
        ("-100", "-50", "50"),
        ("-50", "-100", "-50"),
        ("-100", "100", "200"),
        ("100", "-100", "-200"),
        ("0", "0.00000000000000000001", "1E-20"),
        ("0.00000000000000000001", "0", "-1E-20"),
    ],
)
def test_exact_decimal_difference(
    old_value,
    new_value,
    expected,
):

    assert exact_decimal_difference(
        D(old_value),
        D(new_value),
    ) == D(expected)


@pytest.mark.parametrize(
    "precision",
    [1, 3, 10, 28],
)
def test_high_precision_difference(precision):

    old_value = D(
        "12345678901234567890."
        "12345678901234567890"
    )

    new_value = D(
        "12345678901234567890."
        "12345678901234567891"
    )

    with localcontext() as context:

        context.prec = precision

        assert exact_decimal_difference(
            old_value,
            new_value,
        ) == D("1E-20")

        assert exact_decimal_difference(
            new_value,
            old_value,
        ) == D("-1E-20")

        assert context.prec == precision


# ==========================================================
# 12. DECIMAL CONTEXT ISOLATION AND SAFETY
# ==========================================================

@pytest.mark.parametrize(
    "rounding",
    [ROUND_DOWN, ROUND_UP],
)
def test_caller_decimal_context_settings_preserved(
    rounding,
):

    with localcontext() as context:

        context.prec = 3

        context.rounding = rounding

        context.traps[Inexact] = True

        context.traps[Rounded] = True

        original_flags = dict(context.flags)

        original_traps = dict(context.traps)

        result = exact_decimal_sum(
            (
                D("123456789.123456789"),
                D("0.000000001"),
            )
        )

        assert result == D(
            "123456789.123456790"
        )

        assert context.prec == 3

        assert context.rounding == rounding

        assert dict(context.flags) == original_flags

        assert dict(context.traps) == original_traps


def test_caller_decimal_context_restored_after_rejection():

    with localcontext() as context:

        context.prec = 7

        original_flags = dict(context.flags)

        with pytest.raises(AggregateValueError):

            exact_decimal_sum(
                (
                    D("100"),
                    D("NaN"),
                )
            )

        assert getcontext().prec == 7

        assert dict(getcontext().flags) == original_flags


def test_required_precision_covers_large_exponent_gap():

    values = (
        D("1E+100"),
        D("1E-100"),
    )

    assert calculate_required_precision(values) >= 201


def test_required_precision_has_minimum_capacity():

    assert calculate_required_precision(
        (D("1"),)
    ) >= 28


def test_empty_precision_calculation_is_safe():

    assert calculate_required_precision(()) == 28


def test_required_precision_safety_limit(monkeypatch):

    monkeypatch.setattr(
        engine,
        "MAX_ARITHMETIC_PRECISION",
        30,
    )

    with pytest.raises(AggregateArithmeticError):

        exact_decimal_sum(
            (
                D("1E+100"),
                D("1E-100"),
            )
        )


def test_aggregate_result_over_coefficient_limit_rejected(
    monkeypatch,
):

    monkeypatch.setattr(
        engine,
        "MAX_DECIMAL_DIGITS",
        3,
    )

    with pytest.raises(AggregateValueError):

        exact_decimal_sum(
            (
                D("999"),
                D("1"),
            )
        )


def test_arithmetic_limit_becomes_review_status(
    monkeypatch,
):

    case = make_case(
        ["1E+100", "1E-100"],
        ["100"],
        execute=False,
    )

    monkeypatch.setattr(
        engine,
        "MAX_ARITHMETIC_PRECISION",
        30,
    )

    result = execute_case(case)

    audit = get_side_audit(
        result,
        WorkbookRole.OLD,
    )

    assert audit.status == ARITHMETIC_ERROR

    assert audit.value is None

    assert audit.contributing_count == 2

    assert get_aggregate(result).status == NOT_COMPARABLE

    assert_complete_coverage(result, 2, 1)


# ==========================================================
# 13. INTEGRATED SUM AGGREGATION
# ==========================================================

@pytest.mark.parametrize(
    "old_values,new_values,old_total,new_total,difference",
    [
        ([100], [120], "100", "120", "20"),
        ([100, 200], [100, 200], "300", "300", "0"),
        ([100, 200], [150, 150], "300", "300", "0"),
        ([0], [0], "0", "0", "0"),
        ([100, -100], [0], "0", "0", "0"),
        ([-100, -50], [-100], "-150", "-100", "50"),
        (["0.1", "0.2"], ["0.3"], "0.3", "0.3", "0"),
        ([100, 100], [100], "200", "100", "-100"),
        ([100], [100, 100], "100", "200", "100"),
    ],
)
def test_integrated_sum_results(
    old_values,
    new_values,
    old_total,
    new_total,
    difference,
):

    case = make_case(
        old_values,
        new_values,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D(old_total)

    assert aggregate.new_value == D(new_total)

    assert aggregate.difference == D(difference)

    assert aggregate.status == (
        MATCHED if D(difference).is_zero()
        else MISMATCHED
    )

    assert_complete_coverage(
        case.result,
        len(old_values),
        len(new_values),
    )


@pytest.mark.parametrize(
    "old_count,new_count",
    [
        (old_count, new_count)

        for old_count in range(1, 5)

        for new_count in range(1, 5)
    ],
)
def test_sum_preserves_duplicate_occurrences(
    old_count,
    new_count,
):

    case = make_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Duplicate"]

            for _ in range(old_count)
        ],

        new_rows=[
            ["PO-1", "A", 100, "Duplicate"]

            for _ in range(new_count)
        ],
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D(old_count * 100)

    assert aggregate.new_value == D(new_count * 100)

    assert aggregate.old_contributing_records == old_count

    assert aggregate.new_contributing_records == new_count

    assert_complete_coverage(
        case.result,
        old_count,
        new_count,
    )


# ==========================================================
# 14. SUM COMPLETENESS AND MISSING VALUES
# ==========================================================

@pytest.mark.parametrize(
    "missing_value",
    [None, "", " ", "   ", "\t", "\n"],
)
def test_missing_sum_input_is_not_zero(missing_value):

    case = make_case(
        [100, missing_value],
        [100, 0],
    )

    aggregate = get_aggregate(case.result)

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    assert aggregate.old_value is None

    assert aggregate.new_value == D("100")

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.difference is None

    assert audit.status == MISSING

    assert audit.contributing_rows == (2,)

    assert audit.missing_rows == (3,)

    assert audit.invalid_rows == ()


@pytest.mark.parametrize(
    "old_values,new_values",
    [
        ([None], [0]),
        ([0], [None]),
        ([None], [None]),
        ([None, None], [None, None]),
        ([100, None], [100]),
        ([100], [100, None]),
    ],
)
def test_any_missing_sum_input_requires_review(
    old_values,
    new_values,
):

    case = make_case(
        old_values,
        new_values,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.difference is None

    assert_complete_coverage(
        case.result,
        len(old_values),
        len(new_values),
    )


def test_actual_zero_sum_has_valid_contributor():

    case = make_case([0], [0])

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    assert audit.status == VALID

    assert audit.value == ZERO

    assert audit.contributing_rows == (2,)

    assert audit.missing_rows == ()


# ==========================================================
# 15. ABSENT TRANSACTION AGGREGATION
# ==========================================================

@pytest.mark.parametrize(
    "method",
    [SUM, COUNT, CONSISTENT],
)
@pytest.mark.parametrize(
    "old_values,new_values",
    [
        ([0], []),
        ([], [0]),
        ([100], []),
        ([], [100]),
    ],
)
def test_absent_transaction_never_assigned_zero(
    method,
    old_values,
    new_values,
):

    case = make_case(
        old_values,
        new_values,
        method=method,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.difference is None

    absent_role = (
        WorkbookRole.OLD
        if not old_values
        else WorkbookRole.NEW
    )

    audit = get_side_audit(
        case.result,
        absent_role,
    )

    assert audit.status == ABSENT

    assert audit.value is None

    assert audit.examined_rows == ()

    assert audit.contributing_rows == ()

    assert_complete_coverage(
        case.result,
        len(old_values),
        len(new_values),
    )


def test_unknown_voucher_rejected():

    case = make_case(
        [100],
        [100],
        selected="UNKNOWN",
        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_case(case)


# ==========================================================
# 16. PROTECTED AND INVALID SUM INPUTS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        "=1+1",
        "=A2",
        "#N/A",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#NULL!",
        True,
        False,
        "INVALID",
        "1,000",
        "AED 100",
        "100 ",
        " 100",
        "NaN",
        "Infinity",
    ],
)
def test_invalid_sum_input_retained_for_review(value):

    case = make_case(
        [100, value],
        [100, 0],
    )

    aggregate = get_aggregate(case.result)

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.old_value is None

    assert audit.status == INVALID

    assert audit.invalid_rows == (3,)

    assert audit.contributing_rows == (2,)

    assert_complete_coverage(case.result, 2, 2)


def test_invalid_inputs_take_priority_over_missing():

    case = make_case(
        [100, None, "#N/A"],
        [100, 0, 0],
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    assert audit.status == INVALID

    assert audit.contributing_rows == (2,)

    assert audit.missing_rows == (3,)

    assert audit.invalid_rows == (4,)

    assert audit.value is None


@pytest.mark.parametrize(
    "value",
    [
        float("inf"),
        float("-inf"),
        D("NaN"),
        D("Infinity"),
    ],
)
def test_nonfinite_original_sum_cell_requires_review(value):

    case = make_case(
        [100],
        [100],
        execute=False,
    )

    old_data = replace_original_cell(
        case.old_data,
        2,
        3,
        CellData(value),
    )

    result = execute_case(
        case,
        old_data=old_data,
    )

    audit = get_side_audit(
        result,
        WorkbookRole.OLD,
    )

    assert audit.status == INVALID

    assert audit.invalid_rows == (2,)

    assert audit.value is None


# ==========================================================
# 17. COUNT OCCURRENCE POLICY
# ==========================================================

@pytest.mark.parametrize(
    "values,expected",
    [
        ([None], 0),
        ([None, None], 0),
        (["", " "], 0),
        ([0], 1),
        ([False], 1),
        ([True], 1),
        (["ABC"], 1),
        ([100, 100, 100], 3),
        ([100, None, 100], 2),
        ([0, False, "", None, "ABC"], 3),
        (["0", "0", None], 2),
        ([100, 100, 0, None, "", False, "A"], 5),
    ],
)
def test_count_present_valid_occurrences(
    values,
    expected,
):

    case = make_case(
        values,
        values,
        method=COUNT,
        comparison_type=EXACT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D(expected)

    assert aggregate.new_value == D(expected)

    assert aggregate.status == MATCHED

    assert aggregate.old_contributing_records == expected

    assert aggregate.new_contributing_records == expected

    assert_complete_coverage(
        case.result,
        len(values),
        len(values),
    )


def test_count_is_not_distinct_value_count():

    case = make_case(
        [100, 100, 100],
        [100],

        method=COUNT,

        comparison_type=EXACT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D("3")

    assert aggregate.new_value == D("1")

    assert aggregate.difference == D("-2")

    assert aggregate.status == MISMATCHED


def test_count_all_missing_differs_from_absent_voucher():

    case = make_case(
        [None, None],
        [],

        method=COUNT,

        comparison_type=EXACT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == ZERO

    assert aggregate.new_value is None

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.difference is None


@pytest.mark.parametrize(
    "value",
    [
        "=A2",
        "=1+1",
        "#N/A",
        "#VALUE!",
        "#DIV/0!",
    ],
)
def test_protected_count_values_require_review(value):

    case = make_case(
        [100, value],
        [100, 200],

        method=COUNT,

        comparison_type=EXACT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.old_value is None

    assert aggregate.new_value == D("2")


def test_count_policy_does_not_require_numeric_text():

    case = make_case(
        ["ABC"],
        ["DEF"],

        method=COUNT,

        comparison_type=NUMERIC,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D("1")

    assert aggregate.new_value == D("1")

    assert aggregate.status == MATCHED

    assert (
        case.result.item_matching_result
        .not_comparable_count
        == 1
    )


@pytest.mark.parametrize(
    "tolerance",
    [
        D("0"),
        D("1"),
        D("10"),
        D("100"),
    ],
)
def test_count_always_uses_exact_count_difference(
    tolerance,
):

    case = make_case(
        [100, 200],
        [100],

        method=COUNT,

        tolerance=tolerance,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.difference == D("-1")

    assert aggregate.status == MISMATCHED

    assert case.result.within_tolerance_count == 0


# ==========================================================
# 18. CONSISTENT_VALUE NUMERIC POLICY
# ==========================================================

@pytest.mark.parametrize(
    "values,expected",
    [
        ([100], "100"),
        ([100, 100], "100"),
        ([100, 100, 100], "100"),
        ([None, 100, None], "100"),
        (["100.00", 100, "1E+2"], "100"),
        ([0, "0.00", None], "0"),
        ([-100, "-100.0"], "-100"),
        (["00110", 110], "110"),
    ],
)
def test_consistent_numeric_document_value(
    values,
    expected,
):

    case = make_case(
        values,
        [expected],

        method=CONSISTENT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D(expected)

    assert aggregate.new_value == D(expected)

    assert aggregate.status == MATCHED


@pytest.mark.parametrize(
    "values",
    [
        [100, 101],
        [100, 100, 101],
        [0, 1],
        [100, -100],
        ["100.00000000000000000001", "100"],
    ],
)
def test_conflicting_document_values_are_not_selected(values):

    case = make_case(
        values,
        [100],

        method=CONSISTENT,
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    aggregate = get_aggregate(case.result)

    assert audit.status == INCONSISTENT

    assert audit.value is None

    assert aggregate.status == NOT_COMPARABLE

    assert aggregate.difference is None

    assert audit.contributing_count == len(values)


@pytest.mark.parametrize(
    "values",
    [
        [None],
        [None, None],
        ["", " "],
        [None, "", "   "],
    ],
)
def test_document_value_requires_one_valid_occurrence(values):

    case = make_case(
        values,
        [100],

        method=CONSISTENT,
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    assert audit.status == MISSING

    assert audit.value is None

    assert case.result.not_comparable_count == 1


@pytest.mark.parametrize(
    "value",
    [
        "=1+1",
        "#N/A",
        "#VALUE!",
        "INVALID",
        True,
        False,
    ],
)
def test_invalid_document_values_prevent_certification(value):

    case = make_case(
        [100, value],
        [100],

        method=CONSISTENT,
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    assert audit.status == INVALID

    assert audit.invalid_rows == (3,)

    assert audit.value is None


def test_inconsistent_document_values_ignore_tolerance():

    case = make_case(
        ["100", "100.001"],
        ["100"],

        method=CONSISTENT,

        tolerance=D("0.01"),
    )

    assert case.result.not_comparable_count == 1

    assert get_side_audit(
        case.result,
        WorkbookRole.OLD,
    ).status == INCONSISTENT


# ==========================================================
# 19. CONSISTENT_VALUE TYPED DOCUMENT VALUES
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        "AED",
        "USD",
        "00110",
        "PO-001",
        "Approved",
        " A ",
    ],
)
def test_consistent_text_document_values(value):

    case = make_case(
        [value, None, value],
        [value],

        method=CONSISTENT,

        comparison_type=TEXT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == value

    assert aggregate.new_value == value

    assert aggregate.status == MATCHED

    assert aggregate.difference is None


@pytest.mark.parametrize(
    "old_value,new_value",
    [
        ("AED", "USD"),
        ("00110", "110"),
        ("ABC", "abc"),
        ("ABC", "ABC "),
    ],
)
def test_different_text_document_values_mismatch(
    old_value,
    new_value,
):

    case = make_case(
        [old_value, old_value],
        [new_value, new_value],

        method=CONSISTENT,

        comparison_type=TEXT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.status == MISMATCHED

    assert aggregate.difference is None


def test_conflicting_text_values_on_same_side():

    case = make_case(
        ["AED", "USD"],
        ["AED"],

        method=CONSISTENT,

        comparison_type=TEXT,
    )

    assert case.result.not_comparable_count == 1


def test_exact_document_policy_preserves_text_numeric_distinction():

    case = make_case(
        ["100"],
        [100],

        method=CONSISTENT,

        comparison_type=EXACT,
    )

    assert case.result.mismatched_count == 1

    assert get_aggregate(
        case.result
    ).difference is None


def test_exact_document_numeric_values_use_decimal():

    case = make_case(
        [100, 100.0],
        [100],

        method=CONSISTENT,

        comparison_type=EXACT,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D("100")

    assert isinstance(aggregate.old_value, Decimal)

    assert aggregate.status == MATCHED


@pytest.mark.parametrize(
    "value",
    [True, False],
)
def test_consistent_boolean_document_values(value):

    case = make_case(
        [value, value, None],
        [value],

        method=CONSISTENT,

        comparison_type=BOOLEAN,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value is value

    assert aggregate.new_value is value

    assert aggregate.status == MATCHED


def test_different_boolean_document_values():

    case = make_case(
        [True, True],
        [False],

        method=CONSISTENT,

        comparison_type=BOOLEAN,
    )

    assert case.result.mismatched_count == 1


def test_inconsistent_boolean_document_values():

    case = make_case(
        [True, False],
        [True],

        method=CONSISTENT,

        comparison_type=BOOLEAN,
    )

    assert case.result.not_comparable_count == 1


# ==========================================================
# 20. AGGREGATE NUMERIC TOLERANCE
# ==========================================================

@pytest.mark.parametrize(
    "method",
    [SUM, CONSISTENT],
)
@pytest.mark.parametrize(
    "new_value,expected_status",
    [
        ("100", MATCHED),
        ("100.001", WITHIN_TOLERANCE),
        ("99.999", WITHIN_TOLERANCE),
        ("100.01", WITHIN_TOLERANCE),
        ("99.99", WITHIN_TOLERANCE),
        ("100.010001", MISMATCHED),
        ("99.989999", MISMATCHED),
    ],
)
def test_aggregate_tolerance_boundaries(
    method,
    new_value,
    expected_status,
):

    case = make_case(
        ["100"],
        [new_value],

        method=method,

        tolerance=D("0.01"),
    )

    assert get_aggregate(
        case.result
    ).status == expected_status


def test_small_aggregate_difference_is_not_exact_match():

    case = make_case(
        ["100"],
        ["100.00000000000000000001"],
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.difference == D("1E-20")

    assert aggregate.status == MISMATCHED


def test_small_difference_with_explicit_tolerance():

    case = make_case(
        ["100"],
        ["100.00000000000000000001"],

        tolerance=D("1E-20"),
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.difference == D("1E-20")

    assert aggregate.status == WITHIN_TOLERANCE

    assert case.result.matched_count == 0


# ==========================================================
# 21. INTEGRATED HIGH-PRECISION AGGREGATION
# ==========================================================

@pytest.mark.parametrize(
    "precision",
    [3, 10, 28],
)
def test_integrated_high_precision_total_difference(
    precision,
):

    old_value = (
        "12345678901234567890."
        "12345678901234567890"
    )

    new_value = (
        "12345678901234567890."
        "12345678901234567891"
    )

    case = make_case(
        [old_value],
        [new_value],
        execute=False,
    )

    with localcontext() as context:

        context.prec = precision

        result = execute_case(case)

        aggregate = get_aggregate(result)

        assert aggregate.old_value == D(old_value)

        assert aggregate.new_value == D(new_value)

        assert aggregate.difference == D("1E-20")

        assert aggregate.status == MISMATCHED

        assert context.prec == precision


@pytest.mark.parametrize(
    "method",
    [SUM, CONSISTENT],
)
def test_original_raw_xml_precision_in_aggregate(method):

    case = make_case(
        [1250.1234567890123],
        [1250.1234567890123],

        method=method,

        execute=False,
    )

    old_data = replace_original_cell(
        case.old_data,
        2,
        3,
        CellData(
            1250.1234567890123,

            raw_numeric_text=(
                "1250.12345678901234567"
            ),
        ),
    )

    new_data = replace_original_cell(
        case.new_data,
        2,
        3,
        CellData(
            1250.1234567890123,

            raw_numeric_text=(
                "1250.12345678901234568"
            ),
        ),
    )

    result = execute_case(
        case,
        old_data=old_data,
        new_data=new_data,
    )

    aggregate = get_aggregate(result)

    assert aggregate.old_value == D(
        "1250.12345678901234567"
    )

    assert aggregate.new_value == D(
        "1250.12345678901234568"
    )

    assert aggregate.difference == D("1E-17")

    assert aggregate.status == MISMATCHED


# ==========================================================
# 22. AGGREGATION INDEPENDENT OF ITEM MATCHING
# ==========================================================

def test_equal_totals_do_not_hide_item_mismatches():

    case = make_case(
        [10, 20],
        [15, 15],
    )

    result = case.result

    assert result.matched_count == 1

    assert (
        result.item_matching_result.mismatched_count
        == 2
    )

    assert not result.transactions[0].is_fully_matched


def test_missing_and_extra_items_contribute_to_totals():

    case = make_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Matched"],
            ["PO-1", "B", 200, "Missing"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Matched"],
            ["PO-1", "C", 300, "Extra"],
        ],
    )

    aggregate = get_aggregate(case.result)

    matching = case.result.item_matching_result

    assert aggregate.old_value == D("300")

    assert aggregate.new_value == D("400")

    assert aggregate.difference == D("100")

    assert matching.missing_count == 1

    assert matching.extra_count == 1


def test_ambiguous_items_contribute_to_totals():

    case = make_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 10, "Old"],
            ["PO-1", "A", 20, "Old"],
        ],

        new_rows=[
            ["PO-1", "A", 12, "New"],
            ["PO-1", "A", 18, "New"],
        ],
    )

    result = case.result

    aggregate = get_aggregate(result)

    assert aggregate.old_value == D("30")

    assert aggregate.new_value == D("30")

    assert aggregate.status == MATCHED

    assert result.item_matching_result.ambiguous_count == 4

    assert not result.transactions[0].is_fully_matched


def test_incomplete_item_identity_does_not_remove_amount():

    case = make_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Old"],
            ["PO-1", None, 200, "Incomplete"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "New"],
            ["PO-1", "B", 200, "New"],
        ],
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D("300")

    assert aggregate.new_value == D("300")

    assert (
        case.result.item_matching_result.ambiguous_count
        > 0
    )

    assert not case.result.transactions[0].is_fully_matched


def test_original_matching_tuple_preserved(sample):

    original = sample.matching.transactions[0]

    aggregated = sample.result.transactions[0]

    assert aggregated.record_matches is original.record_matches

    assert aggregated.findings == original.findings

    assert original.aggregates == ()


def test_matching_result_not_modified_by_aggregation(sample):

    original = sample.matching

    result = execute_sample(sample)

    assert result.item_matching_result is original

    assert original.transactions[0].aggregates == ()

    assert result.transactions[0].record_matches is (
        original.transactions[0].record_matches
    )


# ==========================================================
# 23. VOUCHER SCOPE AND INHERITANCE
# ==========================================================

def test_unselected_vouchers_excluded_from_main_totals(sample):

    aggregate = get_aggregate(
        sample.result,
        "amount",
    )

    assert aggregate.old_value == D("3500")

    assert aggregate.new_value == D("3700")

    assert sample.matching.old_unselected_records == 1

    assert sample.matching.new_unselected_records == 1


def test_unassigned_records_excluded_from_voucher_totals(sample):

    assert len(
        sample.matching.old_unassigned_records
    ) == 1

    assert len(
        sample.matching.new_unassigned_records
    ) == 2

    assert get_aggregate(
        sample.result,
        "qty",
    ).old_value == D("45")


def test_switch_to_another_voucher(sample):

    config = replace(
        sample.config,

        selected_identity=identity("00111"),
    )

    result = execute_sample(
        sample,
        config=config,
        matching_result=None,
        plan=None,
    )

    aggregate = get_aggregate(
        result,
        "amount",
    )

    assert aggregate.old_value == D("99999")

    assert aggregate.new_value == D("88888")

    assert result.transaction_count == 1

    assert_complete_coverage(result, 7, 8)


@pytest.mark.parametrize(
    "inherit_old,inherit_new",
    [
        (False, False),
        (True, False),
        (False, True),
        (True, True),
    ],
)
def test_independent_inheritance_aggregate_scope(
    inherit_old,
    inherit_new,
):

    case = make_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Parent"],
            [None, "B", 200, "Child"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Parent"],
            [None, "B", 200, "Child"],
        ],

        inherit_old=inherit_old,

        inherit_new=inherit_new,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D(
        "300" if inherit_old else "100"
    )

    assert aggregate.new_value == D(
        "300" if inherit_new else "100"
    )

    assert_complete_coverage(case.result, 2, 2)


def test_blank_row_prevents_inheritance_into_voucher_totals():

    case = make_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Parent"],
            [None, None, None, None],
            [None, "B", 900, "Orphan"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Parent"],
        ],

        inherit_old=True,
    )

    aggregate = get_aggregate(case.result)

    assert aggregate.old_value == D("100")

    assert aggregate.new_value == D("100")

    assert len(
        case.result.item_matching_result.old_unassigned_records
    ) == 2

    assert_complete_coverage(case.result, 3, 1)


def test_original_inherited_primary_values_remain_blank(sample):

    for row in sample.new_data.records[1:5]:

        assert row.cells[2].is_blank


def test_changed_inheritance_rejects_stale_matching(sample):

    config = replace(
        sample.config,

        inherit_new_parent_id=False,
    )

    with pytest.raises(AggregationError):

        execute_sample(
            sample,
            config=config,
        )


# ==========================================================
# 24. AGGREGATION MAPPING AUTHORIZATION
# ==========================================================

def test_valid_configured_aggregation_rules(sample):

    rules = get_configured_aggregation_rules(
        sample.plan,
        sample.config,
    )

    assert tuple(
        rule.aggregation_method
        for rule in rules
    ) == (
        SUM,
        SUM,
        CONSISTENT,
    )


def test_mapped_field_without_aggregation_not_calculated():

    case = make_case(
        [100],
        [110],

        mapping_rows=[
            ["Value", "Value"],
            ["Remarks", "Remarks"],
        ],
    )

    assert case.result.mapping_plan.resolved_count == 2

    assert case.result.aggregate_count == 1


def test_duplicate_mapping_not_aggregated_twice():

    case = make_case(
        [100],
        [110],

        mapping_rows=[
            ["Value", "Value"],
            ["Value", "Value"],
        ],
    )

    assert case.result.aggregate_count == 1

    assert case.result.mapping_plan.resolved_count == 1


def test_partial_mapping_aggregates_resolved_rules_only():

    case = make_case(
        [100],
        [110],

        mapping_rows=[
            ["Value", "Value"],
            ["Remarks", "Missing New Header"],
        ],
    )

    assert case.result.mapping_plan.resolved_count == 1

    assert case.result.mapping_plan.unresolved_count == 1

    assert case.result.aggregate_count == 1


def test_strict_mapping_blocks_unresolved_mapping():

    case = make_case(
        [100],
        [110],

        mapping_rows=[
            ["Value", "Value"],
            ["Remarks", "Missing New Header"],
        ],

        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_case(
            case,
            require_all_mappings=True,
        )


def test_strict_mapping_accepts_complete_mapping(sample):

    result = execute_sample(
        sample,
        require_all_mappings=True,
    )

    assert result.aggregate_count == 3


def test_unmapped_aggregation_rule_rejected():

    case = make_case(
        [100],
        [110],

        mapping_rows=[
            ["Remarks", "Remarks"],
        ],

        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_case(case)


def test_conflicting_aggregation_mapping_rejected():

    case = make_case(
        [100],
        [110],

        mapping_rows=[
            ["Value", "Value"],
            ["Value", "Remarks"],
        ],

        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_case(case)


def test_blocked_mapping_plan_rejected(sample):

    with pytest.raises(DataComparisonError):

        get_configured_aggregation_rules(
            ColumnMappingPlan(()),
            sample.config,
        )


def test_changed_mapping_workbook_rejects_supplied_matching(
    sample,
):

    changed_mapping = make_mapping(
        [
            ["qty", "Quantity"],
        ]
    )

    with pytest.raises(DataComparisonError):

        execute_sample(
            sample,

            mapping_data=changed_mapping,
        )


def test_stale_supplied_mapping_plan_rejected(sample):

    with pytest.raises(AggregationError):

        execute_sample(
            sample,
            plan=ColumnMappingPlan(()),
        )


def test_changed_aggregation_method_rejects_old_matching(
    sample,
):

    rules = list(
        sample.config.field_rules
    )

    rules[0] = replace(
        rules[0],

        aggregation_method=COUNT,
    )

    config = replace(
        sample.config,

        field_rules=tuple(rules),
    )

    with pytest.raises(AggregationError):

        execute_sample(
            sample,
            config=config,
        )


def test_identity_column_not_authorized_for_aggregation(sample):

    mapping_data = make_mapping(
        [
            ["qty", "Quantity"],
            ["amount", "Item Amount"],
            ["document_total", "Grand Total"],
            ["po_no", "Purchase Order ID"],
        ]
    )

    config = replace(
        sample.config,

        field_rules=(
            *sample.config.field_rules,

            FieldComparisonRule(
                ColumnPair(1, 3, EXACT),

                aggregation_method=COUNT,
            ),
        ),
    )

    with pytest.raises(DataComparisonError):

        execute_sample(
            sample,

            config=config,

            mapping_data=mapping_data,

            matching_result=None,

            plan=None,
        )


# ==========================================================
# 25. ORIGINAL MATCHING RESULT AUTHORIZATION
# ==========================================================

def test_supplied_matching_result_authorized(sample):

    matching = authorize_aggregation_inputs(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,

        matching_result=sample.matching,
    )

    assert matching is sample.matching


def test_matching_can_be_built_from_original_inputs(sample):

    matching = authorize_aggregation_inputs(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
    )

    assert matching == sample.matching


@pytest.mark.parametrize(
    "side",
    ["old_data", "new_data"],
)
def test_different_original_workbook_object_rejected(
    sample,
    side,
):

    original = getattr(sample, side)

    copied = replace(original)

    assert copied == original

    assert copied is not original

    with pytest.raises(AggregationError):

        execute_sample(
            sample,

            **{side: copied},
        )


def test_altered_matching_transaction_coverage_rejected(sample):

    changed = replace(
        sample.matching,

        transactions=(),
    )

    with pytest.raises(DataComparisonError):

        execute_sample(
            sample,

            matching_result=changed,
        )


def test_stale_voucher_matching_result_rejected(sample):

    config = replace(
        sample.config,

        selected_identity=identity("00111"),
    )

    with pytest.raises(AggregationError):

        execute_sample(
            sample,
            config=config,
        )


# ==========================================================
# 26. SIDE AUDIT STRUCTURAL INTEGRITY
# ==========================================================

def test_side_audit_coverage_valid(sample):

    audit = get_side_audit(
        sample.result,
        WorkbookRole.OLD,
        "amount",
    )

    assert_complete_side_coverage(audit)


@pytest.mark.parametrize(
    "changes",
    [
        {
            "examined_rows": (2, 3, 4, 5),
        },
        {
            "examined_rows": (2, 3, 4, 5, 6, 6),
        },
        {
            "examined_rows": (6, 5, 4, 3, 2),
        },
        {
            "contributing_rows": (2, 3, 4, 5),
        },
        {
            "contributing_rows": (2, 3, 4, 5, 6, 6),
        },
        {
            "missing_rows": (2,),
        },
        {
            "invalid_rows": (3,),
        },
        {
            "contributing_rows": (2, 3, 4, 5, 999),
        },
        {
            "value": None,
        },
        {
            "comparison_key": None,
        },
        {
            "status": ABSENT,
        },
        {
            "status": INVALID,
        },
    ],
)
def test_altered_valid_sum_side_audit_rejected(
    sample,
    changes,
):

    audit = get_side_audit(
        sample.result,
        WorkbookRole.OLD,
        "amount",
    )

    altered = replace(
        audit,
        **changes,
    )

    with pytest.raises(AggregationIntegrityError):

        verify_side_audit_coverage(
            altered,
            (2, 3, 4, 5, 6),
        )


def test_valid_sum_with_missing_input_classification_rejected(
    sample,
):

    audit = get_side_audit(
        sample.result,
        WorkbookRole.OLD,
        "amount",
    )

    altered = replace(
        audit,

        contributing_rows=(2, 3, 4, 5),

        missing_rows=(6,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_side_audit_coverage(
            altered,
            audit.examined_rows,
        )


def test_valid_count_must_equal_contributing_count():

    case = make_case(
        [100, None, 200],
        [100],

        method=COUNT,

        comparison_type=EXACT,
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    altered = replace(
        audit,

        value=D("3"),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_side_audit_coverage(
            altered,
            audit.examined_rows,
        )


def test_absent_transaction_cannot_have_certified_zero():

    case = make_case(
        [100],
        [],
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.NEW,
    )

    altered = replace(
        audit,

        value=ZERO,
    )

    with pytest.raises(AggregationIntegrityError):

        verify_side_audit_coverage(
            altered,
            (),
        )


def test_inconsistent_document_cannot_have_certified_value():

    case = make_case(
        [100, 101],
        [100],

        method=CONSISTENT,
    )

    audit = get_side_audit(
        case.result,
        WorkbookRole.OLD,
    )

    altered = replace(
        audit,

        value=D("100"),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_side_audit_coverage(
            altered,
            audit.examined_rows,
        )


# ==========================================================
# 27. COMPLETE AGGREGATION STRUCTURAL INTEGRITY
# ==========================================================

def test_complete_aggregation_verifier_accepts_valid_result(
    sample,
):

    assert verify_aggregation_coverage(
        sample.result
    ) is None


def test_missing_aggregate_transaction_detected(sample):

    altered = replace(
        sample.result,

        transactions=(),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_missing_transaction_audit_detected(sample):

    altered = replace(
        sample.result,

        transaction_audits=(),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_duplicate_transaction_audit_detected(sample):

    altered = replace(
        sample.result,

        transaction_audits=(
            *sample.result.transaction_audits,
            sample.result.transaction_audits[0],
        ),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_missing_aggregate_field_detected(sample):

    transaction = sample.result.transactions[0]

    altered_transaction = replace(
        transaction,

        aggregates=transaction.aggregates[:-1],
    )

    altered = replace(
        sample.result,

        transactions=(altered_transaction,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_reordered_aggregate_fields_detected(sample):

    transaction = sample.result.transactions[0]

    altered_transaction = replace(
        transaction,

        aggregates=tuple(
            reversed(transaction.aggregates)
        ),
    )

    altered = replace(
        sample.result,

        transactions=(altered_transaction,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_missing_field_audit_detected(sample):

    audit = sample.result.transaction_audits[0]

    changed_audit = replace(
        audit,

        fields=audit.fields[:-1],
    )

    altered = replace(
        sample.result,

        transaction_audits=(changed_audit,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_incorrect_transaction_audit_identity_detected(sample):

    audit = sample.result.transaction_audits[0]

    changed_audit = replace(
        audit,

        identity=identity("ALTERED"),
    )

    altered = replace(
        sample.result,

        transaction_audits=(changed_audit,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_replaced_original_matching_tuple_detected(sample):

    transaction = sample.result.transactions[0]

    copied_matches = tuple(
        list(transaction.record_matches)
    )

    assert copied_matches == transaction.record_matches

    assert copied_matches is not transaction.record_matches

    altered_transaction = replace(
        transaction,

        record_matches=copied_matches,
    )

    altered = replace(
        sample.result,

        transactions=(altered_transaction,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_changed_aggregate_difference_detected(sample):

    transaction = sample.result.transactions[0]

    audit = sample.result.transaction_audits[0]

    aggregate = transaction.aggregates[0]

    changed_aggregate = replace(
        aggregate,

        difference=D("999"),
    )

    changed_transaction = replace(
        transaction,

        aggregates=(
            changed_aggregate,
            *transaction.aggregates[1:],
        ),
    )

    changed_field = replace(
        audit.fields[0],

        result=changed_aggregate,
    )

    changed_audit = replace(
        audit,

        fields=(
            changed_field,
            *audit.fields[1:],
        ),
    )

    altered = replace(
        sample.result,

        transactions=(changed_transaction,),

        transaction_audits=(changed_audit,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_changed_contributor_count_detected(sample):

    transaction = sample.result.transactions[0]

    audit = sample.result.transaction_audits[0]

    aggregate = transaction.aggregates[0]

    changed_aggregate = replace(
        aggregate,

        old_contributing_records=999,
    )

    changed_transaction = replace(
        transaction,

        aggregates=(
            changed_aggregate,
            *transaction.aggregates[1:],
        ),
    )

    changed_field = replace(
        audit.fields[0],

        result=changed_aggregate,
    )

    changed_audit = replace(
        audit,

        fields=(
            changed_field,
            *audit.fields[1:],
        ),
    )

    altered = replace(
        sample.result,

        transactions=(changed_transaction,),

        transaction_audits=(changed_audit,),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


def test_changed_side_audit_role_detected(sample):

    transaction_audit = sample.result.transaction_audits[0]

    field_audit = transaction_audit.fields[0]

    changed_side = replace(
        field_audit.old_audit,

        role=WorkbookRole.NEW,
    )

    changed_field = replace(
        field_audit,

        old_audit=changed_side,
    )

    changed_transaction_audit = replace(
        transaction_audit,

        fields=(
            changed_field,
            *transaction_audit.fields[1:],
        ),
    )

    altered = replace(
        sample.result,

        transaction_audits=(
            changed_transaction_audit,
        ),
    )

    with pytest.raises(AggregationIntegrityError):

        verify_aggregation_coverage(altered)


# ==========================================================
# 28. SUMMARY AND PREVIEW VERIFICATION
# ==========================================================

def test_main_aggregation_summary(sample):

    summary = get_aggregation_summary(
        sample.result
    )

    assert summary["aggregation_engine_version"] == "1.0.0"

    assert summary["comparison_mode"] == "Voucher Comparison"

    assert summary["aggregation_enabled"] is True

    assert summary["aggregation_performed"] is True

    assert summary["transactions"] == 1

    assert summary["aggregate_fields"] == 3

    assert summary["matched_aggregates"] == 0

    assert summary["mismatched_aggregates"] == 3

    assert summary["not_comparable_aggregates"] == 0

    assert summary["old_accounted_records"] == 7

    assert summary["new_accounted_records"] == 8


def test_summary_retains_original_item_counts(sample):

    summary = get_aggregation_summary(
        sample.result
    )

    matching = sample.matching

    assert summary["matched_items"] == matching.matched_count

    assert summary["mismatched_items"] == matching.mismatched_count

    assert summary["missing_items"] == matching.missing_count

    assert summary["extra_items"] == matching.extra_count

    assert summary["ambiguous_items"] == matching.ambiguous_count


def test_aggregate_preview_contains_every_configured_field(
    sample,
):

    preview = get_aggregate_preview(
        sample.result
    )

    assert len(preview) == 3

    assert tuple(
        row["Old Field"]
        for row in preview
    ) == (
        "qty",
        "amount",
        "document_total",
    )


def test_aggregate_preview_preserves_decimal_values(sample):

    preview = get_aggregate_preview(
        sample.result
    )

    for row in preview:

        assert isinstance(
            row["Old Value"],
            Decimal,
        )

        assert isinstance(
            row["New Value"],
            Decimal,
        )

        assert isinstance(
            row["Difference"],
            Decimal,
        )


def test_aggregate_differences_only_preview_excludes_matches():

    case = make_case(
        [100],
        [100],
    )

    assert len(
        get_aggregate_preview(case.result)
    ) == 1

    assert get_aggregate_preview(
        case.result,
        differences_only=True,
    ) == ()


def test_differences_preview_retains_review_status():

    case = make_case(
        [None],
        [0],
    )

    preview = get_aggregate_preview(
        case.result,

        differences_only=True,
    )

    assert len(preview) == 1

    assert preview[0]["Status"] == NOT_COMPARABLE.value

    assert preview[0]["Old Value"] is None

    assert preview[0]["New Value"] == ZERO


def test_aggregate_side_audit_preview_count(sample):

    preview = get_aggregate_audit_preview(
        sample.result
    )

    assert len(preview) == 6


def test_document_continuation_rows_visible_in_preview(sample):

    preview = get_aggregate_audit_preview(
        sample.result
    )

    row = next(
        row

        for row in preview

        if (
            row["Workbook Role"] == WorkbookRole.NEW.value
            and row["Field"] == "Grand Total"
        )
    )

    assert row["Examined Records"] == 5

    assert row["Contributing Records"] == 1

    assert row["Missing Records"] == 4

    assert row["Missing Excel Rows"] == (
        3, 4, 5, 6
    )


# ==========================================================
# 29. INVALID INPUT VALIDATION
# ==========================================================

@pytest.mark.parametrize(
    "argument",
    [
        "old_data",
        "new_data",
        "mapping_data",
        "config",
    ],
)
@pytest.mark.parametrize(
    "value",
    [None, {}, [], "invalid"],
)
def test_invalid_aggregation_inputs_rejected(
    sample,
    argument,
    value,
):

    with pytest.raises(AggregationError):

        execute_sample(
            sample,

            **{argument: value},
        )


@pytest.mark.parametrize(
    "value",
    [None, 0, 1, "True", []],
)
def test_invalid_mapping_completeness_flag_rejected(
    sample,
    value,
):

    with pytest.raises(AggregationError):

        execute_sample(
            sample,

            require_all_mappings=value,
        )


@pytest.mark.parametrize(
    "value",
    [None, 0, 1, "True", []],
)
def test_invalid_differences_only_flag_rejected(
    sample,
    value,
):

    with pytest.raises(AggregationError):

        get_aggregate_preview(
            sample.result,

            differences_only=value,
        )


@pytest.mark.parametrize(
    "value",
    [{}, [], "invalid", 100],
)
def test_invalid_supplied_matching_result_rejected(
    sample,
    value,
):

    with pytest.raises(AggregationError):

        execute_sample(
            sample,

            matching_result=value,
        )


@pytest.mark.parametrize(
    "function",
    [
        get_aggregation_summary,
        get_aggregate_preview,
        get_aggregate_audit_preview,
        verify_aggregation_coverage,
    ],
)
def test_invalid_complete_result_rejected(function):

    with pytest.raises(AggregationError):

        function(None)


def test_invalid_side_audit_rejected():

    with pytest.raises(AggregationIntegrityError):

        verify_side_audit_coverage(
            None,
            (),
        )


def test_invalid_workbook_role_for_calculation(sample):

    group = sample.matching.grouping.old_result.groups[0]

    rule = sample.config.field_rules[0]

    with pytest.raises(AggregationIntegrityError):

        calculate_aggregate_side(
            sample.new_data,

            group,

            rule,
        )


def test_none_aggregation_rule_not_directly_calculated(sample):

    rule = replace(
        sample.config.field_rules[0],

        aggregation_method=NONE,
    )

    group = sample.matching.grouping.old_result.groups[0]

    with pytest.raises(AggregationError):

        calculate_aggregate_side(
            sample.old_data,

            group,

            rule,
        )


# ==========================================================
# 30. ORIGINAL WORKBOOK PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_original_workbook_fingerprint_unchanged(
    sample,
    side,
):

    execute_sample(sample)

    content = getattr(
        sample,
        f"{side}_content",
    )

    original_hash = getattr(
        sample,
        f"{side}_hash",
    )

    assert calculate_fingerprint(
        content
    ) == original_hash


def test_original_old_workbook_model_unchanged(sample):

    fresh = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        "Data",
    )

    assert sample.old_data == fresh


def test_original_new_workbook_model_unchanged(sample):

    fresh = read_new_workbook(
        sample.new_content,
        "new.xlsx",
        "Data",
    )

    assert sample.new_data == fresh


def test_original_mapping_model_unchanged(sample):

    fresh = read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        "Data",
    )

    assert sample.mapping_data == fresh


def test_repeated_aggregation_is_deterministic(sample):

    first = execute_sample(sample)

    second = execute_sample(sample)

    assert first == second

    assert first == sample.result


def test_aggregation_does_not_create_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        tmp_path.rglob("*")
    )

    result = execute_sample(sample)

    get_aggregation_summary(result)

    get_aggregate_preview(result)

    get_aggregate_audit_preview(result)

    verify_aggregation_coverage(result)

    after = set(
        tmp_path.rglob("*")
    )

    assert before == after


# ==========================================================
# 31. PERMANENT PRECISION-SAFE 20,000-RECORD WORKLOAD
# ==========================================================

def test_large_precision_safe_aggregation_workload():
    """
    Aggregate 10,000 old and 10,000 new original rows.

    Duplicate source records are deliberately preserved.

    One new record differs by exactly 1E-20.

    Caller Decimal precision is deliberately reduced to 3.

    No hardware-dependent runtime threshold is imposed.
    """

    old_rows = [
        [
            "PO-1",
            "ITEM-A",
            "0.01",
            "Original",
        ]

        for _ in range(10_000)
    ]

    new_rows = [
        [
            "PO-1",
            "ITEM-A",
            "0.01",
            "Updated",
        ]

        for _ in range(9_999)
    ]

    new_rows.append(
        [
            "PO-1",
            "ITEM-A",
            "0.01000000000000000001",
            "Changed amount",
        ]
    )

    new_rows.reverse()

    case = make_case(
        [],
        [],

        old_rows=old_rows,

        new_rows=new_rows,

        execute=False,
    )

    started = perf_counter()

    with localcontext() as context:

        context.prec = 3

        result = execute_case(case)

        aggregate = get_aggregate(result)

        assert aggregate.old_value == D("100")

        assert aggregate.new_value == D(
            "100.00000000000000000001"
        )

        assert aggregate.difference == D("1E-20")

        assert aggregate.status == MISMATCHED

        assert aggregate.old_contributing_records == 10_000

        assert aggregate.new_contributing_records == 10_000

        matching = result.item_matching_result

        assert matching.matched_count == 9_999

        assert matching.mismatched_count == 1

        assert matching.ambiguous_count == 0

        assert matching.missing_count == 0

        assert matching.extra_count == 0

        assert_complete_coverage(
            result,
            10_000,
            10_000,
        )

        audit = get_field_audit(result)

        assert audit.old_audit.examined_rows == (
            case.old_data.excel_rows
        )

        assert audit.new_audit.examined_rows == (
            case.new_data.excel_rows
        )

        assert context.prec == 3

    elapsed = perf_counter() - started

    print(
        "20,000-original-record aggregation workload: "
        f"{elapsed:.3f} seconds"
    )

    print(
        "Exact aggregate difference:",
        aggregate.difference,
    )
