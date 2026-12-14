
"""
Permanent automated tests for the Complete Comparison Engine.

Version: 1.0.0

Coverage:
    - Complete three-workbook integration.
    - Dynamic mapping and physical column configuration.
    - Sheet and Voucher comparison scope.
    - Original workbook reuse.
    - Duplicate-aware matching and conservative ambiguity.
    - Configured Voucher aggregation.
    - Authoritative inheritance settings.
    - Complete original record accounting.
    - Mapping authorization and partial mapping protection.
    - Grouping diagnostic compatibility.
    - Consolidated validation findings.
    - Summary method compatibility.
    - Complete original record previews.
    - Exact Decimal arithmetic.
    - Structural pipeline tampering detection.
    - Prevention of premature integrity certification.
    - Permanent 20,000-original-record workload.

All workbook fixtures are synthetic and generated in memory.
No confidential ERP data is required.
"""

from dataclasses import replace
from decimal import Decimal, localcontext
from io import BytesIO
from time import perf_counter
from types import SimpleNamespace

import pytest

from openpyxl import Workbook

import core.data_comparison.comparison_engine as engine
import core.data_comparison.aggregation_engine as aggregation_engine

from core.data_comparison.models import (
    DataComparisonError,
    ColumnPair,
    ColumnMappingPlan,
    ComparisonConfig,
    ComparisonMode,
    ComparisonStatus,
    ComparisonResult,
    FieldComparisonRule,
    ValueComparisonType,
    AggregationMethod,
    FieldStatus,
    MatchStatus,
    WorkbookRole,
    IntegrityCheck,
    IntegrityReport,
    ValidationFinding,
    ValidationSeverity,
)

from core.data_comparison.excel_reader import (
    calculate_fingerprint,
    read_old_workbook,
    read_new_workbook,
    read_mapping_workbook,
)

from core.data_comparison.comparison_engine import (
    COMPARISON_ENGINE_VERSION,
    ComparisonEngineError,
    ComparisonPipelineIntegrityError,
    ComparisonWorkbooks,
    PreparedComparison,
    ComparisonExecution,
    load_comparison_workbooks,
    prepare_comparison,
    prepare_transaction_selection,
    format_transaction_identity,
    get_available_transactions,
    execute_prepared_comparison,
    execute_comparison,
    run_workbook_comparison,
    change_comparison_scope,
    determine_observed_status,
    verify_pipeline_coverage,
    get_comparison_summary,
    get_comparison_record_preview,
    get_field_difference_preview,
    get_unassigned_record_preview,
    get_unselected_record_preview,
    get_comparison_transaction_preview,
    get_comparison_aggregate_preview,
    get_comparison_aggregate_audit_preview,
    get_comparison_mapping_summary,
    get_comparison_mapping_preview,
    get_comparison_findings_preview,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

D = Decimal

ZERO = D("0")

SHEET = ComparisonMode.SHEET

VOUCHER = ComparisonMode.VOUCHER

EXACT = ValueComparisonType.EXACT

NUMERIC = ValueComparisonType.NUMERIC

TEXT = ValueComparisonType.TEXT

SUM = AggregationMethod.SUM

COUNT = AggregationMethod.COUNT

CONSISTENT = AggregationMethod.CONSISTENT_VALUE

NONE = AggregationMethod.NONE

FULLY_MATCHED = ComparisonStatus.FULLY_MATCHED

DIFFERENCES_FOUND = ComparisonStatus.DIFFERENCES_FOUND

REVIEW_REQUIRED = ComparisonStatus.REVIEW_REQUIRED

NOT_STARTED = ComparisonStatus.NOT_STARTED

BLOCKED = ComparisonStatus.BLOCKED

WARNING = ValidationSeverity.WARNING

INFO = ValidationSeverity.INFO

ERROR = ValidationSeverity.ERROR


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def make_workbook(rows, sheet_name="Data"):
    """Create a synthetic Excel workbook entirely in memory."""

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


def load_workbooks(
    old_rows,
    new_rows,
    mapping_rows,
    **options,
):
    return load_comparison_workbooks(
        make_workbook(old_rows),
        "old.xlsx",
        "Data",

        make_workbook(new_rows),
        "new.xlsx",
        "Data",

        make_workbook(mapping_rows),
        "mapping.xlsx",
        "Data",

        **options,
    )


def simple_case(
    old_values,
    new_values,
    *,
    mode=SHEET,
    method=SUM,
    comparison_type=NUMERIC,
    tolerance=ZERO,
    partial_mapping=False,
    old_rows=None,
    new_rows=None,
    selected="PO-1",
    inherit_old=False,
    inherit_new=False,
    execute=True,
):

    headers = ["ID", "Item", "Value", "Remarks"]

    if old_rows is None:
        old_rows = [
            ["PO-1", f"ITEM-{index}", value, "Old"]

            for index, value in enumerate(old_values)
        ]

    if new_rows is None:
        new_rows = [
            ["PO-1", f"ITEM-{index}", value, "New"]

            for index, value in enumerate(new_values)
        ]

    mapping_rows = [
        ["Old", "New"],
        ["Value", "Value"],
    ]

    if partial_mapping:
        mapping_rows.append(
            ["Remarks", "Missing New Header"]
        )

    workbooks = load_workbooks(
        [headers, *old_rows],
        [headers, *new_rows],
        mapping_rows,
    )

    config = ComparisonConfig(
        mode=mode,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        selected_identity=(
            identity(selected)
            if mode == VOUCHER
            else None
        ),

        inherit_old_parent_id=inherit_old,

        inherit_new_parent_id=inherit_new,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(
                    3,
                    3,
                    comparison_type,
                ),

                numeric_tolerance=tolerance,

                aggregation_method=method,
            ),
        ),
    )

    execution = None

    if execute:
        execution = execute_comparison(
            workbooks,
            config,
        )

    return SimpleNamespace(
        workbooks=workbooks,
        config=config,
        execution=execution,
    )


def find_transaction(execution, value):

    return next(
        transaction
        for transaction in execution.result.transactions
        if transaction.identity == identity(value)
    )


def find_aggregate(execution, field_name):

    return next(
        aggregate
        for aggregate in execution.aggregation_result.aggregates
        if aggregate.old_column.name == field_name
    )


def matching_counts(execution):

    matching = execution.item_matching_result

    return (
        matching.matched_count,
        matching.mismatched_count,
        matching.missing_count,
        matching.extra_count,
        matching.ambiguous_count,
    )


def assert_pending_verification(execution):

    assert not execution.integrity_verified

    assert not execution.can_export_report

    assert not execution.result.is_fully_matched

    assert not (
        execution.result.integrity_report
        .verification_completed
    )

    assert execution.result.integrity_report.checks == ()

    assert execution.result.integrity_report.findings == ()


def assert_complete_original_coverage(execution):

    for role, workbook, unassigned, unselected in (
        (
            WorkbookRole.OLD,

            execution.workbooks.old_data,

            execution.result.old_unassigned_records,

            execution.old_unselected_records,
        ),
        (
            WorkbookRole.NEW,

            execution.workbooks.new_data,

            execution.result.new_unassigned_records,

            execution.new_unselected_records,
        ),
    ):

        compared = []

        for transaction in execution.result.transactions:

            for match in transaction.record_matches:

                record = (
                    match.old_record
                    if role == WorkbookRole.OLD
                    else match.new_record
                )

                if record is not None:
                    compared.append(record)

        accounted = (
            tuple(compared)
            + unassigned
            + unselected
        )

        expected_index = {
            record.excel_row: record
            for record in workbook.records
        }

        actual_rows = [
            record.excel_row
            for record in accounted
        ]

        # Every physical source row must appear once.

        assert len(actual_rows) == workbook.row_count

        assert len(actual_rows) == len(set(actual_rows))

        assert set(actual_rows) == set(expected_index)

        # The original SourceRecord object must remain
        # attached to each accounting category.

        for record in accounted:

            assert record.role == role

            assert record.record is (
                expected_index[record.excel_row]
            )

    assert (
        execution.old_original_accounted_records
        == execution.workbooks.old_record_count
    )

    assert (
        execution.new_original_accounted_records
        == execution.workbooks.new_record_count
    )

    assert verify_pipeline_coverage(execution) is None

    assert_pending_verification(execution)


def assert_findings_contain(execution, code):

    findings = get_comparison_findings_preview(
        execution
    )

    assert any(
        finding["Code"] == code
        for finding in findings
    )


# ==========================================================
# 3. MAIN SYNTHETIC ERP FIXTURE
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

            ["00111", "X", 10, 100, 300, "Old X1"],
            ["00111", "X", 20, 200, 300, "Old X2"],

            ["00112", "Y", 1, 50, 50, "Exact match"],

            ["00113", "Z", 2, 80, 80, "Old only"],

            [None, "ORPHAN", 10, 99999, 99999, "Orphan"],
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

            [7, "C", "00110", 3700, 700, "New C"],
            [10, "A", None, 3700, 1000, "New A1"],
            [0, "E", None, 3700, 0, "Extra E"],
            [10, "A", None, 3700, 1000, "New A2"],
            [20, "B", None, 3700, 1000, "New B"],

            [12, "X", "00111", 300, 120, "New X1"],
            [18, "X", None, 300, 180, "New X2"],

            [1, "Y", "00112", 50, 50, "Different remarks"],

            [3, "Z", "00114", 90, 90, "New only"],

            [None, None, None, None, None, None],

            [20, "ORPHAN", None, 88888, 88888, "Orphan"],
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

    workbooks = load_comparison_workbooks(
        old_content,
        "old.xlsx",
        "Data",

        new_content,
        "new.xlsx",
        "Data",

        mapping_content,
        "mapping.xlsx",
        "Data",
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 3),

        item_key=ColumnPair(2, 2),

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

    preparation = prepare_comparison(
        workbooks,
        config,
    )

    sheet = execute_prepared_comparison(
        preparation
    )

    vouchers = {
        value: change_comparison_scope(
            sheet,
            VOUCHER,
            selected_identity=identity(value),
        )

        for value in (
            "00110",
            "00111",
            "00112",
            "00113",
            "00114",
        )
    }

    return SimpleNamespace(
        old_content=old_content,
        new_content=new_content,
        mapping_content=mapping_content,

        old_hash=calculate_fingerprint(old_content),
        new_hash=calculate_fingerprint(new_content),
        mapping_hash=calculate_fingerprint(mapping_content),

        workbooks=workbooks,
        config=config,
        preparation=preparation,
        sheet=sheet,
        vouchers=vouchers,
        voucher=vouchers["00110"],
    )


# ==========================================================
# 4. MODULE AND MODEL COMPATIBILITY
# ==========================================================

def test_comparison_engine_version():

    assert COMPARISON_ENGINE_VERSION == "1.0.0"


def test_original_workbook_container_model(sample):

    assert isinstance(
        sample.workbooks,
        ComparisonWorkbooks,
    )


def test_prepared_comparison_model(sample):

    assert isinstance(
        sample.preparation,
        PreparedComparison,
    )


def test_execution_model(sample):

    assert isinstance(
        sample.sheet,
        ComparisonExecution,
    )


def test_existing_comparison_result_model_used(sample):

    assert isinstance(
        sample.sheet.result,
        ComparisonResult,
    )


def test_original_workbook_counts(sample):

    assert sample.workbooks.old_record_count == 10

    assert sample.workbooks.new_record_count == 11

    assert sample.workbooks.total_original_records == 21


def test_original_mapping_entries_retained(sample):

    assert sample.workbooks.mapping_data.mapping_count == 3


def test_authoritative_configuration_retained(sample):

    assert sample.sheet.config == sample.config

    assert sample.sheet.result.config == sample.config

    assert sample.sheet.item_matching_result.config == (
        sample.config
    )


def test_authorized_mapping_plan_retained(sample):

    assert sample.sheet.mapping_plan == (
        sample.preparation.mapping_plan
    )

    assert sample.sheet.result.mapping_plan == (
        sample.sheet.mapping_plan
    )


def test_original_grouping_reference_retained(sample):

    assert sample.sheet.grouping is (
        sample.sheet.item_matching_result.grouping
    )


def test_existing_summary_method_is_callable(sample):
    """Regression protection for Phase 10.1 summary defect."""

    assert callable(sample.sheet.result.summary)

    assert isinstance(
        sample.sheet.result.summary(),
        dict,
    )


def test_complete_summary_uses_existing_model_method(
    sample,
    monkeypatch,
):

    original = ComparisonResult.summary

    calls = []

    def tracked_summary(result):

        calls.append(result)

        return original(result)

    monkeypatch.setattr(
        ComparisonResult,
        "summary",
        tracked_summary,
    )

    summary = get_comparison_summary(
        sample.sheet
    )

    assert isinstance(summary, dict)

    assert calls

    assert any(
        result is sample.sheet.result
        for result in calls
    )


# ==========================================================
# 5. WORKBOOK LOADING AND DIRECT PIPELINE
# ==========================================================

def test_direct_excel_bytes_pipeline_equivalence(sample):

    execution = run_workbook_comparison(
        sample.old_content,
        "old.xlsx",
        "Data",

        sample.new_content,
        "new.xlsx",
        "Data",

        sample.mapping_content,
        "mapping.xlsx",
        "Data",

        sample.config,
    )

    assert execution.result == sample.sheet.result

    assert_complete_original_coverage(execution)


def test_loaded_workbooks_pipeline_equivalence(sample):

    execution = execute_comparison(
        sample.workbooks,
        sample.config,
    )

    assert execution.result == sample.sheet.result


def test_prepared_pipeline_equivalence(sample):

    execution = execute_prepared_comparison(
        sample.preparation
    )

    assert execution.result == sample.sheet.result


def test_independent_header_and_data_start_rows():

    workbooks = load_workbooks(
        [
            ["Old ERP export"],
            ["ID", "Item", "Amount"],
            ["Metadata row"],
            ["00110", "A", 100],
        ],
        [
            ["New ERP export"],
            ["Additional information"],
            ["Value", "Item", "Voucher"],
            ["Metadata row"],
            [120, "A", "00110"],
        ],
        [
            ["Mapping instructions"],
            ["Old", "New"],
            ["Amount", "Value"],
        ],

        old_header_row=2,
        old_data_start_row=4,

        new_header_row=3,
        new_data_start_row=5,

        mapping_header_row=2,
        mapping_data_start_row=3,
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 3),

        item_key=ColumnPair(2, 2),

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 1, NUMERIC)
            ),
        ),
    )

    execution = execute_comparison(
        workbooks,
        config,
    )

    assert workbooks.old_data.excel_rows == (4,)

    assert workbooks.new_data.excel_rows == (5,)

    field = (
        execution.result.transactions[0]
        .record_matches[0]
        .fields[0]
    )

    assert field.old_column.excel_column == 3

    assert field.new_column.excel_column == 1

    assert field.numeric_difference == D("20")

    assert_complete_original_coverage(execution)


def test_dynamic_mapping_column_positions():

    old_content = make_workbook(
        [
            ["ID", "Item", "Amount"],
            ["PO-1", "A", 100],
        ]
    )

    new_content = make_workbook(
        [
            ["ID", "Item", "Value"],
            ["PO-1", "A", 120],
        ]
    )

    mapping_content = make_workbook(
        [
            ["Notes", "New", "Unused", "Old"],
            ["Map amount", "Value", None, "Amount"],
        ]
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        mapping_old_column=4,

        mapping_new_column=2,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 3, NUMERIC)
            ),
        ),
    )

    execution = run_workbook_comparison(
        old_content,
        "old.xlsx",
        "Data",

        new_content,
        "new.xlsx",
        "Data",

        mapping_content,
        "mapping.xlsx",
        "Data",

        config,
    )

    assert execution.mapping_plan.resolved_count == 1

    field = (
        execution.result.transactions[0]
        .record_matches[0]
        .fields[0]
    )

    assert field.old_column.name == "Amount"

    assert field.new_column.name == "Value"

    assert field.numeric_difference == D("20")


@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_invalid_excel_bytes_rejected(sample, side):

    contents = {
        "old": sample.old_content,
        "new": sample.new_content,
        "mapping": sample.mapping_content,
    }

    contents[side] = b"Not a valid Excel workbook"

    with pytest.raises(DataComparisonError):

        run_workbook_comparison(
            contents["old"],
            "old.xlsx",
            "Data",

            contents["new"],
            "new.xlsx",
            "Data",

            contents["mapping"],
            "mapping.xlsx",
            "Data",

            sample.config,
        )


@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_unknown_worksheet_rejected(sample, side):

    names = {
        "old": "Data",
        "new": "Data",
        "mapping": "Data",
    }

    names[side] = "UNKNOWN_SHEET"

    with pytest.raises(DataComparisonError):

        load_comparison_workbooks(
            sample.old_content,
            "old.xlsx",
            names["old"],

            sample.new_content,
            "new.xlsx",
            names["new"],

            sample.mapping_content,
            "mapping.xlsx",
            names["mapping"],
        )


# ==========================================================
# 6. TRANSACTION SELECTION AND SEARCH
# ==========================================================

def test_complete_transaction_union(sample):

    options = get_available_transactions(
        sample.preparation
    )

    assert len(options) == 5

    assert {
        option["Identity"]
        for option in options
    } == {
        identity("00110"),
        identity("00111"),
        identity("00112"),
        identity("00113"),
        identity("00114"),
    }


@pytest.mark.parametrize(
    "value,old_count,new_count,availability",
    [
        ("00110", 5, 5, "Both Workbooks"),
        ("00111", 2, 2, "Both Workbooks"),
        ("00112", 1, 1, "Both Workbooks"),
        ("00113", 1, 0, "Old Only"),
        ("00114", 0, 1, "New Only"),
    ],
)
def test_transaction_selection_counts(
    sample,
    value,
    old_count,
    new_count,
    availability,
):

    option = next(
        row
        for row in get_available_transactions(
            sample.preparation
        )
        if row["Identity"] == identity(value)
    )

    assert option["Label"] == value

    assert option["Old Records"] == old_count

    assert option["New Records"] == new_count

    assert option["Availability"] == availability


@pytest.mark.parametrize(
    "search,expected",
    [
        ("", 5),
        ("00110", 1),
        ("0011", 5),
        ("00112", 1),
        ("UNKNOWN", 0),
        (" 00113 ", 1),
        ("TEXT", 5),
        ("text", 5),
    ],
)
def test_transaction_search(sample, search, expected):

    assert len(
        get_available_transactions(
            sample.preparation,
            search=search,
        )
    ) == expected


def test_search_does_not_modify_grouping(sample):

    original = sample.preparation.grouping

    get_available_transactions(
        sample.preparation,
        search="00110",
    )

    assert sample.preparation.grouping is original

    assert original.transaction_count == 5


def test_prepare_selection_from_voucher_configuration(sample):

    preparation = prepare_transaction_selection(
        sample.workbooks,
        sample.voucher.config,
    )

    assert preparation.config.mode == SHEET

    assert preparation.config.selected_identity is None

    assert preparation.available_transaction_count == 5

    assert sample.voucher.config.mode == VOUCHER

    assert sample.voucher.config.selected_identity == (
        identity("00110")
    )


@pytest.mark.parametrize(
    "value",
    ["00110", "PO-001", "A-100", "0"],
)
def test_display_identity_preserves_original_text(value):

    assert format_transaction_identity(
        identity(value)
    ) == value


@pytest.mark.parametrize(
    "value",
    [
        None,
        "",
        [],
        (),
        ("text",),
        (("text",),),
        (("text", 100),),
    ],
)
def test_invalid_display_identity_rejected(value):

    with pytest.raises(ComparisonEngineError):

        format_transaction_identity(value)


def test_display_label_is_not_the_selection_identity():

    text_identity = (("text", "1"),)

    numeric_identity = (("numeric", "1"),)

    assert format_transaction_identity(
        text_identity
    ) == format_transaction_identity(
        numeric_identity
    )

    assert text_identity != numeric_identity


def test_numeric_and_text_transaction_ids_remain_separate():

    workbooks = load_workbooks(
        [
            ["ID", "Item", "Value"],
            [110, "A", 100],
            ["110", "A", 200],
            ["00110", "A", 300],
        ],
        [
            ["ID", "Item", "Value"],
            [110, "A", 100],
            ["110", "A", 200],
            ["00110", "A", 300],
        ],
        [
            ["Old", "New"],
            ["Value", "Value"],
        ],
    )

    config = ComparisonConfig(
        mode=SHEET,
        primary_key=ColumnPair(1, 1),
        item_key=ColumnPair(2, 2),
    )

    execution = execute_comparison(
        workbooks,
        config,
    )

    options = get_available_transactions(
        execution.preparation
    )

    assert len(options) == 3

    assert len({
        option["Identity"]
        for option in options
    }) == 3

    assert any(
        option["Identity"] == identity("00110")
        for option in options
    )

    assert execution.item_matching_result.matched_count == 3


# ==========================================================
# 7. COMPLETE SHEET COMPARISON
# ==========================================================

def test_sheet_comparison_all_transactions(sample):

    assert len(sample.sheet.result.transactions) == 5

    assert sample.sheet.result.old_compared_records == 9

    assert sample.sheet.result.new_compared_records == 9


def test_sheet_financial_aggregation_never_executed(
    sample,
    monkeypatch,
):

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Sheet Comparison attempted financial aggregation."
        )

    monkeypatch.setattr(
        aggregation_engine,
        "calculate_aggregate_side",
        forbidden,
    )

    execution = execute_comparison(
        sample.workbooks,
        sample.config,
    )

    assert execution.aggregation_result.aggregate_count == 0

    assert all(
        transaction.aggregates == ()
        for transaction in execution.result.transactions
    )


def test_sheet_preserves_aggregation_preferences(sample):

    assert sample.sheet.config.field_rules == (
        sample.config.field_rules
    )

    assert not (
        sample.sheet.aggregation_result
        .aggregation_performed
    )


def test_sheet_contains_no_unselected_records(sample):

    assert sample.sheet.old_unselected_records == ()

    assert sample.sheet.new_unselected_records == ()


def test_sheet_unassigned_records_preserved(sample):

    assert len(
        sample.sheet.result.old_unassigned_records
    ) == 1

    assert len(
        sample.sheet.result.new_unassigned_records
    ) == 2


def test_sheet_original_record_coverage(sample):

    assert_complete_original_coverage(
        sample.sheet
    )


def test_corrected_main_sheet_matching_counts(sample):
    """Regression protection for incorrect Phase 10.1 expectations."""

    assert matching_counts(sample.sheet) == (
        1,  # Exact matched pairs.
        2,  # Mismatched pairs.
        2,  # Missing old records.
        2,  # Additional new records.
        8,  # Ambiguous original records.
    )

    assert sample.sheet.item_matching_result.paired_count == 3


@pytest.mark.parametrize(
    "value,expected",
    [
        ("00110", (0, 2, 1, 1, 4)),
        ("00111", (0, 0, 0, 0, 4)),
        ("00112", (1, 0, 0, 0, 0)),
        ("00113", (0, 0, 1, 0, 0)),
        ("00114", (0, 0, 0, 1, 0)),
    ],
)
def test_corrected_transaction_matching_outcomes(
    sample,
    value,
    expected,
):

    transaction = find_transaction(
        sample.sheet,
        value,
    )

    actual = (
        transaction.matched_count,
        transaction.mismatched_count,
        transaction.missing_count,
        transaction.extra_count,
        transaction.ambiguous_count,
    )

    assert actual == expected


def test_ambiguous_records_are_never_arbitrarily_paired(
    sample,
):

    ambiguous = [
        match

        for transaction in sample.sheet.result.transactions

        for match in transaction.record_matches

        if match.status == MatchStatus.AMBIGUOUS
    ]

    assert len(ambiguous) == 8

    for match in ambiguous:

        assert (
            (match.old_record is None)
            != (match.new_record is None)
        )

        assert match.fields == ()


def test_every_paired_record_compares_all_mapped_fields(
    sample,
):

    for transaction in sample.sheet.result.transactions:

        for match in transaction.record_matches:

            if (
                match.old_record is not None
                and match.new_record is not None
            ):

                assert len(match.fields) == 3

                assert {
                    field.old_column.name
                    for field in match.fields
                } == {
                    "qty",
                    "amount",
                    "document_total",
                }


def test_unmapped_remarks_do_not_affect_matching(sample):

    transaction = find_transaction(
        sample.sheet,
        "00112",
    )

    assert transaction.matched_count == 1

    match = transaction.record_matches[0]

    assert (
        match.old_record.record.cells[5].value
        != match.new_record.record.cells[5].value
    )

    assert all(
        field.status == FieldStatus.MATCHED
        for field in match.fields
    )


# ==========================================================
# 8. DUPLICATE MULTIPLICITY AND AMBIGUITY
# ==========================================================

@pytest.mark.parametrize(
    "old_count,new_count",
    [
        (old_count, new_count)

        for old_count in range(1, 5)

        for new_count in range(1, 5)
    ],
)
def test_exact_duplicate_multiplicity(
    old_count,
    new_count,
):

    case = simple_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Old duplicate"]
            for _ in range(old_count)
        ],

        new_rows=[
            ["PO-1", "A", 100, "New duplicate"]
            for _ in range(new_count)
        ],
    )

    assert matching_counts(case.execution) == (
        min(old_count, new_count),
        0,
        max(old_count - new_count, 0),
        max(new_count - old_count, 0),
        0,
    )

    assert_complete_original_coverage(
        case.execution
    )


def test_unique_residual_match_after_exact_duplicates():

    case = simple_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Old 1"],
            ["PO-1", "A", 100, "Old 2"],
            ["PO-1", "A", 200, "Old 3"],
        ],

        new_rows=[
            ["PO-1", "A", 210, "New 3"],
            ["PO-1", "A", 100, "New 1"],
            ["PO-1", "A", 100, "New 2"],
        ],
    )

    assert matching_counts(case.execution) == (
        2, 1, 0, 0, 0
    )

    assert_complete_original_coverage(
        case.execution
    )


def test_multiple_residual_candidates_remain_ambiguous():

    case = simple_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Old 1"],
            ["PO-1", "A", 200, "Old 2"],
        ],

        new_rows=[
            ["PO-1", "A", 110, "New 1"],
            ["PO-1", "A", 190, "New 2"],
        ],
    )

    assert matching_counts(case.execution) == (
        0, 0, 0, 0, 4
    )

    assert case.execution.observed_status == (
        REVIEW_REQUIRED
    )


def test_additional_line_identity_resolves_duplicate_items():

    workbooks = load_workbooks(
        [
            ["ID", "Item", "Line", "Value"],
            ["PO-1", "A", "L1", 100],
            ["PO-1", "A", "L2", 200],
        ],
        [
            ["ID", "Item", "Line", "Value"],
            ["PO-1", "A", "L2", 190],
            ["PO-1", "A", "L1", 110],
        ],
        [
            ["Old", "New"],
            ["Value", "Value"],
        ],
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        line_identity_columns=(
            ColumnPair(3, 3),
        ),

        field_rules=(
            FieldComparisonRule(
                ColumnPair(4, 4, NUMERIC)
            ),
        ),
    )

    execution = execute_comparison(
        workbooks,
        config,
    )

    assert matching_counts(execution) == (
        0, 2, 0, 0, 0
    )

    for match in execution.result.record_matches:

        assert match.old_record.line_identity == (
            match.new_record.line_identity
        )

    assert_complete_original_coverage(execution)


def test_incomplete_item_identity_requires_review():

    case = simple_case(
        [],
        [],

        old_rows=[
            ["PO-1", None, 100, "Missing item key"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Valid item key"],
        ],
    )

    assert case.execution.item_matching_result.paired_count == 0

    assert (
        case.execution.item_matching_result.ambiguous_count
        > 0
    )

    assert case.execution.observed_status == REVIEW_REQUIRED

    assert_complete_original_coverage(
        case.execution
    )


# ==========================================================
# 9. VOUCHER COMPARISON SCOPE
# ==========================================================

@pytest.mark.parametrize(
    "value,old_count,new_count",
    [
        ("00110", 5, 5),
        ("00111", 2, 2),
        ("00112", 1, 1),
        ("00113", 1, 0),
        ("00114", 0, 1),
    ],
)
def test_selected_voucher_scope(
    sample,
    value,
    old_count,
    new_count,
):

    execution = sample.vouchers[value]

    assert len(execution.result.transactions) == 1

    assert execution.result.transactions[0].identity == (
        identity(value)
    )

    assert execution.result.old_compared_records == old_count

    assert execution.result.new_compared_records == new_count

    assert len(
        execution.old_unselected_records
    ) == 9 - old_count

    assert len(
        execution.new_unselected_records
    ) == 9 - new_count

    assert_complete_original_coverage(execution)


def test_voucher_preserves_matching_outcomes_from_sheet(
    sample,
):

    original = find_transaction(
        sample.sheet,
        "00110",
    )

    selected = sample.voucher.result.transactions[0]

    assert selected.record_matches == original.record_matches


def test_unselected_records_are_not_missing_or_extra(sample):

    matching = sample.voucher.item_matching_result

    assert matching.missing_count == 1

    assert matching.extra_count == 1

    assert len(sample.voucher.old_unselected_records) == 4

    assert len(sample.voucher.new_unselected_records) == 4


def test_unselected_records_retain_physical_row_order(sample):

    for records in (
        sample.voucher.old_unselected_records,
        sample.voucher.new_unselected_records,
    ):

        rows = tuple(
            record.excel_row
            for record in records
        )

        assert rows == tuple(sorted(rows))


def test_voucher_mode_without_aggregation_preferences():

    case = simple_case(
        [100],
        [100],

        mode=VOUCHER,

        method=NONE,
    )

    assert case.execution.aggregation_result.aggregate_count == 0

    assert not (
        case.execution.aggregation_result
        .aggregation_performed
    )

    assert_pending_verification(
        case.execution
    )


def test_unknown_voucher_selection_rejected(sample):

    with pytest.raises(DataComparisonError):

        change_comparison_scope(
            sample.sheet,

            VOUCHER,

            selected_identity=identity("UNKNOWN"),
        )


def test_voucher_requires_selected_identity(sample):

    with pytest.raises(ComparisonEngineError):

        change_comparison_scope(
            sample.sheet,
            VOUCHER,
        )


def test_sheet_rejects_selected_identity(sample):

    with pytest.raises(ComparisonEngineError):

        change_comparison_scope(
            sample.voucher,

            SHEET,

            selected_identity=identity("00110"),
        )


# ==========================================================
# 10. ORIGINAL WORKBOOK REUSE
# ==========================================================

def test_scope_change_reuses_original_workbooks(sample):

    execution = change_comparison_scope(
        sample.sheet,

        VOUCHER,

        selected_identity=identity("00110"),
    )

    assert execution.workbooks is sample.workbooks

    assert execution.workbooks.old_data is (
        sample.workbooks.old_data
    )

    assert execution.workbooks.new_data is (
        sample.workbooks.new_data
    )

    assert execution.workbooks.mapping_data is (
        sample.workbooks.mapping_data
    )


def test_scope_change_never_reloads_excel(
    sample,
    monkeypatch,
):

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Original Excel workbook was unnecessarily reloaded."
        )

    for name in (
        "read_old_workbook",
        "read_new_workbook",
        "read_mapping_workbook",
    ):

        monkeypatch.setattr(
            engine,
            name,
            forbidden,
        )

    voucher = change_comparison_scope(
        sample.sheet,

        VOUCHER,

        selected_identity=identity("00110"),
    )

    restored = change_comparison_scope(
        voucher,
        SHEET,
    )

    assert restored.workbooks is sample.workbooks

    assert restored.result == sample.sheet.result


def test_previous_execution_remains_unchanged(sample):

    previous = sample.voucher.result

    change_comparison_scope(
        sample.voucher,
        SHEET,
    )

    assert sample.voucher.result is previous

    assert sample.voucher.aggregation_result.aggregate_count == 3


def test_strict_mapping_policy_preserved_on_scope_change(
    sample,
):

    sheet = execute_comparison(
        sample.workbooks,
        sample.config,
        require_all_mappings=True,
    )

    voucher = change_comparison_scope(
        sheet,

        VOUCHER,

        selected_identity=identity("00110"),
    )

    assert voucher.preparation.require_all_mappings is True


def test_repeated_scope_changes_are_deterministic(sample):

    first = change_comparison_scope(
        sample.sheet,

        VOUCHER,

        selected_identity=identity("00110"),
    )

    second = change_comparison_scope(
        sample.sheet,

        VOUCHER,

        selected_identity=identity("00110"),
    )

    assert first.result == second.result

    assert (
        first.old_unselected_records
        == second.old_unselected_records
    )

    assert (
        first.new_unselected_records
        == second.new_unselected_records
    )


# ==========================================================
# 11. CONFIGURED VOUCHER AGGREGATION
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

    aggregate = find_aggregate(
        sample.voucher,
        field_name,
    )

    assert aggregate.old_value == D(old_value)

    assert aggregate.new_value == D(new_value)

    assert aggregate.difference == D(difference)

    assert aggregate.method == method

    assert aggregate.status == FieldStatus.MISMATCHED


@pytest.mark.parametrize(
    "field_name",
    ["qty", "amount", "document_total"],
)
def test_ambiguous_records_contribute_to_aggregates(
    sample,
    field_name,
):

    aggregate = find_aggregate(
        sample.voucher,
        field_name,
    )

    assert aggregate.old_contributing_records == 5

    assert aggregate.new_contributing_records == 5


def test_equal_aggregates_do_not_conceal_ambiguous_records(
    sample,
):

    execution = sample.vouchers["00111"]

    assert execution.aggregation_result.matched_count == 3

    assert execution.item_matching_result.ambiguous_count == 4

    assert execution.observed_status == REVIEW_REQUIRED

    assert not execution.result.transactions[0].is_fully_matched


def test_equal_aggregates_do_not_conceal_mismatched_pairs():

    case = simple_case(
        [10, 20],
        [15, 15],

        mode=VOUCHER,
    )

    execution = case.execution

    assert execution.aggregation_result.matched_count == 1

    assert execution.item_matching_result.mismatched_count == 2

    assert execution.observed_status == DIFFERENCES_FOUND


@pytest.mark.parametrize(
    "value,absent_side",
    [
        ("00113", "new_value"),
        ("00114", "old_value"),
    ],
)
def test_absent_voucher_never_receives_zero_total(
    sample,
    value,
    absent_side,
):

    execution = sample.vouchers[value]

    for aggregate in execution.aggregation_result.aggregates:

        assert getattr(
            aggregate,
            absent_side,
        ) is None

        assert aggregate.difference is None

        assert aggregate.status == FieldStatus.NOT_COMPARABLE


def test_missing_sum_value_requires_review():

    case = simple_case(
        [100, None],
        [100, 0],

        mode=VOUCHER,
    )

    execution = case.execution

    assert execution.aggregation_result.not_comparable_count == 1

    assert execution.observed_status == REVIEW_REQUIRED


def test_count_aggregation_preserves_occurrences():

    case = simple_case(
        [100, 100, None, 0],
        [100, 0],

        mode=VOUCHER,

        method=COUNT,

        comparison_type=EXACT,
    )

    aggregate = case.execution.aggregation_result.aggregates[0]

    assert aggregate.old_value == D("3")

    assert aggregate.new_value == D("2")

    assert aggregate.difference == D("-1")


def test_inconsistent_document_total_requires_review():

    case = simple_case(
        [100, 101],
        [100],

        mode=VOUCHER,

        method=CONSISTENT,
    )

    aggregate = case.execution.aggregation_result.aggregates[0]

    assert aggregate.old_value is None

    assert aggregate.status == FieldStatus.NOT_COMPARABLE

    assert case.execution.observed_status == REVIEW_REQUIRED


# ==========================================================
# 12. AUTHORITATIVE INHERITANCE CONFIGURATION
# ==========================================================

@pytest.mark.parametrize(
    "inherit_old,inherit_new",
    [
        (False, False),
        (True, False),
        (False, True),
        (True, True),
    ],
)
def test_independent_inheritance_settings(
    inherit_old,
    inherit_new,
):

    case = simple_case(
        [],
        [],

        mode=VOUCHER,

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

    execution = case.execution

    aggregate = execution.aggregation_result.aggregates[0]

    assert aggregate.old_value == D(
        "300" if inherit_old else "100"
    )

    assert aggregate.new_value == D(
        "300" if inherit_new else "100"
    )

    assert execution.result.old_compared_records == (
        2 if inherit_old else 1
    )

    assert execution.result.new_compared_records == (
        2 if inherit_new else 1
    )

    assert_complete_original_coverage(execution)


def test_inherited_primary_cells_remain_original_blanks(
    sample,
):

    for record in sample.workbooks.new_data.records[1:5]:

        assert record.cells[2].is_blank


def test_original_inheritance_parent_row_retained(sample):

    inherited = [
        match.new_record

        for match in sample.voucher.result.record_matches

        if match.new_record is not None
        and match.new_record.is_inherited
    ]

    assert len(inherited) == 4

    assert all(
        record.inherited_parent_row == 2
        for record in inherited
    )


def test_blank_row_resets_parent_inheritance():

    case = simple_case(
        [],
        [],

        mode=VOUCHER,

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

    execution = case.execution

    assert execution.result.old_compared_records == 1

    assert len(
        execution.result.old_unassigned_records
    ) == 2

    assert (
        execution.aggregation_result.aggregates[0]
        .old_value
        == D("100")
    )

    assert_complete_original_coverage(execution)


def test_stale_inheritance_grouping_rejected(sample):

    config = replace(
        sample.config,

        inherit_new_parent_id=False,
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            sample.workbooks,
            config,

            grouping=sample.sheet.grouping,
        )


# ==========================================================
# 13. MAPPING AUTHORIZATION
# ==========================================================

def test_complete_mapping_strict_authorization(sample):

    execution = execute_comparison(
        sample.workbooks,
        sample.config,
        require_all_mappings=True,
    )

    assert execution.mapping_plan.resolved_count == 3

    assert execution.mapping_plan.unresolved_count == 0


def test_partial_mapping_preserves_resolved_comparison():

    case = simple_case(
        [100],
        [100],

        partial_mapping=True,
    )

    execution = case.execution

    assert execution.mapping_plan.resolved_count == 1

    assert execution.mapping_plan.unresolved_count == 1

    assert execution.item_matching_result.matched_count == 1

    assert execution.observed_status == REVIEW_REQUIRED

    assert_findings_contain(
        execution,
        "PARTIAL_MAPPING_COMPARISON",
    )


def test_strict_mapping_rejects_partial_mapping():

    case = simple_case(
        [100],
        [100],

        partial_mapping=True,

        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            case.workbooks,
            case.config,

            require_all_mappings=True,
        )


def test_partial_mapping_scope_change_retains_warning():

    case = simple_case(
        [100],
        [100],

        partial_mapping=True,
    )

    voucher = change_comparison_scope(
        case.execution,

        VOUCHER,

        selected_identity=identity("PO-1"),
    )

    assert voucher.mapping_plan.unresolved_count == 1

    assert voucher.observed_status == REVIEW_REQUIRED

    assert_findings_contain(
        voucher,
        "PARTIAL_MAPPING_COMPARISON",
    )


def test_stale_supplied_mapping_plan_rejected(sample):

    case = simple_case(
        [100],
        [100],

        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            case.workbooks,
            case.config,

            plan=sample.preparation.mapping_plan,
        )


def test_changed_original_mapping_rejects_stale_plan(sample):

    mapping_data = read_mapping_workbook(
        make_workbook(
            [
                ["Old", "New"],
                ["qty", "Quantity"],
            ]
        ),
        "changed_mapping.xlsx",
        "Data",
    )

    workbooks = replace(
        sample.workbooks,

        mapping_data=mapping_data,
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            workbooks,
            sample.config,

            plan=sample.preparation.mapping_plan,
        )


def test_conflicting_mapping_rejected():

    workbooks = load_workbooks(
        [
            ["ID", "Item", "Amount"],
            ["PO-1", "A", 100],
        ],
        [
            ["ID", "Item", "Value", "Other"],
            ["PO-1", "A", 100, 200],
        ],
        [
            ["Old", "New"],
            ["Amount", "Value"],
            ["Amount", "Other"],
        ],
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            workbooks,
            config,
        )


def test_no_resolved_mappings_rejected():

    workbooks = load_workbooks(
        [
            ["ID", "Item", "Amount"],
            ["PO-1", "A", 100],
        ],
        [
            ["ID", "Item", "Value"],
            ["PO-1", "A", 100],
        ],
        [
            ["Old", "New"],
            ["Missing Old", "Missing New"],
        ],
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            workbooks,
            config,
        )


def test_duplicate_mapping_not_compared_twice():

    workbooks = load_workbooks(
        [
            ["ID", "Item", "Amount"],
            ["PO-1", "A", 100],
        ],
        [
            ["ID", "Item", "Amount"],
            ["PO-1", "A", 110],
        ],
        [
            ["Old", "New"],
            ["Amount", "Amount"],
            ["Amount", "Amount"],
        ],
    )

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),
    )

    execution = execute_comparison(
        workbooks,
        config,
    )

    assert execution.mapping_plan.resolved_count == 1

    assert len(
        execution.result.record_matches[0].fields
    ) == 1


# ==========================================================
# 14. PREPARED COMPARISON REAUTHORIZATION
# ==========================================================

def test_prepared_comparison_reauthorizes_mapping(
    sample,
    monkeypatch,
):

    original = engine.authorize_mapping_plan

    calls = []

    def tracked(*args, **kwargs):

        calls.append(True)

        return original(*args, **kwargs)

    monkeypatch.setattr(
        engine,
        "authorize_mapping_plan",
        tracked,
    )

    execute_prepared_comparison(
        sample.preparation
    )

    assert calls


def test_altered_prepared_mapping_rejected(sample):

    preparation = replace(
        sample.preparation,

        mapping_plan=ColumnMappingPlan(()),
    )

    with pytest.raises(DataComparisonError):

        execute_prepared_comparison(preparation)


def test_altered_prepared_inheritance_rejected(sample):

    preparation = replace(
        sample.preparation,

        config=replace(
            sample.config,

            inherit_new_parent_id=False,
        ),
    )

    with pytest.raises(DataComparisonError):

        execute_prepared_comparison(preparation)


@pytest.mark.parametrize(
    "side",
    ["old_data", "new_data"],
)
def test_stale_grouping_from_different_workbook_rejected(
    sample,
    side,
):

    original = getattr(
        sample.workbooks,
        side,
    )

    copied = replace(original)

    assert copied is not original

    workbooks = replace(
        sample.workbooks,

        **{side: copied},
    )

    with pytest.raises(DataComparisonError):

        execute_comparison(
            workbooks,
            sample.config,

            grouping=sample.sheet.grouping,
        )


# ==========================================================
# 15. GROUPING DIAGNOSTIC COMPATIBILITY
# ==========================================================

def synthetic_grouping(
    findings=(),
    old_findings=(),
    new_findings=(),
):

    return SimpleNamespace(
        findings=findings,

        old_result=SimpleNamespace(
            role=WorkbookRole.OLD,
            findings=old_findings,
        ),

        new_result=SimpleNamespace(
            role=WorkbookRole.NEW,
            findings=new_findings,
        ),
    )


def test_grouping_without_findings_is_supported(sample):

    findings = engine.get_grouping_validation_findings(
        sample.sheet.grouping
    )

    assert isinstance(findings, tuple)


def test_existing_validation_finding_retained_unchanged():

    original = ValidationFinding(
        severity=WARNING,

        code="SYNTHETIC_GROUPING_WARNING",

        message="Synthetic grouping warning.",

        old_excel_row=5,
    )

    grouping = synthetic_grouping(
        findings=(original,),
    )

    findings = engine.get_grouping_validation_findings(
        grouping
    )

    assert findings == (original,)

    assert findings[0] is original


@pytest.mark.parametrize(
    "raw_severity,expected",
    [
        ("ERROR", ERROR),
        ("error", ERROR),
        (" Error ", ERROR),
        ("INFO", INFO),
        ("info", INFO),
        ("WARNING", WARNING),
        ("warning", WARNING),
        ("UNKNOWN", WARNING),
        (None, WARNING),
        (123, WARNING),
        (ERROR, ERROR),
        (INFO, INFO),
        (WARNING, WARNING),
    ],
)
def test_grouping_diagnostic_severity_conversion(
    raw_severity,
    expected,
):

    diagnostic = SimpleNamespace(
        code="GROUPING_TEST",

        message="Synthetic grouping diagnostic.",

        severity=raw_severity,
    )

    grouping = synthetic_grouping(
        findings=(diagnostic,),
    )

    findings = engine.get_grouping_validation_findings(
        grouping
    )

    assert len(findings) == 1

    assert findings[0].severity == expected


@pytest.mark.parametrize(
    "role",
    [WorkbookRole.OLD, WorkbookRole.NEW],
)
def test_grouping_diagnostic_physical_row_conversion(role):

    diagnostic = SimpleNamespace(
        code="ROW_TEST",

        message="Original row requires review.",

        severity="WARNING",

        role=role,

        excel_row=12,
    )

    grouping = synthetic_grouping(
        findings=(diagnostic,),
    )

    finding = engine.get_grouping_validation_findings(
        grouping
    )[0]

    if role == WorkbookRole.OLD:

        assert finding.old_excel_row == 12

        assert finding.new_excel_row is None

    else:

        assert finding.new_excel_row == 12

        assert finding.old_excel_row is None


def test_grouping_diagnostic_role_inherited_from_container():

    diagnostic = SimpleNamespace(
        message="Synthetic original row warning.",

        excel_row=7,
    )

    grouping = synthetic_grouping(
        old_findings=(diagnostic,),
    )

    finding = engine.get_grouping_validation_findings(
        grouping
    )[0]

    assert finding.old_excel_row == 7


def test_unknown_grouping_diagnostic_not_treated_as_harmless():

    grouping = synthetic_grouping(
        findings=(object(),),
    )

    finding = engine.get_grouping_validation_findings(
        grouping
    )[0]

    assert finding.severity == WARNING

    assert finding.code == "GROUPING_DIAGNOSTIC"

    assert finding.message


@pytest.mark.parametrize(
    "value",
    [None, "", " ", 100],
)
def test_invalid_grouping_code_uses_conservative_fallback(value):

    diagnostic = SimpleNamespace(
        code=value,

        message="Synthetic warning.",
    )

    finding = engine.get_grouping_validation_findings(
        synthetic_grouping(
            findings=(diagnostic,),
        )
    )[0]

    assert finding.code == "GROUPING_DIAGNOSTIC"


def test_grouping_diagnostics_deduplicated():

    finding = ValidationFinding(
        severity=WARNING,

        code="DUPLICATE_WARNING",

        message="Synthetic duplicate warning.",
    )

    grouping = synthetic_grouping(
        findings=(finding,),

        old_findings=(finding,),

        new_findings=(finding,),
    )

    findings = engine.get_grouping_validation_findings(
        grouping
    )

    assert findings == (finding,)


def test_invalid_grouping_findings_collection_rejected():

    grouping = synthetic_grouping(
        findings="Invalid findings collection",
    )

    with pytest.raises(ComparisonEngineError):

        engine.get_grouping_validation_findings(
            grouping
        )


# ==========================================================
# 16. CONSOLIDATED VALIDATION FINDINGS
# ==========================================================

@pytest.mark.parametrize(
    "code",
    [
        "UNASSIGNED_SOURCE_RECORD",
        "VOUCHER_SCOPE_APPLIED",
        "AMBIGUOUS_RECORDS_PRESENT",
        "INDEPENDENT_VERIFICATION_PENDING",
    ],
)
def test_main_voucher_findings_retained(sample, code):

    assert_findings_contain(
        sample.voucher,
        code,
    )


def test_unassigned_findings_preserve_original_rows(sample):

    findings = [
        finding

        for finding in sample.voucher.result.findings

        if finding.code == "UNASSIGNED_SOURCE_RECORD"
    ]

    assert len(findings) == 3

    assert {
        finding.old_excel_row

        for finding in findings

        if finding.old_excel_row is not None
    } == {
        record.excel_row
        for record in sample.voucher.result.old_unassigned_records
    }

    assert {
        finding.new_excel_row

        for finding in findings

        if finding.new_excel_row is not None
    } == {
        record.excel_row
        for record in sample.voucher.result.new_unassigned_records
    }


def test_sheet_does_not_receive_voucher_scope_finding(sample):

    assert all(
        finding.code != "VOUCHER_SCOPE_APPLIED"
        for finding in sample.sheet.result.findings
    )


@pytest.mark.parametrize(
    "severity",
    [WARNING, INFO, ERROR],
)
def test_findings_severity_filter(sample, severity):

    expected = [
        row

        for row in get_comparison_findings_preview(
            sample.voucher
        )

        if row["Severity"] == severity.value
    ]

    actual = get_comparison_findings_preview(
        sample.voucher,

        severity=severity,
    )

    assert actual == tuple(expected)


def test_identical_findings_are_deduplicated():

    finding = ValidationFinding(
        severity=WARNING,

        code="TEST",

        message="Synthetic finding.",
    )

    assert engine.deduplicate_findings(
        (finding, finding, finding)
    ) == (finding,)


def test_findings_from_different_rows_remain_distinct():

    first = ValidationFinding(
        severity=WARNING,

        code="TEST",

        message="Synthetic row finding.",

        old_excel_row=2,
    )

    second = replace(
        first,

        old_excel_row=3,
    )

    assert engine.deduplicate_findings(
        (first, second, first)
    ) == (first, second)


def test_findings_from_different_workbook_sides_remain_distinct():

    old = ValidationFinding(
        severity=WARNING,

        code="TEST",

        message="Synthetic row finding.",

        old_excel_row=2,
    )

    new = ValidationFinding(
        severity=WARNING,

        code="TEST",

        message="Synthetic row finding.",

        new_excel_row=2,
    )

    assert engine.deduplicate_findings(
        (old, new)
    ) == (old, new)


def test_protected_item_value_finding():

    case = simple_case(
        ["=1+1"],
        [2],
    )

    assert_findings_contain(
        case.execution,

        "ITEM_VALUES_REQUIRE_REVIEW",
    )


def test_unavailable_aggregate_finding():

    case = simple_case(
        [None],
        [0],

        mode=VOUCHER,
    )

    assert_findings_contain(
        case.execution,

        "AGGREGATE_VALUES_REQUIRE_REVIEW",
    )


def test_empty_comparison_finding():

    case = simple_case([], [])

    assert_findings_contain(
        case.execution,

        "NO_COMPARABLE_RECORDS",
    )


# ==========================================================
# 17. OBSERVED AND OFFICIAL COMPARISON STATUS
# ==========================================================

@pytest.mark.parametrize(
    "mode",
    [SHEET, VOUCHER],
)
def test_exact_matching_observed_status_not_certified(mode):

    case = simple_case(
        [100, 200],
        [100, 200],

        mode=mode,
    )

    execution = case.execution

    assert execution.observed_status == FULLY_MATCHED

    assert execution.official_status == REVIEW_REQUIRED

    assert_pending_verification(execution)


@pytest.mark.parametrize(
    "old_values,new_values,expected",
    [
        ([100], [100], FULLY_MATCHED),
        ([100], [110], DIFFERENCES_FOUND),
        ([100], [], DIFFERENCES_FOUND),
        ([], [100], DIFFERENCES_FOUND),
        (["=1+1"], [2], REVIEW_REQUIRED),
        (["#N/A"], [2], REVIEW_REQUIRED),
        (["INVALID"], [2], REVIEW_REQUIRED),
        ([], [], NOT_STARTED),
    ],
)
def test_observed_sheet_status(
    old_values,
    new_values,
    expected,
):

    case = simple_case(
        old_values,
        new_values,
    )

    assert determine_observed_status(
        case.execution
    ) == expected

    assert_pending_verification(
        case.execution
    )


@pytest.mark.parametrize(
    "difference,tolerance,expected",
    [
        ("0", "0", FULLY_MATCHED),
        ("0.001", "0.01", DIFFERENCES_FOUND),
        ("0.01", "0.01", DIFFERENCES_FOUND),
        ("0.011", "0.01", DIFFERENCES_FOUND),
    ],
)
def test_numeric_tolerance_never_confused_with_exact_match(
    difference,
    tolerance,
    expected,
):

    case = simple_case(
        ["100"],

        [str(D("100") + D(difference))],

        tolerance=D(tolerance),
    )

    assert case.execution.observed_status == expected

    assert_pending_verification(
        case.execution
    )


def test_unassigned_records_prevent_fully_matched_outcome():

    case = simple_case(
        [],
        [],

        old_rows=[
            ["PO-1", "A", 100, "Matched"],
            [None, "B", 500, "Unassigned"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Matched"],
        ],
    )

    assert case.execution.item_matching_result.matched_count == 1

    assert case.execution.observed_status == REVIEW_REQUIRED


def test_unselected_vouchers_alone_do_not_require_review():

    case = simple_case(
        [],
        [],

        mode=VOUCHER,

        old_rows=[
            ["PO-1", "A", 100, "Selected"],
            ["PO-2", "B", 200, "Unselected"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Selected"],
            ["PO-2", "B", 999, "Unselected"],
        ],
    )

    execution = case.execution

    assert execution.observed_status == FULLY_MATCHED

    assert execution.official_status == REVIEW_REQUIRED

    assert len(execution.old_unselected_records) == 1

    assert len(execution.new_unselected_records) == 1


# ==========================================================
# 18. SUMMARY VERIFICATION
# ==========================================================

@pytest.mark.parametrize(
    "key,expected",
    [
        ("comparison_engine_version", "1.0.0"),
        ("comparison_mode", "Voucher Comparison"),
        ("available_transactions", 5),
        ("selected_transactions", 1),
        ("resolved_mappings", 3),
        ("unresolved_mappings", 0),
        ("old_original_records", 10),
        ("new_original_records", 11),
        ("old_compared_records", 5),
        ("new_compared_records", 5),
        ("old_unassigned_records", 1),
        ("new_unassigned_records", 2),
        ("old_unselected_records", 4),
        ("new_unselected_records", 4),
        ("old_original_accounted_records", 10),
        ("new_original_accounted_records", 11),
        ("paired_records", 2),
        ("matched_records", 0),
        ("mismatched_records", 2),
        ("missing_records", 1),
        ("extra_records", 1),
        ("ambiguous_records", 4),
        ("not_comparable_records", 0),
        ("aggregate_fields", 3),
        ("matched_aggregates", 0),
        ("mismatched_aggregates", 3),
        ("aggregation_performed", True),
        ("integrity_verification_completed", False),
        ("integrity_verified", False),
        ("can_export_report", False),
        ("fully_matched", False),
    ],
)
def test_main_voucher_summary_values(
    sample,
    key,
    expected,
):

    summary = get_comparison_summary(
        sample.voucher
    )

    assert summary[key] == expected


def test_summary_keeps_observed_and_official_status_separate():

    case = simple_case(
        [100],
        [100],
    )

    summary = get_comparison_summary(
        case.execution
    )

    assert summary["observed_comparison_status"] == (
        FULLY_MATCHED.value
    )

    assert summary["comparison_status"] == (
        REVIEW_REQUIRED.value
    )

    assert summary["fully_matched"] is False


def test_summary_does_not_modify_original_model(sample):

    before = sample.voucher.result.summary()

    get_comparison_summary(
        sample.voucher
    )

    after = sample.voucher.result.summary()

    assert before == after


# ==========================================================
# 19. RECORD AND FIELD PREVIEWS
# ==========================================================

def test_corrected_voucher_record_preview_count(sample):

    rows = get_comparison_record_preview(
        sample.voucher,

        limit=None,
    )

    assert len(rows) == 8


def test_original_full_rows_retained_in_record_preview(sample):

    rows = get_comparison_record_preview(
        sample.voucher,

        limit=None,
    )

    for row in rows:

        for key in (
            "Old Original Record",
            "New Original Record",
        ):

            original = row[key]

            if original is not None:

                assert original.column_count == 6


@pytest.mark.parametrize(
    "limit,expected",
    [
        (1, 1),
        (2, 2),
        (5, 5),
        (8, 8),
        (100, 8),
        (None, 8),
    ],
)
def test_record_preview_limit(sample, limit, expected):

    rows = get_comparison_record_preview(
        sample.voucher,

        limit=limit,
    )

    assert len(rows) == expected

    assert len(
        sample.voucher.result.record_matches
    ) == 8


def test_corrected_field_difference_preview_count(sample):

    rows = get_field_difference_preview(
        sample.voucher,

        limit=None,
    )

    assert len(rows) == 4


def test_corrected_all_mapped_field_preview_count(sample):

    rows = get_field_difference_preview(
        sample.voucher,

        include_matched=True,

        limit=None,
    )

    assert len(rows) == 6


def test_field_preview_exact_physical_cell_difference(sample):

    rows = get_field_difference_preview(
        sample.voucher,

        limit=None,
    )

    quantity = next(
        row
        for row in rows
        if row["Old Field"] == "qty"
    )

    assert quantity["Old Excel Row"] == 5

    assert quantity["New Excel Row"] == 2

    assert quantity["Old Excel Column"] == 3

    assert quantity["New Excel Column"] == 1

    assert quantity["Old Value"] == 5

    assert quantity["New Value"] == 7

    assert quantity["Numeric Difference"] == D("2")

    assert quantity["Field Status"] == (
        FieldStatus.MISMATCHED.value
    )


def test_field_preview_does_not_include_unmapped_columns(sample):

    rows = get_field_difference_preview(
        sample.voucher,

        include_matched=True,

        limit=None,
    )

    assert {
        row["Old Field"]
        for row in rows
    } == {
        "qty",
        "amount",
        "document_total",
    }


@pytest.mark.parametrize(
    "limit,expected",
    [
        (1, 1),
        (2, 2),
        (4, 4),
        (10, 4),
        (None, 4),
    ],
)
def test_field_preview_limit(sample, limit, expected):

    assert len(
        get_field_difference_preview(
            sample.voucher,
            limit=limit,
        )
    ) == expected


def test_matched_fields_excluded_by_default():

    case = simple_case(
        [100],
        [100],
    )

    assert get_field_difference_preview(
        case.execution
    ) == ()


def test_matched_fields_available_when_requested():

    case = simple_case(
        [100],
        [100],
    )

    rows = get_field_difference_preview(
        case.execution,

        include_matched=True,
    )

    assert len(rows) == 1

    assert rows[0]["Field Status"] == (
        FieldStatus.MATCHED.value
    )


def test_protected_field_preview_preserves_original_formula():

    case = simple_case(
        ["=1+1"],
        [2],
    )

    rows = get_field_difference_preview(
        case.execution
    )

    assert len(rows) == 1

    assert rows[0]["Old Value"] == "=1+1"

    assert rows[0]["Field Status"] == (
        FieldStatus.NOT_COMPARABLE.value
    )


def test_differences_only_record_preview():

    case = simple_case(
        [100, 200],
        [100, 210],
    )

    assert len(
        get_comparison_record_preview(
            case.execution,

            differences_only=True,

            limit=None,
        )
    ) == 1


# ==========================================================
# 20. UNASSIGNED AND UNSELECTED PREVIEWS
# ==========================================================

def test_unassigned_preview_complete_original_records(sample):

    rows = get_unassigned_record_preview(
        sample.voucher,

        limit=None,
    )

    assert len(rows) == 3

    assert all(
        row["Original Record"] is not None
        for row in rows
    )

    assert all(
        row["Transaction Identity"] is None
        for row in rows
    )


def test_unselected_preview_complete_original_records(sample):

    rows = get_unselected_record_preview(
        sample.voucher,

        limit=None,
    )

    assert len(rows) == 8

    assert all(
        row["Transaction Identity"] != identity("00110")
        for row in rows
    )

    assert all(
        row["Status"] == "Outside Selected Voucher"
        for row in rows
    )


def test_sheet_unselected_preview_is_empty(sample):

    assert get_unselected_record_preview(
        sample.sheet
    ) == ()


@pytest.mark.parametrize(
    "function,expected",
    [
        (get_unassigned_record_preview, 3),
        (get_unselected_record_preview, 8),
    ],
)
def test_separate_original_record_preview_limits(
    sample,
    function,
    expected,
):

    assert len(
        function(
            sample.voucher,

            limit=1,
        )
    ) == 1

    assert len(
        function(
            sample.voucher,

            limit=None,
        )
    ) == expected


# ==========================================================
# 21. TRANSACTION, MAPPING AND AGGREGATE PREVIEWS
# ==========================================================

def test_sheet_transaction_preview_count(sample):

    assert len(
        get_comparison_transaction_preview(
            sample.sheet
        )
    ) == 5


def test_voucher_transaction_preview_includes_aggregation(sample):

    rows = get_comparison_transaction_preview(
        sample.voucher
    )

    assert len(rows) == 1

    assert rows[0]["Aggregate Fields"] == 3

    assert rows[0]["Mismatched Aggregates"] == 3

    assert rows[0]["Independent Verification"] == "Pending"


def test_voucher_aggregate_preview_count(sample):

    assert len(
        get_comparison_aggregate_preview(
            sample.voucher
        )
    ) == 3


def test_voucher_aggregate_audit_preview_count(sample):

    assert len(
        get_comparison_aggregate_audit_preview(
            sample.voucher
        )
    ) == 6


def test_sheet_aggregate_previews_are_empty(sample):

    assert get_comparison_aggregate_preview(
        sample.sheet
    ) == ()

    assert get_comparison_aggregate_audit_preview(
        sample.sheet
    ) == ()


def test_matching_aggregate_filtered_from_difference_preview(
    sample,
):

    assert get_comparison_aggregate_preview(
        sample.vouchers["00111"],

        differences_only=True,
    ) == ()


def test_mapping_preview_count(sample):

    rows = get_comparison_mapping_preview(
        sample.preparation
    )

    assert len(rows) == 3


def test_mapping_summary_available(sample):

    summary = get_comparison_mapping_summary(
        sample.preparation
    )

    assert isinstance(summary, dict)

    assert summary


# ==========================================================
# 22. NUMERICAL PRECISION
# ==========================================================

@pytest.mark.parametrize(
    "precision",
    [1, 3, 10, 28],
)
def test_high_precision_complete_pipeline(precision):

    old_value = (
        "12345678901234567890."
        "12345678901234567890"
    )

    new_value = (
        "12345678901234567890."
        "12345678901234567891"
    )

    case = simple_case(
        [old_value],
        [new_value],

        mode=VOUCHER,

        execute=False,
    )

    with localcontext() as context:

        context.prec = precision

        flags = dict(context.flags)

        traps = dict(context.traps)

        execution = execute_comparison(
            case.workbooks,
            case.config,
        )

        aggregate = execution.aggregation_result.aggregates[0]

        assert aggregate.old_value == D(old_value)

        assert aggregate.new_value == D(new_value)

        assert aggregate.difference == D("1E-20")

        field = execution.result.record_matches[0].fields[0]

        assert field.numeric_difference == D("1E-20")

        assert context.prec == precision

        assert dict(context.flags) == flags

        assert dict(context.traps) == traps

        assert_complete_original_coverage(execution)


@pytest.mark.parametrize(
    "old_value,new_value,expected",
    [
        ("100", "100.000", "0"),
        ("100", "100.00000000000000000001", "1E-20"),
        ("100.00000000000000000001", "100", "-1E-20"),
        ("-100", "100", "200"),
        ("0", "-0", "0"),
    ],
)
def test_exact_integrated_numeric_differences(
    old_value,
    new_value,
    expected,
):

    case = simple_case(
        [old_value],
        [new_value],

        mode=VOUCHER,
    )

    execution = case.execution

    aggregate = execution.aggregation_result.aggregates[0]

    assert aggregate.difference == D(expected)

    field = execution.result.record_matches[0].fields[0]

    assert field.numeric_difference == D(expected)


# ==========================================================
# 23. STRUCTURAL PIPELINE TAMPERING
# ==========================================================

def test_missing_unselected_records_detected(sample):

    altered = replace(
        sample.voucher,

        old_unselected_records=(),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_duplicate_unselected_record_detected(sample):

    records = sample.voucher.new_unselected_records

    altered = replace(
        sample.voucher,

        new_unselected_records=(
            *records,
            records[0],
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_reordered_unselected_records_detected(sample):

    altered = replace(
        sample.voucher,

        old_unselected_records=tuple(
            reversed(
                sample.voucher.old_unselected_records
            )
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_copied_original_source_record_detected(sample):

    original = sample.voucher.old_unselected_records[0]

    copied = replace(
        original,

        record=replace(original.record),
    )

    altered = replace(
        sample.voucher,

        old_unselected_records=(
            copied,
            *sample.voucher.old_unselected_records[1:],
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_changed_unselected_identity_detected(sample):

    original = sample.voucher.old_unselected_records[0]

    changed = replace(
        original,

        transaction_identity=identity("ALTERED"),
    )

    altered = replace(
        sample.voucher,

        old_unselected_records=(
            changed,
            *sample.voucher.old_unselected_records[1:],
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_missing_unassigned_records_detected(sample):

    result = replace(
        sample.voucher.result,

        old_unassigned_records=(),
    )

    altered = replace(
        sample.voucher,

        result=result,
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_copied_unassigned_source_object_detected(sample):

    original = sample.voucher.result.old_unassigned_records[0]

    copied = replace(
        original,

        record=replace(original.record),
    )

    result = replace(
        sample.voucher.result,

        old_unassigned_records=(copied,),
    )

    altered = replace(
        sample.voucher,

        result=result,
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_copied_official_transaction_tuple_detected(sample):

    copied = tuple(
        list(sample.voucher.result.transactions)
    )

    assert copied == sample.voucher.result.transactions

    assert copied is not sample.voucher.result.transactions

    altered = replace(
        sample.voucher,

        result=replace(
            sample.voucher.result,

            transactions=copied,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_removed_pipeline_findings_detected(sample):

    altered = replace(
        sample.voucher,

        result=replace(
            sample.voucher.result,

            findings=(),
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_added_unauthorized_pipeline_finding_detected(sample):

    finding = ValidationFinding(
        severity=INFO,

        code="UNAUTHORIZED_FINDING",

        message="Synthetic unauthorized finding.",
    )

    altered = replace(
        sample.voucher,

        result=replace(
            sample.voucher.result,

            findings=(
                *sample.voucher.result.findings,
                finding,
            ),
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_changed_preparation_configuration_detected(sample):

    altered = replace(
        sample.voucher,

        preparation=replace(
            sample.voucher.preparation,

            config=replace(
                sample.voucher.config,

                inherit_new_parent_id=False,
            ),
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_changed_preparation_mapping_plan_detected(sample):

    altered = replace(
        sample.voucher,

        preparation=replace(
            sample.voucher.preparation,

            mapping_plan=ColumnMappingPlan(()),
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_changed_original_workbook_reference_detected(sample):

    reference = replace(
        sample.voucher.result.old_reference,

        filename="altered_old.xlsx",
    )

    altered = replace(
        sample.voucher,

        result=replace(
            sample.voucher.result,

            old_reference=reference,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_changed_grouping_reference_detected(sample):

    copied = replace(
        sample.voucher.grouping
    )

    altered = replace(
        sample.voucher,

        preparation=replace(
            sample.voucher.preparation,

            grouping=copied,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_changed_original_workbook_container_detected(sample):

    changed_workbooks = replace(
        sample.workbooks,

        old_data=replace(
            sample.workbooks.old_data
        ),
    )

    altered = replace(
        sample.voucher,

        preparation=replace(
            sample.voucher.preparation,

            workbooks=changed_workbooks,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


# ==========================================================
# 24. PREMATURE INTEGRITY CERTIFICATION PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "mode",
    [SHEET, VOUCHER],
)
def test_successful_processing_never_certifies_integrity(mode):

    case = simple_case(
        [100, 200],
        [100, 200],

        mode=mode,
    )

    assert_pending_verification(
        case.execution
    )

    assert case.execution.official_status == REVIEW_REQUIRED


@pytest.mark.parametrize(
    "passed",
    [True, False],
)
def test_unauthorized_completed_integrity_report_rejected(
    passed,
):

    case = simple_case(
        [100],
        [100],
    )

    report = IntegrityReport(
        checks=(
            IntegrityCheck(
                code="UNAUTHORIZED_TEST_CHECK",

                description="Synthetic integrity check.",

                passed=passed,
            ),
        ),

        verification_completed=True,
    )

    altered = replace(
        case.execution,

        result=replace(
            case.execution.result,

            integrity_report=report,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_unfinished_integrity_checks_not_injected(sample):

    report = IntegrityReport(
        checks=(
            IntegrityCheck(
                code="PREMATURE_CHECK",

                description="Synthetic pending check.",

                passed=True,
            ),
        ),

        verification_completed=False,
    )

    altered = replace(
        sample.voucher,

        result=replace(
            sample.voucher.result,

            integrity_report=report,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_unfinished_integrity_findings_not_injected(sample):

    report = IntegrityReport(
        findings=(
            ValidationFinding(
                severity=INFO,

                code="PREMATURE_FINDING",

                message="Synthetic integrity finding.",
            ),
        ),

        verification_completed=False,
    )

    altered = replace(
        sample.voucher,

        result=replace(
            sample.voucher.result,

            integrity_report=report,
        ),
    )

    with pytest.raises(ComparisonPipelineIntegrityError):

        verify_pipeline_coverage(altered)


def test_failed_integrity_report_observed_as_blocked():

    case = simple_case(
        [100],
        [100],
    )

    report = IntegrityReport(
        checks=(
            IntegrityCheck(
                code="FAILED_CHECK",

                description="Synthetic failed check.",

                passed=False,
            ),
        ),

        verification_completed=True,
    )

    altered = replace(
        case.execution,

        result=replace(
            case.execution.result,

            integrity_report=report,
        ),
    )

    assert altered.observed_status == BLOCKED

    assert not altered.can_export_report


# ==========================================================
# 25. INVALID INPUT AND SAFETY VALIDATION
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [None, {}, [], "invalid", 100],
)
def test_invalid_workbook_container_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        prepare_comparison(
            value,
            sample.config,
        )


@pytest.mark.parametrize(
    "value",
    [None, {}, [], "invalid", 100],
)
def test_invalid_comparison_configuration_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        prepare_comparison(
            sample.workbooks,
            value,
        )


@pytest.mark.parametrize(
    "value",
    [None, 0, 1, "True", []],
)
def test_invalid_mapping_completeness_flag_rejected(
    sample,
    value,
):

    with pytest.raises(ComparisonEngineError):

        execute_comparison(
            sample.workbooks,
            sample.config,

            require_all_mappings=value,
        )


@pytest.mark.parametrize(
    "value",
    [None, {}, [], "invalid"],
)
def test_invalid_prepared_comparison_rejected(value):

    with pytest.raises(ComparisonEngineError):

        execute_prepared_comparison(value)


@pytest.mark.parametrize(
    "value",
    [None, "Sheet Comparison", "Voucher Comparison", 0],
)
def test_invalid_scope_mode_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        change_comparison_scope(
            sample.sheet,
            value,
        )


@pytest.mark.parametrize(
    "value",
    [None, 1, [], {}],
)
def test_invalid_transaction_search_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        get_available_transactions(
            sample.preparation,

            search=value,
        )


@pytest.mark.parametrize(
    "value",
    [0, -1, True, False, "10", 1.5, 10001],
)
@pytest.mark.parametrize(
    "function",
    [
        get_comparison_record_preview,
        get_field_difference_preview,
        get_unassigned_record_preview,
        get_unselected_record_preview,
    ],
)
def test_invalid_preview_limits_rejected(
    sample,
    function,
    value,
):

    with pytest.raises(ComparisonEngineError):

        function(
            sample.voucher,

            limit=value,
        )


@pytest.mark.parametrize(
    "value",
    [None, 0, 1, "True", []],
)
def test_invalid_record_preview_flag_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        get_comparison_record_preview(
            sample.voucher,

            differences_only=value,
        )


@pytest.mark.parametrize(
    "value",
    [None, 0, 1, "True", []],
)
def test_invalid_field_preview_flag_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        get_field_difference_preview(
            sample.voucher,

            include_matched=value,
        )


@pytest.mark.parametrize(
    "value",
    ["WARNING", 1, True, []],
)
def test_invalid_findings_severity_rejected(sample, value):

    with pytest.raises(ComparisonEngineError):

        get_comparison_findings_preview(
            sample.voucher,

            severity=value,
        )


@pytest.mark.parametrize(
    "function",
    [
        get_comparison_summary,
        get_comparison_record_preview,
        get_field_difference_preview,
        get_unassigned_record_preview,
        get_unselected_record_preview,
        get_comparison_transaction_preview,
        get_comparison_aggregate_preview,
        get_comparison_aggregate_audit_preview,
        get_comparison_findings_preview,
        determine_observed_status,
        verify_pipeline_coverage,
    ],
)
def test_invalid_execution_rejected(function):

    with pytest.raises(ComparisonEngineError):

        function(None)


def test_swapped_original_workbook_roles_rejected(sample):

    with pytest.raises(ComparisonEngineError):

        ComparisonWorkbooks(
            old_data=sample.workbooks.new_data,

            new_data=sample.workbooks.old_data,

            mapping_data=sample.workbooks.mapping_data,
        )


def test_combined_original_record_limit(sample, monkeypatch):

    monkeypatch.setattr(
        engine,

        "MAX_COMPARISON_RECORDS",

        20,
    )

    with pytest.raises(ComparisonEngineError):

        ComparisonWorkbooks(
            old_data=sample.workbooks.old_data,

            new_data=sample.workbooks.new_data,

            mapping_data=sample.workbooks.mapping_data,
        )


def test_combined_original_record_limit_boundary(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        engine,

        "MAX_COMPARISON_RECORDS",

        21,
    )

    workbooks = ComparisonWorkbooks(
        old_data=sample.workbooks.old_data,

        new_data=sample.workbooks.new_data,

        mapping_data=sample.workbooks.mapping_data,
    )

    assert workbooks.total_original_records == 21


# ==========================================================
# 26. ORIGINAL WORKBOOK PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_original_workbook_fingerprints_unchanged(sample, side):

    content = getattr(
        sample,

        f"{side}_content",
    )

    expected = getattr(
        sample,

        f"{side}_hash",
    )

    assert calculate_fingerprint(content) == expected


def test_original_old_workbook_model_unchanged(sample):

    fresh = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        "Data",
    )

    assert sample.workbooks.old_data == fresh


def test_original_new_workbook_model_unchanged(sample):

    fresh = read_new_workbook(
        sample.new_content,
        "new.xlsx",
        "Data",
    )

    assert sample.workbooks.new_data == fresh


def test_original_mapping_workbook_model_unchanged(sample):

    fresh = read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        "Data",
    )

    assert sample.workbooks.mapping_data == fresh


@pytest.mark.parametrize(
    "value",
    ["00110", "00111", "00112", "00113", "00114"],
)
def test_complete_original_coverage_for_every_voucher(
    sample,
    value,
):

    assert_complete_original_coverage(
        sample.vouchers[value]
    )


def test_comparison_pipeline_creates_no_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(tmp_path.rglob("*"))

    execution = execute_comparison(
        sample.workbooks,
        sample.config,
    )

    voucher = change_comparison_scope(
        execution,

        VOUCHER,

        selected_identity=identity("00110"),
    )

    get_comparison_summary(voucher)

    get_comparison_record_preview(voucher)

    get_field_difference_preview(voucher)

    get_comparison_aggregate_preview(voucher)

    get_comparison_findings_preview(voucher)

    verify_pipeline_coverage(voucher)

    after = set(tmp_path.rglob("*"))

    assert before == after


# ==========================================================
# 27. PERMANENT 20,000-ORIGINAL-RECORD WORKLOAD
# ==========================================================

def test_large_complete_comparison_pipeline_workload(
    monkeypatch,
):
    """
    Permanent end-to-end precision and coverage workload.

    10,000 old source records.
    10,000 new source records.
    9,999 exact matched pairs.
    1 high-precision mismatched pair.
    Exact aggregate difference: 1E-20.

    No hardware-dependent runtime threshold is imposed.
    """

    record_count = 10_000

    headers = [
        "ID",
        "Item",
        "Amount",
        "Remarks",
    ]

    old_rows = [
        [
            "PO-STRESS",
            "ITEM-A",
            "0.01",
            f"Original row {index}",
        ]

        for index in range(record_count)
    ]

    new_rows = [
        [
            "PO-STRESS",
            "ITEM-A",
            "0.01",
            f"Updated row {index}",
        ]

        for index in range(record_count - 1)
    ]

    new_rows.append(
        [
            "PO-STRESS",
            "ITEM-A",
            "0.01000000000000000001",
            "High precision change",
        ]
    )

    new_rows.reverse()

    old_content = make_workbook(
        [headers, *old_rows]
    )

    new_content = make_workbook(
        [headers, *new_rows]
    )

    mapping_content = make_workbook(
        [
            ["Old", "New"],
            ["Amount", "Amount"],
        ]
    )

    original_hashes = (
        calculate_fingerprint(old_content),
        calculate_fingerprint(new_content),
        calculate_fingerprint(mapping_content),
    )

    workbooks = load_comparison_workbooks(
        old_content,
        "old_stress.xlsx",
        "Data",

        new_content,
        "new_stress.xlsx",
        "Data",

        mapping_content,
        "mapping_stress.xlsx",
        "Data",
    )

    old_original_records = workbooks.old_data.records

    new_original_records = workbooks.new_data.records

    original_mapping = workbooks.mapping_data.mappings

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 3, NUMERIC),

                aggregation_method=SUM,
            ),
        ),
    )

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Unexpected workbook reading or aggregation."
        )

    started = perf_counter()

    with localcontext() as context:

        context.prec = 3

        original_flags = dict(context.flags)

        original_traps = dict(context.traps)

        # Sheet Comparison must never perform aggregation.

        with monkeypatch.context() as patcher:

            patcher.setattr(
                aggregation_engine,

                "calculate_aggregate_side",

                forbidden,
            )

            sheet = execute_comparison(
                workbooks,
                config,

                require_all_mappings=True,
            )

        assert matching_counts(sheet) == (
            9999, 1, 0, 0, 0
        )

        assert sheet.item_matching_result.paired_count == 10_000

        assert sheet.aggregation_result.aggregate_count == 0

        assert sheet.observed_status == DIFFERENCES_FOUND

        assert sheet.official_status == REVIEW_REQUIRED

        assert_complete_original_coverage(sheet)

        fields = get_field_difference_preview(
            sheet,

            limit=None,
        )

        assert len(fields) == 1

        assert fields[0]["Numeric Difference"] == D("1E-20")

        sheet_elapsed = perf_counter() - started

        voucher_started = perf_counter()

        # Scope changes must reuse original workbook objects.

        with monkeypatch.context() as patcher:

            for name in (
                "read_old_workbook",
                "read_new_workbook",
                "read_mapping_workbook",
            ):

                patcher.setattr(
                    engine,

                    name,

                    forbidden,
                )

            voucher = change_comparison_scope(
                sheet,

                VOUCHER,

                selected_identity=identity("PO-STRESS"),
            )

        assert voucher.workbooks is workbooks

        assert voucher.preparation.require_all_mappings is True

        assert matching_counts(voucher) == (
            9999, 1, 0, 0, 0
        )

        assert voucher.item_matching_result.paired_count == 10_000

        assert voucher.aggregation_result.aggregate_count == 1

        assert (
            voucher.result.transactions[0].record_matches

            == sheet.result.transactions[0].record_matches
        )

        aggregate = voucher.aggregation_result.aggregates[0]

        assert aggregate.old_value == D("100")

        assert aggregate.new_value == D(
            "100.00000000000000000001"
        )

        assert aggregate.difference == D("1E-20")

        assert aggregate.status == FieldStatus.MISMATCHED

        assert aggregate.old_contributing_records == 10_000

        assert aggregate.new_contributing_records == 10_000

        audit = (
            voucher.aggregation_result
            .transaction_audits[0]
            .fields[0]
        )

        assert audit.old_audit.examined_rows == (
            workbooks.old_data.excel_rows
        )

        assert audit.new_audit.examined_rows == (
            workbooks.new_data.excel_rows
        )

        assert audit.old_audit.contributing_rows == (
            workbooks.old_data.excel_rows
        )

        assert audit.new_audit.contributing_rows == (
            workbooks.new_data.excel_rows
        )

        assert_complete_original_coverage(voucher)

        summary = get_comparison_summary(voucher)

        assert summary["matched_records"] == 9999

        assert summary["mismatched_records"] == 1

        assert summary["old_original_accounted_records"] == 10_000

        assert summary["new_original_accounted_records"] == 10_000

        assert summary["integrity_verified"] is False

        assert summary["can_export_report"] is False

        assert len(
            get_comparison_record_preview(
                voucher,

                limit=10,
            )
        ) == 10

        assert len(
            get_comparison_record_preview(
                voucher,

                differences_only=True,

                limit=None,
            )
        ) == 1

        assert voucher.observed_status == DIFFERENCES_FOUND

        assert voucher.official_status == REVIEW_REQUIRED

        assert_pending_verification(voucher)

        assert context.prec == 3

        assert dict(context.flags) == original_flags

        assert dict(context.traps) == original_traps

        voucher_elapsed = (
            perf_counter() - voucher_started
        )

    assert workbooks.old_data.records is old_original_records

    assert workbooks.new_data.records is new_original_records

    assert workbooks.mapping_data.mappings is original_mapping

    assert (
        calculate_fingerprint(old_content),
        calculate_fingerprint(new_content),
        calculate_fingerprint(mapping_content),
    ) == original_hashes

    assert sheet.aggregation_result.aggregate_count == 0

    print()

    print(
        "20,000-original-record complete pipeline "
        "workload passed."
    )

    print("Old original records:", record_count)

    print("New original records:", record_count)

    print("Matched pairs:", 9999)

    print("Mismatched pairs:", 1)

    print("Exact aggregate difference:", aggregate.difference)

    print(f"Sheet processing: {sheet_elapsed:.3f} seconds")

    print(f"Voucher processing: {voucher_elapsed:.3f} seconds")

    print("Independent integrity verified:", False)

    print("Report export allowed:", False)
