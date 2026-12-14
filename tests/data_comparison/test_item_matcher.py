
"""
Permanent automated tests for the Data Comparison Item Matcher.

Item Matcher version: 1.0.0

Coverage:
    - Exact mapped-value occurrence matching.
    - Duplicate multiplicity and record preservation.
    - Unique residual correspondence.
    - Ambiguous records without arbitrary pairing.
    - Transaction, item and line identity boundaries.
    - Missing and additional record detection.
    - Incomplete identity protection.
    - Formula and Excel error protection.
    - Exact numerical precision.
    - Numeric tolerance distinction.
    - Mapping and grouping authorization.
    - Partial mapping comparison.
    - Original comparison model compatibility.
    - Authoritative inheritance configuration.
    - Sheet and Voucher comparison scope.
    - Structural integrity verification.
    - Original workbook and record protection.
    - 20,000-original-record workload.

All fixtures use synthetic data.
No confidential company ERP data is required.
"""

from dataclasses import replace
from decimal import Decimal, localcontext
from io import BytesIO
from itertools import permutations
from time import perf_counter
from types import SimpleNamespace

import pytest

from openpyxl import Workbook

import core.data_comparison.item_matcher as matcher

from core.data_comparison.models import (
    DataComparisonError,
    CellData,
    CellKind,
    ColumnPair,
    ColumnMappingPlan,
    ComparisonConfig,
    ComparisonMode,
    FieldComparisonRule,
    ValueComparisonType,
    MatchStatus,
    MatchMethod,
    FieldStatus,
    WorkbookRole,
    GroupedRecord as ComparisonGroupedRecord,
    RecordMatch,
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

from core.data_comparison.record_grouping import (
    RecordGroupingOptions,
    build_record_grouping,
    build_transaction_pairs,
)

from core.data_comparison.item_matcher import (
    ITEM_MATCHER_VERSION,
    ItemMatchingError,
    MatchingIntegrityError,
    ItemMatchingResult,
    get_grouping_options,
    authorize_record_grouping,
    adapt_grouped_record,
    adapt_unassigned_records,
    derive_paired_match_status,
    match_selected_transactions,
    verify_transaction_match_coverage,
    verify_complete_matching_coverage,
    get_item_matching_summary,
    get_record_match_preview,
    get_transaction_match_preview,
)


# ==========================================================
# 1. TEST CONSTANTS
# ==========================================================

EXACT = ValueComparisonType.EXACT
NUMERIC = ValueComparisonType.NUMERIC
TEXT = ValueComparisonType.TEXT

MATCHED = MatchStatus.MATCHED
MISMATCHED = MatchStatus.MISMATCHED
AMBIGUOUS = MatchStatus.AMBIGUOUS
MISSING = MatchStatus.MISSING_IN_NEW
EXTRA = MatchStatus.EXTRA_IN_NEW
NOT_COMPARABLE = MatchStatus.NOT_COMPARABLE
WITHIN_TOLERANCE = MatchStatus.WITHIN_TOLERANCE

ZERO = Decimal("0")

HEADERS = [
    "ID",
    "Item",
    "Qty",
    "Line",
    "Remarks",
]


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def make_workbook(rows, sheet_name="Data"):
    """Generate a synthetic workbook entirely in memory."""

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

    content = make_workbook(
        [
            ["Old", "New"],
            *rows,
        ]
    )

    return read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
    )


def find_transaction(result, value):

    return next(
        transaction

        for transaction in result.transactions

        if transaction.identity == identity(value)
    )


def find_transaction_pair(result, value):

    return next(
        pair

        for pair in result.grouping.transaction_pairs

        if pair.identity == identity(value)
    )


def count_status(transaction, status):

    return sum(
        match.status == status

        for match in transaction.record_matches
    )


def get_matches(result, status):

    return tuple(
        match

        for match in result.record_matches

        if match.status == status
    )


def get_paired_matches(result):

    return tuple(
        match

        for match in result.record_matches

        if (
            match.old_record is not None
            and match.new_record is not None
        )
    )


def get_old_rows(result):

    return tuple(
        match.old_record.excel_row

        for match in result.record_matches

        if match.old_record is not None
    )


def get_new_rows(result):

    return tuple(
        match.new_record.excel_row

        for match in result.record_matches

        if match.new_record is not None
    )


def replace_original_cell(
    workbook,
    excel_row,
    excel_column,
    replacement_cell,
):
    """
    Create a separate synthetic immutable workbook model.

    Original workbook objects are not modified.
    """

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


def make_case(
    old_rows,
    new_rows,
    *,
    item_key=True,
    line_key=False,
    inherit_old=False,
    inherit_new=False,
    tolerance=ZERO,
    map_primary=False,
    comparison_type=NUMERIC,
    mapping_rows=None,
    additional_rules=(),
    execute=True,
):
    """
    Create a reusable synthetic matching scenario.

    By default:
        Primary identity = ID.
        Secondary identity = Item.
        Compared field = Qty.
        Remarks and Line are not compared.
    """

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

    if mapping_rows is None:

        mapping_rows = [
            ["Qty", "Qty"],
        ]

        if map_primary:

            mapping_rows.append(
                ["ID", "ID"]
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

    rules = (
        FieldComparisonRule(
            ColumnPair(
                3,
                3,
                comparison_type,
            ),
            numeric_tolerance=tolerance,
        ),
        *additional_rules,
    )

    config = ComparisonConfig(
        mode=ComparisonMode.SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=(
            ColumnPair(2, 2)
            if item_key
            else None
        ),

        line_identity_columns=(
            (ColumnPair(4, 4),)
            if line_key
            else ()
        ),

        field_rules=rules,

        inherit_old_parent_id=inherit_old,

        inherit_new_parent_id=inherit_new,
    )

    result = None

    if execute:

        result = match_selected_transactions(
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

    return match_selected_transactions(
        **arguments
    )


def assert_complete_coverage(
    result,
    old_count,
    new_count,
):

    assert result.old_accounted_records == old_count

    assert result.new_accounted_records == new_count

    assert len(get_old_rows(result)) == len(
        set(get_old_rows(result))
    )

    assert len(get_new_rows(result)) == len(
        set(get_new_rows(result))
    )

    assert verify_complete_matching_coverage(
        result
    ) is None


def get_outcome_counts(result):

    return {
        status: result.count_by_status(status)

        for status in MatchStatus
    }


# ==========================================================
# 3. SHARED INTEGRATION FIXTURE
# ==========================================================

@pytest.fixture(scope="module")
def sample():

    old_content = make_workbook(
        [
            ["po_no", "item_code", "qty", "remarks"],

            ["00110", "A", 10, "Original A1"],
            ["00110", "B", 20, "Original B"],
            ["00110", "A", 10, "Original A2"],
            ["00110", "C", 5, "Original C"],
            ["00110", "D", 8, "Original D"],

            ["00111", "X", 10, "X1"],
            ["00111", "X", 20, "X2"],

            ["00112", "Y", 10, "Y1"],
            ["00112", "Y", 20, "Y2"],

            ["00113", "Z", 30, "Old only"],

            ["00114", "Q", 10, "Known item"],

            [None, "ORPHAN", 1, "Unassigned old"],
        ]
    )

    new_content = make_workbook(
        [
            [
                "Quantity",
                "Description",
                "Purchase Order ID",
                "Item Code",
            ],

            [7, "Updated C", "00110", "C"],
            [10, "Updated A1", "00110", "A"],
            [12, "Additional E", "00110", "E"],
            [10, "Updated A2", "00110", "A"],
            [20, "Updated B", "00110", "B"],

            [12, "Updated X1", "00111", "X"],
            [22, "Updated X2", "00111", "X"],

            [25, "Updated Y2", "00112", "Y"],
            [10, "Updated Y1", "00112", "Y"],

            [40, "New only", "00115", "Z"],

            [15, "Unknown item", "00114", None],

            [2, "Unassigned new", None, "ORPHAN"],
        ]
    )

    mapping_content = make_workbook(
        [
            ["Old", "New"],
            ["qty", "Quantity"],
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
        mode=ComparisonMode.SHEET,

        primary_key=ColumnPair(1, 3),

        item_key=ColumnPair(2, 4),

        field_rules=(
            FieldComparisonRule(
                ColumnPair(
                    3,
                    1,
                    NUMERIC,
                )
            ),
        ),
    )

    plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    result = match_selected_transactions(
        old_data,
        new_data,
        mapping_data,
        config,
        plan=plan,
    )

    voucher_config = replace(
        config,
        mode=ComparisonMode.VOUCHER,
        selected_identity=identity("00110"),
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
        voucher_config=voucher_config,

        plan=plan,
        result=result,
        grouping=result.grouping,
    )


# ==========================================================
# 4. MODULE AND RESULT VALIDATION
# ==========================================================

def test_item_matcher_version():

    assert ITEM_MATCHER_VERSION == "1.0.0"


def test_item_matching_result_type(sample):

    assert isinstance(
        sample.result,
        ItemMatchingResult,
    )


def test_original_configuration_retained(sample):

    assert sample.result.config == sample.config


def test_authorized_mapping_plan_retained(sample):

    assert sample.result.mapping_plan == sample.plan

    assert sample.result.mapping_plan.can_compare


def test_complete_grouping_retained(sample):

    assert sample.result.grouping is sample.grouping


def test_original_workbook_references_retained(sample):

    assert (
        sample.grouping.old_result.workbook
        is sample.old_data
    )

    assert (
        sample.grouping.new_result.workbook
        is sample.new_data
    )


@pytest.mark.parametrize(
    "status,expected",
    [
        (MATCHED, 4),
        (MISMATCHED, 2),
        (MISSING, 2),
        (EXTRA, 2),
        (AMBIGUOUS, 6),
        (NOT_COMPARABLE, 0),
        (WITHIN_TOLERANCE, 0),
    ],
)
def test_complete_status_counts(
    sample,
    status,
    expected,
):

    assert sample.result.count_by_status(
        status
    ) == expected


@pytest.mark.parametrize(
    "status",
    [
        None,
        "Matched",
        "Ambiguous",
        0,
        True,
        [],
    ],
)
def test_invalid_match_status_rejected(sample, status):

    with pytest.raises(ItemMatchingError):

        sample.result.count_by_status(status)


# ==========================================================
# 5. MAIN TRANSACTION MATCHING RESULTS
# ==========================================================

@pytest.mark.parametrize(
    "transaction,matched,mismatched,missing,extra,ambiguous",
    [
        ("00110", 3, 1, 1, 1, 0),
        ("00111", 0, 0, 0, 0, 4),
        ("00112", 1, 1, 0, 0, 0),
        ("00113", 0, 0, 1, 0, 0),
        ("00114", 0, 0, 0, 0, 2),
        ("00115", 0, 0, 0, 1, 0),
    ],
)
def test_transaction_matching_outcomes(
    sample,
    transaction,
    matched,
    mismatched,
    missing,
    extra,
    ambiguous,
):

    result = find_transaction(
        sample.result,
        transaction,
    )

    assert count_status(result, MATCHED) == matched

    assert count_status(result, MISMATCHED) == mismatched

    assert count_status(result, MISSING) == missing

    assert count_status(result, EXTRA) == extra

    assert count_status(result, AMBIGUOUS) == ambiguous


@pytest.mark.parametrize(
    "transaction,old_count,new_count",
    [
        ("00110", 5, 5),
        ("00111", 2, 2),
        ("00112", 2, 2),
        ("00113", 1, 0),
        ("00114", 1, 1),
        ("00115", 0, 1),
    ],
)
def test_transaction_original_record_counts(
    sample,
    transaction,
    old_count,
    new_count,
):

    result = find_transaction(
        sample.result,
        transaction,
    )

    assert result.old_record_count == old_count

    assert result.new_record_count == new_count


def test_transaction_union_order_retained(sample):

    assert tuple(
        transaction.identity

        for transaction in sample.result.transactions
    ) == tuple(
        identity(value)

        for value in (
            "00110",
            "00111",
            "00112",
            "00113",
            "00114",
            "00115",
        )
    )


def test_main_result_pair_count(sample):

    assert sample.result.paired_count == 6


def test_main_result_complete_coverage(sample):

    assert_complete_coverage(
        sample.result,
        12,
        12,
    )


# ==========================================================
# 6. EXACT MATCHING WITH REORDERED ROWS
# ==========================================================

def test_reordered_item_c_correctly_paired(sample):

    transaction = find_transaction(
        sample.result,
        "00110",
    )

    match = next(
        match

        for match in transaction.record_matches

        if match.status == MISMATCHED
    )

    assert match.old_record.item_identity == identity("C")

    assert match.new_record.item_identity == identity("C")

    assert match.old_record.excel_row == 5

    assert match.new_record.excel_row == 2


def test_original_mismatch_values_retained(sample):

    transaction = find_transaction(
        sample.result,
        "00110",
    )

    match = next(
        match

        for match in transaction.record_matches

        if match.status == MISMATCHED
    )

    assert len(match.fields) == 1

    field = match.fields[0]

    assert field.old_cell.value == 5

    assert field.new_cell.value == 7

    assert field.numeric_difference == Decimal("2")


def test_exact_matches_use_signature_method(sample):

    for match in get_matches(
        sample.result,
        MATCHED,
    ):

        assert match.method == MatchMethod.EXACT_SIGNATURE


@pytest.mark.parametrize(
    "order",
    list(permutations(range(3))),
)
def test_matching_independent_of_new_row_order(order):

    rows = [
        ["PO-1", "A", 10, "L1", "Original A"],
        ["PO-1", "B", 20, "L2", "Original B"],
        ["PO-1", "C", 30, "L3", "Original C"],
    ]

    case = make_case(
        rows,
        [rows[index] for index in order],
    )

    assert case.result.matched_count == 3

    assert case.result.mismatched_count == 0

    assert case.result.ambiguous_count == 0

    assert_complete_coverage(
        case.result,
        3,
        3,
    )


@pytest.mark.parametrize(
    "old_order",
    list(permutations(range(3))),
)
def test_matching_independent_of_old_row_order(old_order):

    rows = [
        ["PO-1", "A", 10, "L1", "Old A"],
        ["PO-1", "A", 20, "L1", "Old A2"],
        ["PO-1", "B", 30, "L2", "Old B"],
    ]

    case = make_case(
        [rows[index] for index in old_order],
        list(reversed(rows)),
    )

    assert case.result.matched_count == 3

    assert case.result.ambiguous_count == 0

    assert_complete_coverage(
        case.result,
        3,
        3,
    )


# ==========================================================
# 7. EXACT DUPLICATE MULTIPLICITY
# ==========================================================

@pytest.mark.parametrize(
    "old_count,new_count",
    [
        (old_count, new_count)

        for old_count in range(6)

        for new_count in range(6)
    ],
)
def test_exact_duplicate_multiplicity(
    old_count,
    new_count,
):

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", f"Old {index}"]

            for index in range(old_count)
        ],
        [
            ["PO-1", "A", 10, "L1", f"New {index}"]

            for index in range(new_count)
        ],
    )

    result = case.result

    assert result.matched_count == min(
        old_count,
        new_count,
    )

    assert result.missing_count == max(
        0,
        old_count - new_count,
    )

    assert result.extra_count == max(
        0,
        new_count - old_count,
    )

    assert result.mismatched_count == 0

    assert result.ambiguous_count == 0

    assert_complete_coverage(
        result,
        old_count,
        new_count,
    )


def test_identical_duplicate_occurrences_remain_distinct(
    sample,
):

    transaction = find_transaction(
        sample.result,
        "00110",
    )

    duplicate_matches = tuple(
        match

        for match in transaction.record_matches

        if (
            match.old_record is not None
            and match.old_record.item_identity
            == identity("A")
        )
    )

    assert len(duplicate_matches) == 2

    assert {
        match.old_record.excel_row
        for match in duplicate_matches
    } == {2, 4}

    assert {
        match.new_record.excel_row
        for match in duplicate_matches
    } == {3, 5}


def test_duplicate_matching_is_deterministic():

    rows = [
        ["PO-1", "A", 10, "L1", "First"],
        ["PO-1", "A", 10, "L1", "Second"],
        ["PO-1", "A", 10, "L1", "Third"],
    ]

    case = make_case(
        rows,
        list(reversed(rows)),
    )

    first = case.result

    second = execute_case(case)

    assert first == second

    assert first.matched_count == 3


def test_duplicate_multiplicity_with_multiple_signatures():

    case = make_case(
        [
            ["PO-1", "A", quantity, "L1", "Old"]

            for quantity in (10, 10, 20, 20, 30)
        ],
        [
            ["PO-1", "A", quantity, "L1", "New"]

            for quantity in (20, 10, 30, 10, 20)
        ],
    )

    assert case.result.matched_count == 5

    assert case.result.ambiguous_count == 0

    assert_complete_coverage(
        case.result,
        5,
        5,
    )


# ==========================================================
# 8. UNIQUE RESIDUAL MATCHING
# ==========================================================

@pytest.mark.parametrize(
    "old_values,new_values,matched,mismatched",
    [
        ((10,), (11,), 0, 1),
        ((10, 20), (10, 25), 1, 1),
        ((10, 10, 20), (10, 10, 25), 2, 1),
        ((10, 20, 30), (30, 25, 10), 2, 1),
        ((10, 10, 10), (10, 10, 12), 2, 1),
    ],
)
def test_unique_residual_pair_after_exact_matches(
    old_values,
    new_values,
    matched,
    mismatched,
):

    case = make_case(
        [
            ["PO-1", "A", value, "L1", "Old"]

            for value in old_values
        ],
        [
            ["PO-1", "A", value, "L1", "New"]

            for value in new_values
        ],
    )

    assert case.result.matched_count == matched

    assert case.result.mismatched_count == mismatched

    assert case.result.ambiguous_count == 0

    for match in get_matches(
        case.result,
        MISMATCHED,
    ):

        assert match.method == MatchMethod.UNIQUE_ITEM_KEY

    assert_complete_coverage(
        case.result,
        len(old_values),
        len(new_values),
    )


def test_unique_residual_numeric_difference_direction():

    case = make_case(
        [
            ["PO-1", "A", 25, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 20, "L1", "New"],
        ],
    )

    field = case.result.record_matches[0].fields[0]

    assert field.numeric_difference == Decimal("-5")


# ==========================================================
# 9. AMBIGUOUS RECORD MATCHING
# ==========================================================

@pytest.mark.parametrize(
    "old_values,new_values,expected_matched,expected_ambiguous",
    [
        ((10, 20), (12, 22), 0, 4),
        ((10,), (12, 22), 0, 3),
        ((10, 20), (12,), 0, 3),
        ((10, 20, 30), (12, 22, 32), 0, 6),
        ((10, 20, 30), (10, 22, 32), 1, 4),
        ((10, 10, 20), (10, 12, 25), 1, 4),
        ((10, 20, 30), (10, 25), 1, 3),
        ((10, 20), (10, 25, 30), 1, 3),
    ],
)
def test_unresolved_multiple_candidates_remain_ambiguous(
    old_values,
    new_values,
    expected_matched,
    expected_ambiguous,
):

    case = make_case(
        [
            ["PO-1", "A", value, "L1", "Old"]

            for value in old_values
        ],
        [
            ["PO-1", "A", value, "L1", "New"]

            for value in new_values
        ],
    )

    result = case.result

    assert result.matched_count == expected_matched

    assert result.ambiguous_count == expected_ambiguous

    assert result.mismatched_count == 0

    assert result.missing_count == 0

    assert result.extra_count == 0

    for match in get_matches(result, AMBIGUOUS):

        assert (
            match.old_record is None
            or match.new_record is None
        )

        assert match.method == MatchMethod.NONE

        assert match.fields == ()

    assert_complete_coverage(
        result,
        len(old_values),
        len(new_values),
    )


def test_unmapped_remarks_cannot_resolve_ambiguity():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Same reference 1"],
            ["PO-1", "A", 20, "L1", "Same reference 2"],
        ],
        [
            ["PO-1", "A", 12, "L1", "Same reference 1"],
            ["PO-1", "A", 22, "L1", "Same reference 2"],
        ],
    )

    assert case.result.ambiguous_count == 4

    assert case.result.paired_count == 0


def test_unconfigured_line_cannot_resolve_ambiguity():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            ["PO-1", "A", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 12, "L1", "New"],
            ["PO-1", "A", 22, "L2", "New"],
        ],
        line_key=False,
    )

    assert case.result.ambiguous_count == 4

    assert case.result.paired_count == 0


def test_ambiguous_status_does_not_hide_original_records():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old 1"],
            ["PO-1", "A", 20, "L1", "Old 2"],
        ],
        [
            ["PO-1", "A", 12, "L1", "New 1"],
            ["PO-1", "A", 22, "L1", "New 2"],
        ],
    )

    preview = get_record_match_preview(
        case.result
    )

    assert len(preview) == 4

    assert all(
        row["Status"] == AMBIGUOUS.value
        for row in preview
    )

    assert_complete_coverage(
        case.result,
        2,
        2,
    )


# ==========================================================
# 10. TRANSACTION AND ITEM IDENTITY BOUNDARIES
# ==========================================================

@pytest.mark.parametrize(
    "old_id,new_id",
    [
        ("PO-1", "PO-2"),
        ("00110", "110"),
        ("ABC", "abc"),
        ("ABC", "ABC "),
        ("110", 110),
        (True, 1),
        (False, 0),
    ],
)
def test_different_transaction_ids_never_paired(
    old_id,
    new_id,
):

    case = make_case(
        [
            [old_id, "A", 100, "L1", "Old"],
        ],
        [
            [new_id, "A", 100, "L1", "New"],
        ],
    )

    assert case.result.paired_count == 0

    assert case.result.missing_count == 1

    assert case.result.extra_count == 1


@pytest.mark.parametrize(
    "old_item,new_item",
    [
        ("A", "B"),
        ("00110", "110"),
        ("ABC", "abc"),
        ("ABC", "ABC "),
        ("110", 110),
        (True, 1),
        (False, 0),
    ],
)
def test_different_item_ids_never_paired(
    old_item,
    new_item,
):

    case = make_case(
        [
            ["PO-1", old_item, 100, "L1", "Old"],
        ],
        [
            ["PO-1", new_item, 100, "L1", "New"],
        ],
    )

    assert case.result.paired_count == 0

    assert case.result.missing_count == 1

    assert case.result.extra_count == 1

    assert_complete_coverage(
        case.result,
        1,
        1,
    )


def test_explicit_numeric_item_identity_policy():

    case = make_case(
        [
            ["PO-1", "00110", 100, "L1", "Old"],
        ],
        [
            ["PO-1", 110, 100, "L1", "New"],
        ],
        execute=False,
    )

    config = replace(
        case.config,
        item_key=ColumnPair(
            2,
            2,
            NUMERIC,
        ),
    )

    result = execute_case(
        case,
        config=config,
    )

    assert result.matched_count == 1


# ==========================================================
# 11. ADDITIONAL LINE IDENTITY MATCHING
# ==========================================================

@pytest.mark.parametrize(
    "old_line,new_line",
    [
        ("L1", "L2"),
        ("001", "1"),
        ("A", "a"),
        ("A", "A "),
        ("10", 10),
    ],
)
def test_different_line_identities_never_paired(
    old_line,
    new_line,
):

    case = make_case(
        [
            ["PO-1", "A", 100, old_line, "Old"],
        ],
        [
            ["PO-1", "A", 100, new_line, "New"],
        ],
        line_key=True,
    )

    assert case.result.paired_count == 0

    assert case.result.missing_count == 1

    assert case.result.extra_count == 1


def test_unique_line_identity_resolves_duplicate_items():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old 1"],
            ["PO-1", "A", 20, "L2", "Old 2"],
        ],
        [
            ["PO-1", "A", 25, "L2", "New 2"],
            ["PO-1", "A", 15, "L1", "New 1"],
        ],
        line_key=True,
    )

    assert case.result.mismatched_count == 2

    assert case.result.ambiguous_count == 0

    for match in case.result.record_matches:

        assert match.method == MatchMethod.UNIQUE_LINE_ID

        assert (
            match.old_record.line_identity
            == match.new_record.line_identity
        )

        assert (
            match.fields[0].numeric_difference
            == Decimal("5")
        )


def test_equal_line_identity_cannot_override_different_item():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "B", 100, "L1", "New"],
        ],
        line_key=True,
    )

    assert case.result.paired_count == 0

    assert case.result.missing_count == 1

    assert case.result.extra_count == 1


def test_multiple_additional_line_components():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "BATCH-1"],
            ["PO-1", "A", 20, "L1", "BATCH-2"],
        ],
        [
            ["PO-1", "A", 25, "L1", "BATCH-2"],
            ["PO-1", "A", 15, "L1", "BATCH-1"],
        ],
        execute=False,
    )

    config = replace(
        case.config,
        line_identity_columns=(
            ColumnPair(4, 4),
            ColumnPair(5, 5),
        ),
    )

    result = execute_case(
        case,
        config=config,
    )

    assert result.mismatched_count == 2

    assert result.ambiguous_count == 0

    assert all(
        len(match.old_record.line_identity) == 2

        for match in result.record_matches
    )


def test_line_identity_without_item_key():

    case = make_case(
        [
            ["PO-1", "Old A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "New A", 20, "L1", "New"],
        ],
        item_key=False,
        line_key=True,
    )

    assert case.result.mismatched_count == 1

    assert (
        case.result.record_matches[0].method
        == MatchMethod.UNIQUE_LINE_ID
    )


# ==========================================================
# 12. PRIMARY-ONLY MATCHING
# ==========================================================

def test_primary_only_exact_matching():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "B", 10, "L2", "New"],
        ],
        item_key=False,
    )

    assert case.result.matched_count == 1


def test_primary_only_unique_residual_matching():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "B", 20, "L2", "New"],
        ],
        item_key=False,
    )

    assert case.result.mismatched_count == 1

    match = case.result.record_matches[0]

    assert match.method == (
        MatchMethod.UNIQUE_REMAINING_RECORD
    )

    assert match.old_record.item_identity == ()

    assert match.new_record.item_identity == ()


def test_primary_only_multiple_candidates_are_ambiguous():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            ["PO-1", "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 12, "L1", "New"],
            ["PO-1", "B", 22, "L2", "New"],
        ],
        item_key=False,
    )

    assert case.result.ambiguous_count == 4

    assert case.result.paired_count == 0


# ==========================================================
# 13. MISSING AND ADDITIONAL RECORDS
# ==========================================================

@pytest.mark.parametrize(
    "old_count,new_count",
    [
        (1, 0),
        (2, 0),
        (5, 0),
        (0, 1),
        (0, 2),
        (0, 5),
    ],
)
def test_one_sided_transaction_records(
    old_count,
    new_count,
):

    case = make_case(
        [
            ["PO-1", "A", index, "L1", "Old"]

            for index in range(old_count)
        ],
        [
            ["PO-1", "A", index, "L1", "New"]

            for index in range(new_count)
        ],
    )

    assert case.result.missing_count == old_count

    assert case.result.extra_count == new_count

    assert case.result.paired_count == 0

    assert case.result.ambiguous_count == 0

    assert_complete_coverage(
        case.result,
        old_count,
        new_count,
    )


def test_missing_record_retains_old_original_values(sample):

    match = next(
        match

        for match in find_transaction(
            sample.result,
            "00110",
        ).record_matches

        if match.status == MISSING
    )

    assert match.old_record.item_identity == identity("D")

    assert match.new_record is None

    assert match.fields == ()

    assert match.old_record.record.cells[2].value == 8


def test_extra_record_retains_new_original_values(sample):

    match = next(
        match

        for match in find_transaction(
            sample.result,
            "00110",
        ).record_matches

        if match.status == EXTRA
    )

    assert match.new_record.item_identity == identity("E")

    assert match.old_record is None

    assert match.fields == ()

    assert match.new_record.record.cells[0].value == 12


def test_one_sided_transaction_with_missing_item_identity():

    case = make_case(
        [
            ["PO-1", None, 100, "L1", "Old"],
        ],
        [],
    )

    assert case.result.missing_count == 1

    assert case.result.paired_count == 0

    assert_complete_coverage(
        case.result,
        1,
        0,
    )


# ==========================================================
# 14. INCOMPLETE IDENTITY PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "incomplete_item",
    [
        None,
        "",
        " ",
        "   ",
        "=A2",
        "#N/A",
        "#VALUE!",
    ],
)
def test_incomplete_new_item_prevents_unsafe_pairing(
    incomplete_item,
):

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", incomplete_item, 20, "L1", "New"],
        ],
    )

    assert case.result.ambiguous_count == 2

    assert case.result.paired_count == 0

    assert case.result.missing_count == 0

    assert case.result.extra_count == 0


@pytest.mark.parametrize(
    "incomplete_item",
    [
        None,
        "",
        " ",
        "=A2",
        "#N/A",
    ],
)
def test_incomplete_old_item_prevents_unsafe_pairing(
    incomplete_item,
):

    case = make_case(
        [
            ["PO-1", incomplete_item, 10, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 20, "L1", "New"],
        ],
    )

    assert case.result.ambiguous_count == 2

    assert case.result.paired_count == 0


def test_both_item_identities_missing_are_not_paired():

    case = make_case(
        [
            ["PO-1", None, 100, "L1", "Old"],
        ],
        [
            ["PO-1", None, 100, "L1", "New"],
        ],
    )

    assert case.result.ambiguous_count == 2

    assert case.result.matched_count == 0


def test_missing_configured_line_identity_blocks_pairing():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 20, None, "New"],
        ],
        line_key=True,
    )

    assert case.result.ambiguous_count == 2

    assert case.result.paired_count == 0


def test_known_conflicting_item_rules_out_incomplete_candidate():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "B", 20, None, "New"],
        ],
        line_key=True,
    )

    assert case.result.missing_count == 1

    assert case.result.ambiguous_count == 1

    assert case.result.paired_count == 0


def test_known_conflicting_line_rules_out_incomplete_candidate():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", None, 20, "L2", "New"],
        ],
        line_key=True,
    )

    assert case.result.missing_count == 1

    assert case.result.ambiguous_count == 1


def test_incomplete_candidate_blocks_unique_residual_pair():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 20, "L1", "New 1"],
            ["PO-1", None, 30, "L1", "New 2"],
        ],
    )

    assert case.result.ambiguous_count == 3

    assert case.result.paired_count == 0


def test_complete_exact_match_retained_with_incomplete_candidate():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 10, "L1", "Exact"],
            ["PO-1", None, 30, "L1", "Incomplete"],
        ],
    )

    assert case.result.matched_count == 1

    assert case.result.ambiguous_count == 1

    assert_complete_coverage(
        case.result,
        1,
        2,
    )


# ==========================================================
# 15. PROTECTED FORMULAS AND EXCEL ERRORS
# ==========================================================

@pytest.mark.parametrize(
    "protected_value",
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
    ],
)
def test_identical_protected_values_are_not_exact_matches(
    protected_value,
):

    case = make_case(
        [
            ["PO-1", "A", protected_value, "L1", "Old"],
        ],
        [
            ["PO-1", "A", protected_value, "L1", "New"],
        ],
    )

    assert case.result.matched_count == 0

    assert case.result.not_comparable_count == 1

    assert case.result.paired_count == 1

    match = case.result.record_matches[0]

    assert match.method == MatchMethod.UNIQUE_ITEM_KEY

    assert match.fields[0].status == (
        FieldStatus.NOT_COMPARABLE
    )


@pytest.mark.parametrize(
    "old_value,new_value",
    [
        ("=1+1", 2),
        (2, "=1+1"),
        ("#N/A", 100),
        (100, "#N/A"),
        ("=1+1", None),
        (None, "#VALUE!"),
    ],
)
def test_protected_mapped_values_require_review(
    old_value,
    new_value,
):

    case = make_case(
        [
            ["PO-1", "A", old_value, "L1", "Old"],
        ],
        [
            ["PO-1", "A", new_value, "L1", "New"],
        ],
    )

    assert case.result.not_comparable_count == 1

    assert case.result.matched_count == 0

    assert case.result.record_matches[0].fields[
        0
    ].numeric_difference is None


def test_protected_values_with_multiple_candidates_are_ambiguous():

    case = make_case(
        [
            ["PO-1", "A", "=1+1", "L1", "Old 1"],
            ["PO-1", "A", "=2+2", "L1", "Old 2"],
        ],
        [
            ["PO-1", "A", 2, "L1", "New 1"],
            ["PO-1", "A", 4, "L1", "New 2"],
        ],
    )

    assert case.result.ambiguous_count == 4

    assert case.result.paired_count == 0


def test_unmapped_formula_does_not_affect_matching():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "=A2"],
        ],
        [
            ["PO-1", "A", 100, "L1", "Different"],
        ],
    )

    assert case.result.matched_count == 1

    assert (
        case.result.record_matches[0]
        .old_record.record.cells[4].kind
        == CellKind.FORMULA
    )


def test_unmapped_excel_error_does_not_affect_matching():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "#N/A"],
        ],
        [
            ["PO-1", "A", 100, "L1", "Different"],
        ],
    )

    assert case.result.matched_count == 1


# ==========================================================
# 16. NUMERICAL PRECISION AND TOLERANCE
# ==========================================================

@pytest.mark.parametrize(
    "old_value,new_value",
    [
        (100, 100.0),
        ("100", "100.00"),
        ("100.00", 100),
        ("1E+2", 100),
        ("0.000", 0),
        ("-0", 0),
        ("00110", 110),
    ],
)
def test_authorized_numeric_equivalence_matches(
    old_value,
    new_value,
):

    case = make_case(
        [
            ["PO-1", "A", old_value, "L1", "Old"],
        ],
        [
            ["PO-1", "A", new_value, "L1", "New"],
        ],
    )

    assert case.result.matched_count == 1

    assert (
        case.result.record_matches[0].method
        == MatchMethod.EXACT_SIGNATURE
    )


def test_exact_default_does_not_convert_numeric_text():

    case = make_case(
        [
            ["PO-1", "A", "100", "L1", "Old"],
        ],
        [
            ["PO-1", "A", 100, "L1", "New"],
        ],
        comparison_type=EXACT,
    )

    assert case.result.mismatched_count == 1

    assert case.result.matched_count == 0


@pytest.mark.parametrize(
    "old_value,new_value",
    [
        (None, 0),
        (0, None),
        (None, "0"),
        ("0", None),
    ],
)
def test_blank_and_zero_are_not_exact_matches(
    old_value,
    new_value,
):

    case = make_case(
        [
            ["PO-1", "A", old_value, "L1", "Old"],
        ],
        [
            ["PO-1", "A", new_value, "L1", "New"],
        ],
    )

    assert case.result.mismatched_count == 1


def test_two_blank_mapped_values_can_match():

    case = make_case(
        [
            ["PO-1", "A", None, "L1", "Old"],
        ],
        [
            ["PO-1", "A", None, "L1", "New"],
        ],
    )

    assert case.result.matched_count == 1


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
def test_numeric_tolerance_status_remains_distinct(
    new_value,
    expected_status,
):

    case = make_case(
        [
            ["PO-1", "A", "100", "L1", "Old"],
        ],
        [
            ["PO-1", "A", new_value, "L1", "New"],
        ],
        tolerance=Decimal("0.01"),
    )

    match = case.result.record_matches[0]

    assert match.status == expected_status

    if expected_status == MATCHED:

        assert match.method == MatchMethod.EXACT_SIGNATURE

    else:

        assert match.method == MatchMethod.UNIQUE_ITEM_KEY


def test_numeric_tolerance_does_not_resolve_multiple_candidates():

    case = make_case(
        [
            ["PO-1", "A", "100", "L1", "Old"],
            ["PO-1", "A", "200", "L1", "Old"],
        ],
        [
            ["PO-1", "A", "100.001", "L1", "New"],
            ["PO-1", "A", "200.001", "L1", "New"],
        ],
        tolerance=Decimal("0.01"),
    )

    assert case.result.ambiguous_count == 4

    assert case.result.paired_count == 0

    assert case.result.within_tolerance_count == 0


@pytest.mark.parametrize(
    "precision",
    [3, 10, 28],
)
def test_high_precision_matching_preserves_difference(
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

    with localcontext() as context:

        context.prec = precision

        case = make_case(
            [
                ["PO-1", "A", old_value, "L1", "Old"],
            ],
            [
                ["PO-1", "A", new_value, "L1", "New"],
            ],
        )

        match = case.result.record_matches[0]

        assert match.status == MISMATCHED

        assert (
            match.fields[0].numeric_difference
            == Decimal("1E-20")
        )

        assert context.prec == precision


def test_original_xml_numeric_precision_controls_signatures():

    case = make_case(
        [
            ["PO-1", "A", 1250.1234567890123, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 1250.1234567890123, "L1", "New"],
        ],
        execute=False,
    )

    old_data = replace_original_cell(
        case.old_data,
        2,
        3,
        CellData(
            1250.1234567890123,
            raw_numeric_text="1250.12345678901234567",
        ),
    )

    new_data = replace_original_cell(
        case.new_data,
        2,
        3,
        CellData(
            1250.1234567890123,
            raw_numeric_text="1250.12345678901234568",
        ),
    )

    result = execute_case(
        case,
        old_data=old_data,
        new_data=new_data,
    )

    assert result.matched_count == 0

    assert result.mismatched_count == 1

    field = result.record_matches[0].fields[0]

    assert field.old_cell.value == field.new_cell.value

    assert (
        field.numeric_difference
        == Decimal("1E-17")
    )


# ==========================================================
# 17. EVERY AUTHORIZED MAPPED FIELD COMPARED
# ==========================================================

def test_only_mapping_authorized_fields_compared(sample):

    for match in get_paired_matches(sample.result):

        assert len(match.fields) == 1

        assert match.fields[0].old_column.name == "qty"

        assert match.fields[0].new_column.name == "Quantity"


def test_unmapped_original_values_remain_available(sample):

    match = next(
        match

        for match in get_matches(
            sample.result,
            MISMATCHED,
        )

        if match.old_record.item_identity == identity("C")
    )

    assert (
        match.old_record.record.cells[3].value
        == "Original C"
    )

    assert (
        match.new_record.record.cells[1].value
        == "Updated C"
    )

    assert match.old_record.record.column_count == 4

    assert match.new_record.record.column_count == 4


def test_multiple_mapped_fields_are_compared():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old remarks"],
        ],
        [
            ["PO-1", "A", 110, "L1", "New remarks"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Line", "Line"],
            ["Remarks", "Remarks"],
        ],
    )

    match = case.result.record_matches[0]

    assert match.status == MISMATCHED

    assert len(match.fields) == 3

    assert tuple(
        field.old_column.name

        for field in match.fields

        if field.status == FieldStatus.MISMATCHED
    ) == (
        "Qty",
        "Remarks",
    )


def test_identical_qty_cannot_hide_other_mapped_difference():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old remarks"],
        ],
        [
            ["PO-1", "A", 100, "L1", "New remarks"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Remarks"],
        ],
    )

    assert case.result.matched_count == 0

    assert case.result.mismatched_count == 1


def test_equal_transaction_totals_do_not_hide_item_changes():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            ["PO-1", "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 15, "L1", "New"],
            ["PO-1", "B", 15, "L2", "New"],
        ],
    )

    # Synthetic totals are equal, but both items differ.

    assert 10 + 20 == 15 + 15

    assert case.result.mismatched_count == 2

    assert case.result.matched_count == 0

    assert case.result.transactions[0].aggregates == ()


def test_not_comparable_field_takes_priority_over_mismatch():

    case = make_case(
        [
            ["PO-1", "A", "=1+1", "L1", "Old remarks"],
        ],
        [
            ["PO-1", "A", 2, "L1", "New remarks"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Remarks"],
        ],
    )

    match = case.result.record_matches[0]

    assert match.status == NOT_COMPARABLE

    assert tuple(
        field.status

        for field in match.fields
    ) == (
        FieldStatus.NOT_COMPARABLE,
        FieldStatus.MISMATCHED,
    )


def test_mismatch_takes_priority_over_within_tolerance():

    case = make_case(
        [
            ["PO-1", "A", "100", "L1", "Old remarks"],
        ],
        [
            ["PO-1", "A", "100.001", "L1", "New remarks"],
        ],
        tolerance=Decimal("0.01"),
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Remarks"],
        ],
    )

    assert case.result.mismatched_count == 1

    assert case.result.within_tolerance_count == 0


# ==========================================================
# 18. PARTIAL MAPPING AUTHORIZATION
# ==========================================================

def test_partial_mapping_compares_only_resolved_fields():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 100, "L1", "New"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Missing New Header"],
        ],
    )

    result = case.result

    assert result.mapping_plan.resolved_count == 1

    assert result.mapping_plan.unresolved_count == 1

    assert result.matched_count == 1

    assert len(result.record_matches[0].fields) == 1

    summary = get_item_matching_summary(result)

    assert summary["unresolved_mappings"] == 1


def test_partial_mapping_retains_resolved_field_differences():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 110, "L1", "New"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Missing Old Header", "Remarks"],
        ],
    )

    assert case.result.mismatched_count == 1

    assert case.result.mapping_plan.unresolved_count == 1


def test_strict_mapping_completeness_rejects_partial_mapping():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 100, "L1", "New"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Missing New Header"],
        ],
        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_case(
            case,
            require_all_mappings=True,
        )


def test_strict_mapping_completeness_accepts_complete_mapping(
    sample,
):

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
        require_all_mappings=True,
    )

    assert result.mapping_plan.unresolved_count == 0

    assert result.matched_count == 4


def test_no_resolved_mappings_blocks_item_matching():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 100, "L1", "New"],
        ],
        mapping_rows=[
            ["Missing Old", "Missing New"],
        ],
        execute=False,
    )

    config = replace(
        case.config,
        field_rules=(),
    )

    with pytest.raises(DataComparisonError):

        execute_case(
            case,
            config=config,
        )


def test_duplicate_mapping_rows_do_not_duplicate_field_results():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 110, "L1", "New"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Qty", "Qty"],
        ],
    )

    assert case.result.mapping_plan.resolved_count == 1

    assert len(
        case.result.record_matches[0].fields
    ) == 1


def test_conflicting_mapping_blocks_comparison():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Old"],
        ],
        [
            ["PO-1", "A", 100, "L1", "New"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Qty", "Remarks"],
        ],
        execute=False,
    )

    with pytest.raises(DataComparisonError):

        execute_case(case)


# ==========================================================
# 19. STALE AND ALTERED MAPPING AUTHORIZATION
# ==========================================================

def test_supplied_valid_mapping_plan_is_authorized(sample):

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
        plan=sample.plan,
    )

    assert result == sample.result


def test_changed_mapping_workbook_rejects_old_plan(sample):

    mapping_data = make_mapping(
        [
            ["remarks", "Description"],
        ]
    )

    config = replace(
        sample.config,
        field_rules=(),
    )

    with pytest.raises(DataComparisonError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            mapping_data,
            config,
            plan=sample.plan,
        )


def test_empty_supplied_mapping_plan_rejected(sample):

    with pytest.raises(DataComparisonError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.config,
            plan=ColumnMappingPlan(()),
        )


def test_changed_numeric_tolerance_rejects_stale_plan(sample):

    original_rule = sample.config.field_rules[0]

    changed_rule = replace(
        original_rule,
        numeric_tolerance=Decimal("0.01"),
    )

    config = replace(
        sample.config,
        field_rules=(changed_rule,),
    )

    with pytest.raises(DataComparisonError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            config,
            plan=sample.plan,
        )


def test_changed_mapped_header_rejects_old_plan(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[2] = replace(
        columns[2],
        name="Changed Quantity",
    )

    old_data = replace(
        sample.old_data,
        columns=tuple(columns),
    )

    with pytest.raises(DataComparisonError):

        match_selected_transactions(
            old_data,
            sample.new_data,
            sample.mapping_data,
            sample.config,
            plan=sample.plan,
        )


# ==========================================================
# 20. GROUPING AUTHORIZATION
# ==========================================================

def test_supplied_valid_grouping_reused(sample):

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
        grouping=sample.grouping,
    )

    assert result.grouping is sample.grouping

    assert result == sample.result


def test_grouping_rebuilt_from_original_inputs(sample):

    result = authorize_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.config,
    )

    assert result == sample.grouping


def test_grouping_from_different_workbook_object_rejected(
    sample,
):

    copied_old = replace(
        sample.old_data
    )

    assert copied_old == sample.old_data

    assert copied_old is not sample.old_data

    with pytest.raises(ItemMatchingError):

        match_selected_transactions(
            copied_old,
            sample.new_data,
            sample.mapping_data,
            sample.config,
            grouping=sample.grouping,
        )


@pytest.mark.parametrize(
    "changes",
    [
        {"item_key": None},
        {"line_identity_columns": (ColumnPair(4, 2),)},
        {"inherit_old_parent_id": True},
        {"inherit_new_parent_id": True},
    ],
)
def test_stale_grouping_configuration_rejected(
    sample,
    changes,
):

    config = replace(
        sample.config,
        **changes,
    )

    with pytest.raises(ItemMatchingError):

        authorize_record_grouping(
            sample.old_data,
            sample.new_data,
            config,
            sample.grouping,
        )


def test_altered_secondary_identity_metadata_rejected(sample):

    grouping = sample.grouping

    old_group = grouping.old_result.groups[0]

    changed_assignment = replace(
        old_group.records[0],
        item_identity=identity("ALTERED"),
    )

    changed_group = replace(
        old_group,
        records=(
            changed_assignment,
            *old_group.records[1:],
        ),
    )

    changed_old_result = replace(
        grouping.old_result,
        groups=(
            changed_group,
            *grouping.old_result.groups[1:],
        ),
    )

    # Rebuild the pair relationships to keep structural
    # grouping references internally consistent.

    changed_pairs = build_transaction_pairs(
        changed_old_result,
        grouping.new_result,
    )

    changed_grouping = replace(
        grouping,
        old_result=changed_old_result,
        transaction_pairs=changed_pairs,
    )

    # Reconstruction from the original records must
    # still detect the incorrect secondary identity.

    with pytest.raises(MatchingIntegrityError):

        authorize_record_grouping(
            sample.old_data,
            sample.new_data,
            sample.config,
            changed_grouping,
        )


def test_altered_grouping_record_coverage_rejected(sample):

    changed_old = replace(
        sample.grouping.old_result,
        groups=sample.grouping.old_result.groups[:-1],
    )

    changed_grouping = replace(
        sample.grouping,
        old_result=changed_old,
    )

    with pytest.raises(DataComparisonError):

        authorize_record_grouping(
            sample.old_data,
            sample.new_data,
            sample.config,
            changed_grouping,
        )


# ==========================================================
# 21. AUTHORITATIVE INHERITANCE SETTINGS
# ==========================================================

@pytest.mark.parametrize(
    "old_enabled,new_enabled",
    [
        (False, False),
        (True, False),
        (False, True),
        (True, True),
    ],
)
def test_grouping_options_derived_from_comparison_config(
    old_enabled,
    new_enabled,
):

    case = make_case(
        [],
        [],
        inherit_old=old_enabled,
        inherit_new=new_enabled,
        execute=False,
    )

    options = get_grouping_options(
        case.config
    )

    assert options == RecordGroupingOptions(
        inherit_old_primary_id=old_enabled,
        inherit_new_primary_id=new_enabled,
    )


@pytest.mark.parametrize(
    "old_enabled,new_enabled",
    [
        (False, False),
        (True, False),
        (False, True),
        (True, True),
    ],
)
def test_independent_inheritance_during_item_matching(
    old_enabled,
    new_enabled,
):

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            [None, "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 10, "L1", "New"],
            [None, "B", 20, "L2", "New"],
        ],
        inherit_old=old_enabled,
        inherit_new=new_enabled,
    )

    result = case.result

    assert (
        result.grouping.old_result.inherited_record_count
        == int(old_enabled)
    )

    assert (
        result.grouping.new_result.inherited_record_count
        == int(new_enabled)
    )

    assert len(
        result.old_unassigned_records
    ) == int(not old_enabled)

    assert len(
        result.new_unassigned_records
    ) == int(not new_enabled)

    assert result.matched_count == (
        2 if old_enabled and new_enabled else 1
    )

    assert_complete_coverage(
        result,
        2,
        2,
    )


def test_inherited_new_record_matches_repeated_old_id():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            ["PO-1", "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 10, "L1", "New"],
            [None, "B", 20, "L2", "New"],
        ],
        inherit_new=True,
    )

    assert case.result.matched_count == 2

    match = next(
        match

        for match in case.result.record_matches

        if match.new_record.item_identity == identity("B")
    )

    assert match.new_record.inherited_parent_row == 2

    assert (
        match.new_record.transaction_identity
        == identity("PO-1")
    )

    assert match.new_record.record.cells[0].is_blank


def test_mapped_inherited_primary_cell_difference_preserved():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            ["PO-1", "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 10, "L1", "New"],
            [None, "B", 20, "L2", "New"],
        ],
        inherit_new=True,
        map_primary=True,
    )

    assert case.result.matched_count == 1

    assert case.result.mismatched_count == 1

    match = get_matches(
        case.result,
        MISMATCHED,
    )[0]

    field = next(
        field

        for field in match.fields

        if field.old_column.name == "ID"
    )

    assert field.old_cell.value == "PO-1"

    assert field.new_cell.is_blank

    assert field.status == FieldStatus.MISMATCHED


def test_both_inherited_original_primary_cells_remain_blank():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            [None, "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 10, "L1", "New"],
            [None, "B", 20, "L2", "New"],
        ],
        inherit_old=True,
        inherit_new=True,
        map_primary=True,
    )

    assert case.result.matched_count == 2


# ==========================================================
# 22. EXISTING COMPARISON MODEL COMPATIBILITY
# ==========================================================

def test_original_transaction_comparison_models_used(sample):

    assert all(
        isinstance(
            transaction,
            TransactionComparison,
        )

        for transaction in sample.result.transactions
    )


def test_original_record_match_models_used(sample):

    assert all(
        isinstance(
            match,
            RecordMatch,
        )

        for match in sample.result.record_matches
    )


def test_original_grouped_record_model_adapter(sample):

    original = sample.grouping.old_result.groups[
        0
    ].records[0]

    adapted = adapt_grouped_record(
        original
    )

    assert isinstance(
        adapted,
        ComparisonGroupedRecord,
    )

    assert adapted.role == original.role

    assert adapted.record is original.record

    assert (
        adapted.transaction_identity
        == original.primary_identity
    )

    assert adapted.item_identity == original.item_identity

    assert adapted.line_identity == ()


def test_unassigned_record_adapter_preserves_original_row(sample):

    adapted = adapt_unassigned_records(
        sample.result.old_unassigned_records
    )

    assert len(adapted) == 1

    assert adapted[0].transaction_identity is None

    assert (
        adapted[0].record
        is sample.result.old_unassigned_records[0].record
    )


def test_unassigned_adapter_rejects_assigned_record(sample):

    assigned = sample.grouping.old_result.groups[
        0
    ].records[0]

    with pytest.raises(MatchingIntegrityError):

        adapt_unassigned_records(
            (assigned,)
        )


@pytest.mark.parametrize(
    "invalid_records",
    [
        None,
        [],
        {},
        "records",
        (None,),
    ],
)
def test_invalid_unassigned_record_collection_rejected(
    invalid_records,
):

    with pytest.raises(ItemMatchingError):

        adapt_unassigned_records(
            invalid_records
        )


def test_empty_unassigned_record_adapter():

    assert adapt_unassigned_records(()) == ()


# ==========================================================
# 23. SHEET AND VOUCHER SCOPE
# ==========================================================

def test_sheet_has_no_unselected_records(sample):

    assert sample.result.old_unselected_records == 0

    assert sample.result.new_unselected_records == 0


@pytest.mark.parametrize(
    "transaction,old_count,new_count",
    [
        ("00110", 5, 5),
        ("00111", 2, 2),
        ("00112", 2, 2),
        ("00113", 1, 0),
        ("00114", 1, 1),
        ("00115", 0, 1),
    ],
)
def test_voucher_scope_selects_only_requested_transaction(
    sample,
    transaction,
    old_count,
    new_count,
):

    config = replace(
        sample.voucher_config,
        selected_identity=identity(transaction),
    )

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        config,
        grouping=sample.grouping,
    )

    assert result.transaction_count == 1

    assert (
        result.transactions[0].identity
        == identity(transaction)
    )

    assert result.old_compared_records == old_count

    assert result.new_compared_records == new_count

    assert result.old_unselected_records == 11 - old_count

    assert result.new_unselected_records == 11 - new_count

    assert len(result.old_unassigned_records) == 1

    assert len(result.new_unassigned_records) == 1

    assert_complete_coverage(
        result,
        12,
        12,
    )


@pytest.mark.parametrize(
    "transaction",
    [
        "00110",
        "00111",
        "00112",
        "00113",
        "00114",
        "00115",
    ],
)
def test_voucher_matches_same_transaction_as_sheet(
    sample,
    transaction,
):

    config = replace(
        sample.voucher_config,
        selected_identity=identity(transaction),
    )

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        config,
        grouping=sample.grouping,
    )

    expected = find_transaction(
        sample.result,
        transaction,
    )

    assert result.transactions == (expected,)


def test_unknown_voucher_selection_rejected(sample):

    config = replace(
        sample.voucher_config,
        selected_identity=identity("UNKNOWN"),
    )

    with pytest.raises(DataComparisonError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            config,
            grouping=sample.grouping,
        )


def test_voucher_selection_does_not_modify_complete_grouping(
    sample,
):

    original = sample.grouping.transaction_pairs

    match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.voucher_config,
        grouping=sample.grouping,
    )

    assert (
        sample.grouping.transaction_pairs
        == original
    )

    assert sample.grouping.transaction_count == 6


def test_no_financial_aggregation_in_either_mode(sample):

    for config in (
        sample.config,
        sample.voucher_config,
    ):

        result = match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            config,
        )

        assert all(
            transaction.aggregates == ()

            for transaction in result.transactions
        )


# ==========================================================
# 24. EMPTY AND UNASSIGNED WORKBOOKS
# ==========================================================

def test_both_header_only_workbooks():

    case = make_case([], [])

    result = case.result

    assert result.transaction_count == 0

    assert result.record_matches == ()

    assert result.matched_count == 0

    assert_complete_coverage(result, 0, 0)


def test_only_unassigned_records_retained():

    case = make_case(
        [
            [None, "A", 10, "L1", "Old"],
        ],
        [
            [None, "A", 10, "L1", "New"],
        ],
    )

    assert case.result.transaction_count == 0

    assert case.result.paired_count == 0

    assert len(case.result.old_unassigned_records) == 1

    assert len(case.result.new_unassigned_records) == 1

    assert_complete_coverage(
        case.result,
        1,
        1,
    )


def test_internal_blank_rows_are_not_removed():

    case = make_case(
        [
            ["PO-1", "A", 10, "L1", "Old"],
            [None, None, None, None, None],
            ["PO-2", "B", 20, "L2", "Old"],
        ],
        [
            ["PO-1", "A", 10, "L1", "New"],
            ["PO-2", "B", 20, "L2", "New"],
        ],
    )

    assert case.result.matched_count == 2

    assert len(case.result.old_unassigned_records) == 1

    blank = case.result.old_unassigned_records[0]

    assert blank.record.is_blank

    assert blank.excel_row == 3

    assert_complete_coverage(
        case.result,
        3,
        2,
    )


def test_invalid_primary_formula_retained_as_unassigned():

    case = make_case(
        [
            ["=A2", "A", 10, "L1", "Old"],
        ],
        [],
    )

    assert case.result.paired_count == 0

    assert len(case.result.old_unassigned_records) == 1

    assert (
        case.result.old_unassigned_records[0]
        .record.cells[0].value
        == "=A2"
    )

    assert_complete_coverage(
        case.result,
        1,
        0,
    )


# ==========================================================
# 25. STRUCTURAL MATCHING INTEGRITY
# ==========================================================

def test_every_original_selected_record_accounted_once(sample):

    old_rows = get_old_rows(
        sample.result
    )

    new_rows = get_new_rows(
        sample.result
    )

    assert len(old_rows) == 11

    assert len(new_rows) == 11

    assert len(set(old_rows)) == 11

    assert len(set(new_rows)) == 11


def test_transaction_coverage_verification(sample):

    for transaction in sample.result.transactions:

        pair = next(
            pair

            for pair in sample.grouping.transaction_pairs

            if pair.identity == transaction.identity
        )

        assert verify_transaction_match_coverage(
            pair,
            transaction,
            sample.plan,
            sample.config,
        ) is None


def test_missing_transaction_comparison_detected(sample):

    altered = replace(
        sample.result,
        transactions=sample.result.transactions[:-1],
    )

    with pytest.raises(MatchingIntegrityError):

        verify_complete_matching_coverage(
            altered
        )


def test_duplicate_transaction_comparison_detected(sample):

    altered = replace(
        sample.result,
        transactions=(
            *sample.result.transactions,
            sample.result.transactions[0],
        ),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_complete_matching_coverage(
            altered
        )


def test_reordered_transaction_comparison_detected(sample):

    altered = replace(
        sample.result,
        transactions=tuple(
            reversed(sample.result.transactions)
        ),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_complete_matching_coverage(
            altered
        )


def test_missing_original_record_detected(sample):

    original = find_transaction(
        sample.result,
        "00110",
    )

    altered = replace(
        original,
        record_matches=original.record_matches[:-1],
    )

    pair = find_transaction_pair(
        sample.result,
        "00110",
    )

    with pytest.raises(MatchingIntegrityError):

        verify_transaction_match_coverage(
            pair,
            altered,
            sample.plan,
            sample.config,
        )


def test_duplicate_original_record_rejected(sample):

    original = find_transaction(
        sample.result,
        "00110",
    )

    # Existing immutable models may reject duplication
    # before the matcher verifier is reached.

    with pytest.raises(DataComparisonError):

        altered = replace(
            original,
            record_matches=(
                *original.record_matches,
                original.record_matches[0],
            ),
        )

        verify_transaction_match_coverage(
            find_transaction_pair(
                sample.result,
                "00110",
            ),
            altered,
            sample.plan,
            sample.config,
        )


def test_mismatched_transaction_identity_rejected(sample):

    pair = find_transaction_pair(
        sample.result,
        "00110",
    )

    transaction = find_transaction(
        sample.result,
        "00111",
    )

    with pytest.raises(MatchingIntegrityError):

        verify_transaction_match_coverage(
            pair,
            transaction,
            sample.plan,
            sample.config,
        )


def test_copied_original_source_record_rejected(sample):

    original = find_transaction(
        sample.result,
        "00110",
    )

    match = original.record_matches[0]

    copied_source = replace(
        match.old_record.record
    )

    assert copied_source == match.old_record.record

    assert copied_source is not match.old_record.record

    altered_match = replace(
        match,
        old_record=replace(
            match.old_record,
            record=copied_source,
        ),
    )

    altered_transaction = replace(
        original,
        record_matches=(
            altered_match,
            *original.record_matches[1:],
        ),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_transaction_match_coverage(
            find_transaction_pair(
                sample.result,
                "00110",
            ),
            altered_transaction,
            sample.plan,
            sample.config,
        )


def test_altered_unmapped_original_cell_rejected(sample):

    transaction = find_transaction(
        sample.result,
        "00110",
    )

    match = transaction.record_matches[0]

    cells = list(
        match.old_record.record.cells
    )

    cells[3] = CellData(
        "ALTERED ORIGINAL REMARKS"
    )

    altered_source = replace(
        match.old_record.record,
        cells=tuple(cells),
    )

    altered_match = replace(
        match,
        old_record=replace(
            match.old_record,
            record=altered_source,
        ),
    )

    altered_transaction = replace(
        transaction,
        record_matches=(
            altered_match,
            *transaction.record_matches[1:],
        ),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_transaction_match_coverage(
            find_transaction_pair(
                sample.result,
                "00110",
            ),
            altered_transaction,
            sample.plan,
            sample.config,
        )


def test_blocked_mapping_plan_in_result_rejected(sample):

    altered = replace(
        sample.result,
        mapping_plan=ColumnMappingPlan(()),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_complete_matching_coverage(
            altered
        )


def test_changed_inheritance_configuration_in_result_rejected(
    sample,
):

    config = replace(
        sample.config,
        inherit_new_parent_id=True,
    )

    altered = replace(
        sample.result,
        config=config,
    )

    with pytest.raises(MatchingIntegrityError):

        verify_complete_matching_coverage(
            altered
        )


def test_incorrect_voucher_scope_in_result_rejected(sample):

    altered = replace(
        sample.result,
        config=sample.voucher_config,
    )

    with pytest.raises(MatchingIntegrityError):

        verify_complete_matching_coverage(
            altered
        )


# ==========================================================
# 26. MAPPED FIELD COVERAGE VERIFICATION
# ==========================================================

def test_missing_authorized_field_comparison_detected():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Same"],
        ],
        [
            ["PO-1", "A", 100, "L1", "Same"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Remarks"],
        ],
    )

    transaction = case.result.transactions[0]

    match = transaction.record_matches[0]

    altered_match = replace(
        match,
        fields=match.fields[:1],
    )

    altered_transaction = replace(
        transaction,
        record_matches=(altered_match,),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_transaction_match_coverage(
            case.result.grouping.transaction_pairs[0],
            altered_transaction,
            case.result.mapping_plan,
            case.config,
        )


def test_reordered_mapped_field_results_detected():

    case = make_case(
        [
            ["PO-1", "A", 100, "L1", "Same"],
        ],
        [
            ["PO-1", "A", 100, "L1", "Same"],
        ],
        mapping_rows=[
            ["Qty", "Qty"],
            ["Remarks", "Remarks"],
        ],
    )

    transaction = case.result.transactions[0]

    match = transaction.record_matches[0]

    altered_match = replace(
        match,
        fields=tuple(
            reversed(match.fields)
        ),
    )

    altered_transaction = replace(
        transaction,
        record_matches=(altered_match,),
    )

    with pytest.raises(MatchingIntegrityError):

        verify_transaction_match_coverage(
            case.result.grouping.transaction_pairs[0],
            altered_transaction,
            case.result.mapping_plan,
            case.config,
        )


def test_empty_field_status_requires_review():

    assert derive_paired_match_status(
        ()
    ) == NOT_COMPARABLE


def test_field_status_derivation_matches_record_status(sample):

    for match in get_paired_matches(
        sample.result
    ):

        assert (
            derive_paired_match_status(match.fields)
            == match.status
        )


# ==========================================================
# 27. SUMMARY AND PREVIEW VERIFICATION
# ==========================================================

def test_complete_matching_summary(sample):

    summary = get_item_matching_summary(
        sample.result
    )

    expected = {
        "item_matcher_version": "1.0.0",
        "comparison_mode": "Sheet Comparison",
        "transactions": 6,
        "available_transactions": 6,
        "resolved_mappings": 1,
        "unresolved_mappings": 0,
        "paired_records": 6,
        "matched_records": 4,
        "mismatched_records": 2,
        "within_tolerance_records": 0,
        "missing_records": 2,
        "extra_records": 2,
        "ambiguous_records": 6,
        "not_comparable_records": 0,
        "old_compared_records": 11,
        "new_compared_records": 11,
        "old_unassigned_records": 1,
        "new_unassigned_records": 1,
        "old_unselected_records": 0,
        "new_unselected_records": 0,
        "old_accounted_records": 12,
        "new_accounted_records": 12,
        "aggregate_calculations_performed": False,
    }

    assert summary == expected


def test_full_record_preview_count(sample):

    preview = get_record_match_preview(
        sample.result
    )

    assert len(preview) == 16

    assert len(preview) == len(
        sample.result.record_matches
    )


def test_differences_only_preview_count(sample):

    preview = get_record_match_preview(
        sample.result,
        differences_only=True,
    )

    assert len(preview) == 12

    assert all(
        row["Status"] != MATCHED.value

        for row in preview
    )


def test_preview_contains_complete_original_records(sample):

    preview = get_record_match_preview(
        sample.result
    )

    for row in preview:

        if row["Old Original Record"] is not None:

            assert row["Old Original Record"].column_count == 4

        if row["New Original Record"] is not None:

            assert row["New Original Record"].column_count == 4


def test_preview_retains_original_mismatched_rows(sample):

    preview = get_record_match_preview(
        sample.result,
        differences_only=True,
    )

    row = next(
        row

        for row in preview

        if (
            row["Old Excel Row"] == 5
            and row["New Excel Row"] == 2
        )
    )

    assert row["Status"] == MISMATCHED.value

    assert row["Compared Fields"] == 1

    assert row["Different Fields"] == 1

    assert row["Old Original Record"].cells[2].value == 5

    assert row["New Original Record"].cells[0].value == 7


def test_transaction_preview_count(sample):

    preview = get_transaction_match_preview(
        sample.result
    )

    assert len(preview) == 6


def test_transaction_preview_contains_ambiguous_count(sample):

    preview = get_transaction_match_preview(
        sample.result
    )

    row = next(
        row

        for row in preview

        if row["Transaction Identity"] == identity("00111")
    )

    assert row["Ambiguous Records"] == 4

    assert row["Old Records"] == 2

    assert row["New Records"] == 2


def test_unpaired_preview_has_no_compared_fields(sample):

    preview = get_record_match_preview(
        sample.result
    )

    for row in preview:

        if row["Status"] in (
            AMBIGUOUS.value,
            MISSING.value,
            EXTRA.value,
        ):

            assert row["Compared Fields"] == 0


# ==========================================================
# 28. INVALID INPUT VALIDATION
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
    "invalid_value",
    [
        None,
        {},
        [],
        "invalid",
    ],
)
def test_invalid_matching_inputs_rejected(
    sample,
    argument,
    invalid_value,
):

    arguments = {
        "old_data": sample.old_data,
        "new_data": sample.new_data,
        "mapping_data": sample.mapping_data,
        "config": sample.config,
    }

    arguments[argument] = invalid_value

    with pytest.raises(ItemMatchingError):

        match_selected_transactions(
            **arguments
        )


def test_reversed_workbook_roles_rejected(sample):

    with pytest.raises(ItemMatchingError):

        match_selected_transactions(
            sample.new_data,
            sample.old_data,
            sample.mapping_data,
            sample.config,
        )


@pytest.mark.parametrize(
    "invalid_flag",
    [
        None,
        0,
        1,
        "True",
        [],
    ],
)
def test_invalid_mapping_completeness_flag_rejected(
    sample,
    invalid_flag,
):

    with pytest.raises(ItemMatchingError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.config,
            require_all_mappings=invalid_flag,
        )


@pytest.mark.parametrize(
    "invalid_flag",
    [
        None,
        0,
        1,
        "True",
        [],
    ],
)
def test_invalid_preview_flag_rejected(
    sample,
    invalid_flag,
):

    with pytest.raises(ItemMatchingError):

        get_record_match_preview(
            sample.result,
            differences_only=invalid_flag,
        )


@pytest.mark.parametrize(
    "invalid_grouping",
    [
        {},
        [],
        "invalid",
        100,
    ],
)
def test_invalid_supplied_grouping_rejected(
    sample,
    invalid_grouping,
):

    with pytest.raises(ItemMatchingError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.config,
            grouping=invalid_grouping,
        )


@pytest.mark.parametrize(
    "function",
    [
        get_item_matching_summary,
        get_record_match_preview,
        get_transaction_match_preview,
        verify_complete_matching_coverage,
        get_grouping_options,
        adapt_grouped_record,
    ],
)
def test_invalid_result_or_model_rejected(function):

    with pytest.raises(ItemMatchingError):

        function(None)


def test_combined_matching_record_limit_enforced(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        matcher,
        "MAX_MATCHING_RECORDS",
        23,
    )

    with pytest.raises(ItemMatchingError):

        match_selected_transactions(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.config,
        )


def test_combined_matching_record_limit_boundary(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        matcher,
        "MAX_MATCHING_RECORDS",
        24,
    )

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
    )

    assert_complete_coverage(
        result,
        12,
        12,
    )


# ==========================================================
# 29. ORIGINAL WORKBOOK AND RECORD PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_original_workbook_fingerprint_unchanged(
    sample,
    side,
):

    match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
    )

    content = getattr(
        sample,
        f"{side}_content",
    )

    fingerprint = getattr(
        sample,
        f"{side}_hash",
    )

    assert calculate_fingerprint(
        content
    ) == fingerprint


def test_complete_original_old_data_unchanged(sample):

    fresh = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        "Data",
    )

    assert sample.old_data == fresh


def test_complete_original_new_data_unchanged(sample):

    fresh = read_new_workbook(
        sample.new_content,
        "new.xlsx",
        "Data",
    )

    assert sample.new_data == fresh


def test_complete_original_mapping_data_unchanged(sample):

    fresh = read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        "Data",
    )

    assert sample.mapping_data == fresh


@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_every_matched_record_retains_original_object(
    sample,
    side,
):

    workbook = getattr(
        sample,
        f"{side}_data",
    )

    index = {
        record.excel_row: record

        for record in workbook.records
    }

    for match in sample.result.record_matches:

        record = getattr(
            match,
            f"{side}_record",
        )

        if record is not None:

            assert (
                record.record
                is index[record.excel_row]
            )


def test_original_compared_cell_objects_retained(sample):

    for match in get_paired_matches(
        sample.result
    ):

        for field in match.fields:

            old_index = sample.old_data.get_column_index(
                field.old_column.excel_column
            )

            new_index = sample.new_data.get_column_index(
                field.new_column.excel_column
            )

            assert (
                field.old_cell
                is match.old_record.record.cells[old_index]
            )

            assert (
                field.new_cell
                is match.new_record.record.cells[new_index]
            )


def test_repeated_matching_is_deterministic(sample):

    first = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
        plan=sample.plan,
        grouping=sample.grouping,
    )

    second = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
        plan=sample.plan,
        grouping=sample.grouping,
    )

    assert first == second

    assert first == sample.result


def test_item_matching_does_not_create_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        tmp_path.rglob("*")
    )

    result = match_selected_transactions(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.config,
    )

    get_item_matching_summary(result)

    get_record_match_preview(result)

    get_transaction_match_preview(result)

    verify_complete_matching_coverage(result)

    after = set(
        tmp_path.rglob("*")
    )

    assert before == after


# ==========================================================
# 30. PERMANENT 20,000-ORIGINAL-RECORD WORKLOAD
# ==========================================================

def test_large_duplicate_aware_matching_workload():
    """
    Match 10,000 old and 10,000 new original rows.

    The new workbook:
        - Reverses the original record order.
        - Changes every unmapped remarks field.
        - Preserves configured identities.
        - Preserves mapped numerical values.

    No hardware-dependent runtime limit is imposed.
    """

    old_rows = [
        [
            f"PO-{index % 100:04d}",

            f"ITEM-{(index // 100) % 10:03d}",

            ((index // 1000) % 5) + 1,

            "L1",

            f"Original row {index}",
        ]

        for index in range(10_000)
    ]

    new_rows = [
        [
            row[0],
            row[1],
            row[2],
            row[3],
            f"Updated row {index}",
        ]

        for index, row in enumerate(
            reversed(old_rows)
        )
    ]

    case = make_case(
        old_rows,
        new_rows,
        execute=False,
    )

    started = perf_counter()

    result = execute_case(case)

    elapsed = perf_counter() - started

    assert result.transaction_count == 100

    assert result.matched_count == 10_000

    assert result.paired_count == 10_000

    assert result.mismatched_count == 0

    assert result.missing_count == 0

    assert result.extra_count == 0

    assert result.ambiguous_count == 0

    assert result.not_comparable_count == 0

    assert result.within_tolerance_count == 0

    assert_complete_coverage(
        result,
        10_000,
        10_000,
    )

    assert set(
        get_old_rows(result)
    ) == set(
        case.old_data.excel_rows
    )

    assert set(
        get_new_rows(result)
    ) == set(
        case.new_data.excel_rows
    )

    assert all(
        transaction.aggregates == ()

        for transaction in result.transactions
    )

    print(
        "20,000-original-record matching workload: "
        f"{elapsed:.3f} seconds"
    )
