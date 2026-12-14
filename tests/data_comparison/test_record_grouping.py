
"""
Permanent automated tests for the Data Comparison
Record Grouping module.

Record Grouping version: 1.0.0

Coverage:
    - Dynamic primary and secondary identities.
    - Additional composite line identities.
    - Nonconsecutive transaction grouping.
    - Duplicate record preservation.
    - Independent parent-child inheritance.
    - Inheritance boundary protection.
    - Missing and invalid identity handling.
    - Typed and leading-zero identities.
    - Common and one-sided transaction groups.
    - Sheet and Voucher transaction selection.
    - Complete original row coverage.
    - Structural integrity verification.
    - Original workbook protection.
    - 10,000-record grouping workload.

All fixtures contain synthetic data.
No actual ERP workbook is required.
"""

from dataclasses import replace
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace
from time import perf_counter

import pytest

from openpyxl import Workbook

import core.data_comparison.record_grouping as grouping

from core.data_comparison.models import (
    CellData,
    CellKind,
    ColumnPair,
    ComparisonConfig,
    ComparisonMode,
    ValueComparisonType,
    WorkbookRole,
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
    RECORD_GROUPING_VERSION,
    RecordGroupingError,
    GroupingIntegrityError,
    AssignmentStatus,
    ItemIdentityStatus,
    TransactionPresence,
    RecordGroupingOptions,
    GroupedRecord,
    TransactionGroup,
    WorkbookGroupingResult,
    TransactionGroupPair,
    RecordGroupingResult,
    classify_original_records,
    group_workbook_records,
    build_transaction_pairs,
    build_record_grouping,
    verify_workbook_grouping_coverage,
    verify_complete_grouping_coverage,
    select_transaction_pairs,
    get_identity_display_text,
    get_transaction_options,
    get_workbook_grouping_summary,
    get_grouping_summary,
    get_transaction_group_preview,
    get_unassigned_record_preview,
    get_inherited_record_preview,
)


# ==========================================================
# 1. TEST CONSTANTS
# ==========================================================

EXACT = ValueComparisonType.EXACT
NUMERIC = ValueComparisonType.NUMERIC
TEXT = ValueComparisonType.TEXT
BOOLEAN = ValueComparisonType.BOOLEAN

ASSIGNED = AssignmentStatus.ASSIGNED
INHERITED = AssignmentStatus.INHERITED
BLANK_ROW = AssignmentStatus.BLANK_ROW

MISSING_PRIMARY = AssignmentStatus.MISSING_PRIMARY_ID
INVALID_PRIMARY = AssignmentStatus.INVALID_PRIMARY_ID

VALID = ItemIdentityStatus.VALID
MISSING = ItemIdentityStatus.MISSING
INVALID = ItemIdentityStatus.INVALID
NOT_CONFIGURED = ItemIdentityStatus.NOT_CONFIGURED


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def make_workbook(rows, sheet_name="Data"):
    """Generate an Excel workbook entirely in memory."""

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


def text_identity(value):

    return (("text", value),)


def numeric_identity(value):

    return (("numeric", value),)


def all_assignments(result):

    assigned = tuple(
        record
        for group in result.groups
        for record in group.records
    )

    return assigned + result.unassigned_records


def assignments_by_row(result):

    return {
        record.excel_row: record
        for record in all_assignments(result)
    }


def get_assignment(result, excel_row):

    return assignments_by_row(result)[excel_row]


def get_pair(result, identity):

    return next(
        pair
        for pair in result.transaction_pairs
        if pair.identity == identity
    )


def simple_config(**changes):

    arguments = {
        "mode": ComparisonMode.SHEET,
        "primary_key": ColumnPair(1, 1),
        "item_key": ColumnPair(2, 2),
    }

    arguments.update(changes)

    return ComparisonConfig(**arguments)


def make_old_data(rows):

    return read_old_workbook(
        make_workbook(rows),
        "synthetic_old.xlsx",
        "Data",
    )


def make_new_data(rows):

    return read_new_workbook(
        make_workbook(rows),
        "synthetic_new.xlsx",
        "Data",
    )


def replace_original_cell(
    workbook,
    excel_row,
    excel_column,
    replacement_cell,
):
    """
    Create a separate synthetic workbook model.

    The supplied original workbook model remains unchanged.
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


def replace_group(result, identity, replacement_group):

    return replace(
        result,
        groups=tuple(
            replacement_group
            if group.identity == identity
            else group
            for group in result.groups
        ),
    )


def replace_assignment(
    result,
    excel_row,
    replacement_assignment,
):
    """Create an intentionally altered grouping result."""

    groups = tuple(
        replace(
            group,
            records=tuple(
                replacement_assignment
                if record.excel_row == excel_row
                else record
                for record in group.records
            ),
        )
        for group in result.groups
    )

    unassigned = tuple(
        replacement_assignment
        if record.excel_row == excel_row
        else record
        for record in result.unassigned_records
    )

    return replace(
        result,
        groups=groups,
        unassigned_records=unassigned,
    )


# ==========================================================
# 3. SHARED SYNTHETIC INTEGRATION FIXTURE
# ==========================================================

@pytest.fixture(scope="module")
def sample():

    old_content = make_workbook(
        [
            [
                "po_no",
                "item_code",
                "qty",
                "line_no",
                "remarks",
            ],

            # Excel row 2
            ["00110", "A", 10, "L1", "Original A"],

            # Excel row 3
            ["00110", "B", 20, "L2", "Original B"],

            # Excel row 4
            ["00111", "C", 5, "L1", "Original C"],

            # Excel row 5: Child record
            [None, "D", 15, "L2", "Child D"],

            # Excel row 6: Exact duplicate of row 2
            ["00110", "A", 10, "L1", "Original A"],

            # Excel row 7
            ["00112", "E", 30, "L1", "Original E"],

            # Excel row 8: Completely blank
            [None, None, None, None, None],

            # Excel row 9: Orphan after blank row
            [None, "F", 40, "L2", "Orphan F"],

            # Excel row 10: Old-only transaction
            ["00113", "G", 50, "L1", "Old only"],

            # Excel row 11: Missing item identity
            ["00114", None, 1, "L1", "Missing item"],

            # Excel row 12: Missing line identity
            ["00114", "H", 2, None, "Missing line"],

            # Excel row 13: Protected formula ID
            ["=A2", "I", 3, "L1", "Invalid parent"],

            # Excel row 14: Orphan after invalid parent
            [None, "J", 4, "L2", "Orphan J"],
        ]
    )

    # New ERP data intentionally uses a different
    # physical column order and parent-child structure.

    new_content = make_workbook(
        [
            [
                "Quantity",
                "Item Code",
                "Description",
                "Purchase Order ID",
                "Line Reference",
            ],

            # Excel row 2
            [5, "C", "New C", "00111", "L1"],

            # Excel row 3
            [15, "D", "New D", None, "L2"],

            # Excel row 4
            [10, "A", "New A", "00110", "L1"],

            # Excel row 5
            [20, "B", "New B", None, "L2"],

            # Excel row 6
            [10, "A", "New A", None, "L1"],

            # Excel row 7
            [30, "E", "New E", "00112", "L1"],

            # Excel row 8: New-only transaction
            [60, "K", "New only", "00115", "L1"],

            # Excel row 9
            [1, None, "Missing item", "00114", "L1"],

            # Excel row 10
            [2, "H", "Missing line", None, None],

            # Excel row 11: Completely blank
            [None, None, None, None, None],

            # Excel row 12: Orphan
            [4, "J", "Orphan J", None, "L2"],
        ]
    )

    # Only Quantity is included in the mapping file.
    # Identity fields are configured independently.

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
        primary_key=ColumnPair(1, 4),
        item_key=ColumnPair(2, 2),
        line_identity_columns=(
            ColumnPair(4, 5),
        ),
    )

    plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    options = RecordGroupingOptions(
        inherit_old_primary_id=True,
        inherit_new_primary_id=True,
    )

    result = build_record_grouping(
        old_data,
        new_data,
        config,
        options,
    )

    default_result = build_record_grouping(
        old_data,
        new_data,
        config,
    )

    voucher_config = replace(
        config,
        mode=ComparisonMode.VOUCHER,
        selected_identity=text_identity("00110"),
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
        options=options,
        plan=plan,

        result=result,
        default_result=default_result,

        old_result=result.old_result,
        new_result=result.new_result,

        old_rows=assignments_by_row(result.old_result),
        new_rows=assignments_by_row(result.new_result),
    )


# ==========================================================
# 4. MODULE AND OPTIONS VALIDATION
# ==========================================================

def test_record_grouping_version():

    assert RECORD_GROUPING_VERSION == "1.0.0"


def test_default_inheritance_disabled():

    options = RecordGroupingOptions()

    assert not options.inherit_old_primary_id
    assert not options.inherit_new_primary_id


@pytest.mark.parametrize(
    "old_enabled,new_enabled",
    [
        (False, False),
        (True, False),
        (False, True),
        (True, True),
    ],
)
def test_independent_inheritance_options(
    old_enabled,
    new_enabled,
):

    options = RecordGroupingOptions(
        inherit_old_primary_id=old_enabled,
        inherit_new_primary_id=new_enabled,
    )

    assert (
        options.inheritance_enabled(WorkbookRole.OLD)
        is old_enabled
    )

    assert (
        options.inheritance_enabled(WorkbookRole.NEW)
        is new_enabled
    )


@pytest.mark.parametrize(
    "field",
    [
        "inherit_old_primary_id",
        "inherit_new_primary_id",
    ],
)
@pytest.mark.parametrize(
    "value",
    [
        None,
        0,
        1,
        "True",
        "False",
        [],
    ],
)
def test_invalid_inheritance_options_rejected(field, value):

    with pytest.raises(RecordGroupingError):

        RecordGroupingOptions(
            **{field: value}
        )


@pytest.mark.parametrize(
    "role",
    [
        WorkbookRole.MAPPING,
        "Old",
        None,
    ],
)
def test_invalid_inheritance_role_rejected(role):

    with pytest.raises(RecordGroupingError):

        RecordGroupingOptions().inheritance_enabled(
            role
        )


# ==========================================================
# 5. BASELINE INTEGRATION TESTS
# ==========================================================

def test_mapping_plan_remains_valid(sample):

    assert sample.plan.can_compare

    assert sample.plan.resolved_count == 1


def test_grouping_does_not_authorize_unmapped_fields(sample):

    mapping = sample.plan.mappings[0]

    assert mapping.old_column.excel_column == 3
    assert mapping.new_column.excel_column == 1

    assert mapping.old_column.name == "qty"
    assert mapping.new_column.name == "Quantity"


def test_complete_grouping_result_type(sample):

    assert isinstance(
        sample.result,
        RecordGroupingResult,
    )

    assert isinstance(
        sample.old_result,
        WorkbookGroupingResult,
    )


@pytest.mark.parametrize(
    "side,expected",
    [
        ("old", 13),
        ("new", 11),
    ],
)
def test_original_workbook_record_counts(
    sample,
    side,
    expected,
):

    workbook = getattr(sample, f"{side}_data")

    assert workbook.row_count == expected


@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_original_workbook_reference_retained(sample, side):

    result = getattr(sample, f"{side}_result")
    workbook = getattr(sample, f"{side}_data")

    assert result.workbook is workbook


def test_original_identity_configuration_retained(sample):

    for result in (
        sample.old_result,
        sample.new_result,
    ):

        assert result.primary_key == sample.config.primary_key

        assert result.item_key == sample.config.item_key

        assert (
            result.line_identity_columns
            == sample.config.line_identity_columns
        )


# ==========================================================
# 6. DEFAULT GROUPING WITHOUT INHERITANCE
# ==========================================================

@pytest.mark.parametrize(
    "side,assigned,unassigned,original",
    [
        ("old", 8, 5, 13),
        ("new", 5, 6, 11),
    ],
)
def test_default_grouping_counts(
    sample,
    side,
    assigned,
    unassigned,
    original,
):

    result = getattr(
        sample.default_result,
        f"{side}_result",
    )

    assert result.assigned_record_count == assigned

    assert result.unassigned_record_count == unassigned

    assert result.original_record_count == original

    assert result.total_accounted_records == original

    assert result.inherited_record_count == 0

    assert not result.inheritance_enabled


@pytest.mark.parametrize(
    "side,row",
    [
        ("old", 5),
        ("old", 9),
        ("old", 14),
        ("new", 3),
        ("new", 5),
        ("new", 6),
        ("new", 10),
        ("new", 12),
    ],
)
def test_blank_primary_ids_unassigned_without_inheritance(
    sample,
    side,
    row,
):

    result = getattr(
        sample.default_result,
        f"{side}_result",
    )

    assignment = get_assignment(result, row)

    assert assignment.assignment_status == MISSING_PRIMARY

    assert not assignment.is_assigned

    assert assignment.primary_identity is None


# ==========================================================
# 7. GROUPING WITH INHERITANCE
# ==========================================================

@pytest.mark.parametrize(
    "side,assigned,unassigned,inherited,groups",
    [
        ("old", 9, 4, 1, 5),
        ("new", 9, 2, 4, 5),
    ],
)
def test_grouping_counts_with_inheritance(
    sample,
    side,
    assigned,
    unassigned,
    inherited,
    groups,
):

    result = getattr(sample, f"{side}_result")

    assert result.assigned_record_count == assigned

    assert result.unassigned_record_count == unassigned

    assert result.inherited_record_count == inherited

    assert result.group_count == groups

    assert result.inheritance_enabled


@pytest.mark.parametrize(
    "old_enabled,new_enabled,old_inherited,new_inherited",
    [
        (False, False, 0, 0),
        (True, False, 1, 0),
        (False, True, 0, 4),
        (True, True, 1, 4),
    ],
)
def test_independent_workbook_inheritance(
    sample,
    old_enabled,
    new_enabled,
    old_inherited,
    new_inherited,
):

    result = build_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.config,
        RecordGroupingOptions(
            inherit_old_primary_id=old_enabled,
            inherit_new_primary_id=new_enabled,
        ),
    )

    assert (
        result.old_result.inherited_record_count
        == old_inherited
    )

    assert (
        result.new_result.inherited_record_count
        == new_inherited
    )

    assert result.old_result.total_accounted_records == 13

    assert result.new_result.total_accounted_records == 11


# ==========================================================
# 8. NONCONSECUTIVE TRANSACTION GROUPING
# ==========================================================

@pytest.mark.parametrize(
    "transaction,expected_rows",
    [
        ("00110", (2, 3, 6)),
        ("00111", (4, 5)),
        ("00112", (7,)),
        ("00113", (10,)),
        ("00114", (11, 12)),
    ],
)
def test_old_transaction_group_membership(
    sample,
    transaction,
    expected_rows,
):

    group = sample.old_result.get_group(
        text_identity(transaction)
    )

    assert isinstance(group, TransactionGroup)

    assert group.excel_rows == expected_rows

    assert group.record_count == len(expected_rows)


@pytest.mark.parametrize(
    "transaction,expected_rows",
    [
        ("00110", (4, 5, 6)),
        ("00111", (2, 3)),
        ("00112", (7,)),
        ("00114", (9, 10)),
        ("00115", (8,)),
    ],
)
def test_new_transaction_group_membership(
    sample,
    transaction,
    expected_rows,
):

    group = sample.new_result.get_group(
        text_identity(transaction)
    )

    assert group.excel_rows == expected_rows


def test_group_order_follows_first_occurrence(sample):

    assert sample.old_result.identities == tuple(
        text_identity(value)
        for value in (
            "00110",
            "00111",
            "00112",
            "00113",
            "00114",
        )
    )

    assert sample.new_result.identities == tuple(
        text_identity(value)
        for value in (
            "00111",
            "00110",
            "00112",
            "00115",
            "00114",
        )
    )


def test_group_lookup_does_not_create_missing_group(sample):

    count = sample.old_result.group_count

    assert sample.old_result.get_group(
        text_identity("UNKNOWN")
    ) is None

    assert sample.old_result.group_count == count


# ==========================================================
# 9. DUPLICATE RECORD PRESERVATION
# ==========================================================

def test_exact_duplicate_original_cells_preserved(sample):

    first = sample.old_rows[2]
    duplicate = sample.old_rows[6]

    assert first.record.cells == duplicate.record.cells

    assert first.excel_row == 2

    assert duplicate.excel_row == 6


def test_duplicate_records_remain_separate_objects(sample):

    first = sample.old_rows[2]
    duplicate = sample.old_rows[6]

    assert first.record is not duplicate.record

    assert first.record is sample.old_data.records[0]

    assert duplicate.record is sample.old_data.records[4]


def test_duplicate_secondary_identities_retained(sample):

    assert (
        sample.old_rows[2].item_identity
        == sample.old_rows[6].item_identity
        == text_identity("A")
    )


def test_duplicate_composite_identities_retained(sample):

    assert (
        sample.old_rows[2].matching_identity
        == sample.old_rows[6].matching_identity
        == (
            ("text", "A"),
            ("text", "L1"),
        )
    )


def test_all_duplicate_occurrences_retained_in_group(sample):

    group = sample.old_result.get_group(
        text_identity("00110")
    )

    assert group.record_count == 3

    assert group.excel_rows == (2, 3, 6)

    assert sum(
        record.item_identity == text_identity("A")
        for record in group.records
    ) == 2


def test_duplicate_only_workbook_preserves_every_row():

    data = make_old_data(
        [
            ["ID", "Item", "Qty"],
            *[
                ["PO-1", "ITEM-A", 10]
                for _ in range(20)
            ],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert result.group_count == 1

    assert result.assigned_record_count == 20

    assert result.groups[0].excel_rows == tuple(
        range(2, 22)
    )

    assert result.total_accounted_records == 20


# ==========================================================
# 10. PARENT-CHILD INHERITANCE REFERENCES
# ==========================================================

@pytest.mark.parametrize(
    "side,row,parent,transaction,primary_position",
    [
        ("old", 5, 4, "00111", 0),
        ("new", 3, 2, "00111", 3),
        ("new", 5, 4, "00110", 3),
        ("new", 6, 4, "00110", 3),
        ("new", 10, 9, "00114", 3),
    ],
)
def test_inherited_primary_identity_and_parent_reference(
    sample,
    side,
    row,
    parent,
    transaction,
    primary_position,
):

    rows = getattr(sample, f"{side}_rows")

    assignment = rows[row]

    assert assignment.assignment_status == INHERITED

    assert assignment.is_assigned

    assert assignment.is_inherited

    assert (
        assignment.primary_identity
        == text_identity(transaction)
    )

    assert assignment.original_primary_identity is None

    assert assignment.inherited_from_excel_row == parent

    assert assignment.record.cells[
        primary_position
    ].is_blank


def test_inheritance_references_original_parent_not_child(
    sample,
):

    assert sample.new_rows[5].inherited_from_excel_row == 4

    assert sample.new_rows[6].inherited_from_excel_row == 4

    assert sample.new_rows[6].inherited_from_excel_row != 5


def test_original_explicit_id_has_no_inheritance_reference(
    sample,
):

    assignment = sample.old_rows[2]

    assert assignment.assignment_status == ASSIGNED

    assert assignment.is_assigned

    assert not assignment.is_inherited

    assert assignment.inherited_from_excel_row is None

    assert (
        assignment.original_primary_identity
        == assignment.primary_identity
        == text_identity("00110")
    )


def test_new_explicit_parent_replaces_previous_context():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["A", "ITEM-1"],
            [None, "ITEM-2"],
            ["B", "ITEM-3"],
            [None, "ITEM-4"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    rows = assignments_by_row(result)

    assert rows[3].primary_identity == text_identity("A")

    assert rows[5].primary_identity == text_identity("B")

    assert rows[5].inherited_from_excel_row == 4


def test_repeated_explicit_parent_updates_parent_reference():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["A", "ITEM-1"],
            [None, "ITEM-2"],
            ["A", "ITEM-3"],
            [None, "ITEM-4"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    rows = assignments_by_row(result)

    assert rows[3].inherited_from_excel_row == 2

    assert rows[5].inherited_from_excel_row == 4

    assert result.group_count == 1

    assert result.groups[0].excel_rows == (2, 3, 4, 5)


# ==========================================================
# 11. INHERITANCE BOUNDARY PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "side,row,status",
    [
        ("old", 8, BLANK_ROW),
        ("old", 9, MISSING_PRIMARY),
        ("old", 13, INVALID_PRIMARY),
        ("old", 14, MISSING_PRIMARY),
        ("new", 11, BLANK_ROW),
        ("new", 12, MISSING_PRIMARY),
    ],
)
def test_inheritance_boundaries_in_integration_fixture(
    sample,
    side,
    row,
    status,
):

    assignment = getattr(
        sample,
        f"{side}_rows",
    )[row]

    assert assignment.assignment_status == status

    assert not assignment.is_assigned

    assert assignment.primary_identity is None

    assert assignment.inherited_from_excel_row is None


def test_leading_orphan_cannot_inherit_future_parent():

    data = make_old_data(
        [
            ["ID", "Item"],
            [None, "ORPHAN"],
            ["PO-1", "ITEM-A"],
            [None, "ITEM-B"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    rows = assignments_by_row(result)

    assert rows[2].assignment_status == MISSING_PRIMARY

    assert rows[3].assignment_status == ASSIGNED

    assert rows[4].assignment_status == INHERITED

    assert rows[4].inherited_from_excel_row == 3


@pytest.mark.parametrize(
    "empty_value",
    [
        "",
        " ",
        "   ",
        "\t",
        "\n",
    ],
)
def test_explicit_empty_text_resets_inheritance(empty_value):

    data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "ITEM-A"],
            [None, "ITEM-B"],
            [None, "ITEM-C"],
        ]
    )

    # Use a separate immutable model to ensure
    # explicit empty text is retained as text.

    data = replace_original_cell(
        data,
        3,
        1,
        CellData(empty_value),
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    rows = assignments_by_row(result)

    assert rows[3].assignment_status == MISSING_PRIMARY

    assert rows[4].assignment_status == MISSING_PRIMARY

    assert result.inherited_record_count == 0


@pytest.mark.parametrize(
    "protected_cell",
    [
        CellData("=A2", CellKind.FORMULA),
        CellData("#N/A", CellKind.ERROR),
        CellData("#VALUE!", CellKind.ERROR),
        CellData(float("inf")),
        CellData(Decimal("NaN")),
    ],
)
def test_invalid_parent_resets_inheritance(protected_cell):

    data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "ITEM-A"],
            ["TEMP", "ITEM-B"],
            [None, "ITEM-C"],
        ]
    )

    data = replace_original_cell(
        data,
        3,
        1,
        protected_cell,
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    rows = assignments_by_row(result)

    assert rows[3].assignment_status == INVALID_PRIMARY

    assert rows[4].assignment_status == MISSING_PRIMARY

    assert result.inherited_record_count == 0


def test_physical_row_gap_resets_inheritance():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "ITEM-A"],
            [None, "ITEM-B"],
        ]
    )

    # Simulate a nonconsecutive physical row model.
    # The second original record moves from row 3 to 5.

    moved_record = replace(
        data.records[1],
        excel_row=5,
    )

    data = replace(
        data,
        records=(
            data.records[0],
            moved_record,
        ),
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    rows = assignments_by_row(result)

    assert rows[5].assignment_status == MISSING_PRIMARY

    assert result.inherited_record_count == 0

    assert result.total_accounted_records == 2


def test_blank_row_retains_original_source_object(sample):

    blank = sample.old_rows[8]

    assert blank.is_blank_row

    assert blank.record.is_blank

    assert blank.record is sample.old_data.records[6]


def test_blank_row_is_not_business_identity_review(sample):

    assert not sample.old_rows[8].has_identity_review


# ==========================================================
# 12. SECONDARY ITEM IDENTITY EXTRACTION
# ==========================================================

@pytest.mark.parametrize(
    "side,row,expected",
    [
        ("old", 2, "A"),
        ("old", 3, "B"),
        ("old", 4, "C"),
        ("old", 5, "D"),
        ("old", 6, "A"),
        ("new", 2, "C"),
        ("new", 3, "D"),
        ("new", 4, "A"),
        ("new", 5, "B"),
        ("new", 6, "A"),
    ],
)
def test_secondary_item_identity(
    sample,
    side,
    row,
    expected,
):

    assignment = getattr(
        sample,
        f"{side}_rows",
    )[row]

    assert assignment.item_identity == text_identity(expected)

    assert assignment.item_identity_status == VALID


@pytest.mark.parametrize(
    "side,row",
    [
        ("old", 11),
        ("new", 9),
    ],
)
def test_missing_secondary_item_identity_retained(
    sample,
    side,
    row,
):

    assignment = getattr(
        sample,
        f"{side}_rows",
    )[row]

    assert assignment.item_identity_status == MISSING

    assert assignment.item_identity is None

    assert assignment.matching_identity is None

    assert assignment.is_assigned

    assert assignment.has_identity_review


@pytest.mark.parametrize(
    "value",
    [
        None,
        "",
        " ",
        "   ",
        "\t",
    ],
)
def test_missing_item_identity_variants(value):

    data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "TEMP"],
        ]
    )

    data = replace_original_cell(
        data,
        2,
        2,
        CellData(value),
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assignment = result.groups[0].records[0]

    assert assignment.item_identity_status == MISSING

    assert assignment.item_identity is None

    assert assignment.has_identity_review

    assert result.assigned_record_count == 1


@pytest.mark.parametrize(
    "cell",
    [
        CellData("=A2", CellKind.FORMULA),
        CellData("#N/A", CellKind.ERROR),
        CellData(float("inf")),
        CellData(Decimal("NaN")),
    ],
)
def test_invalid_item_identity_does_not_remove_record(cell):

    data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "TEMP"],
        ]
    )

    data = replace_original_cell(
        data,
        2,
        2,
        cell,
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assignment = result.groups[0].records[0]

    assert assignment.item_identity_status == INVALID

    assert assignment.matching_identity is None

    assert assignment.is_assigned

    assert assignment.has_identity_review

    assert result.total_accounted_records == 1


# ==========================================================
# 13. ADDITIONAL AND COMPOSITE LINE IDENTITIES
# ==========================================================

def test_additional_line_identity_extracted(sample):

    assert (
        sample.old_rows[2].line_identity
        == text_identity("L1")
    )

    assert sample.old_rows[2].line_identity_status == VALID


def test_composite_matching_identity(sample):

    assert sample.old_rows[2].matching_identity == (
        ("text", "A"),
        ("text", "L1"),
    )


def test_old_new_composite_identities_equivalent(sample):

    assert (
        sample.old_rows[2].matching_identity
        == sample.new_rows[4].matching_identity
    )


@pytest.mark.parametrize(
    "side,row",
    [
        ("old", 12),
        ("new", 10),
    ],
)
def test_missing_line_identity_requires_review(
    sample,
    side,
    row,
):

    assignment = getattr(
        sample,
        f"{side}_rows",
    )[row]

    assert assignment.line_identity_status == MISSING

    assert assignment.line_identity is None

    assert assignment.matching_identity is None

    assert assignment.is_assigned

    assert assignment.has_identity_review


def test_multiple_additional_line_identity_components():

    data = make_old_data(
        [
            ["ID", "Item", "Line", "Batch"],
            ["PO-1", "A", "L1", "B1"],
            ["PO-1", "A", "L1", "B2"],
        ]
    )

    config = simple_config(
        line_identity_columns=(
            ColumnPair(3, 3),
            ColumnPair(4, 4),
        )
    )

    result = group_workbook_records(
        data,
        config,
    )

    first, second = result.groups[0].records

    assert first.line_identity == (
        ("text", "L1"),
        ("text", "B1"),
    )

    assert first.matching_identity == (
        ("text", "A"),
        ("text", "L1"),
        ("text", "B1"),
    )

    assert first.matching_identity != second.matching_identity


def test_missing_composite_component_is_not_dropped():

    data = make_old_data(
        [
            ["ID", "Item", "Line", "Batch"],
            ["PO-1", "A", "L1", None],
        ]
    )

    config = simple_config(
        line_identity_columns=(
            ColumnPair(3, 3),
            ColumnPair(4, 4),
        )
    )

    result = group_workbook_records(
        data,
        config,
    )

    assignment = result.groups[0].records[0]

    assert assignment.line_identity_status == MISSING

    assert assignment.line_identity is None

    assert assignment.matching_identity is None


def test_invalid_composite_component_has_priority_over_missing():

    data = make_old_data(
        [
            ["ID", "Item", "Line", "Batch"],
            ["PO-1", "A", None, "#N/A"],
        ]
    )

    config = simple_config(
        line_identity_columns=(
            ColumnPair(3, 3),
            ColumnPair(4, 4),
        )
    )

    result = group_workbook_records(
        data,
        config,
    )

    assignment = result.groups[0].records[0]

    assert assignment.line_identity_status == INVALID

    assert assignment.line_identity is None

    assert assignment.matching_identity is None


def test_line_identity_without_item_key():

    data = make_old_data(
        [
            ["ID", "Item", "Line"],
            ["PO-1", "A", "L1"],
        ]
    )

    config = simple_config(
        item_key=None,
        line_identity_columns=(
            ColumnPair(3, 3),
        ),
    )

    result = group_workbook_records(
        data,
        config,
    )

    assignment = result.groups[0].records[0]

    assert assignment.item_identity_status == NOT_CONFIGURED

    assert assignment.line_identity_status == VALID

    assert assignment.matching_identity == text_identity("L1")


def test_item_identity_without_additional_line_key():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "ITEM-A"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assignment = result.groups[0].records[0]

    assert assignment.item_identity_status == VALID

    assert assignment.line_identity_status == NOT_CONFIGURED

    assert assignment.matching_identity == text_identity(
        "ITEM-A"
    )


def test_primary_only_grouping_supported(sample):

    config = replace(
        sample.config,
        item_key=None,
        line_identity_columns=(),
    )

    result = build_record_grouping(
        sample.old_data,
        sample.new_data,
        config,
        sample.options,
    )

    assignment = get_assignment(
        result.old_result,
        2,
    )

    assert assignment.item_identity_status == NOT_CONFIGURED

    assert assignment.line_identity_status == NOT_CONFIGURED

    assert assignment.matching_identity is None

    assert not assignment.has_identity_review

    assert result.transaction_count == 6

    assert result.old_result.total_accounted_records == 13


# ==========================================================
# 14. TYPED PRIMARY IDENTITIES
# ==========================================================

@pytest.mark.parametrize(
    "value,expected",
    [
        ("00110", (("text", "00110"),)),
        ("110", (("text", "110"),)),
        (110, (("numeric", "11E1"),)),
        (100.0, (("numeric", "1E2"),)),
        (0, (("numeric", "0"),)),
        (False, (("boolean", "false"),)),
        (True, (("boolean", "true"),)),
        (" A ", (("text", " A "),)),
    ],
)
def test_typed_primary_identity(value, expected):

    data = make_old_data(
        [
            ["ID", "Item"],
            [value, "ITEM-A"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert result.group_count == 1

    assert result.groups[0].identity == expected


def test_leading_zero_and_mixed_type_ids_remain_distinct():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["00110", "A"],
            ["110", "B"],
            [110, "C"],
            [0, "D"],
            [False, "E"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert result.group_count == 5

    assert result.total_accounted_records == 5

    assert result.get_group(
        text_identity("00110")
    ).excel_rows == (2,)

    assert result.get_group(
        text_identity("110")
    ).excel_rows == (3,)

    assert result.get_group(
        numeric_identity("11E1")
    ).excel_rows == (4,)

    assert result.get_group(
        numeric_identity("0")
    ).excel_rows == (5,)

    assert result.get_group(
        (("boolean", "false"),)
    ).excel_rows == (6,)


def test_equivalent_numeric_ids_share_transaction_group():

    data = make_old_data(
        [
            ["ID", "Item"],
            [100, "A"],
            [100.0, "B"],
        ]
    )

    data = replace_original_cell(
        data,
        3,
        1,
        CellData(Decimal("100.000")),
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert result.group_count == 1

    assert result.groups[0].excel_rows == (2, 3)


def test_explicit_numeric_identity_policy():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["00110", "A"],
            ["110", "B"],
            [110, "C"],
        ]
    )

    config = simple_config(
        primary_key=ColumnPair(1, 1, NUMERIC)
    )

    result = group_workbook_records(
        data,
        config,
    )

    assert result.group_count == 1

    assert result.groups[0].excel_rows == (2, 3, 4)


def test_invalid_numeric_primary_text_requires_review():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["NOT-NUMERIC", "A"],
        ]
    )

    config = simple_config(
        primary_key=ColumnPair(1, 1, NUMERIC)
    )

    result = group_workbook_records(
        data,
        config,
    )

    assert result.group_count == 0

    assert result.invalid_primary_count == 1


def test_explicit_text_policy_does_not_convert_numeric_id():

    data = make_old_data(
        [
            ["ID", "Item"],
            [110, "A"],
        ]
    )

    config = simple_config(
        primary_key=ColumnPair(1, 1, TEXT)
    )

    result = group_workbook_records(
        data,
        config,
    )

    assert result.invalid_primary_count == 1

    assert result.assigned_record_count == 0


def test_explicit_boolean_identity_policy():

    data = make_old_data(
        [
            ["ID", "Item"],
            [False, "A"],
            [0, "B"],
        ]
    )

    config = simple_config(
        primary_key=ColumnPair(1, 1, BOOLEAN)
    )

    result = group_workbook_records(
        data,
        config,
    )

    assert result.group_count == 1

    assert result.invalid_primary_count == 1

    assert result.groups[0].identity == (
        ("boolean", "false"),
    )


# ==========================================================
# 15. ZERO-PADDED AND HIGH-PRECISION IDENTITIES
# ==========================================================

def test_zero_padded_numeric_primary_matches_text_identity():

    data = make_old_data(
        [
            ["ID", "Item"],
            ["00110", "A"],
            [110, "B"],
            ["110", "C"],
        ]
    )

    data = replace_original_cell(
        data,
        3,
        1,
        CellData(
            110,
            number_format="00000",
            raw_numeric_text="110",
        ),
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert result.group_count == 2

    assert result.get_group(
        text_identity("00110")
    ).excel_rows == (2, 3)

    assert result.get_group(
        text_identity("110")
    ).excel_rows == (4,)


def test_zero_padded_primary_original_value_unchanged():

    data = make_old_data(
        [
            ["ID", "Item"],
            [110, "A"],
        ]
    )

    data = replace_original_cell(
        data,
        2,
        1,
        CellData(
            110,
            number_format="00000",
            raw_numeric_text="110",
        ),
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assignment = result.groups[0].records[0]

    assert assignment.primary_identity == text_identity("00110")

    assert assignment.record.cells[0].value == 110

    assert assignment.record.cells[0].number_format == "00000"

    assert assignment.record.cells[0].raw_numeric_text == "110"


def test_high_precision_primary_ids_do_not_merge():

    data = make_old_data(
        [
            ["ID", "Item"],
            [1250.1234567890123, "A"],
            [1250.1234567890123, "B"],
        ]
    )

    data = replace_original_cell(
        data,
        2,
        1,
        CellData(
            1250.1234567890123,
            raw_numeric_text="1250.12345678901234567",
        ),
    )

    data = replace_original_cell(
        data,
        3,
        1,
        CellData(
            1250.1234567890123,
            raw_numeric_text="1250.12345678901234568",
        ),
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert data.records[0].cells[0].value == (
        data.records[1].cells[0].value
    )

    assert result.group_count == 2

    assert result.groups[0].identity != result.groups[1].identity

    assert result.total_accounted_records == 2


# ==========================================================
# 16. TRANSACTION PRESENCE AND UNION
# ==========================================================

def test_complete_transaction_union_counts(sample):

    assert sample.result.transaction_count == 6

    assert sample.result.common_transaction_count == 4

    assert sample.result.old_only_transaction_count == 1

    assert sample.result.new_only_transaction_count == 1


@pytest.mark.parametrize(
    "transaction,old_count,new_count,presence",
    [
        ("00110", 3, 3, TransactionPresence.BOTH),
        ("00111", 2, 2, TransactionPresence.BOTH),
        ("00112", 1, 1, TransactionPresence.BOTH),
        ("00113", 1, 0, TransactionPresence.OLD_ONLY),
        ("00114", 2, 2, TransactionPresence.BOTH),
        ("00115", 0, 1, TransactionPresence.NEW_ONLY),
    ],
)
def test_transaction_pair_presence_and_counts(
    sample,
    transaction,
    old_count,
    new_count,
    presence,
):

    pair = get_pair(
        sample.result,
        text_identity(transaction),
    )

    assert isinstance(pair, TransactionGroupPair)

    assert pair.old_record_count == old_count

    assert pair.new_record_count == new_count

    assert pair.presence == presence


def test_old_only_transaction_has_no_new_group(sample):

    pair = get_pair(
        sample.result,
        text_identity("00113"),
    )

    assert pair.old_group is not None

    assert pair.new_group is None


def test_new_only_transaction_has_no_old_group(sample):

    pair = get_pair(
        sample.result,
        text_identity("00115"),
    )

    assert pair.old_group is None

    assert pair.new_group is not None


def test_union_preserves_old_first_order(sample):

    assert sample.result.available_identities == tuple(
        text_identity(value)
        for value in (
            "00110",
            "00111",
            "00112",
            "00113",
            "00114",
            "00115",
        )
    )


def test_combined_group_references_are_original(sample):

    pair = get_pair(
        sample.result,
        text_identity("00110"),
    )

    assert pair.old_group is sample.old_result.get_group(
        text_identity("00110")
    )

    assert pair.new_group is sample.new_result.get_group(
        text_identity("00110")
    )


def test_transaction_presence_not_based_on_equal_row_counts():

    old_data = make_old_data(
        [
            ["ID", "Item"],
            ["PO-1", "A"],
            ["PO-1", "B"],
        ]
    )

    new_data = make_new_data(
        [
            ["ID", "Item"],
            ["PO-1", "A"],
        ]
    )

    result = build_record_grouping(
        old_data,
        new_data,
        simple_config(),
    )

    pair = result.transaction_pairs[0]

    assert pair.presence == TransactionPresence.BOTH

    assert pair.old_record_count == 2

    assert pair.new_record_count == 1


def test_pair_requires_at_least_one_workbook_group():

    with pytest.raises(RecordGroupingError):

        TransactionGroupPair(
            identity=text_identity("PO-1")
        )


def test_pair_rejects_incorrect_old_group_role(sample):

    group = sample.new_result.groups[0]

    with pytest.raises(RecordGroupingError):

        TransactionGroupPair(
            identity=group.identity,
            old_group=group,
        )


def test_pair_rejects_incorrect_new_group_role(sample):

    group = sample.old_result.groups[0]

    with pytest.raises(RecordGroupingError):

        TransactionGroupPair(
            identity=group.identity,
            new_group=group,
        )


def test_pair_rejects_inconsistent_transaction_identity(sample):

    with pytest.raises(RecordGroupingError):

        TransactionGroupPair(
            identity=text_identity("UNKNOWN"),
            old_group=sample.old_result.groups[0],
        )


# ==========================================================
# 17. SHEET AND VOUCHER COMPARISON SELECTION
# ==========================================================

def test_sheet_selects_all_transaction_pairs(sample):

    selected = select_transaction_pairs(
        sample.result,
        sample.config,
    )

    assert selected == sample.result.transaction_pairs

    assert len(selected) == 6


@pytest.mark.parametrize(
    "transaction,old_count,new_count",
    [
        ("00110", 3, 3),
        ("00111", 2, 2),
        ("00112", 1, 1),
        ("00113", 1, 0),
        ("00114", 2, 2),
        ("00115", 0, 1),
    ],
)
def test_voucher_selects_only_requested_transaction(
    sample,
    transaction,
    old_count,
    new_count,
):

    config = replace(
        sample.voucher_config,
        selected_identity=text_identity(transaction),
    )

    selected = select_transaction_pairs(
        sample.result,
        config,
    )

    assert len(selected) == 1

    assert selected[0].identity == text_identity(transaction)

    assert selected[0].old_record_count == old_count

    assert selected[0].new_record_count == new_count


def test_unknown_voucher_selection_rejected(sample):

    config = replace(
        sample.voucher_config,
        selected_identity=text_identity("UNKNOWN"),
    )

    with pytest.raises(RecordGroupingError):

        select_transaction_pairs(
            sample.result,
            config,
        )


def test_mode_switch_does_not_remove_other_groups(sample):

    original_pairs = sample.result.transaction_pairs

    select_transaction_pairs(
        sample.result,
        sample.voucher_config,
    )

    selected = select_transaction_pairs(
        sample.result,
        sample.config,
    )

    assert selected == original_pairs

    assert sample.result.transaction_count == 6


def test_unassigned_records_remain_available_in_voucher_mode(
    sample,
):

    select_transaction_pairs(
        sample.result,
        sample.voucher_config,
    )

    assert sample.old_result.unassigned_record_count == 4

    assert sample.new_result.unassigned_record_count == 2


def test_sheet_and_voucher_build_identical_grouping(sample):

    result = build_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.voucher_config,
        sample.options,
    )

    assert result == sample.result


@pytest.mark.parametrize(
    "changes",
    [
        {"item_key": None},
        {"line_identity_columns": ()},
        {"primary_key": ColumnPair(3, 1)},
    ],
)
def test_changed_identity_configuration_rejects_stale_selection(
    sample,
    changes,
):

    config = replace(
        sample.config,
        **changes,
    )

    with pytest.raises(RecordGroupingError):

        select_transaction_pairs(
            sample.result,
            config,
        )


# ==========================================================
# 18. EMPTY AND ONE-SIDED WORKBOOKS
# ==========================================================

def test_header_only_workbook_supported():

    data = make_old_data(
        [
            ["ID", "Item"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
    )

    assert result.original_record_count == 0

    assert result.group_count == 0

    assert result.total_accounted_records == 0

    assert result.unassigned_records == ()

    assert verify_workbook_grouping_coverage(result) is None


def test_both_header_only_workbooks_supported():

    rows = [["ID", "Item"]]

    result = build_record_grouping(
        make_old_data(rows),
        make_new_data(rows),
        simple_config(),
    )

    assert result.transaction_count == 0

    assert result.old_result.total_accounted_records == 0

    assert result.new_result.total_accounted_records == 0

    assert verify_complete_grouping_coverage(result) is None


@pytest.mark.parametrize(
    "empty_side",
    ["old", "new"],
)
def test_one_empty_workbook_preserves_other_transactions(
    empty_side,
):

    empty_rows = [["ID", "Item"]]

    populated_rows = [
        ["ID", "Item"],
        ["PO-1", "A"],
        ["PO-2", "B"],
    ]

    if empty_side == "old":

        old_data = make_old_data(empty_rows)
        new_data = make_new_data(populated_rows)

        expected = TransactionPresence.NEW_ONLY

    else:

        old_data = make_old_data(populated_rows)
        new_data = make_new_data(empty_rows)

        expected = TransactionPresence.OLD_ONLY

    result = build_record_grouping(
        old_data,
        new_data,
        simple_config(),
    )

    assert result.transaction_count == 2

    assert all(
        pair.presence == expected
        for pair in result.transaction_pairs
    )

    assert result.common_transaction_count == 0


def test_all_records_missing_primary_are_retained():

    data = make_old_data(
        [
            ["ID", "Item"],
            [None, "A"],
            [None, "B"],
            [None, "C"],
        ]
    )

    result = group_workbook_records(
        data,
        simple_config(),
        inheritance_enabled=True,
    )

    assert result.group_count == 0

    assert result.unassigned_record_count == 3

    assert result.missing_primary_count == 3

    assert result.total_accounted_records == 3


# ==========================================================
# 19. COMPLETE ORIGINAL ROW COVERAGE
# ==========================================================

@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_every_original_physical_row_accounted_once(
    sample,
    side,
):

    result = getattr(sample, f"{side}_result")

    workbook = getattr(sample, f"{side}_data")

    assignments = all_assignments(result)

    physical_rows = tuple(
        record.excel_row
        for record in assignments
    )

    assert len(physical_rows) == len(set(physical_rows))

    assert set(physical_rows) == set(workbook.excel_rows)

    assert len(physical_rows) == workbook.row_count


@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_every_assignment_retains_original_record_object(
    sample,
    side,
):

    result = getattr(sample, f"{side}_result")

    workbook = getattr(sample, f"{side}_data")

    assignments = assignments_by_row(result)

    for record in workbook.records:

        assert (
            assignments[record.excel_row].record
            is record
        )


@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_workbook_grouping_integrity_verification(
    sample,
    side,
):

    result = getattr(sample, f"{side}_result")

    assert verify_workbook_grouping_coverage(result) is None


def test_complete_grouping_integrity_verification(sample):

    assert verify_complete_grouping_coverage(
        sample.result
    ) is None


def test_combined_pair_record_counts_cover_assigned_records(
    sample,
):

    assert sum(
        pair.old_record_count
        for pair in sample.result.transaction_pairs
    ) == sample.old_result.assigned_record_count

    assert sum(
        pair.new_record_count
        for pair in sample.result.transaction_pairs
    ) == sample.new_result.assigned_record_count


def test_classification_retains_original_physical_row_order(
    sample,
):

    classified = classify_original_records(
        sample.old_data,
        sample.config,
        inheritance_enabled=True,
    )

    assert tuple(
        assignment.excel_row
        for assignment in classified
    ) == sample.old_data.excel_rows


def test_classification_matches_grouped_assignments(sample):

    classified = classify_original_records(
        sample.old_data,
        sample.config,
        inheritance_enabled=True,
    )

    actual = assignments_by_row(sample.old_result)

    assert all(
        actual[assignment.excel_row] == assignment
        for assignment in classified
    )


# ==========================================================
# 20. STRUCTURAL INTEGRITY — ALTERED GROUPS
# ==========================================================

def test_removed_transaction_group_detected(sample):

    altered = replace(
        sample.old_result,
        groups=sample.old_result.groups[:-1],
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_duplicate_transaction_group_detected(sample):

    altered = replace(
        sample.old_result,
        groups=(
            *sample.old_result.groups,
            sample.old_result.groups[0],
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_empty_transaction_group_detected(sample):

    group = sample.old_result.groups[0]

    altered_group = replace(
        group,
        records=(),
    )

    altered = replace_group(
        sample.old_result,
        group.identity,
        altered_group,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_removed_group_record_detected(sample):

    group = sample.old_result.groups[0]

    altered_group = replace(
        group,
        records=group.records[:-1],
    )

    altered = replace_group(
        sample.old_result,
        group.identity,
        altered_group,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_duplicate_group_record_detected(sample):

    group = sample.old_result.groups[0]

    altered_group = replace(
        group,
        records=(
            group.records[0],
            *group.records,
        ),
    )

    altered = replace_group(
        sample.old_result,
        group.identity,
        altered_group,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_reversed_group_record_order_detected(sample):

    group = sample.old_result.groups[0]

    altered_group = replace(
        group,
        records=tuple(
            reversed(group.records)
        ),
    )

    altered = replace_group(
        sample.old_result,
        group.identity,
        altered_group,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_incorrect_transaction_group_role_detected(sample):

    group = sample.old_result.groups[0]

    altered_group = replace(
        group,
        role=WorkbookRole.NEW,
    )

    altered = replace_group(
        sample.old_result,
        group.identity,
        altered_group,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_incorrect_group_identity_detected(sample):

    group = sample.old_result.groups[0]

    altered_group = replace(
        group,
        identity=text_identity("ALTERED"),
    )

    altered = replace_group(
        sample.old_result,
        group.identity,
        altered_group,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


# ==========================================================
# 21. STRUCTURAL INTEGRITY — ALTERED ORIGINAL RECORDS
# ==========================================================

def test_removed_unassigned_record_detected(sample):

    altered = replace(
        sample.old_result,
        unassigned_records=(
            sample.old_result.unassigned_records[:-1]
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_duplicate_unassigned_record_detected(sample):

    altered = replace(
        sample.old_result,
        unassigned_records=(
            *sample.old_result.unassigned_records,
            sample.old_result.unassigned_records[0],
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_record_present_in_group_and_unassigned_detected(sample):

    altered = replace(
        sample.old_result,
        unassigned_records=(
            *sample.old_result.unassigned_records,
            sample.old_rows[2],
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_unknown_physical_row_detected(sample):

    original = sample.old_rows[2]

    changed_record = replace(
        original.record,
        excel_row=999,
    )

    changed_assignment = replace(
        original,
        record=changed_record,
    )

    altered = replace_assignment(
        sample.old_result,
        2,
        changed_assignment,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_copied_source_record_object_detected(sample):

    original = sample.old_rows[2]

    copied_record = replace(
        original.record
    )

    assert copied_record == original.record

    assert copied_record is not original.record

    altered = replace_assignment(
        sample.old_result,
        2,
        replace(
            original,
            record=copied_record,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_changed_original_cell_detected(sample):

    assignment = sample.old_rows[2]

    cells = list(
        assignment.record.cells
    )

    cells[2] = CellData(999999)

    changed_record = replace(
        assignment.record,
        cells=tuple(cells),
    )

    altered = replace_assignment(
        sample.old_result,
        2,
        replace(
            assignment,
            record=changed_record,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_incorrect_record_role_detected(sample):

    assignment = sample.old_rows[2]

    altered = replace_assignment(
        sample.old_result,
        2,
        replace(
            assignment,
            role=WorkbookRole.NEW,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_unassigned_status_inside_group_detected(sample):

    assignment = sample.old_rows[2]

    altered = replace_assignment(
        sample.old_result,
        2,
        replace(
            assignment,
            assignment_status=MISSING_PRIMARY,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_blank_row_status_tampering_detected(sample):

    assignment = sample.old_rows[8]

    altered = replace_assignment(
        sample.old_result,
        8,
        replace(
            assignment,
            assignment_status=MISSING_PRIMARY,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_unassigned_record_with_effective_identity_detected(
    sample,
):

    assignment = sample.old_rows[9]

    altered = replace_assignment(
        sample.old_result,
        9,
        replace(
            assignment,
            primary_identity=text_identity("00112"),
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


# ==========================================================
# 22. STRUCTURAL INTEGRITY — ALTERED INHERITANCE
# ==========================================================

@pytest.mark.parametrize(
    "parent_row",
    [None, 2, 3, 5, 6, 100],
)
def test_incorrect_inheritance_parent_reference_detected(
    sample,
    parent_row,
):

    assignment = sample.old_rows[5]

    altered = replace_assignment(
        sample.old_result,
        5,
        replace(
            assignment,
            inherited_from_excel_row=parent_row,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_inherited_record_with_original_identity_detected(sample):

    assignment = sample.old_rows[5]

    altered = replace_assignment(
        sample.old_result,
        5,
        replace(
            assignment,
            original_primary_identity=text_identity("00111"),
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_changed_explicit_primary_identity_detected(sample):

    assignment = sample.old_rows[2]

    altered = replace_assignment(
        sample.old_result,
        2,
        replace(
            assignment,
            original_primary_identity=text_identity("ALTERED"),
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_explicit_parent_with_inheritance_reference_detected(
    sample,
):

    assignment = sample.old_rows[2]

    altered = replace_assignment(
        sample.old_result,
        2,
        replace(
            assignment,
            inherited_from_excel_row=1,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_inherited_status_changed_to_direct_detected(sample):

    assignment = sample.old_rows[5]

    altered = replace_assignment(
        sample.old_result,
        5,
        replace(
            assignment,
            assignment_status=ASSIGNED,
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_inheritance_flag_tampering_detected(sample):

    altered = replace(
        sample.old_result,
        inheritance_enabled=False,
    )

    with pytest.raises(GroupingIntegrityError):

        verify_workbook_grouping_coverage(altered)


def test_combined_inheritance_options_mismatch_detected(sample):

    altered = replace(
        sample.result,
        options=RecordGroupingOptions(),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_complete_grouping_coverage(altered)


# ==========================================================
# 23. STRUCTURAL INTEGRITY — TRANSACTION UNION
# ==========================================================

def test_missing_combined_transaction_pair_detected(sample):

    altered = replace(
        sample.result,
        transaction_pairs=(
            sample.result.transaction_pairs[:-1]
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_complete_grouping_coverage(altered)


def test_duplicate_combined_transaction_pair_detected(sample):

    altered = replace(
        sample.result,
        transaction_pairs=(
            *sample.result.transaction_pairs,
            sample.result.transaction_pairs[0],
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_complete_grouping_coverage(altered)


def test_reordered_combined_transaction_pairs_detected(sample):

    altered = replace(
        sample.result,
        transaction_pairs=tuple(
            reversed(
                sample.result.transaction_pairs
            )
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_complete_grouping_coverage(altered)


def test_changed_combined_transaction_presence_detected(sample):

    pair = sample.result.transaction_pairs[0]

    altered_pair = replace(
        pair,
        new_group=None,
    )

    altered = replace(
        sample.result,
        transaction_pairs=(
            altered_pair,
            *sample.result.transaction_pairs[1:],
        ),
    )

    with pytest.raises(GroupingIntegrityError):

        verify_complete_grouping_coverage(altered)


def test_pair_builder_rejects_reversed_workbook_roles(sample):

    with pytest.raises(RecordGroupingError):

        build_transaction_pairs(
            sample.new_result,
            sample.old_result,
        )


def test_pair_builder_rejects_different_identity_configuration(
    sample,
):

    altered_new = replace(
        sample.new_result,
        item_key=None,
    )

    with pytest.raises(RecordGroupingError):

        build_transaction_pairs(
            sample.old_result,
            altered_new,
        )


# ==========================================================
# 24. GROUPING SUMMARY TESTS
# ==========================================================

def test_complete_grouping_summary(sample):

    summary = get_grouping_summary(
        sample.result
    )

    assert summary["record_grouping_version"] == "1.0.0"

    assert summary["transaction_count"] == 6

    assert summary["common_transactions"] == 4

    assert summary["old_only_transactions"] == 1

    assert summary["new_only_transactions"] == 1


def test_old_workbook_summary(sample):

    summary = get_workbook_grouping_summary(
        sample.old_result
    )

    assert summary["role"] == WorkbookRole.OLD.value

    assert summary["original_records"] == 13

    assert summary["transaction_groups"] == 5

    assert summary["assigned_records"] == 9

    assert summary["inherited_records"] == 1

    assert summary["unassigned_records"] == 4

    assert summary["blank_rows"] == 1

    assert summary["missing_primary_ids"] == 2

    assert summary["invalid_primary_ids"] == 1

    assert summary["identity_review_records"] == 5

    assert summary["accounted_records"] == 13

    assert summary["inheritance_enabled"] is True


def test_new_workbook_summary(sample):

    summary = get_workbook_grouping_summary(
        sample.new_result
    )

    assert summary["role"] == WorkbookRole.NEW.value

    assert summary["original_records"] == 11

    assert summary["transaction_groups"] == 5

    assert summary["assigned_records"] == 9

    assert summary["inherited_records"] == 4

    assert summary["unassigned_records"] == 2

    assert summary["blank_rows"] == 1

    assert summary["missing_primary_ids"] == 1

    assert summary["invalid_primary_ids"] == 0

    assert summary["identity_review_records"] == 3

    assert summary["accounted_records"] == 11

    assert summary["inheritance_enabled"] is True


def test_blank_rows_are_separate_from_invalid_id_count(sample):

    assert sample.old_result.blank_row_count == 1

    assert sample.old_result.invalid_primary_count == 1

    assert sample.old_result.missing_primary_count == 2


def test_transaction_identity_review_count(sample):

    group = sample.old_result.get_group(
        text_identity("00114")
    )

    assert group.identity_review_count == 2

    assert group.record_count == 2


def test_transaction_inherited_record_count(sample):

    group = sample.new_result.get_group(
        text_identity("00110")
    )

    assert group.record_count == 3

    assert group.inherited_count == 2


# ==========================================================
# 25. PREVIEW AND TRANSACTION SELECTOR TESTS
# ==========================================================

@pytest.mark.parametrize(
    "identity,expected",
    [
        (
            (("text", "00110"),),
            "00110 [Text]",
        ),
        (
            (("numeric", "11E1"),),
            "11E1 [Number]",
        ),
        (
            (("boolean", "false"),),
            "false [boolean]",
        ),
        (
            (("date", "2026-01-01"),),
            "2026-01-01 [date]",
        ),
    ],
)
def test_identity_display_text(identity, expected):

    assert get_identity_display_text(
        identity
    ) == expected


def test_transaction_options_include_complete_union(sample):

    options = get_transaction_options(
        sample.result
    )

    assert len(options) == 6

    assert tuple(
        option["identity"]
        for option in options
    ) == sample.result.available_identities


def test_transaction_options_preserve_typed_identity(sample):

    option = get_transaction_options(
        sample.result
    )[0]

    assert option["identity"] == text_identity("00110")

    assert option["label"] == "00110 [Text]"

    assert option["old_record_count"] == 3

    assert option["new_record_count"] == 3


def test_selector_distinguishes_old_and_new_only_transactions(
    sample,
):

    options = {
        option["identity"]: option
        for option in get_transaction_options(
            sample.result
        )
    }

    assert options[
        text_identity("00113")
    ]["presence"] == TransactionPresence.OLD_ONLY.value

    assert options[
        text_identity("00115")
    ]["presence"] == TransactionPresence.NEW_ONLY.value


def test_complete_transaction_preview(sample):

    preview = get_transaction_group_preview(
        sample.result
    )

    assert len(preview) == 6

    assert preview[0]["Old Excel Rows"] == (2, 3, 6)

    assert preview[0]["New Excel Rows"] == (4, 5, 6)


def test_sheet_transaction_preview(sample):

    preview = get_transaction_group_preview(
        sample.result,
        sample.config,
    )

    assert len(preview) == 6


def test_voucher_transaction_preview(sample):

    preview = get_transaction_group_preview(
        sample.result,
        sample.voucher_config,
    )

    assert len(preview) == 1

    assert (
        preview[0]["Transaction Identity"]
        == text_identity("00110")
    )


def test_old_only_preview_has_empty_new_rows(sample):

    preview = get_transaction_group_preview(
        sample.result
    )

    row = next(
        row
        for row in preview
        if row["Transaction Identity"]
        == text_identity("00113")
    )

    assert row["New Excel Rows"] == ()

    assert row["New Records"] == 0


def test_new_only_preview_has_empty_old_rows(sample):

    preview = get_transaction_group_preview(
        sample.result
    )

    row = next(
        row
        for row in preview
        if row["Transaction Identity"]
        == text_identity("00115")
    )

    assert row["Old Excel Rows"] == ()

    assert row["Old Records"] == 0


@pytest.mark.parametrize(
    "side,expected_rows",
    [
        ("old", (8, 9, 13, 14)),
        ("new", (11, 12)),
    ],
)
def test_unassigned_preview_preserves_all_original_rows(
    sample,
    side,
    expected_rows,
):

    result = getattr(sample, f"{side}_result")

    preview = get_unassigned_record_preview(result)

    assert tuple(
        row["Excel Row"]
        for row in preview
    ) == expected_rows

    assignments = assignments_by_row(result)

    assert all(
        row["Original Record"]
        is assignments[row["Excel Row"]].record
        for row in preview
    )


@pytest.mark.parametrize(
    "side,expected_rows",
    [
        ("old", (5,)),
        ("new", (3, 5, 6, 10)),
    ],
)
def test_inherited_preview_preserves_physical_order(
    sample,
    side,
    expected_rows,
):

    result = getattr(sample, f"{side}_result")

    preview = get_inherited_record_preview(result)

    assert tuple(
        row["Excel Row"]
        for row in preview
    ) == expected_rows

    assert all(
        row["Original Primary Identity"] is None
        for row in preview
    )


def test_inherited_preview_retains_parent_reference(sample):

    preview = get_inherited_record_preview(
        sample.new_result
    )

    assert tuple(
        row["Inherited From Excel Row"]
        for row in preview
    ) == (2, 4, 4, 9)


def test_no_inheritance_produces_empty_inherited_preview(sample):

    assert get_inherited_record_preview(
        sample.default_result.old_result
    ) == ()


# ==========================================================
# 26. INVALID INPUT AND SAFETY VALIDATION
# ==========================================================

@pytest.mark.parametrize(
    "invalid_workbook",
    [None, {}, [], "workbook"],
)
def test_invalid_workbook_input_rejected(invalid_workbook):

    with pytest.raises(RecordGroupingError):

        group_workbook_records(
            invalid_workbook,
            simple_config(),
        )


@pytest.mark.parametrize(
    "invalid_config",
    [None, {}, [], "config"],
)
def test_invalid_configuration_rejected(sample, invalid_config):

    with pytest.raises(RecordGroupingError):

        group_workbook_records(
            sample.old_data,
            invalid_config,
        )


@pytest.mark.parametrize(
    "invalid_flag",
    [None, 0, 1, "True", []],
)
def test_invalid_grouping_inheritance_flag_rejected(
    sample,
    invalid_flag,
):

    with pytest.raises(RecordGroupingError):

        group_workbook_records(
            sample.old_data,
            sample.config,
            inheritance_enabled=invalid_flag,
        )


def test_incorrect_old_and_new_workbook_roles_rejected(sample):

    with pytest.raises(RecordGroupingError):

        build_record_grouping(
            sample.new_data,
            sample.old_data,
            sample.config,
        )


@pytest.mark.parametrize(
    "argument",
    ["old_data", "new_data"],
)
def test_invalid_combined_workbook_input_rejected(
    sample,
    argument,
):

    arguments = {
        "old_data": sample.old_data,
        "new_data": sample.new_data,
        "config": sample.config,
    }

    arguments[argument] = None

    with pytest.raises(RecordGroupingError):

        build_record_grouping(**arguments)


def test_invalid_options_object_rejected(sample):

    with pytest.raises(RecordGroupingError):

        build_record_grouping(
            sample.old_data,
            sample.new_data,
            sample.config,
            options="invalid",
        )


@pytest.mark.parametrize(
    "changes",
    [
        {"primary_key": ColumnPair(100, 100)},
        {"item_key": ColumnPair(100, 100)},
        {
            "line_identity_columns": (
                ColumnPair(100, 100),
            )
        },
    ],
)
def test_unavailable_identity_columns_rejected(
    sample,
    changes,
):

    config = replace(
        sample.config,
        **changes,
    )

    with pytest.raises(RecordGroupingError):

        group_workbook_records(
            sample.old_data,
            config,
        )


def test_grouping_record_limit_enforced(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        grouping,
        "MAX_GROUPING_RECORDS",
        12,
    )

    with pytest.raises(RecordGroupingError):

        group_workbook_records(
            sample.old_data,
            sample.config,
        )


def test_workbook_at_record_limit_is_supported(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        grouping,
        "MAX_GROUPING_RECORDS",
        13,
    )

    result = group_workbook_records(
        sample.old_data,
        sample.config,
    )

    assert result.total_accounted_records == 13


@pytest.mark.parametrize(
    "function",
    [
        verify_workbook_grouping_coverage,
        verify_complete_grouping_coverage,
        get_workbook_grouping_summary,
        get_grouping_summary,
        get_transaction_options,
        get_transaction_group_preview,
        get_unassigned_record_preview,
        get_inherited_record_preview,
    ],
)
def test_invalid_grouping_result_rejected(function):

    with pytest.raises(RecordGroupingError):

        function(None)


def test_invalid_complete_verification_flag_rejected(sample):

    with pytest.raises(GroupingIntegrityError):

        verify_complete_grouping_coverage(
            sample.result,
            verify_workbooks="True",
        )


def test_invalid_selection_result_rejected(sample):

    with pytest.raises(RecordGroupingError):

        select_transaction_pairs(
            None,
            sample.config,
        )


def test_invalid_selection_configuration_rejected(sample):

    with pytest.raises(RecordGroupingError):

        select_transaction_pairs(
            sample.result,
            None,
        )


# ==========================================================
# 27. ORIGINAL WORKBOOK AND DATA PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_original_workbook_fingerprints_unchanged(
    sample,
    side,
):

    build_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.config,
        sample.options,
    )

    content = getattr(sample, f"{side}_content")

    original_hash = getattr(sample, f"{side}_hash")

    assert calculate_fingerprint(
        content
    ) == original_hash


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


def test_original_old_physical_row_order_preserved(sample):

    assert sample.old_data.excel_rows == tuple(
        range(2, 15)
    )


def test_original_new_physical_row_order_preserved(sample):

    assert sample.new_data.excel_rows == tuple(
        range(2, 13)
    )


def test_original_inherited_cells_remain_blank(sample):

    assert sample.old_data.records[3].cells[0].is_blank

    assert sample.new_data.records[1].cells[3].is_blank

    assert sample.new_data.records[3].cells[3].is_blank

    assert sample.new_data.records[4].cells[3].is_blank


def test_original_invalid_formula_remains_unchanged(sample):

    cell = sample.old_rows[13].record.cells[0]

    assert cell.kind == CellKind.FORMULA

    assert cell.value == "=A2"


def test_original_unmapped_remarks_remain_available(sample):

    assert (
        sample.old_rows[4].record.cells[4].value
        == "Original C"
    )

    assert (
        sample.new_rows[2].record.cells[2].value
        == "New C"
    )


def test_repeated_grouping_is_deterministic(sample):

    first = build_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.config,
        sample.options,
    )

    second = build_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.config,
        sample.options,
    )

    assert first == second

    assert first == sample.result


def test_grouping_does_not_create_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        tmp_path.rglob("*")
    )

    result = build_record_grouping(
        sample.old_data,
        sample.new_data,
        sample.config,
        sample.options,
    )

    get_grouping_summary(result)

    get_transaction_options(result)

    get_transaction_group_preview(result)

    get_inherited_record_preview(result.new_result)

    get_unassigned_record_preview(result.old_result)

    verify_complete_grouping_coverage(result)

    after = set(
        tmp_path.rglob("*")
    )

    assert before == after


# ==========================================================
# 28. PERMANENT 10,000-RECORD WORKLOAD TEST
# ==========================================================

def test_large_nonconsecutive_transaction_grouping():
    """
    Verify grouping coverage and duplicate retention
    using 10,000 synthetic original records.

    No strict execution-time threshold is imposed.
    Runtime varies with hardware and system workload.
    """

    rows = [
        ["Transaction ID", "Item Code", "Quantity"]
    ]

    rows.extend(
        [
            f"PO-{index % 100:04d}",
            f"ITEM-{index % 10:03d}",
            10,
        ]
        for index in range(10_000)
    )

    data = make_old_data(rows)

    started = perf_counter()

    result = group_workbook_records(
        data,
        simple_config(),
    )

    elapsed = perf_counter() - started

    assert result.original_record_count == 10_000

    assert result.assigned_record_count == 10_000

    assert result.total_accounted_records == 10_000

    assert result.group_count == 100

    assert result.unassigned_record_count == 0

    assert result.inherited_record_count == 0

    assert all(
        group.record_count == 100
        for group in result.groups
    )

    assert len(
        all_assignments(result)
    ) == 10_000

    physical_rows = [
        record.excel_row
        for record in all_assignments(result)
    ]

    assert len(set(physical_rows)) == 10_000

    assert set(physical_rows) == set(data.excel_rows)

    assert verify_workbook_grouping_coverage(
        result
    ) is None

    print(
        f"10,000-record grouping duration: "
        f"{elapsed:.3f} seconds"
    )
