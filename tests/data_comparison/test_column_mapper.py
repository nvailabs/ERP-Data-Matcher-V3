
"""
Permanent automated tests for the Data Comparison Column Mapper.

Column Mapper version: 1.0.0

Tests verify:

    - Mapping-file-driven field authorization.
    - Dynamic comparison identity selection.
    - Physical column resolution.
    - Duplicate and conflicting mappings.
    - Missing and ambiguous mapped columns.
    - Exact header matching.
    - Configurable field comparison rules.
    - Sheet and Voucher aggregation restrictions.
    - Mapping plan authorization.
    - Complete original record preservation.

All workbook fixtures are synthetic.

No actual ERP workbooks are required.
No test workbook is permanently saved.
"""

from dataclasses import replace
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace

import pytest

from openpyxl import Workbook

from core.data_comparison.models import (
    WorkbookRole,
    WorkbookReference,
    WorkbookData,
    ColumnDefinition,
    ColumnMapping,
    MappingData,
    ColumnPair,
    FieldComparisonRule,
    ComparisonConfig,
    ComparisonMode,
    ValueComparisonType,
    AggregationMethod,
    MappingStatus,
    ValidationSeverity,
    ValidationFinding,
    ColumnMappingPlan,
)

from core.data_comparison.excel_reader import (
    read_old_workbook,
    read_new_workbook,
    read_mapping_workbook,
    calculate_fingerprint,
)

from core.data_comparison.column_mapper import (
    COLUMN_MAPPER_VERSION,
    ColumnMappingError,
    ColumnResolution,
    normalize_header,
    build_column_position_index,
    build_header_index,
    resolve_column_reference,
    get_identity_column_pairs,
    build_column_mapping_plan,
    verify_mapping_row_coverage,
    authorize_mapping_plan,
    get_authorized_field_rules,
    get_active_aggregation_rules,
    get_mapping_plan_summary,
    get_mapping_plan_preview,
    get_mapping_findings_preview,
    get_comparison_column_options,
    get_unmapped_columns,
)


# ==========================================================
# 1. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def make_workbook(rows, sheet_name="Data"):
    """Create a synthetic workbook entirely in memory."""

    workbook = Workbook()

    worksheet = workbook.active

    worksheet.title = sheet_name

    for row in rows:
        worksheet.append(row)

    stream = BytesIO()

    try:

        workbook.save(stream)

        return stream.getvalue()

    finally:

        workbook.close()

        stream.close()


def get_pair(mapping):

    return (
        mapping.old_column.excel_column,
        mapping.new_column.excel_column,
    )


def get_resolved_pairs(plan):

    return {
        get_pair(mapping)

        for mapping in plan.mappings

        if mapping.is_resolved
    }


def get_finding_codes(plan):

    return {
        finding.code
        for finding in plan.findings
    }


def get_mapping_by_pair(plan, old_column, new_column):

    return next(
        mapping

        for mapping in plan.mappings

        if mapping.is_resolved

        and get_pair(mapping) == (
            old_column,
            new_column,
        )
    )


def build_plan(sample, **changes):

    arguments = {
        "old_data": sample.old_data,
        "new_data": sample.new_data,
        "mapping_data": sample.mapping_data,
        "config": sample.sheet_config,
    }

    arguments.update(changes)

    return build_column_mapping_plan(
        **arguments
    )


def append_mapping(
    sample,
    old_name,
    new_name,
    old_position=None,
    new_position=None,
):

    mapping = ColumnMapping(
        mapping_excel_row=10,
        old_column_name=old_name,
        new_column_name=new_name,
        old_excel_column=old_position,
        new_excel_column=new_position,
    )

    return replace(
        sample.mapping_data,
        mappings=(
            sample.mapping_data.mappings
            + (mapping,)
        ),
    )


# ==========================================================
# 2. SHARED SYNTHETIC FIXTURE
# ==========================================================

@pytest.fixture(scope="module")
def sample():

    old_content = make_workbook(
        [
            [
                "po_no",
                "item_code",
                "qty",
                "rate",
                "amount",
                "tax",
                "discount",
                "remarks",
            ],
            [
                "00110",
                "A",
                10,
                100,
                1000,
                50,
                0,
                "Original A",
            ],
            [
                "00110",
                "B",
                20,
                50,
                1000,
                50,
                0,
                "Original B",
            ],
            [
                "00110",
                "C",
                5,
                200,
                1000,
                50,
                0,
                "Original C",
            ],
        ]
    )

    # The migrated records intentionally use
    # a different item order.

    new_content = make_workbook(
        [
            [
                "Purchase Order ID",
                "Item Code",
                "Item Quantity",
                "Item Rate",
                "Item Amount",
                "Tax Amount",
                "Discount",
                "Description",
            ],
            [
                "00110",
                "C",
                5,
                220,
                1100,
                55,
                0,
                "Updated C",
            ],
            [
                "00110",
                "A",
                10,
                100,
                1000,
                50,
                0,
                "Original A",
            ],
            [
                "00110",
                "B",
                20,
                50,
                1000,
                50,
                0,
                "Original B",
            ],
        ]
    )

    mapping_content = make_workbook(
        [
            ["Old Column Name", "New Column Name"],
            ["po_no", "Purchase Order ID"],
            ["item_code", "Item Code"],
            ["qty", "Item Quantity"],
            ["rate", "Item Rate"],
            ["amount", "Item Amount"],
            ["tax", "Tax Amount"],
            ["discount", "Discount"],

            # Identical duplicate relationship.

            ["rate", "Item Rate"],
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

    qty_rule = FieldComparisonRule(
        column_pair=ColumnPair(
            3,
            3,
            ValueComparisonType.NUMERIC,
        ),
        aggregation_method=AggregationMethod.SUM,
    )

    rate_rule = FieldComparisonRule(
        column_pair=ColumnPair(
            4,
            4,
            ValueComparisonType.NUMERIC,
        ),
    )

    amount_rule = FieldComparisonRule(
        column_pair=ColumnPair(
            5,
            5,
            ValueComparisonType.NUMERIC,
        ),
        aggregation_method=AggregationMethod.SUM,
    )

    tax_rule = FieldComparisonRule(
        column_pair=ColumnPair(
            6,
            6,
            ValueComparisonType.NUMERIC,
        ),
        aggregation_method=AggregationMethod.SUM,
    )

    discount_rule = FieldComparisonRule(
        column_pair=ColumnPair(
            7,
            7,
            ValueComparisonType.NUMERIC,
        ),
        aggregation_method=AggregationMethod.SUM,
    )

    rules = (
        qty_rule,
        rate_rule,
        amount_rule,
        tax_rule,
        discount_rule,
    )

    sheet_config = ComparisonConfig(
        mode=ComparisonMode.SHEET,
        primary_key=ColumnPair(1, 1),
        item_key=ColumnPair(2, 2),
        field_rules=rules,
    )

    voucher_config = replace(
        sheet_config,
        mode=ComparisonMode.VOUCHER,
        selected_identity=(
            ("text", "00110"),
        ),
    )

    sheet_plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        sheet_config,
    )

    voucher_plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        voucher_config,
    )

    return SimpleNamespace(
        old_content=old_content,
        new_content=new_content,
        mapping_content=mapping_content,

        old_hash=calculate_fingerprint(
            old_content
        ),

        new_hash=calculate_fingerprint(
            new_content
        ),

        mapping_hash=calculate_fingerprint(
            mapping_content
        ),

        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,

        rules=rules,
        qty_rule=qty_rule,
        rate_rule=rate_rule,
        amount_rule=amount_rule,
        tax_rule=tax_rule,
        discount_rule=discount_rule,

        sheet_config=sheet_config,
        voucher_config=voucher_config,

        sheet_plan=sheet_plan,
        voucher_plan=voucher_plan,
    )


# ==========================================================
# 3. MODULE AND BASELINE MAPPING TESTS
# ==========================================================

def test_column_mapper_version():

    assert COLUMN_MAPPER_VERSION == "1.0.0"


def test_original_mapping_count(sample):

    assert sample.mapping_data.mapping_count == 8


def test_original_workbook_record_counts(sample):

    assert sample.old_data.row_count == 3

    assert sample.new_data.row_count == 3


def test_original_workbook_column_counts(sample):

    assert sample.old_data.column_count == 8

    assert sample.new_data.column_count == 8


def test_valid_mapping_plan_can_compare(sample):

    assert sample.sheet_plan.can_compare

    assert sample.voucher_plan.can_compare


def test_seven_unique_fields_resolved(sample):

    assert sample.sheet_plan.resolved_count == 7

    assert sample.sheet_plan.total_mappings == 7


def test_no_unresolved_mappings(sample):

    assert sample.sheet_plan.unresolved_count == 0


def test_no_mapping_validation_errors(sample):

    assert sample.sheet_plan.error_count == 0


def test_authorized_mapping_pairs(sample):

    assert get_resolved_pairs(
        sample.sheet_plan
    ) == {
        (1, 1),
        (2, 2),
        (3, 3),
        (4, 4),
        (5, 5),
        (6, 6),
        (7, 7),
    }


def test_all_original_mapping_rows_accounted_for(sample):

    assert verify_mapping_row_coverage(
        sample.mapping_data,
        sample.sheet_plan,
    ) is None


# ==========================================================
# 4. MAPPING-FILE-DRIVEN COMPARISON
# ==========================================================

def test_only_mapped_fields_authorized(sample):

    rules = get_authorized_field_rules(
        sample.sheet_plan
    )

    authorized = {
        (
            rule.column_pair.old_excel_column,
            rule.column_pair.new_excel_column,
        )
        for rule in rules
    }

    assert len(authorized) == 7

    assert (8, 8) not in authorized


def test_unmapped_old_columns_retained(sample):

    unmapped = get_unmapped_columns(
        sample.old_data,
        sample.new_data,
        sample.sheet_plan,
    )

    assert tuple(
        column.name
        for column in unmapped["old"]
    ) == ("remarks",)


def test_unmapped_new_columns_retained(sample):

    unmapped = get_unmapped_columns(
        sample.old_data,
        sample.new_data,
        sample.sheet_plan,
    )

    assert tuple(
        column.name
        for column in unmapped["new"]
    ) == ("Description",)


def test_unmapped_values_remain_available(sample):

    assert (
        sample.old_data.records[2].cells[7].value
        == "Original C"
    )

    assert (
        sample.new_data.records[0].cells[7].value
        == "Updated C"
    )


def test_subset_of_mapped_fields_supported(sample):

    mapping_data = replace(
        sample.mapping_data,
        mappings=(
            sample.mapping_data.mappings[2],
            sample.mapping_data.mappings[3],
        ),
    )

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert plan.can_compare

    assert plan.resolved_count == 2

    assert get_resolved_pairs(plan) == {
        (3, 3),
        (4, 4),
    }


def test_primary_key_not_required_in_mapping_file(sample):

    mapping_data = replace(
        sample.mapping_data,
        mappings=(
            sample.mapping_data.mappings[2],
        ),
    )

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert plan.can_compare

    assert config.primary_key == ColumnPair(1, 1)

    assert get_resolved_pairs(plan) == {
        (3, 3),
    }


def test_secondary_key_not_required_in_mapping_file(sample):

    mapping_data = replace(
        sample.mapping_data,
        mappings=(
            sample.mapping_data.mappings[0],
            sample.mapping_data.mappings[2],
        ),
    )

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert plan.can_compare

    assert config.item_key == ColumnPair(2, 2)

    assert (2, 2) not in get_resolved_pairs(plan)


def test_same_named_unmapped_columns_not_auto_mapped():

    old_content = make_workbook(
        [
            ["ID", "Amount", "Remarks"],
            ["110", 100, "Old remarks"],
        ]
    )

    new_content = make_workbook(
        [
            ["ID", "Amount", "Remarks"],
            ["110", 100, "New remarks"],
        ]
    )

    mapping_content = make_workbook(
        [
            ["Old", "New"],
            ["Amount", "Amount"],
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
        primary_key=ColumnPair(1, 1),
    )

    plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    assert plan.can_compare

    assert get_resolved_pairs(plan) == {
        (2, 2),
    }

    assert (1, 1) not in get_resolved_pairs(plan)

    assert (3, 3) not in get_resolved_pairs(plan)


def test_unmapped_configured_rule_is_not_auto_authorized(sample):

    config = replace(
        sample.sheet_config,
        field_rules=(
            sample.rules
            + (
                FieldComparisonRule(
                    ColumnPair(8, 8)
                ),
            )
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "UNAUTHORIZED_FIELD_RULE"
        in get_finding_codes(plan)
    )


# ==========================================================
# 5. DIFFERENT PHYSICAL COLUMN POSITIONS
# ==========================================================

def test_different_column_order_supported():

    old_data = read_old_workbook(
        make_workbook(
            [
                ["ID", "Item", "Qty", "Rate"],
                ["110", "A", 10, 100],
            ]
        ),
        "old.xlsx",
        "Data",
    )

    new_data = read_new_workbook(
        make_workbook(
            [
                ["Unit Rate", "Quantity", "Code", "Voucher"],
                [100, 10, "A", "110"],
            ]
        ),
        "new.xlsx",
        "Data",
    )

    mapping_data = read_mapping_workbook(
        make_workbook(
            [
                ["Old", "New"],
                ["ID", "Voucher"],
                ["Item", "Code"],
                ["Qty", "Quantity"],
                ["Rate", "Unit Rate"],
            ]
        ),
        "mapping.xlsx",
        "Data",
    )

    config = ComparisonConfig(
        mode=ComparisonMode.SHEET,
        primary_key=ColumnPair(1, 4),
        item_key=ColumnPair(2, 3),
    )

    plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    assert plan.can_compare

    assert get_resolved_pairs(plan) == {
        (1, 4),
        (2, 3),
        (3, 2),
        (4, 1),
    }


def test_physical_column_index(sample):

    index = build_column_position_index(
        sample.old_data
    )

    assert len(index) == 8

    assert index[1].name == "po_no"

    assert index[4].name == "rate"


def test_mapping_order_does_not_define_column_position(sample):

    mapping_data = replace(
        sample.mapping_data,
        mappings=tuple(
            replace(
                mapping,
                mapping_excel_row=index + 2,
            )

            for index, mapping in enumerate(
                reversed(
                    sample.mapping_data.mappings
                )
            )
        ),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert plan.can_compare

    assert (
        get_resolved_pairs(plan)
        == get_resolved_pairs(sample.sheet_plan)
    )


# ==========================================================
# 6. HEADER NORMALIZATION TESTS
# ==========================================================

@pytest.mark.parametrize(
    "original,expected",
    [
        ("Rate", "Rate"),
        ("rate", "rate"),
        (" RATE ", " RATE "),
        ("Item  Rate", "Item  Rate"),
        ("000110", "000110"),
        ("", ""),
    ],
)
def test_default_header_normalization(
    original,
    expected,
):

    assert normalize_header(
        original
    ) == expected


@pytest.mark.parametrize(
    "original,expected",
    [
        ("Rate", "rate"),
        ("RATE", "rate"),
        ("Item Rate", "item rate"),
        ("Qty", "qty"),
    ],
)
def test_case_insensitive_normalization(
    original,
    expected,
):

    assert normalize_header(
        original,
        case_sensitive=False,
    ) == expected


@pytest.mark.parametrize(
    "original,expected",
    [
        (" Rate ", "Rate"),
        ("\tQty\t", "Qty"),
        ("Item  Rate ", "Item  Rate"),
    ],
)
def test_header_whitespace_trimming(
    original,
    expected,
):

    assert normalize_header(
        original,
        trim_whitespace=True,
    ) == expected


def test_invalid_header_type_rejected():

    with pytest.raises(ColumnMappingError):

        normalize_header(100)


def test_combined_header_normalization():

    assert normalize_header(
        " QTY ",
        case_sensitive=False,
        trim_whitespace=True,
    ) == "qty"


@pytest.mark.parametrize(
    "changed_header",
    [
        "Qty",
        "QTY",
        " qty",
        "qty ",
        " QTY ",
    ],
)
def test_exact_header_matching_rejects_changed_names(
    sample,
    changed_header,
):

    mapping = replace(
        sample.mapping_data.mappings[2],
        old_column_name=changed_header,
    )

    mapping_data = replace(
        sample.mapping_data,
        mappings=(mapping,),
    )

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert plan.resolved_count == 0

    assert not plan.can_compare


def test_optional_normalization_resolves_mapping(sample):

    mapping = replace(
        sample.mapping_data.mappings[2],
        old_column_name=" QTY ",
    )

    mapping_data = replace(
        sample.mapping_data,
        mappings=(mapping,),
    )

    config = replace(
        sample.sheet_config,
        field_rules=(),
        case_sensitive_headers=False,
        trim_header_whitespace=True,
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert plan.can_compare

    assert plan.resolved_count == 1

    assert get_resolved_pairs(plan) == {
        (3, 3),
    }

    assert mapping.old_column_name == " QTY "


def test_header_index_preserves_physical_positions(sample):

    index = build_header_index(
        sample.old_data,
        sample.sheet_config,
    )

    assert len(index["rate"]) == 1

    assert index["rate"][0].excel_column == 4


# ==========================================================
# 7. INDIVIDUAL COLUMN RESOLUTION
# ==========================================================

def resolve_old_column(
    sample,
    name,
    position=None,
    workbook=None,
    config=None,
):

    workbook = (
        sample.old_data
        if workbook is None
        else workbook
    )

    config = (
        sample.sheet_config
        if config is None
        else config
    )

    return resolve_column_reference(
        column_name=name,
        explicit_position=position,
        position_index=build_column_position_index(
            workbook
        ),
        header_index=build_header_index(
            workbook,
            config,
        ),
        config=config,
    )


def test_unique_header_resolution(sample):

    result = resolve_old_column(
        sample,
        "rate",
    )

    assert isinstance(
        result,
        ColumnResolution,
    )

    assert result.is_resolved

    assert result.column.excel_column == 4


def test_missing_header_resolution(sample):

    result = resolve_old_column(
        sample,
        "unavailable_field",
    )

    assert result.missing

    assert not result.is_resolved


@pytest.mark.parametrize(
    "name",
    [
        "",
        " ",
        "\t",
        None,
        123,
    ],
)
def test_invalid_column_reference(sample, name):

    result = resolve_old_column(
        sample,
        name,
    )

    assert result.invalid

    assert not result.is_resolved


def test_explicit_column_position_resolution(sample):

    result = resolve_old_column(
        sample,
        "rate",
        position=4,
    )

    assert result.is_resolved

    assert result.column.excel_column == 4


def test_explicit_column_position_must_match_header(sample):

    result = resolve_old_column(
        sample,
        "rate",
        position=3,
    )

    assert result.invalid

    assert not result.is_resolved


def test_missing_explicit_column_position(sample):

    result = resolve_old_column(
        sample,
        "rate",
        position=100,
    )

    assert result.missing

    assert not result.is_resolved


# ==========================================================
# 8. IDENTICAL DUPLICATE MAPPINGS
# ==========================================================

def test_identical_duplicate_mapping_consolidated(sample):

    rate_mappings = tuple(
        mapping

        for mapping in sample.sheet_plan.mappings

        if mapping.is_resolved

        and get_pair(mapping) == (4, 4)
    )

    assert len(rate_mappings) == 1


def test_duplicate_mapping_information_finding(sample):

    findings = tuple(
        finding

        for finding in sample.sheet_plan.findings

        if finding.code == "DUPLICATE_MAPPING_ENTRY"
    )

    assert len(findings) == 1

    assert (
        findings[0].severity
        == ValidationSeverity.INFO
    )

    assert findings[0].mapping_excel_row == 9


def test_duplicate_mapping_references_preserved(sample):

    preview = get_mapping_plan_preview(
        sample.sheet_plan,
        sample.sheet_config,
    )

    row = next(
        item

        for item in preview

        if item["Old Column Reference"] == "rate"
    )

    assert row["Original Mapping Rows"] == (
        5, 9
    )


def test_original_duplicate_mapping_entries_not_removed(sample):

    rate_mappings = tuple(
        mapping

        for mapping in sample.mapping_data.mappings

        if mapping.old_column_name == "rate"
    )

    assert len(rate_mappings) == 2

    assert tuple(
        mapping.mapping_excel_row
        for mapping in rate_mappings
    ) == (5, 9)


def test_duplicate_mapping_count_in_summary(sample):

    summary = get_mapping_plan_summary(
        sample.sheet_plan
    )

    assert summary["original_mapping_entries"] == 8

    assert summary["unique_mapping_entries"] == 7

    assert summary["duplicate_mapping_entries"] == 1


def test_multiple_identical_duplicates_accounted_for(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Item Rate",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    summary = get_mapping_plan_summary(
        plan
    )

    assert plan.can_compare

    assert plan.resolved_count == 7

    assert summary["original_mapping_entries"] == 9

    assert summary["duplicate_mapping_entries"] == 2

    assert verify_mapping_row_coverage(
        mapping_data,
        plan,
    ) is None


# ==========================================================
# 9. DUPLICATE HEADER HANDLING
# ==========================================================

@pytest.fixture
def duplicate_old_headers(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[7] = ColumnDefinition(
        "rate",
        8,
    )

    return replace(
        sample.old_data,
        columns=tuple(columns),
    )


@pytest.fixture
def duplicate_new_headers(sample):

    columns = list(
        sample.new_data.columns
    )

    columns[7] = ColumnDefinition(
        "Item Rate",
        8,
    )

    return replace(
        sample.new_data,
        columns=tuple(columns),
    )


def test_header_index_retains_duplicate_headers(
    sample,
    duplicate_old_headers,
):

    index = build_header_index(
        duplicate_old_headers,
        sample.sheet_config,
    )

    assert tuple(
        column.excel_column
        for column in index["rate"]
    ) == (4, 8)


def test_duplicate_old_header_blocks_comparison(
    sample,
    duplicate_old_headers,
):

    plan = build_plan(
        sample,
        old_data=duplicate_old_headers,
    )

    assert not plan.can_compare

    assert any(
        mapping.status
        == MappingStatus.AMBIGUOUS_OLD_COLUMN

        for mapping in plan.mappings
    )


def test_duplicate_new_header_blocks_comparison(
    sample,
    duplicate_new_headers,
):

    plan = build_plan(
        sample,
        new_data=duplicate_new_headers,
    )

    assert not plan.can_compare

    assert any(
        mapping.status
        == MappingStatus.AMBIGUOUS_NEW_COLUMN

        for mapping in plan.mappings
    )


def test_both_duplicate_headers_reported(
    sample,
    duplicate_old_headers,
    duplicate_new_headers,
):

    plan = build_plan(
        sample,
        old_data=duplicate_old_headers,
        new_data=duplicate_new_headers,
    )

    codes = get_finding_codes(plan)

    assert "AMBIGUOUS_OLD_COLUMN" in codes

    assert "AMBIGUOUS_NEW_COLUMN" in codes

    assert not plan.can_compare


def test_explicit_old_column_resolves_duplicate_header(
    sample,
    duplicate_old_headers,
):

    mapping_data = replace(
        sample.mapping_data,
        mappings=tuple(
            replace(
                mapping,
                old_excel_column=4,
            )

            if mapping.old_column_name == "rate"

            else mapping

            for mapping in sample.mapping_data.mappings
        ),
    )

    plan = build_plan(
        sample,
        old_data=duplicate_old_headers,
        mapping_data=mapping_data,
    )

    assert plan.can_compare

    assert plan.resolved_count == 7


def test_explicit_new_column_resolves_duplicate_header(
    sample,
    duplicate_new_headers,
):

    mapping_data = replace(
        sample.mapping_data,
        mappings=tuple(
            replace(
                mapping,
                new_excel_column=4,
            )

            if mapping.new_column_name == "Item Rate"

            else mapping

            for mapping in sample.mapping_data.mappings
        ),
    )

    plan = build_plan(
        sample,
        new_data=duplicate_new_headers,
        mapping_data=mapping_data,
    )

    assert plan.can_compare

    assert plan.resolved_count == 7


def test_explicit_both_columns_resolve_duplicate_headers(
    sample,
    duplicate_old_headers,
    duplicate_new_headers,
):

    mapping_data = replace(
        sample.mapping_data,
        mappings=tuple(
            replace(
                mapping,
                old_excel_column=4,
                new_excel_column=4,
            )

            if mapping.old_column_name == "rate"

            else mapping

            for mapping in sample.mapping_data.mappings
        ),
    )

    plan = build_plan(
        sample,
        old_data=duplicate_old_headers,
        new_data=duplicate_new_headers,
        mapping_data=mapping_data,
    )

    assert plan.can_compare

    assert plan.resolved_count == 7


def test_incorrect_explicit_header_position_blocked(sample):

    mapping_data = replace(
        sample.mapping_data,
        mappings=tuple(
            replace(
                mapping,
                old_excel_column=3,
            )

            if mapping.old_column_name == "rate"

            else mapping

            for mapping in sample.mapping_data.mappings
        ),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert not plan.can_compare

    assert (
        "INVALID_OLD_COLUMN_REFERENCE"
        in get_finding_codes(plan)
    )


def test_normalization_can_create_header_ambiguity(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[7] = ColumnDefinition(
        "RATE",
        8,
    )

    workbook = replace(
        sample.old_data,
        columns=tuple(columns),
    )

    config = replace(
        sample.sheet_config,
        case_sensitive_headers=False,
    )

    plan = build_plan(
        sample,
        old_data=workbook,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "AMBIGUOUS_OLD_COLUMN"
        in get_finding_codes(plan)
    )


# ==========================================================
# 10. MISSING AND INVALID MAPPINGS
# ==========================================================

@pytest.mark.parametrize(
    "old_name,new_name,expected_status,expected_code",
    [
        (
            "missing_old",
            "Description",
            MappingStatus.MISSING_OLD_COLUMN,
            "MISSING_OLD_COLUMN",
        ),
        (
            "remarks",
            "Missing New",
            MappingStatus.MISSING_NEW_COLUMN,
            "MISSING_NEW_COLUMN",
        ),
    ],
)
def test_missing_mapped_column_retained(
    sample,
    old_name,
    new_name,
    expected_status,
    expected_code,
):

    mapping_data = append_mapping(
        sample,
        old_name,
        new_name,
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert plan.unresolved_count == 1

    assert plan.mappings[-1].status == expected_status

    assert expected_code in get_finding_codes(plan)

    assert plan.can_compare


def test_missing_both_mapped_columns_reported(sample):

    mapping_data = append_mapping(
        sample,
        "delivery_date",
        "Delivery Date",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    codes = get_finding_codes(plan)

    assert "MISSING_OLD_COLUMN" in codes

    assert "MISSING_NEW_COLUMN" in codes

    assert plan.unresolved_count == 1


def test_missing_mapping_does_not_claim_full_resolution(sample):

    mapping_data = append_mapping(
        sample,
        "delivery_date",
        "Delivery Date",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    summary = get_mapping_plan_summary(
        plan
    )

    assert plan.can_compare

    assert not summary["all_mappings_resolved"]


def test_missing_mapping_permits_diagnostic_authorization(sample):

    mapping_data = append_mapping(
        sample,
        "delivery_date",
        "Delivery Date",
    )

    plan = authorize_mapping_plan(
        sample.old_data,
        sample.new_data,
        mapping_data,
        sample.sheet_config,
        require_all_mappings=False,
    )

    assert plan.can_compare

    assert plan.unresolved_count == 1


def test_strict_authorization_blocks_missing_mapping(sample):

    mapping_data = append_mapping(
        sample,
        "delivery_date",
        "Delivery Date",
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            mapping_data,
            sample.sheet_config,
            require_all_mappings=True,
        )


@pytest.mark.parametrize(
    "old_name,new_name",
    [
        ("remarks", ""),
        ("", "Description"),
        (" ", "Description"),
        ("remarks", " "),
    ],
)
def test_invalid_one_sided_mapping_blocks_comparison(
    sample,
    old_name,
    new_name,
):

    mapping_data = append_mapping(
        sample,
        old_name,
        new_name,
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert not plan.can_compare

    assert (
        plan.mappings[-1].status
        == MappingStatus.INVALID
    )


def test_empty_mapping_blocks_comparison(sample):

    mapping_data = replace(
        sample.mapping_data,
        mappings=(),
    )

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert not plan.can_compare

    assert plan.resolved_count == 0

    assert (
        "NO_RESOLVED_MAPPINGS"
        in get_finding_codes(plan)
    )


# ==========================================================
# 11. CONFLICTING MAPPING RELATIONSHIPS
# ==========================================================

def test_one_to_many_mapping_blocks_comparison(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert not plan.can_compare

    assert (
        "CONFLICTING_COLUMN_MAPPING"
        in get_finding_codes(plan)
    )


def test_all_conflicting_duplicate_rows_retained(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    conflicting = tuple(
        mapping

        for mapping in plan.mappings

        if mapping.status
        == MappingStatus.CONFLICTING
    )

    assert len(conflicting) == 3

    assert {
        mapping.mapping.mapping_excel_row
        for mapping in conflicting
    } == {
        5, 9, 10
    }


def test_many_to_one_mapping_blocks_comparison(sample):

    mapping_data = append_mapping(
        sample,
        "remarks",
        "Item Amount",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert not plan.can_compare

    assert any(
        mapping.status == MappingStatus.CONFLICTING
        for mapping in plan.mappings
    )


def test_conflicting_mapping_rules_not_authorized(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    with pytest.raises(ColumnMappingError):

        get_authorized_field_rules(
            plan
        )


def test_conflicting_mapping_plan_cannot_be_authorized(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            mapping_data,
            sample.sheet_config,
        )


def test_conflicting_mapping_row_coverage_preserved(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    assert verify_mapping_row_coverage(
        mapping_data,
        plan,
    ) is None


# ==========================================================
# 12. DYNAMIC IDENTITY COLUMN VALIDATION
# ==========================================================

def test_primary_and_secondary_identity_pairs(sample):

    identities = get_identity_column_pairs(
        sample.sheet_config
    )

    assert identities == (
        (
            "Primary comparison key",
            ColumnPair(1, 1),
        ),
        (
            "Secondary item key",
            ColumnPair(2, 2),
        ),
    )


def test_optional_secondary_identity(sample):

    config = replace(
        sample.sheet_config,
        item_key=None,
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert plan.can_compare

    assert len(
        get_identity_column_pairs(config)
    ) == 1


def test_additional_identity_column_supported(sample):

    config = replace(
        sample.sheet_config,
        line_identity_columns=(
            ColumnPair(8, 8),
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert plan.can_compare

    assert len(
        get_identity_column_pairs(config)
    ) == 3


@pytest.mark.parametrize(
    "old_position,new_position,expected_code",
    [
        (
            100,
            1,
            "MISSING_OLD_IDENTITY_COLUMN",
        ),
        (
            1,
            100,
            "MISSING_NEW_IDENTITY_COLUMN",
        ),
        (
            100,
            100,
            "MISSING_OLD_IDENTITY_COLUMN",
        ),
    ],
)
def test_unavailable_primary_identity_rejected(
    sample,
    old_position,
    new_position,
    expected_code,
):

    config = replace(
        sample.sheet_config,
        primary_key=ColumnPair(
            old_position,
            new_position,
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert expected_code in get_finding_codes(plan)


def test_unavailable_secondary_identity_rejected(sample):

    config = replace(
        sample.sheet_config,
        item_key=ColumnPair(100, 100),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    codes = get_finding_codes(plan)

    assert "MISSING_OLD_IDENTITY_COLUMN" in codes

    assert "MISSING_NEW_IDENTITY_COLUMN" in codes


def test_unavailable_additional_identity_rejected(sample):

    config = replace(
        sample.sheet_config,
        line_identity_columns=(
            ColumnPair(100, 100),
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare


def test_identity_conflicting_with_mapped_columns_rejected(sample):

    config = replace(
        sample.sheet_config,
        primary_key=ColumnPair(1, 8),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "IDENTITY_MAPPING_CONFLICT"
        in get_finding_codes(plan)
    )


def test_identity_default_comparison_type_exact(sample):

    mapping = get_mapping_by_pair(
        sample.sheet_plan,
        1,
        1,
    )

    assert (
        mapping.rule.comparison_type
        == ValueComparisonType.EXACT
    )


def test_numeric_identity_type_inherited(sample):

    config = replace(
        sample.sheet_config,
        primary_key=ColumnPair(
            1,
            1,
            ValueComparisonType.NUMERIC,
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert plan.can_compare

    mapping = get_mapping_by_pair(
        plan,
        1,
        1,
    )

    assert (
        mapping.rule.comparison_type
        == ValueComparisonType.NUMERIC
    )


def test_identity_comparison_type_conflict_rejected(sample):

    rule = FieldComparisonRule(
        ColumnPair(
            1,
            1,
            ValueComparisonType.NUMERIC,
        )
    )

    config = replace(
        sample.sheet_config,
        field_rules=sample.rules + (rule,),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "IDENTITY_COMPARISON_TYPE_CONFLICT"
        in get_finding_codes(plan)
    )


def test_identity_numeric_tolerance_rejected(sample):

    identity = ColumnPair(
        1,
        1,
        ValueComparisonType.NUMERIC,
    )

    rule = FieldComparisonRule(
        column_pair=identity,
        numeric_tolerance=Decimal("0.01"),
    )

    config = replace(
        sample.sheet_config,
        primary_key=identity,
        field_rules=sample.rules + (rule,),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "IDENTITY_TOLERANCE_NOT_ALLOWED"
        in get_finding_codes(plan)
    )


@pytest.mark.parametrize(
    "method",
    [
        AggregationMethod.SUM,
        AggregationMethod.COUNT,
        AggregationMethod.CONSISTENT_VALUE,
    ],
)
def test_identity_aggregation_rejected(
    sample,
    method,
):

    identity = ColumnPair(
        1,
        1,
        ValueComparisonType.NUMERIC,
    )

    rule = FieldComparisonRule(
        column_pair=identity,
        aggregation_method=method,
    )

    config = replace(
        sample.sheet_config,
        primary_key=identity,
        field_rules=sample.rules + (rule,),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "IDENTITY_AGGREGATION_NOT_ALLOWED"
        in get_finding_codes(plan)
    )


# ==========================================================
# 13. FIELD COMPARISON RULE AUTHORIZATION
# ==========================================================

def test_explicit_numeric_rules_preserved(sample):

    mapping = get_mapping_by_pair(
        sample.sheet_plan,
        3,
        3,
    )

    assert mapping.rule == sample.qty_rule

    assert (
        mapping.rule.comparison_type
        == ValueComparisonType.NUMERIC
    )


def test_default_mapped_field_rule_is_exact(sample):

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    mapping = get_mapping_by_pair(
        plan,
        4,
        4,
    )

    assert (
        mapping.rule.comparison_type
        == ValueComparisonType.EXACT
    )

    assert (
        mapping.rule.numeric_tolerance
        == Decimal("0")
    )

    assert (
        mapping.rule.aggregation_method
        == AggregationMethod.NONE
    )


def test_numeric_tolerance_defaults_to_zero(sample):

    for rule in get_authorized_field_rules(
        sample.sheet_plan
    ):

        assert rule.numeric_tolerance == Decimal("0")


def test_explicit_nonidentity_tolerance_preserved(sample):

    rate_rule = replace(
        sample.rate_rule,
        numeric_tolerance=Decimal("0.01"),
    )

    config = replace(
        sample.sheet_config,
        field_rules=tuple(
            rate_rule

            if rule == sample.rate_rule

            else rule

            for rule in sample.rules
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert plan.can_compare

    rate_mapping = get_mapping_by_pair(
        plan,
        4,
        4,
    )

    assert (
        rate_mapping.rule.numeric_tolerance
        == Decimal("0.01")
    )


def test_unavailable_field_rule_column_rejected(sample):

    invalid_rule = FieldComparisonRule(
        ColumnPair(100, 100)
    )

    config = replace(
        sample.sheet_config,
        field_rules=(
            sample.rules + (invalid_rule,)
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert not plan.can_compare

    assert (
        "INVALID_FIELD_RULE_COLUMN"
        in get_finding_codes(plan)
    )


def test_no_field_rule_inference_from_header_name(sample):

    config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    for mapping in plan.mappings:

        if mapping.is_resolved:

            assert (
                mapping.rule.comparison_type
                == ValueComparisonType.EXACT
            )

            assert (
                mapping.rule.aggregation_method
                == AggregationMethod.NONE
            )


# ==========================================================
# 14. SHEET AND VOUCHER AGGREGATION AUTHORIZATION
# ==========================================================

def test_sheet_has_no_active_aggregation_rules(sample):

    rules = get_active_aggregation_rules(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.sheet_config,
        sample.sheet_plan,
    )

    assert rules == ()


def test_voucher_has_four_authorized_aggregate_rules(sample):

    rules = get_active_aggregation_rules(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.voucher_config,
        sample.voucher_plan,
    )

    assert len(rules) == 4


def test_voucher_only_configured_fields_aggregated(sample):

    rules = get_active_aggregation_rules(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.voucher_config,
        sample.voucher_plan,
    )

    assert {
        rule.column_pair.old_excel_column
        for rule in rules
    } == {
        3, 5, 6, 7
    }


def test_rate_not_automatically_aggregated(sample):

    mapping = get_mapping_by_pair(
        sample.voucher_plan,
        4,
        4,
    )

    assert (
        mapping.rule.aggregation_method
        == AggregationMethod.NONE
    )


def test_sheet_and_voucher_share_same_mapped_fields(sample):

    assert (
        sample.sheet_plan.mappings
        == sample.voucher_plan.mappings
    )


def test_sheet_preserves_voucher_preferences(sample):

    assert sum(
        mapping.rule.aggregation_method
        != AggregationMethod.NONE

        for mapping in sample.sheet_plan.mappings

        if mapping.is_resolved
    ) == 4


def test_sheet_aggregation_disabled_finding(sample):

    assert (
        "SHEET_AGGREGATION_DISABLED"
        in get_finding_codes(sample.sheet_plan)
    )


def test_voucher_has_no_sheet_aggregation_finding(sample):

    assert (
        "SHEET_AGGREGATION_DISABLED"
        not in get_finding_codes(sample.voucher_plan)
    )


def test_voucher_without_aggregation_preferences(sample):

    config = replace(
        sample.voucher_config,
        field_rules=(),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert plan.can_compare

    assert get_active_aggregation_rules(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        config,
        plan,
    ) == ()


def test_consistent_value_aggregation_authorized(sample):

    mapping_data = append_mapping(
        sample,
        "remarks",
        "Description",
    )

    rule = FieldComparisonRule(
        column_pair=ColumnPair(8, 8),
        aggregation_method=(
            AggregationMethod.CONSISTENT_VALUE
        ),
    )

    config = replace(
        sample.voucher_config,
        field_rules=sample.rules + (rule,),
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=config,
    )

    assert plan.can_compare

    active_rules = get_active_aggregation_rules(
        sample.old_data,
        sample.new_data,
        mapping_data,
        config,
        plan,
    )

    assert rule in active_rules

    assert len(active_rules) == 5


def test_count_aggregation_authorized(sample):

    rule = FieldComparisonRule(
        column_pair=ColumnPair(4, 4),
        aggregation_method=AggregationMethod.COUNT,
    )

    config = replace(
        sample.voucher_config,
        field_rules=tuple(
            rule

            if item == sample.rate_rule

            else item

            for item in sample.rules
        ),
    )

    plan = build_plan(
        sample,
        config=config,
    )

    assert plan.can_compare

    assert rule in get_active_aggregation_rules(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        config,
        plan,
    )


def test_blocked_mapping_cannot_authorize_aggregates(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=sample.voucher_config,
    )

    with pytest.raises(ColumnMappingError):

        get_active_aggregation_rules(
            sample.old_data,
            sample.new_data,
            mapping_data,
            sample.voucher_config,
            plan,
        )


# ==========================================================
# 15. MAPPING PLAN AUTHORIZATION AND COVERAGE
# ==========================================================

def test_fresh_plan_authorization(sample):

    authorized = authorize_mapping_plan(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.sheet_config,
        plan=sample.sheet_plan,
        require_all_mappings=True,
    )

    assert authorized == sample.sheet_plan


def test_authorization_without_existing_plan(sample):

    authorized = authorize_mapping_plan(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        sample.sheet_config,
    )

    assert authorized == sample.sheet_plan


def test_tampered_mapping_findings_rejected(sample):

    tampered = replace(
        sample.sheet_plan,
        findings=(),
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.sheet_config,
            plan=tampered,
        )


def test_tampered_mapping_relationship_rejected(sample):

    tampered = replace(
        sample.sheet_plan,
        mappings=sample.sheet_plan.mappings[:-1],
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.sheet_config,
            plan=tampered,
        )


def test_changed_configuration_invalidates_old_plan(sample):

    changed_config = replace(
        sample.sheet_config,
        field_rules=(),
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            changed_config,
            plan=sample.sheet_plan,
        )


def test_changed_mapping_input_invalidates_old_plan(sample):

    changed_mapping_data = replace(
        sample.mapping_data,
        mappings=sample.mapping_data.mappings[:-1],
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            changed_mapping_data,
            sample.sheet_config,
            plan=sample.sheet_plan,
        )


def test_changed_workbook_header_invalidates_old_plan(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[3] = ColumnDefinition(
        "changed_rate",
        4,
    )

    changed_workbook = replace(
        sample.old_data,
        columns=tuple(columns),
    )

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            changed_workbook,
            sample.new_data,
            sample.mapping_data,
            sample.sheet_config,
            plan=sample.sheet_plan,
        )


def test_stale_sheet_plan_rejected_in_voucher_mode(sample):

    with pytest.raises(ColumnMappingError):

        get_active_aggregation_rules(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.voucher_config,
            sample.sheet_plan,
        )


def test_missing_mapping_row_coverage_rejected(sample):

    tampered = replace(
        sample.sheet_plan,
        mappings=sample.sheet_plan.mappings[:-1],
    )

    with pytest.raises(ColumnMappingError):

        verify_mapping_row_coverage(
            sample.mapping_data,
            tampered,
        )


def test_missing_duplicate_finding_rejected(sample):

    findings = tuple(
        finding

        for finding in sample.sheet_plan.findings

        if finding.code
        != "DUPLICATE_MAPPING_ENTRY"
    )

    tampered = replace(
        sample.sheet_plan,
        findings=findings,
    )

    with pytest.raises(ColumnMappingError):

        verify_mapping_row_coverage(
            sample.mapping_data,
            tampered,
        )


def test_duplicate_mapping_row_accounting_rejected(sample):

    finding = next(
        finding

        for finding in sample.sheet_plan.findings

        if finding.code == "DUPLICATE_MAPPING_ENTRY"
    )

    tampered = replace(
        sample.sheet_plan,
        findings=(
            sample.sheet_plan.findings
            + (finding,)
        ),
    )

    with pytest.raises(ColumnMappingError):

        verify_mapping_row_coverage(
            sample.mapping_data,
            tampered,
        )


def test_invalid_strict_authorization_flag_rejected(sample):

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.sheet_config,
            require_all_mappings="True",
        )


def test_invalid_existing_plan_type_rejected(sample):

    with pytest.raises(ColumnMappingError):

        authorize_mapping_plan(
            sample.old_data,
            sample.new_data,
            sample.mapping_data,
            sample.sheet_config,
            plan="invalid",
        )


# ==========================================================
# 16. INVALID INPUT MODEL TESTS
# ==========================================================

def test_incorrect_workbook_roles_rejected(sample):

    with pytest.raises(ColumnMappingError):

        build_column_mapping_plan(
            sample.new_data,
            sample.old_data,
            sample.mapping_data,
            sample.sheet_config,
        )


@pytest.mark.parametrize(
    "argument",
    [
        "old_data",
        "new_data",
        "mapping_data",
        "config",
    ],
)
def test_invalid_input_model_rejected(
    sample,
    argument,
):

    with pytest.raises(ColumnMappingError):

        build_plan(
            sample,
            **{argument: None},
        )


@pytest.mark.parametrize(
    "function",
    [
        get_authorized_field_rules,
        get_mapping_plan_summary,
        get_mapping_findings_preview,
    ],
)
def test_invalid_mapping_plan_rejected(function):

    with pytest.raises(ColumnMappingError):

        function(None)


def test_invalid_comparison_column_options_input():

    with pytest.raises(ColumnMappingError):

        get_comparison_column_options(
            None
        )


# ==========================================================
# 17. MAPPING SUMMARY TESTS
# ==========================================================

def test_mapping_summary_counts(sample):

    summary = get_mapping_plan_summary(
        sample.sheet_plan
    )

    assert summary["column_mapper_version"] == "1.0.0"

    assert summary["original_mapping_entries"] == 8

    assert summary["unique_mapping_entries"] == 7

    assert summary["resolved_mappings"] == 7

    assert summary["unresolved_mappings"] == 0

    assert summary["duplicate_mapping_entries"] == 1

    assert summary["validation_errors"] == 0

    assert summary["validation_warnings"] == 0

    assert summary["can_compare"]

    assert summary["all_mappings_resolved"]


def test_mapping_summary_status_counts(sample):

    summary = get_mapping_plan_summary(
        sample.sheet_plan
    )

    assert (
        summary["status_counts"]["Resolved"]
        == 7
    )

    assert sum(
        summary["status_counts"].values()
    ) == 7


def test_missing_column_summary(sample):

    mapping_data = append_mapping(
        sample,
        "remarks",
        "Unavailable Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    summary = get_mapping_plan_summary(
        plan
    )

    assert summary["missing_new_columns"] == 1

    assert summary["unresolved_mappings"] == 1

    assert summary["validation_warnings"] == 1

    assert not summary["all_mappings_resolved"]


def test_conflicting_mapping_summary(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    summary = get_mapping_plan_summary(
        plan
    )

    assert summary["conflicting_mappings"] == 3

    assert summary["validation_errors"] > 0

    assert not summary["can_compare"]


# ==========================================================
# 18. MAPPING PREVIEW TESTS
# ==========================================================

def test_mapping_preview_contains_all_resolved_fields(sample):

    preview = get_mapping_plan_preview(
        sample.sheet_plan,
        sample.sheet_config,
    )

    assert len(preview) == 7


def test_mapping_preview_preserves_header_names(sample):

    preview = get_mapping_plan_preview(
        sample.sheet_plan,
        sample.sheet_config,
    )

    first = preview[0]

    assert first["Old Column Reference"] == "po_no"

    assert (
        first["New Column Reference"]
        == "Purchase Order ID"
    )

    assert first["Resolved Old Header"] == "po_no"

    assert (
        first["Resolved New Header"]
        == "Purchase Order ID"
    )


def test_mapping_preview_preserves_physical_positions(sample):

    preview = get_mapping_plan_preview(
        sample.sheet_plan,
        sample.sheet_config,
    )

    rate = next(
        row

        for row in preview

        if row["Old Column Reference"] == "rate"
    )

    assert rate["Old Excel Column"] == 4

    assert rate["New Excel Column"] == 4


def test_sheet_preview_disables_all_aggregates(sample):

    preview = get_mapping_plan_preview(
        sample.sheet_plan,
        sample.sheet_config,
    )

    assert all(
        row["Active Aggregation"] == "None"
        for row in preview
    )


def test_voucher_preview_displays_active_aggregates(sample):

    preview = get_mapping_plan_preview(
        sample.voucher_plan,
        sample.voucher_config,
    )

    assert sum(
        row["Active Aggregation"] == "Sum"
        for row in preview
    ) == 4


def test_sheet_preview_retains_configured_aggregates(sample):

    preview = get_mapping_plan_preview(
        sample.sheet_plan,
        sample.sheet_config,
    )

    assert sum(
        row["Configured Aggregation"] == "Sum"
        for row in preview
    ) == 4


def test_mapping_preview_contains_unresolved_fields(sample):

    mapping_data = append_mapping(
        sample,
        "delivery_date",
        "Delivery Date",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
    )

    preview = get_mapping_plan_preview(
        plan,
        sample.sheet_config,
    )

    row = preview[-1]

    assert (
        row["Old Column Reference"]
        == "delivery_date"
    )

    assert row["Mapping Status"] != "Resolved"

    assert row["Active Aggregation"] == "None"


def test_blocked_voucher_preview_disables_aggregation(sample):

    mapping_data = append_mapping(
        sample,
        "rate",
        "Description",
    )

    plan = build_plan(
        sample,
        mapping_data=mapping_data,
        config=sample.voucher_config,
    )

    preview = get_mapping_plan_preview(
        plan,
        sample.voucher_config,
    )

    assert all(
        row["Active Aggregation"] == "None"
        for row in preview
    )


def test_mapping_findings_preview(sample):

    preview = get_mapping_findings_preview(
        sample.sheet_plan
    )

    duplicate = next(
        row

        for row in preview

        if row["Code"] == "DUPLICATE_MAPPING_ENTRY"
    )

    assert duplicate["Severity"] == "INFO"

    assert duplicate["Mapping Row"] == 9

    assert duplicate["Old Excel Column"] == 4

    assert duplicate["New Excel Column"] == 4


# ==========================================================
# 19. UI COLUMN SELECTION OPTIONS
# ==========================================================

def test_all_original_columns_available_for_selection(sample):

    options = get_comparison_column_options(
        sample.old_data
    )

    assert len(options) == 8


def test_column_selector_contains_physical_position(sample):

    options = get_comparison_column_options(
        sample.old_data
    )

    assert options[0]["excel_column"] == 1

    assert options[0]["name"] == "po_no"

    assert (
        options[0]["label"]
        == "po_no [Column 1]"
    )


def test_duplicate_header_selector_labels_are_unique(
    sample,
    duplicate_old_headers,
):

    options = get_comparison_column_options(
        duplicate_old_headers
    )

    assert options[3]["name"] == "rate"

    assert options[7]["name"] == "rate"

    assert (
        options[3]["label"]
        != options[7]["label"]
    )


def test_blank_header_remains_selectable(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[7] = ColumnDefinition(
        "",
        8,
    )

    workbook = replace(
        sample.old_data,
        columns=tuple(columns),
    )

    options = get_comparison_column_options(
        workbook
    )

    assert options[7]["name"] == ""

    assert (
        options[7]["label"]
        == "(Blank Header) [Column 8]"
    )


def test_blank_headers_not_automatically_indexed(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[7] = ColumnDefinition(
        "",
        8,
    )

    workbook = replace(
        sample.old_data,
        columns=tuple(columns),
    )

    index = build_header_index(
        workbook,
        sample.sheet_config,
    )

    assert "" not in index


# ==========================================================
# 20. ORIGINAL DATA PROTECTION
# ==========================================================

def test_old_workbook_bytes_unchanged(sample):

    build_plan(sample)

    assert (
        calculate_fingerprint(
            sample.old_content
        )
        == sample.old_hash
    )


def test_new_workbook_bytes_unchanged(sample):

    build_plan(sample)

    assert (
        calculate_fingerprint(
            sample.new_content
        )
        == sample.new_hash
    )


def test_mapping_workbook_bytes_unchanged(sample):

    build_plan(sample)

    assert (
        calculate_fingerprint(
            sample.mapping_content
        )
        == sample.mapping_hash
    )


def test_original_old_records_unchanged(sample):

    before = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        "Data",
    )

    build_plan(sample)

    assert sample.old_data == before


def test_original_new_records_unchanged(sample):

    before = read_new_workbook(
        sample.new_content,
        "new.xlsx",
        "Data",
    )

    build_plan(sample)

    assert sample.new_data == before


def test_original_mapping_records_unchanged(sample):

    before = read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        "Data",
    )

    build_plan(sample)

    assert sample.mapping_data == before


def test_original_item_order_unchanged(sample):

    assert tuple(
        record.cells[1].value
        for record in sample.old_data.records
    ) == (
        "A", "B", "C"
    )

    assert tuple(
        record.cells[1].value
        for record in sample.new_data.records
    ) == (
        "C", "A", "B"
    )


def test_original_numeric_values_unchanged(sample):

    assert (
        sample.old_data.records[2].cells[3].value
        == 200
    )

    assert (
        sample.new_data.records[0].cells[3].value
        == 220
    )


def test_original_leading_zero_identifiers_unchanged(sample):

    assert (
        sample.old_data.records[0].cells[0].value
        == "00110"
    )

    assert (
        sample.new_data.records[0].cells[0].value
        == "00110"
    )


def test_mapping_process_does_not_create_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        tmp_path.rglob("*")
    )

    sheet_plan = build_plan(
        sample
    )

    voucher_plan = build_plan(
        sample,
        config=sample.voucher_config,
    )

    get_mapping_plan_summary(
        sheet_plan
    )

    get_mapping_plan_preview(
        voucher_plan,
        sample.voucher_config,
    )

    after = set(
        tmp_path.rglob("*")
    )

    assert before == after


def test_repeated_mapping_is_deterministic(sample):

    first = build_plan(
        sample
    )

    second = build_plan(
        sample
    )

    assert first == second
