
"""
Permanent automated tests for Data Comparison models.

Model version: 1.0.0

These tests verify structural validation, original
record preservation, comparison configuration,
result consistency and integrity model behavior.

All test data is synthetic and processed in memory.
"""

from dataclasses import FrozenInstanceError, replace
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from types import SimpleNamespace

import pytest

from core.data_comparison.models import (
    MODEL_VERSION,
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    ModelValidationError,
    ComparisonMode,
    WorkbookRole,
    CellKind,
    ValueComparisonType,
    AggregationMethod,
    MappingStatus,
    FieldStatus,
    MatchStatus,
    MatchMethod,
    ValidationSeverity,
    ComparisonStatus,
    WorkbookReference,
    ColumnDefinition,
    CellData,
    SourceRecord,
    WorkbookData,
    ColumnMapping,
    MappingData,
    ColumnPair,
    FieldComparisonRule,
    ComparisonConfig,
    ValidationFinding,
    ResolvedColumnMapping,
    ColumnMappingPlan,
    GroupedRecord,
    TransactionGroup,
    GroupingResult,
    FieldDifference,
    RecordMatch,
    AggregateResult,
    TransactionComparison,
    IntegrityCheck,
    IntegrityReport,
    ComparisonResult,
)


# ==========================================================
# 1. SYNTHETIC TEST HELPERS
# ==========================================================

def make_record(row, values):

    return SourceRecord(
        excel_row=row,
        cells=tuple(
            CellData(value)
            for value in values
        ),
    )


def make_field_comparisons(
    old_record,
    new_record,
    old_columns,
    new_columns,
):

    fields = []

    for position in (3, 4, 5):

        old_cell = old_record.record.cells[
            position - 1
        ]

        new_cell = new_record.record.cells[
            position - 1
        ]

        difference = (
            Decimal(str(new_cell.value))
            - Decimal(str(old_cell.value))
        )

        fields.append(
            FieldDifference(
                old_column=old_columns[position - 1],
                new_column=new_columns[position - 1],
                old_cell=old_cell,
                new_cell=new_cell,
                status=(
                    FieldStatus.MATCHED
                    if difference == 0
                    else FieldStatus.MISMATCHED
                ),
                numeric_difference=difference,
            )
        )

    return tuple(fields)


def make_integrity_report(passed=True):

    # Synthetic integrity approval for model testing.
    # This is not an independent validator execution.

    return IntegrityReport(
        checks=(
            IntegrityCheck(
                code="TEST_RECORD_COVERAGE",
                description="Synthetic record coverage",
                passed=passed,
            ),
            IntegrityCheck(
                code="TEST_FIELD_COMPARISON",
                description="Synthetic field comparison",
                passed=passed,
            ),
        ),
        verification_completed=True,
    )


# ==========================================================
# 2. SHARED SYNTHETIC FIXTURE
# ==========================================================

@pytest.fixture
def sample():

    old_ref = WorkbookReference(
        filename="old.xlsx",
        sheet_name="Purchase Orders",
        role=WorkbookRole.OLD,
        fingerprint="a" * 64,
    )

    new_ref = WorkbookReference(
        filename="new.xlsx",
        sheet_name="ERPNext",
        role=WorkbookRole.NEW,
        fingerprint="b" * 64,
    )

    mapping_ref = WorkbookReference(
        filename="mapping.xlsx",
        sheet_name="Mapping",
        role=WorkbookRole.MAPPING,
        fingerprint="c" * 64,
    )

    old_columns = (
        ColumnDefinition("po_no", 1),
        ColumnDefinition("item_code", 2),
        ColumnDefinition("qty", 3),
        ColumnDefinition("rate", 4),
        ColumnDefinition("amount", 5),
        ColumnDefinition("remarks", 6),
    )

    new_columns = (
        ColumnDefinition("Purchase Order ID", 1),
        ColumnDefinition("Item", 2),
        ColumnDefinition("Item Quantity", 3),
        ColumnDefinition("Item Rate", 4),
        ColumnDefinition("Item Amount", 5),
        ColumnDefinition("Description", 6),
    )

    old_a = make_record(
        2,
        ("110", "A", 10, 100, 1000, "Approved"),
    )

    old_b = make_record(
        3,
        ("110", "B", 20, 50, 1000, "Approved"),
    )

    old_c = make_record(
        4,
        ("110", "C", 5, 200, 1000, "Original"),
    )

    # The new workbook intentionally uses a different
    # item order and contains two changed mapped values.

    new_c = make_record(
        2,
        ("110", "C", 5, 220, 1100, "Updated"),
    )

    new_a = make_record(
        3,
        ("110", "A", 10, 100, 1000, "Approved"),
    )

    new_b = make_record(
        4,
        ("110", "B", 20, 50, 1000, "Approved"),
    )

    old_data = WorkbookData(
        old_ref,
        old_columns,
        (old_a, old_b, old_c),
    )

    new_data = WorkbookData(
        new_ref,
        new_columns,
        (new_c, new_a, new_b),
    )

    primary_key = ColumnPair(1, 1)

    item_key = ColumnPair(2, 2)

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

    rules = (
        qty_rule,
        rate_rule,
        amount_rule,
    )

    identity = (
        ("text", "110"),
    )

    sheet_config = ComparisonConfig(
        mode=ComparisonMode.SHEET,
        primary_key=primary_key,
        item_key=item_key,
        field_rules=rules,
    )

    voucher_config = replace(
        sheet_config,
        mode=ComparisonMode.VOUCHER,
        selected_identity=identity,
    )

    mappings = tuple(
        ColumnMapping(
            mapping_excel_row=index + 2,
            old_column_name=old_columns[position - 1].name,
            new_column_name=new_columns[position - 1].name,
        )

        for index, position in enumerate(
            (3, 4, 5)
        )
    )

    mapping_data = MappingData(
        mapping_ref,
        mappings,
    )

    resolved = tuple(
        ResolvedColumnMapping(
            mapping=mapping,
            status=MappingStatus.RESOLVED,
            old_column=old_columns[position - 1],
            new_column=new_columns[position - 1],
            rule=rule,
        )

        for mapping, position, rule in zip(
            mappings,
            (3, 4, 5),
            rules,
            strict=True,
        )
    )

    plan = ColumnMappingPlan(resolved)

    def group(role, record):

        return GroupedRecord(
            role=role,
            record=record,
            transaction_identity=identity,
            item_identity=(
                ("text", record.cells[1].value),
            ),
        )

    oa = group(WorkbookRole.OLD, old_a)
    ob = group(WorkbookRole.OLD, old_b)
    oc = group(WorkbookRole.OLD, old_c)

    na = group(WorkbookRole.NEW, new_a)
    nb = group(WorkbookRole.NEW, new_b)
    nc = group(WorkbookRole.NEW, new_c)

    old_group = TransactionGroup(
        WorkbookRole.OLD,
        identity,
        (oa, ob, oc),
    )

    new_group = TransactionGroup(
        WorkbookRole.NEW,
        identity,
        (nc, na, nb),
    )

    def make_match(old_record, new_record):

        fields = make_field_comparisons(
            old_record,
            new_record,
            old_columns,
            new_columns,
        )

        status = (
            MatchStatus.MATCHED
            if all(
                field.is_matched
                for field in fields
            )
            else MatchStatus.MISMATCHED
        )

        return RecordMatch(
            status=status,
            method=MatchMethod.UNIQUE_ITEM_KEY,
            old_record=old_record,
            new_record=new_record,
            fields=fields,
        )

    match_a = make_match(oa, na)
    match_b = make_match(ob, nb)
    match_c = make_match(oc, nc)

    sheet_transaction = TransactionComparison(
        identity=identity,
        record_matches=(
            match_a,
            match_b,
            match_c,
        ),
    )

    qty_total = AggregateResult(
        old_column=old_columns[2],
        new_column=new_columns[2],
        method=AggregationMethod.SUM,
        old_value=Decimal("35"),
        new_value=Decimal("35"),
        difference=Decimal("0"),
        status=FieldStatus.MATCHED,
        old_contributing_records=3,
        new_contributing_records=3,
    )

    amount_total = AggregateResult(
        old_column=old_columns[4],
        new_column=new_columns[4],
        method=AggregationMethod.SUM,
        old_value=Decimal("3000"),
        new_value=Decimal("3100"),
        difference=Decimal("100"),
        status=FieldStatus.MISMATCHED,
        old_contributing_records=3,
        new_contributing_records=3,
    )

    voucher_transaction = replace(
        sheet_transaction,
        aggregates=(
            qty_total,
            amount_total,
        ),
    )

    sheet_result = ComparisonResult(
        old_reference=old_ref,
        new_reference=new_ref,
        mapping_reference=mapping_ref,
        config=sheet_config,
        mapping_plan=plan,
        transactions=(sheet_transaction,),
    )

    voucher_result = replace(
        sheet_result,
        config=voucher_config,
        transactions=(voucher_transaction,),
    )

    return SimpleNamespace(
        old_ref=old_ref,
        new_ref=new_ref,
        mapping_ref=mapping_ref,
        old_columns=old_columns,
        new_columns=new_columns,
        old_data=old_data,
        new_data=new_data,
        old_a=old_a,
        old_b=old_b,
        old_c=old_c,
        new_a=new_a,
        new_b=new_b,
        new_c=new_c,
        primary_key=primary_key,
        item_key=item_key,
        rules=rules,
        identity=identity,
        sheet_config=sheet_config,
        voucher_config=voucher_config,
        mapping_data=mapping_data,
        resolved=resolved,
        plan=plan,
        oa=oa,
        ob=ob,
        oc=oc,
        na=na,
        nb=nb,
        nc=nc,
        old_group=old_group,
        new_group=new_group,
        match_a=match_a,
        match_b=match_b,
        match_c=match_c,
        sheet_transaction=sheet_transaction,
        voucher_transaction=voucher_transaction,
        qty_total=qty_total,
        amount_total=amount_total,
        sheet_result=sheet_result,
        voucher_result=voucher_result,
    )


# ==========================================================
# 3. MODULE AND WORKBOOK REFERENCE TESTS
# ==========================================================

def test_model_version():

    assert MODEL_VERSION == "1.0.0"


def test_comparison_modes():

    assert tuple(
        mode.value
        for mode in ComparisonMode
    ) == (
        "Sheet Comparison",
        "Voucher Comparison",
    )


def test_workbook_roles(sample):

    assert sample.old_ref.role == WorkbookRole.OLD

    assert sample.new_ref.role == WorkbookRole.NEW

    assert sample.mapping_ref.role == WorkbookRole.MAPPING


@pytest.mark.parametrize(
    "changes",
    [
        {"filename": ""},
        {"sheet_name": ""},
        {"role": "Old"},
        {"header_row": 0},
        {"header_row": EXCEL_MAX_ROWS + 1},
        {"header_row": True},
        {"data_start_row": 1},
        {"data_start_row": EXCEL_MAX_ROWS + 1},
        {"fingerprint": "invalid"},
        {"fingerprint": "z" * 64},
    ],
)
def test_invalid_workbook_reference(sample, changes):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_ref,
            **changes,
        )


def test_custom_header_and_data_start(sample):

    reference = replace(
        sample.old_ref,
        header_row=3,
        data_start_row=5,
    )

    assert reference.header_row == 3

    assert reference.data_start_row == 5


# ==========================================================
# 4. COLUMN DEFINITION TESTS
# ==========================================================

def test_column_definition():

    column = ColumnDefinition(
        "Item Code",
        5,
        "@",
    )

    assert column.name == "Item Code"

    assert column.excel_column == 5

    assert column.number_format == "@"

    assert column.has_header


def test_blank_header_preserved():

    column = ColumnDefinition("", 2)

    assert column.name == ""

    assert not column.has_header


@pytest.mark.parametrize(
    "position",
    [
        0,
        -1,
        EXCEL_MAX_COLUMNS + 1,
        True,
        1.5,
    ],
)
def test_invalid_column_position(position):

    with pytest.raises(ModelValidationError):

        ColumnDefinition(
            "Item",
            position,
        )


# ==========================================================
# 5. CELL VALUE PRESERVATION TESTS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        "000110",
        "001",
        "110",
        "",
        "  Original text  ",
        "=Literal text",
        0,
        -500,
        125.75,
        12345678901234567890123456789,
        Decimal("1250.12345678901234567890123456789"),
        True,
        False,
        date(2026, 1, 1),
        datetime(2026, 1, 1, 8, 30),
        time(8, 30),
        timedelta(hours=5),
        None,
    ],
)
def test_original_cell_value_preserved(value):

    cell = CellData(value)

    assert type(cell.value) is type(value)

    assert cell.value == value

    if isinstance(value, Decimal):

        assert (
            cell.value.as_tuple()
            == value.as_tuple()
        )


def test_leading_zero_identifier_not_numeric():

    cell = CellData("000110")

    assert cell.value == "000110"

    assert not cell.is_numeric


def test_blank_and_zero_are_distinct():

    assert CellData().is_blank

    assert not CellData(0).is_blank

    assert CellData() != CellData(0)


def test_empty_text_is_not_blank():

    assert not CellData("").is_blank


def test_boolean_not_numeric():

    assert not CellData(True).is_numeric

    assert not CellData(False).is_numeric


@pytest.mark.parametrize(
    "value",
    [
        100,
        -500,
        0.25,
        Decimal("0.000000000000001"),
    ],
)
def test_finite_numeric_values(value):

    cell = CellData(value)

    assert cell.is_numeric

    assert cell.is_finite_numeric


@pytest.mark.parametrize(
    "value",
    [
        float("inf"),
        float("-inf"),
        float("nan"),
        Decimal("Infinity"),
        Decimal("NaN"),
    ],
)
def test_nonfinite_values_retained_for_diagnosis(value):

    cell = CellData(value)

    assert cell.is_numeric

    assert not cell.is_finite_numeric


def test_formula_cell_preserved():

    cell = CellData(
        value="=A1+B1",
        kind=CellKind.FORMULA,
        formula_cached_value=Decimal("125.50"),
    )

    assert cell.is_protected

    assert cell.value == "=A1+B1"

    assert (
        cell.formula_cached_value
        == Decimal("125.50")
    )


def test_excel_error_preserved():

    cell = CellData(
        "#N/A",
        CellKind.ERROR,
    )

    assert cell.is_protected

    assert cell.value == "#N/A"


def test_literal_formula_text_not_protected():

    assert not CellData("=TEXT").is_protected


def test_raw_numeric_representation_preserved():

    cell = CellData(
        value=1250.1234567890123,
        raw_numeric_text="1250.12345678901234567",
    )

    assert (
        cell.raw_numeric_text
        == "1250.12345678901234567"
    )


@pytest.mark.parametrize(
    "kwargs",
    [
        {"value": [100]},
        {"value": {"amount": 100}},
        {"value": 100, "kind": CellKind.BLANK},
        {"value": None, "kind": CellKind.FORMULA},
        {"value": 100, "formula_cached_value": 50},
        {"value": "100", "raw_numeric_text": "100"},
        {"value": 100, "number_format": ""},
        {"value": 100, "kind": "Value"},
    ],
)
def test_invalid_cell_models_rejected(kwargs):

    with pytest.raises(ModelValidationError):

        CellData(**kwargs)


def test_cell_is_immutable():

    cell = CellData("001")

    with pytest.raises(FrozenInstanceError):

        cell.value = "002"


# ==========================================================
# 6. ORIGINAL RECORD AND WORKBOOK TESTS
# ==========================================================

def test_workbook_record_counts(sample):

    assert sample.old_data.row_count == 3

    assert sample.new_data.row_count == 3

    assert sample.old_data.column_count == 6

    assert sample.new_data.column_count == 6


def test_original_row_order_preserved(sample):

    assert sample.old_data.excel_rows == (2, 3, 4)

    assert tuple(
        record.cells[1].value
        for record in sample.new_data.records
    ) == (
        "C",
        "A",
        "B",
    )


def test_original_headers_preserved(sample):

    assert sample.old_data.headers == (
        "po_no",
        "item_code",
        "qty",
        "rate",
        "amount",
        "remarks",
    )


def test_physical_column_lookup(sample):

    assert (
        sample.new_data.get_column(4).name
        == "Item Rate"
    )

    assert (
        sample.old_data.get_cell(
            sample.old_c,
            6,
        ).value
        == "Original"
    )


def test_duplicate_business_records_retained(sample):

    duplicate = replace(
        sample.old_a,
        excel_row=5,
    )

    workbook = replace(
        sample.old_data,
        records=sample.old_data.records + (duplicate,),
    )

    assert workbook.row_count == 4

    assert (
        workbook.records[0].cells
        == workbook.records[3].cells
    )

    assert workbook.excel_rows == (2, 3, 4, 5)


def test_blank_record_retained(sample):

    blank = make_record(
        5,
        (None,) * 6,
    )

    workbook = replace(
        sample.old_data,
        records=sample.old_data.records + (blank,),
    )

    assert workbook.row_count == 4

    assert workbook.records[-1].is_blank


def test_duplicate_and_blank_headers_retained(sample):

    columns = (
        ColumnDefinition("Item", 1),
        ColumnDefinition("Item", 2),
        ColumnDefinition("", 3),
    )

    workbook = WorkbookData(
        reference=sample.old_ref,
        columns=columns,
        records=(
            make_record(
                2,
                ("A", "B", 100),
            ),
        ),
    )

    assert workbook.headers == (
        "Item",
        "Item",
        "",
    )

    assert workbook.column_count == 3


def test_duplicate_physical_rows_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_data,
            records=(
                sample.old_a,
                sample.old_a,
            ),
        )


def test_unordered_physical_rows_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_data,
            records=(
                sample.old_b,
                sample.old_a,
            ),
        )


def test_incorrect_record_width_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_data,
            records=(
                make_record(2, ("110",)),
            ),
        )


def test_duplicate_physical_columns_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_data,
            columns=(
                sample.old_columns[0],
                sample.old_columns[0],
            ),
            records=(),
        )


def test_mutable_record_collection_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_data,
            records=list(sample.old_data.records),
        )


def test_original_record_is_immutable(sample):

    with pytest.raises(FrozenInstanceError):

        sample.old_a.excel_row = 99


def test_missing_physical_column_rejected(sample):

    with pytest.raises(ModelValidationError):

        sample.old_data.get_column(100)


# ==========================================================
# 7. COMPARISON CONFIGURATION TESTS
# ==========================================================

def test_sheet_mode_configuration(sample):

    config = sample.sheet_config

    assert config.is_sheet_comparison

    assert not config.is_voucher_comparison

    assert not config.aggregation_enabled

    assert config.selected_identity is None


def test_voucher_mode_configuration(sample):

    config = sample.voucher_config

    assert config.is_voucher_comparison

    assert not config.is_sheet_comparison

    assert config.aggregation_enabled

    assert config.selected_identity == sample.identity


def test_switch_modes_preserves_field_rules(sample):

    switched = replace(
        sample.voucher_config,
        mode=ComparisonMode.SHEET,
        selected_identity=None,
    )

    assert switched.field_rules == sample.rules

    assert not switched.aggregation_enabled


def test_dynamic_comparison_column_pair():

    pair = ColumnPair(2, 8)

    assert pair.old_excel_column == 2

    assert pair.new_excel_column == 8

    assert (
        pair.comparison_type
        == ValueComparisonType.EXACT
    )


def test_additional_line_identity_columns(sample):

    config = replace(
        sample.sheet_config,
        line_identity_columns=(
            ColumnPair(6, 6),
        ),
    )

    assert len(config.line_identity_columns) == 1


def test_parent_inheritance_defaults_disabled(sample):

    assert not sample.sheet_config.inherit_old_parent_id

    assert not sample.sheet_config.inherit_new_parent_id


def test_independent_parent_inheritance(sample):

    config = replace(
        sample.sheet_config,
        inherit_old_parent_id=True,
        inherit_new_parent_id=False,
    )

    assert config.inherit_old_parent_id

    assert not config.inherit_new_parent_id


def test_voucher_requires_selected_identity(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.voucher_config,
            selected_identity=None,
        )


def test_sheet_rejects_selected_identity(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_config,
            selected_identity=sample.identity,
        )


@pytest.mark.parametrize(
    "identity",
    [
        (),
        (("text", "110"), ("text", "A")),
        ("110",),
    ],
)
def test_invalid_selected_identity(sample, identity):

    with pytest.raises(ModelValidationError):

        replace(
            sample.voucher_config,
            selected_identity=identity,
        )


def test_repeated_identity_column_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_config,
            item_key=sample.primary_key,
        )


def test_duplicate_field_rules_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_config,
            field_rules=(
                sample.rules[0],
                sample.rules[0],
            ),
        )


def test_same_mapping_reference_column_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_config,
            mapping_old_column=1,
            mapping_new_column=1,
        )


def test_numeric_tolerance_defaults_to_zero(sample):

    assert all(
        rule.numeric_tolerance == Decimal("0")
        for rule in sample.rules
    )


@pytest.mark.parametrize(
    "tolerance",
    [
        Decimal("-0.01"),
        Decimal("NaN"),
        Decimal("Infinity"),
        0.01,
    ],
)
def test_invalid_numeric_tolerance(sample, tolerance):

    with pytest.raises(ModelValidationError):

        replace(
            sample.rules[1],
            numeric_tolerance=tolerance,
        )


def test_positive_numeric_tolerance_supported(sample):

    rule = replace(
        sample.rules[1],
        numeric_tolerance=Decimal("0.01"),
    )

    assert rule.numeric_tolerance == Decimal("0.01")


def test_text_sum_aggregation_rejected():

    with pytest.raises(ModelValidationError):

        FieldComparisonRule(
            column_pair=ColumnPair(2, 2),
            aggregation_method=AggregationMethod.SUM,
        )


def test_text_numeric_tolerance_rejected():

    with pytest.raises(ModelValidationError):

        FieldComparisonRule(
            column_pair=ColumnPair(2, 2),
            numeric_tolerance=Decimal("0.01"),
        )


# ==========================================================
# 8. COLUMN MAPPING MODEL TESTS
# ==========================================================

def test_mapping_data_preserved(sample):

    assert sample.mapping_data.mapping_count == 3

    assert (
        sample.mapping_data.mappings[0].old_column_name
        == "qty"
    )

    assert (
        sample.mapping_data.mappings[0].new_column_name
        == "Item Quantity"
    )


def test_resolved_mapping_plan(sample):

    assert sample.plan.total_mappings == 3

    assert sample.plan.resolved_count == 3

    assert sample.plan.unresolved_count == 0

    assert sample.plan.can_compare


def test_missing_mapping_is_retained(sample):

    missing = ResolvedColumnMapping(
        mapping=ColumnMapping(
            5,
            "tax",
            "Tax Amount",
        ),
        status=MappingStatus.MISSING_NEW_COLUMN,
    )

    plan = ColumnMappingPlan(
        sample.resolved + (missing,),
    )

    assert plan.total_mappings == 4

    assert plan.resolved_count == 3

    assert plan.unresolved_count == 1


@pytest.mark.parametrize(
    "status",
    [
        MappingStatus.CONFLICTING,
        MappingStatus.INVALID,
        MappingStatus.AMBIGUOUS_OLD_COLUMN,
        MappingStatus.AMBIGUOUS_NEW_COLUMN,
    ],
)
def test_blocking_mapping_status(sample, status):

    invalid = ResolvedColumnMapping(
        mapping=ColumnMapping(
            5,
            "tax",
            "Tax Amount",
        ),
        status=status,
    )

    plan = ColumnMappingPlan(
        sample.resolved + (invalid,),
    )

    assert not plan.can_compare


def test_mapping_error_blocks_comparison(sample):

    finding = ValidationFinding(
        severity=ValidationSeverity.ERROR,
        code="TEST_MAPPING_ERROR",
        message="Synthetic mapping error",
    )

    plan = replace(
        sample.plan,
        findings=(finding,),
    )

    assert plan.error_count == 1

    assert not plan.can_compare


def test_empty_mapping_plan_blocks_comparison():

    assert not ColumnMappingPlan(()).can_compare


def test_resolved_mapping_requires_both_columns(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.resolved[0],
            new_column=None,
        )


def test_resolved_mapping_rule_must_match_columns(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.resolved[0],
            rule=sample.rules[1],
        )


def test_duplicate_resolved_mapping_rejected(sample):

    with pytest.raises(ModelValidationError):

        ColumnMappingPlan(
            (
                sample.resolved[0],
                sample.resolved[0],
            ),
        )


def test_wrong_mapping_workbook_role_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.mapping_data,
            reference=sample.old_ref,
        )


# ==========================================================
# 9. TRANSACTION GROUPING MODEL TESTS
# ==========================================================

def test_transaction_group_counts(sample):

    assert sample.old_group.row_count == 3

    assert sample.new_group.row_count == 3

    assert sample.old_group.identity == sample.identity


def test_parent_inheritance_preserves_original_blank(sample):

    child = make_record(
        5,
        (None, "D", 1, 50, 50, "Child"),
    )

    grouped = GroupedRecord(
        role=WorkbookRole.OLD,
        record=child,
        transaction_identity=sample.identity,
        item_identity=(("text", "D"),),
        inherited_parent_row=2,
    )

    assert grouped.is_inherited

    assert grouped.inherited_parent_row == 2

    assert grouped.record.cells[0].is_blank


def test_unassigned_record_preserved(sample):

    record = make_record(
        5,
        (None, "D", 1, 50, 50, "Unassigned"),
    )

    unassigned = GroupedRecord(
        role=WorkbookRole.OLD,
        record=record,
        transaction_identity=None,
    )

    grouping = GroupingResult(
        reference=sample.old_ref,
        groups=(sample.old_group,),
        unassigned_records=(unassigned,),
    )

    assert grouping.total_records == 4

    assert grouping.unique_transactions == 1

    assert len(grouping.unassigned_records) == 1


def test_duplicate_group_rows_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_group,
            records=(sample.oa, sample.oa),
        )


def test_duplicate_transaction_groups_rejected(sample):

    with pytest.raises(ModelValidationError):

        GroupingResult(
            reference=sample.old_ref,
            groups=(
                sample.old_group,
                sample.old_group,
            ),
        )


def test_incorrect_group_role_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.old_group,
            role=WorkbookRole.NEW,
        )


def test_invalid_parent_relationship_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.oc,
            inherited_parent_row=sample.oc.excel_row,
        )


# ==========================================================
# 10. FIELD AND RECORD MATCH TESTS
# ==========================================================

def test_reordered_items_can_be_represented_as_matches(sample):

    assert sample.match_a.old_excel_row == 2

    assert sample.match_a.new_excel_row == 3

    assert sample.match_b.old_excel_row == 3

    assert sample.match_b.new_excel_row == 4

    assert sample.match_a.is_matched

    assert sample.match_b.is_matched


def test_changed_fields_retained(sample):

    match = sample.match_c

    assert match.status == MatchStatus.MISMATCHED

    assert match.difference_count == 2

    assert tuple(
        field.old_column.name
        for field in match.differing_fields
    ) == (
        "rate",
        "amount",
    )


def test_exact_numeric_differences_retained(sample):

    differences = {
        field.old_column.name: field.numeric_difference
        for field in sample.match_c.differing_fields
    }

    assert differences == {
        "rate": Decimal("20"),
        "amount": Decimal("100"),
    }


def test_complete_mismatched_original_rows(sample):

    match = sample.match_c

    assert match.old_original_row.column_count == 6

    assert match.new_original_row.column_count == 6

    assert (
        match.old_original_row.cells[5].value
        == "Original"
    )

    assert (
        match.new_original_row.cells[5].value
        == "Updated"
    )


def test_mismatched_record_cannot_be_marked_matched(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.match_c,
            status=MatchStatus.MATCHED,
        )


def test_different_item_identity_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.match_a,
            new_record=sample.nb,
        )


def test_different_transaction_identity_rejected(sample):

    unrelated = replace(
        sample.na,
        transaction_identity=(("text", "999"),),
    )

    with pytest.raises(ModelValidationError):

        replace(
            sample.match_a,
            new_record=unrelated,
        )


def test_different_line_identity_rejected(sample):

    unrelated = replace(
        sample.na,
        line_identity=(("text", "LINE-2"),),
    )

    with pytest.raises(ModelValidationError):

        replace(
            sample.match_a,
            new_record=unrelated,
        )


def test_matched_field_requires_zero_numeric_difference(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.match_a.fields[0],
            numeric_difference=Decimal("1"),
        )


def test_duplicate_compared_field_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.match_a,
            fields=(
                sample.match_a.fields[0],
                sample.match_a.fields[0],
            ),
        )


def test_within_tolerance_not_an_exact_match(sample):

    field = replace(
        sample.match_a.fields[0],
        status=FieldStatus.WITHIN_TOLERANCE,
    )

    match = replace(
        sample.match_a,
        fields=(
            field,
            *sample.match_a.fields[1:],
        ),
        status=MatchStatus.WITHIN_TOLERANCE,
    )

    assert not field.is_matched

    assert not match.is_matched

    assert match.difference_count == 1


def test_missing_record_retained(sample):

    missing = RecordMatch(
        status=MatchStatus.MISSING_IN_NEW,
        method=MatchMethod.NONE,
        old_record=sample.oc,
    )

    assert missing.old_original_row is sample.old_c

    assert missing.new_original_row is None


def test_extra_record_retained(sample):

    extra = RecordMatch(
        status=MatchStatus.EXTRA_IN_NEW,
        method=MatchMethod.NONE,
        new_record=sample.nc,
    )

    assert extra.old_original_row is None

    assert extra.new_original_row is sample.new_c


def test_ambiguous_record_without_guessing(sample):

    ambiguous = RecordMatch(
        status=MatchStatus.AMBIGUOUS,
        method=MatchMethod.NONE,
        old_record=sample.oc,
        details="Multiple candidates require review.",
    )

    assert ambiguous.old_original_row is sample.old_c

    assert ambiguous.new_record is None

    assert not ambiguous.is_matched


def test_missing_record_cannot_have_both_rows(sample):

    with pytest.raises(ModelValidationError):

        RecordMatch(
            status=MatchStatus.MISSING_IN_NEW,
            method=MatchMethod.NONE,
            old_record=sample.oc,
            new_record=sample.nc,
        )


def test_empty_record_match_rejected():

    with pytest.raises(ModelValidationError):

        RecordMatch(
            status=MatchStatus.MATCHED,
            method=MatchMethod.NONE,
        )


# ==========================================================
# 11. TRANSACTION AND AGGREGATE MODEL TESTS
# ==========================================================

def test_transaction_comparison_counts(sample):

    transaction = sample.sheet_transaction

    assert transaction.old_record_count == 3

    assert transaction.new_record_count == 3

    assert transaction.matched_count == 2

    assert transaction.mismatched_count == 1

    assert transaction.status == MatchStatus.MISMATCHED


def test_transaction_cannot_reuse_original_rows(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_transaction,
            record_matches=(
                sample.match_a,
                sample.match_a,
            ),
        )


def test_sheet_transaction_has_no_totals(sample):

    assert sample.sheet_transaction.aggregates == ()


def test_voucher_totals_are_decimal(sample):

    assert (
        sample.qty_total.old_value
        == Decimal("35")
    )

    assert (
        sample.qty_total.new_value
        == Decimal("35")
    )

    assert (
        sample.amount_total.difference
        == Decimal("100")
    )

    assert isinstance(
        sample.amount_total.old_value,
        Decimal,
    )


def test_float_aggregate_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.amount_total,
            old_value=3000.0,
        )


def test_aggregate_requires_valid_method(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.qty_total,
            method=AggregationMethod.NONE,
        )


def test_missing_aggregate_cannot_have_difference(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.amount_total,
            new_value=None,
        )


def test_matching_totals_do_not_hide_record_mismatch(sample):

    matching_amount = replace(
        sample.amount_total,
        new_value=Decimal("3000"),
        difference=Decimal("0"),
        status=FieldStatus.MATCHED,
    )

    transaction = replace(
        sample.voucher_transaction,
        aggregates=(
            sample.qty_total,
            matching_amount,
        ),
    )

    assert all(
        aggregate.is_matched
        for aggregate in transaction.aggregates
    )

    assert transaction.status == MatchStatus.MISMATCHED


def test_missing_transaction_status(sample):

    missing = RecordMatch(
        status=MatchStatus.MISSING_IN_NEW,
        method=MatchMethod.NONE,
        old_record=sample.oc,
    )

    transaction = TransactionComparison(
        identity=sample.identity,
        record_matches=(missing,),
    )

    assert transaction.old_record_count == 1

    assert transaction.new_record_count == 0

    assert (
        transaction.status
        == MatchStatus.MISSING_IN_NEW
    )


def test_extra_transaction_status(sample):

    extra = RecordMatch(
        status=MatchStatus.EXTRA_IN_NEW,
        method=MatchMethod.NONE,
        new_record=sample.nc,
    )

    transaction = TransactionComparison(
        identity=sample.identity,
        record_matches=(extra,),
    )

    assert transaction.old_record_count == 0

    assert transaction.new_record_count == 1

    assert (
        transaction.status
        == MatchStatus.EXTRA_IN_NEW
    )


# ==========================================================
# 12. COMPLETE COMPARISON RESULT TESTS
# ==========================================================

def test_sheet_comparison_result_counts(sample):

    result = sample.sheet_result

    assert result.total_transactions == 1

    assert result.old_accounted_records == 3

    assert result.new_accounted_records == 3

    assert result.matched_records == 2

    assert result.mismatched_records == 1

    assert result.total_field_differences == 2


def test_same_record_results_across_modes(sample):

    assert (
        sample.sheet_result.record_matches
        == sample.voucher_result.record_matches
    )

    assert (
        sample.sheet_result.matched_records
        == sample.voucher_result.matched_records
    )

    assert (
        sample.sheet_result.mismatched_records
        == sample.voucher_result.mismatched_records
    )


def test_sheet_result_rejects_aggregate_results(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_result,
            transactions=(
                sample.voucher_transaction,
            ),
        )


def test_voucher_requires_configured_aggregates(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.voucher_result,
            transactions=(
                sample.sheet_transaction,
            ),
        )


def test_voucher_rejects_unrelated_transaction(sample):

    config = replace(
        sample.voucher_config,
        selected_identity=(("text", "999"),),
    )

    with pytest.raises(ModelValidationError):

        replace(
            sample.voucher_result,
            config=config,
        )


def test_result_requires_every_mapped_field(sample):

    incomplete = replace(
        sample.match_a,
        fields=sample.match_a.fields[:1],
    )

    transaction = replace(
        sample.sheet_transaction,
        record_matches=(
            incomplete,
            sample.match_b,
            sample.match_c,
        ),
    )

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_result,
            transactions=(transaction,),
        )


def test_duplicate_transaction_result_rejected(sample):

    with pytest.raises(ModelValidationError):

        replace(
            sample.sheet_result,
            transactions=(
                sample.sheet_transaction,
                sample.sheet_transaction,
            ),
        )


def test_unverified_result_requires_review(sample):

    assert not sample.sheet_result.integrity_verified

    assert not sample.sheet_result.can_export_report

    assert (
        sample.sheet_result.status
        == ComparisonStatus.REVIEW_REQUIRED
    )


def test_unresolved_mapping_prevents_fully_matched(sample):

    missing = ResolvedColumnMapping(
        mapping=ColumnMapping(
            5,
            "tax",
            "Tax Amount",
        ),
        status=MappingStatus.MISSING_NEW_COLUMN,
    )

    partial_plan = ColumnMappingPlan(
        sample.resolved + (missing,),
    )

    result = replace(
        sample.sheet_result,
        mapping_plan=partial_plan,
        integrity_report=make_integrity_report(),
    )

    assert not result.is_fully_matched

    assert result.status == ComparisonStatus.REVIEW_REQUIRED


def test_unassigned_record_prevents_full_match(sample):

    record = make_record(
        5,
        (None, "D", 1, 50, 50, "Unassigned"),
    )

    unassigned = GroupedRecord(
        role=WorkbookRole.OLD,
        record=record,
        transaction_identity=None,
    )

    result = replace(
        sample.sheet_result,
        old_unassigned_records=(unassigned,),
        integrity_report=make_integrity_report(),
    )

    assert result.old_accounted_records == 4

    assert not result.is_fully_matched

    assert result.status == ComparisonStatus.REVIEW_REQUIRED


# ==========================================================
# 13. INTEGRITY REPORT MODEL TESTS
# ==========================================================

def test_completed_integrity_report():

    report = make_integrity_report()

    assert report.verification_completed

    assert report.total_checks == 2

    assert report.passed_checks == 2

    assert report.failed_checks == 0

    assert report.integrity_verified


def test_incomplete_integrity_report():

    report = IntegrityReport()

    assert not report.integrity_verified


def test_failed_integrity_blocks_report_export(sample):

    result = replace(
        sample.sheet_result,
        integrity_report=make_integrity_report(
            passed=False,
        ),
    )

    assert not result.integrity_verified

    assert not result.can_export_report

    assert result.status == ComparisonStatus.BLOCKED


def test_integrity_error_finding_blocks_verification():

    finding = ValidationFinding(
        severity=ValidationSeverity.ERROR,
        code="TEST_INTEGRITY_ERROR",
        message="Synthetic verification error",
    )

    report = replace(
        make_integrity_report(),
        findings=(finding,),
    )

    assert not report.integrity_verified


def test_empty_completed_integrity_report_rejected():

    with pytest.raises(ModelValidationError):

        IntegrityReport(
            verification_completed=True,
        )


def test_duplicate_integrity_check_codes_rejected():

    check = IntegrityCheck(
        code="TEST_CHECK",
        description="Synthetic check",
        passed=True,
    )

    with pytest.raises(ModelValidationError):

        IntegrityReport(
            checks=(check, check),
            verification_completed=True,
        )


def test_no_critical_checks_cannot_verify_integrity():

    report = IntegrityReport(
        checks=(
            IntegrityCheck(
                code="TEST_OPTIONAL",
                description="Optional synthetic check",
                passed=True,
                critical=False,
            ),
        ),
        verification_completed=True,
    )

    assert not report.integrity_verified


def test_verified_mismatch_is_report_eligible(sample):

    result = replace(
        sample.sheet_result,
        integrity_report=make_integrity_report(),
    )

    assert result.integrity_verified

    assert result.can_export_report

    assert not result.is_fully_matched

    assert (
        result.status
        == ComparisonStatus.DIFFERENCES_FOUND
    )


# ==========================================================
# 14. RESULT SUMMARY TESTS
# ==========================================================

def test_sheet_result_summary(sample):

    result = replace(
        sample.sheet_result,
        integrity_report=make_integrity_report(),
    )

    summary = result.summary()

    assert summary["comparison_mode"] == "Sheet Comparison"

    assert summary["comparison_status"] == "Differences Found"

    assert summary["matched_records"] == 2

    assert summary["mismatched_records"] == 1

    assert summary["total_field_differences"] == 2

    assert summary["resolved_mappings"] == 3

    assert not summary["aggregate_calculations_enabled"]

    assert summary["integrity_verified"]

    assert summary["can_export_report"]

    assert not summary["fully_matched"]


def test_voucher_result_summary(sample):

    summary = sample.voucher_result.summary()

    assert summary["comparison_mode"] == "Voucher Comparison"

    assert summary["aggregate_calculations_enabled"]

    assert summary["matched_records"] == 2

    assert summary["mismatched_records"] == 1


def test_original_workbook_values_remain_unchanged(sample):

    assert sample.old_c.cells[3].value == 200

    assert sample.new_c.cells[3].value == 220

    assert sample.old_c.cells[4].value == 1000

    assert sample.new_c.cells[4].value == 1100

    assert sample.old_c.cells[5].value == "Original"

    assert sample.new_c.cells[5].value == "Updated"
