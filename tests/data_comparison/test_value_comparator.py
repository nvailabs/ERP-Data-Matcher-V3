
"""
Permanent automated tests for the Data Comparison Value Comparator.

Value Comparator version: 1.0.0

Test coverage:
    - Exact numeric and text comparisons.
    - Explicit numeric-text comparison.
    - High-precision Decimal arithmetic.
    - Original Excel XML numeric representations.
    - Blank, Boolean and temporal values.
    - Formula and Excel error protection.
    - Leading-zero identifier preservation.
    - Composite record identities.
    - Mapping-driven field comparisons.
    - Duplicate record signatures.
    - Original workbook and record preservation.
    - Invalid inputs and numerical safety limits.

All workbook fixtures are synthetic.
No actual company ERP data is required.
"""

from dataclasses import replace
from datetime import (
    date,
    datetime,
    time,
    timedelta,
    timezone,
)
from decimal import Decimal, localcontext
from io import BytesIO
from types import SimpleNamespace
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from openpyxl import Workbook

import core.data_comparison.value_comparator as comparator

from core.data_comparison.models import (
    CellData,
    CellKind,
    ColumnPair,
    ColumnDefinition,
    ComparisonConfig,
    ComparisonMode,
    ValueComparisonType,
    FieldComparisonRule,
    FieldDifference,
    FieldStatus,
    ColumnMapping,
    ColumnMappingPlan,
    MappingStatus,
    ResolvedColumnMapping,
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

from core.data_comparison.value_comparator import (
    VALUE_COMPARATOR_VERSION,
    ValueComparisonError,
    NotComparableError,
    IdentityValueError,
    ValueComparisonOutcome,
    parse_numeric_text,
    get_decimal_value,
    exact_decimal_difference,
    canonical_decimal_text,
    get_zero_padded_identifier,
    get_exact_component,
    get_comparison_component,
    compare_numeric_cells,
    compare_cells,
    build_identity_component,
    build_record_identity,
    build_identity_from_columns,
    compare_mapped_field,
    compare_record_fields,
    build_record_signature,
    summarize_field_comparisons,
    get_field_difference_preview,
)


# ==========================================================
# 1. TEST CONSTANTS
# ==========================================================

EXACT = ValueComparisonType.EXACT

NUMERIC = ValueComparisonType.NUMERIC

TEXT = ValueComparisonType.TEXT

BOOLEAN = ValueComparisonType.BOOLEAN

DATE_TIME = ValueComparisonType.DATE_TIME

MATCHED = FieldStatus.MATCHED

MISMATCHED = FieldStatus.MISMATCHED

NOT_COMPARABLE = FieldStatus.NOT_COMPARABLE

WITHIN_TOLERANCE = FieldStatus.WITHIN_TOLERANCE

ZERO = Decimal("0")

MAIN_NS = (
    "http://schemas.openxmlformats.org/"
    "spreadsheetml/2006/main"
)

SHEET_PART = "xl/worksheets/sheet1.xml"


# ==========================================================
# 2. SYNTHETIC TEST HELPERS
# ==========================================================

def compare_values(
    old_value,
    new_value,
    comparison_type=EXACT,
    tolerance=ZERO,
    identifier=False,
):
    """Compare synthetic original values."""

    return compare_cells(
        old_cell=CellData(old_value),
        new_cell=CellData(new_value),
        comparison_type=comparison_type,
        numeric_tolerance=tolerance,
        identifier=identifier,
    )


def make_workbook(rows, sheet_name="Data"):
    """Create an Excel workbook entirely in memory."""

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


def inject_numeric_xml(
    content,
    coordinate,
    numeric_text,
):
    """
    Inject an exact numerical representation into
    a synthetic Excel worksheet.

    This tests the reader and comparator together.
    """

    destination = BytesIO()

    found = False

    with ZipFile(BytesIO(content), "r") as source:

        with ZipFile(destination, "w") as target:

            for member in source.infolist():

                payload = source.read(
                    member.filename
                )

                if member.filename == SHEET_PART:

                    root = ET.fromstring(payload)

                    cell = root.find(
                        f".//{{{MAIN_NS}}}c"
                        f"[@r='{coordinate}']"
                    )

                    assert cell is not None

                    value = cell.find(
                        f"{{{MAIN_NS}}}v"
                    )

                    assert value is not None

                    value.text = numeric_text

                    payload = ET.tostring(
                        root,
                        encoding="utf-8",
                    )

                    found = True

                target.writestr(
                    member,
                    payload,
                )

    assert found

    return destination.getvalue()


# ==========================================================
# 3. SHARED WORKBOOK INTEGRATION FIXTURE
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
                "remarks",
                "reference",
            ],
            [
                "00110",
                "A",
                10,
                100,
                1000,
                "Original A",
                "REF-1",
            ],
            [
                "00110",
                "B",
                20,
                50,
                1000,
                "Original B",
                "REF-2",
            ],
            [
                "00110",
                "C",
                5,
                200,
                1000,
                "Original C",
                "REF-3",
            ],
            [
                "00110",
                "A",
                10,
                100,
                1000,
                "Duplicate A",
                "REF-4",
            ],
        ]
    )

    # New ERP workbook has both a different
    # row order and different column positions.

    new_content = make_workbook(
        [
            [
                "Item Amount",
                "Item Rate",
                "Item Code",
                "Purchase Order ID",
                "Quantity",
                "Description",
                "Reference",
            ],
            [
                1100,
                220,
                "C",
                "00110",
                5,
                "Updated C",
                "REF-3",
            ],
            [
                1000,
                100,
                "A",
                "00110",
                10,
                "Updated A",
                "REF-1",
            ],
            [
                1000,
                50,
                "B",
                "00110",
                20,
                "Updated B",
                "REF-2",
            ],
            [
                1000,
                100,
                "A",
                "00110",
                10,
                "Updated duplicate A",
                "REF-4",
            ],
        ]
    )

    # Primary and secondary identities are
    # intentionally excluded from the mapping.

    mapping_content = make_workbook(
        [
            ["Old", "New"],
            ["qty", "Quantity"],
            ["rate", "Item Rate"],
            ["amount", "Item Amount"],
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

        item_key=ColumnPair(2, 3),

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 5, NUMERIC)
            ),
            FieldComparisonRule(
                ColumnPair(4, 2, NUMERIC)
            ),
            FieldComparisonRule(
                ColumnPair(5, 1, NUMERIC)
            ),
        ),
    )

    plan = build_column_mapping_plan(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    # These pairs are supplied manually.
    # Automatic item matching is not tested here.

    fields_a = compare_record_fields(
        old_data,
        new_data,
        old_data.records[0],
        new_data.records[1],
        plan,
        config,
    )

    fields_b = compare_record_fields(
        old_data,
        new_data,
        old_data.records[1],
        new_data.records[2],
        plan,
        config,
    )

    fields_c = compare_record_fields(
        old_data,
        new_data,
        old_data.records[2],
        new_data.records[0],
        plan,
        config,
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

        config=config,
        plan=plan,

        old_a=old_data.records[0],
        old_b=old_data.records[1],
        old_c=old_data.records[2],
        old_duplicate=old_data.records[3],

        new_c=new_data.records[0],
        new_a=new_data.records[1],
        new_b=new_data.records[2],
        new_duplicate=new_data.records[3],

        fields_a=fields_a,
        fields_b=fields_b,
        fields_c=fields_c,
    )


# ==========================================================
# 4. MODULE AND COMPARISON OUTCOME TESTS
# ==========================================================

def test_value_comparator_version():

    assert VALUE_COMPARATOR_VERSION == "1.0.0"


def test_matched_outcome():

    result = ValueComparisonOutcome(
        status=MATCHED,
        numeric_difference=ZERO,
    )

    assert result.is_matched

    assert not result.requires_review


@pytest.mark.parametrize(
    "status",
    [
        MISMATCHED,
        NOT_COMPARABLE,
        WITHIN_TOLERANCE,
    ],
)
def test_nonmatched_outcomes_require_review(status):

    result = ValueComparisonOutcome(
        status=status,
    )

    assert not result.is_matched

    assert result.requires_review


def test_matched_outcome_requires_zero_difference():

    with pytest.raises(ValueComparisonError):

        ValueComparisonOutcome(
            status=MATCHED,
            numeric_difference=Decimal("1"),
        )


@pytest.mark.parametrize(
    "difference",
    [
        1,
        1.5,
        "1",
        Decimal("NaN"),
        Decimal("Infinity"),
        Decimal("-Infinity"),
    ],
)
def test_invalid_numeric_difference_rejected(difference):

    with pytest.raises(ValueComparisonError):

        ValueComparisonOutcome(
            status=MISMATCHED,
            numeric_difference=difference,
        )


def test_invalid_outcome_status_rejected():

    with pytest.raises(ValueComparisonError):

        ValueComparisonOutcome(
            status="Matched",
        )


def test_invalid_outcome_details_rejected():

    with pytest.raises(ValueComparisonError):

        ValueComparisonOutcome(
            status=MATCHED,
            details=100,
        )


# ==========================================================
# 5. EXACT NUMERICAL COMPARISONS
# ==========================================================

@pytest.mark.parametrize(
    "old_value,new_value",
    [
        (100, 100),
        (100, 100.0),
        (100.0, 100),
        (Decimal("100.00"), 100),
        (Decimal("100.000"), Decimal("100.00")),
        (Decimal("1E+3"), 1000),
        (1000, Decimal("1E+3")),
        (-100, -100.0),
        (Decimal("-125.75"), -125.75),
        (0, 0.0),
        (Decimal("-0"), Decimal("0")),
        (Decimal("0.000"), 0),
        (0.1, Decimal("0.1")),
        (0.25, Decimal("0.2500")),
        (
            123456789012345678901234567890,
            Decimal("123456789012345678901234567890"),
        ),
    ],
)
def test_equal_numeric_values_match(
    old_value,
    new_value,
):

    result = compare_values(
        old_value,
        new_value,
    )

    assert result.status == MATCHED

    assert result.numeric_difference == ZERO


@pytest.mark.parametrize(
    "old_value,new_value,expected_difference",
    [
        (100, 101, "1"),
        (101, 100, "-1"),
        (-100, 100, "200"),
        (100, -100, "-200"),
        (0, 1, "1"),
        (1, 0, "-1"),
        (Decimal("100.01"), 100, "-0.01"),
        (Decimal("100"), Decimal("100.001"), "0.001"),
        (Decimal("0.1"), Decimal("0.2"), "0.1"),
        (
            Decimal("0.000000000000001"),
            Decimal("0.000000000000002"),
            "0.000000000000001",
        ),
        (
            123456789012345678901234567890,
            123456789012345678901234567891,
            "1",
        ),
    ],
)
def test_numeric_mismatches_preserve_exact_difference(
    old_value,
    new_value,
    expected_difference,
):

    result = compare_values(
        old_value,
        new_value,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference == Decimal(
        expected_difference
    )


def test_float_representation_not_binary_decimal_expansion():

    result = get_decimal_value(
        CellData(0.1)
    )

    assert result == Decimal("0.1")


def test_floating_point_difference_not_silently_rounded():

    result = compare_values(
        0.1 + 0.2,
        0.3,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference == Decimal(
        "-0.00000000000000004"
    )


# ==========================================================
# 6. EXACT TEXT COMPARISON
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        "ITEM-A",
        "00110",
        "",
        " ",
        "  Original text  ",
        "Item  A",
        "Nael",
        "ABC|DEF",
        "=LITERAL",
        "100.00",
        "مواد البناء",
        "مرحبا",
    ],
)
def test_identical_original_text_matches(value):

    result = compare_values(
        value,
        value,
    )

    assert result.status == MATCHED


@pytest.mark.parametrize(
    "old_value,new_value",
    [
        ("ABC", "abc"),
        ("ABC", "ABC "),
        ("ABC", " ABC"),
        ("Item  A", "Item A"),
        ("00110", "110"),
        ("0001", "1"),
        ("100.00", "100"),
        ("0", "00"),
        ("", " "),
        ("ABC", "ABD"),
        ("A\nB", "A B"),
        ("\tA", "A"),
        ("\u00e9", "e\u0301"),
    ],
)
def test_original_text_differences_preserved(
    old_value,
    new_value,
):

    result = compare_values(
        old_value,
        new_value,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference is None


def test_explicit_text_comparison():

    assert compare_values(
        "ITEM-A",
        "ITEM-A",
        TEXT,
    ).status == MATCHED


def test_explicit_text_comparison_remains_case_sensitive():

    assert compare_values(
        "ITEM-A",
        "item-a",
        TEXT,
    ).status == MISMATCHED


@pytest.mark.parametrize(
    "value",
    [
        100,
        100.0,
        Decimal("100"),
        True,
        date(2026, 1, 1),
    ],
)
def test_explicit_text_policy_does_not_convert_values(value):

    result = compare_values(
        "100",
        value,
        TEXT,
    )

    assert result.status == NOT_COMPARABLE


# ==========================================================
# 7. MIXED DATA TYPE COMPARISONS
# ==========================================================

@pytest.mark.parametrize(
    "old_value,new_value",
    [
        ("100", 100),
        (100, "100"),
        ("100.00", Decimal("100")),
        ("00110", 110),
        ("0", 0),
        (True, 1),
        (False, 0),
        (True, "True"),
        (False, "false"),
        ("2026-01-01", date(2026, 1, 1)),
        (date(2026, 1, 1), 46023),
    ],
)
def test_exact_comparison_preserves_data_type_distinction(
    old_value,
    new_value,
):

    result = compare_values(
        old_value,
        new_value,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference is None


# ==========================================================
# 8. BLANK VALUE COMPARISONS
# ==========================================================

@pytest.mark.parametrize(
    "comparison_type",
    [
        EXACT,
        NUMERIC,
        TEXT,
        BOOLEAN,
        DATE_TIME,
    ],
)
def test_two_blank_cells_match(comparison_type):

    result = compare_values(
        None,
        None,
        comparison_type,
    )

    assert result.status == MATCHED

    assert result.numeric_difference is None


@pytest.mark.parametrize(
    "value",
    [
        0,
        0.0,
        Decimal("0"),
        "",
        " ",
        "0",
        False,
        True,
        "ITEM-A",
        date(2026, 1, 1),
    ],
)
def test_blank_is_distinct_from_nonblank_value(value):

    assert compare_values(
        None,
        value,
    ).status == MISMATCHED

    assert compare_values(
        value,
        None,
    ).status == MISMATCHED


def test_numeric_blank_does_not_equal_zero():

    assert compare_values(
        None,
        "0",
        NUMERIC,
    ).status == MISMATCHED


def test_blank_and_invalid_numeric_text_require_review():

    assert compare_values(
        None,
        "ABC",
        NUMERIC,
    ).status == NOT_COMPARABLE


def test_blank_and_empty_text_remain_distinct():

    assert CellData().is_blank

    assert not CellData("").is_blank

    assert compare_values(
        None,
        "",
    ).status == MISMATCHED


# ==========================================================
# 9. EXPLICIT NUMERIC TEXT COMPARISONS
# ==========================================================

@pytest.mark.parametrize(
    "old_value,new_value",
    [
        ("100", 100),
        (100, "100"),
        ("100.00", Decimal("100")),
        ("00110", "110"),
        ("1E+3", 1000),
        ("1e3", 1000),
        ("+100", 100),
        ("-125.75", Decimal("-125.75")),
        (".25", Decimal("0.25")),
        ("-.25", Decimal("-0.25")),
        ("100.", 100),
        ("000.000", 0),
        ("-0", Decimal("0")),
        ("0.0001", Decimal("0.00010")),
    ],
)
def test_explicit_numeric_equivalence(
    old_value,
    new_value,
):

    result = compare_values(
        old_value,
        new_value,
        NUMERIC,
    )

    assert result.status == MATCHED

    assert result.numeric_difference == ZERO


@pytest.mark.parametrize(
    "old_value,new_value,difference",
    [
        ("100.01", 100, "-0.01"),
        ("100", "100.01", "0.01"),
        ("00110", "111", "1"),
        ("-100", "100", "200"),
    ],
)
def test_explicit_numeric_mismatch(
    old_value,
    new_value,
    difference,
):

    result = compare_values(
        old_value,
        new_value,
        NUMERIC,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference == Decimal(
        difference
    )


@pytest.mark.parametrize(
    "value",
    [
        "",
        " ",
        " 100 ",
        "100 ",
        "\t100",
        "1,000",
        "1 000",
        "1_000",
        "AED 100",
        "$100",
        "10%",
        "(100)",
        "ABC",
        "NaN",
        "Infinity",
        "-Infinity",
        "1.2.3",
        "1e",
        "0xFF",
        "\u0661\u0660\u0660",
    ],
)
def test_invalid_numeric_text_requires_review(value):

    result = compare_values(
        value,
        100,
        NUMERIC,
    )

    assert result.status == NOT_COMPARABLE

    assert result.numeric_difference is None


def test_identical_invalid_numeric_text_is_not_matched():

    result = compare_values(
        "ABC",
        "ABC",
        NUMERIC,
    )

    assert result.status == NOT_COMPARABLE


# ==========================================================
# 10. DECIMAL PARSING AND EXTRACTION
# ==========================================================

@pytest.mark.parametrize(
    "value,expected",
    [
        ("100", "100"),
        ("00100", "100"),
        ("-100", "-100"),
        ("+100", "100"),
        (".25", "0.25"),
        ("100.", "100"),
        ("1E+4", "10000"),
        ("1E-4", "0.0001"),
        ("0.000000000000000001", "1E-18"),
        (
            "123456789012345678901234567890.12345",
            "123456789012345678901234567890.12345",
        ),
    ],
)
def test_exact_numeric_text_parsing(value, expected):

    assert parse_numeric_text(
        value
    ) == Decimal(expected)


@pytest.mark.parametrize(
    "value",
    [
        "",
        " ",
        "ABC",
        "100,00",
        "1_000",
        "NaN",
        "Infinity",
        "1E+100001",
        "1E-100001",
    ],
)
def test_invalid_decimal_text_rejected(value):

    with pytest.raises(NotComparableError):

        parse_numeric_text(value)


@pytest.mark.parametrize(
    "value",
    [
        None,
        100,
        100.5,
        True,
        Decimal("100"),
    ],
)
def test_numeric_parser_requires_text(value):

    with pytest.raises(ValueComparisonError):

        parse_numeric_text(value)


def test_original_xml_numeric_representation_has_priority():

    cell = CellData(
        1250.1234567890123,
        raw_numeric_text="1250.12345678901234567",
    )

    assert get_decimal_value(
        cell
    ) == Decimal(
        "1250.12345678901234567"
    )


def test_original_decimal_representation_retained():

    value = Decimal(
        "100.000000000000000000"
    )

    result = get_decimal_value(
        CellData(value)
    )

    assert result.as_tuple() == value.as_tuple()


def test_large_integer_extraction_is_exact():

    value = 123456789012345678901234567890

    assert get_decimal_value(
        CellData(value)
    ) == Decimal(value)


def test_numeric_text_requires_explicit_authorization():

    with pytest.raises(NotComparableError):

        get_decimal_value(
            CellData("100")
        )


def test_authorized_numeric_text_extraction():

    assert get_decimal_value(
        CellData("100.25"),
        allow_numeric_text=True,
    ) == Decimal("100.25")


@pytest.mark.parametrize(
    "value",
    [
        None,
        True,
        False,
        "ABC",
        date(2026, 1, 1),
    ],
)
def test_non_numeric_values_rejected_by_decimal_extraction(
    value,
):

    with pytest.raises(NotComparableError):

        get_decimal_value(
            CellData(value),
            allow_numeric_text=True,
        )


def test_invalid_numeric_text_authorization_flag():

    with pytest.raises(ValueComparisonError):

        get_decimal_value(
            CellData("100"),
            allow_numeric_text="True",
        )


# ==========================================================
# 11. HIGH-PRECISION NUMERICAL COMPARISONS
# ==========================================================

def test_different_xml_values_with_identical_parsed_float():

    old_cell = CellData(
        1250.1234567890123,
        raw_numeric_text="1250.12345678901234567",
    )

    new_cell = CellData(
        1250.1234567890123,
        raw_numeric_text="1250.12345678901234568",
    )

    assert old_cell.value == new_cell.value

    result = compare_cells(
        old_cell,
        new_cell,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference == Decimal(
        "1E-17"
    )


def test_equivalent_original_xml_numeric_scales_match():

    old_cell = CellData(
        100,
        raw_numeric_text="100.000000000",
    )

    new_cell = CellData(
        100,
        raw_numeric_text="1E+2",
    )

    result = compare_cells(
        old_cell,
        new_cell,
    )

    assert result.status == MATCHED

    assert result.numeric_difference == ZERO


def test_decimal_difference_beyond_default_precision():

    old = Decimal(
        "123456789012345678901234567890.123456789"
    )

    new = Decimal(
        "123456789012345678901234567890.123456790"
    )

    difference = exact_decimal_difference(
        old,
        new,
    )

    assert difference == Decimal("1E-9")


@pytest.mark.parametrize(
    "precision",
    [
        2,
        3,
        5,
        10,
        28,
    ],
)
def test_ambient_decimal_precision_does_not_hide_difference(
    precision,
):

    old = Decimal(
        "999999999999999999999999999999."
        "12345678901234567890"
    )

    new = Decimal(
        "999999999999999999999999999999."
        "12345678901234567891"
    )

    with localcontext() as context:

        context.prec = precision

        result = compare_values(
            old,
            new,
        )

        assert result.status == MISMATCHED

        assert result.numeric_difference == Decimal(
            "1E-20"
        )

        assert context.prec == precision


@pytest.mark.parametrize(
    "old,new,expected",
    [
        ("1E+30", "1E+30", "0"),
        ("-1E+30", "1E+30", "2E+30"),
        ("1E-30", "2E-30", "1E-30"),
        ("100.123456789", "100.123456788", "-1E-9"),
        ("-100.25", "-100.26", "-0.01"),
        ("-0.01", "0.01", "0.02"),
    ],
)
def test_exact_decimal_subtraction(
    old,
    new,
    expected,
):

    result = exact_decimal_difference(
        Decimal(old),
        Decimal(new),
    )

    assert result == Decimal(expected)


def test_exact_subtraction_handles_carry():

    old = Decimal("-999999999999999999999999999999")

    new = Decimal("1")

    result = exact_decimal_difference(
        old,
        new,
    )

    assert result == Decimal(
        "1000000000000000000000000000000"
    )


def test_exact_subtraction_handles_different_exponents():

    old = Decimal("1E-30")

    new = Decimal("1E+30")

    result = exact_decimal_difference(
        old,
        new,
    )

    expected = Decimal(
        ("9" * 30)
        + "."
        + ("9" * 30)
    )

    assert result == expected


# ==========================================================
# 12. READER AND COMPARATOR PRECISION INTEGRATION
# ==========================================================

def test_original_xml_precision_survives_full_reader_pipeline():

    base = make_workbook(
        [
            ["Amount"],
            [100],
        ]
    )

    old_content = inject_numeric_xml(
        base,
        "A2",
        "1250.12345678901234567",
    )

    new_content = inject_numeric_xml(
        base,
        "A2",
        "1250.12345678901234568",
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

    old_cell = old_data.records[0].cells[0]

    new_cell = new_data.records[0].cells[0]

    assert (
        old_cell.raw_numeric_text
        == "1250.12345678901234567"
    )

    assert (
        new_cell.raw_numeric_text
        == "1250.12345678901234568"
    )

    assert old_cell.value == new_cell.value

    result = compare_cells(
        old_cell,
        new_cell,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference == Decimal(
        "1E-17"
    )


def test_high_precision_numeric_text_not_rounded():

    old_value = (
        "12345678901234567890."
        "12345678901234567890"
    )

    new_value = (
        "12345678901234567890."
        "12345678901234567891"
    )

    result = compare_values(
        old_value,
        new_value,
        NUMERIC,
    )

    assert result.status == MISMATCHED

    assert result.numeric_difference == Decimal(
        "1E-20"
    )


# ==========================================================
# 13. NUMERIC TOLERANCE PROTECTION
# ==========================================================

def test_default_numeric_tolerance_is_exact():

    result = compare_values(
        Decimal("100"),
        Decimal("100.001"),
        NUMERIC,
    )

    assert result.status == MISMATCHED


@pytest.mark.parametrize(
    "new_value",
    [
        "100.001",
        "100.01",
        "99.999",
        "99.99",
    ],
)
def test_explicit_tolerance_has_separate_status(new_value):

    result = compare_values(
        Decimal("100"),
        Decimal(new_value),
        NUMERIC,
        Decimal("0.01"),
    )

    assert result.status == WITHIN_TOLERANCE

    assert not result.is_matched

    assert result.requires_review

    assert result.numeric_difference != ZERO


@pytest.mark.parametrize(
    "new_value",
    [
        "100.010001",
        "99.989999",
        "100.02",
        "99.98",
    ],
)
def test_difference_outside_tolerance_remains_mismatch(
    new_value,
):

    result = compare_values(
        Decimal("100"),
        Decimal(new_value),
        NUMERIC,
        Decimal("0.01"),
    )

    assert result.status == MISMATCHED


def test_exact_equality_remains_matched_with_tolerance():

    result = compare_values(
        100,
        100,
        NUMERIC,
        Decimal("0.01"),
    )

    assert result.status == MATCHED

    assert result.numeric_difference == ZERO


@pytest.mark.parametrize(
    "tolerance",
    [
        Decimal("-0.01"),
        Decimal("NaN"),
        Decimal("Infinity"),
        Decimal("-Infinity"),
        0.01,
        "0.01",
        True,
    ],
)
def test_invalid_tolerance_rejected(tolerance):

    with pytest.raises(ValueComparisonError):

        compare_values(
            100,
            101,
            NUMERIC,
            tolerance,
        )


@pytest.mark.parametrize(
    "comparison_type",
    [
        EXACT,
        TEXT,
        BOOLEAN,
        DATE_TIME,
    ],
)
def test_tolerance_requires_numeric_comparison(
    comparison_type,
):

    with pytest.raises(ValueComparisonError):

        compare_values(
            100,
            101,
            comparison_type,
            Decimal("0.01"),
        )


def test_identity_comparison_cannot_use_tolerance():

    with pytest.raises(ValueComparisonError):

        compare_cells(
            CellData(100),
            CellData(100.001),
            comparison_type=NUMERIC,
            numeric_tolerance=Decimal("0.01"),
            identifier=True,
        )


# ==========================================================
# 14. BOOLEAN COMPARISONS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        True,
        False,
    ],
)
def test_identical_boolean_values_match(value):

    assert compare_values(
        value,
        value,
    ).status == MATCHED


def test_different_boolean_values_mismatch():

    assert compare_values(
        True,
        False,
    ).status == MISMATCHED


@pytest.mark.parametrize(
    "value,number",
    [
        (True, 1),
        (False, 0),
    ],
)
def test_boolean_is_not_numeric(value, number):

    assert compare_values(
        value,
        number,
        EXACT,
    ).status == MISMATCHED

    assert compare_values(
        value,
        number,
        NUMERIC,
    ).status == NOT_COMPARABLE


def test_explicit_boolean_comparison():

    assert compare_values(
        True,
        True,
        BOOLEAN,
    ).status == MATCHED


@pytest.mark.parametrize(
    "value",
    [
        "True",
        "False",
        1,
        0,
        "1",
        "0",
    ],
)
def test_explicit_boolean_policy_rejects_other_types(value):

    result = compare_values(
        True,
        value,
        BOOLEAN,
    )

    assert result.status == NOT_COMPARABLE


# ==========================================================
# 15. DATE AND TIME COMPARISONS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        date(2026, 1, 1),
        datetime(2026, 1, 1),
        datetime(2026, 1, 1, 8, 30, 15),
        datetime(2026, 1, 1, 8, 30, 15, 123456),
        time(8, 30),
        time(8, 30, 15, 123456),
        timedelta(hours=27),
        timedelta(days=-1),
        timedelta(microseconds=1),
    ],
)
def test_identical_temporal_values_match(value):

    assert compare_values(
        value,
        value,
        EXACT,
    ).status == MATCHED

    assert compare_values(
        value,
        value,
        DATE_TIME,
    ).status == MATCHED


@pytest.mark.parametrize(
    "old_value,new_value",
    [
        (
            date(2026, 1, 1),
            date(2026, 1, 2),
        ),
        (
            datetime(2026, 1, 1, 8, 30),
            datetime(2026, 1, 1, 8, 31),
        ),
        (
            datetime(2026, 1, 1, 8, 30, 0, 1),
            datetime(2026, 1, 1, 8, 30, 0, 2),
        ),
        (
            time(8, 30),
            time(8, 31),
        ),
        (
            timedelta(hours=27),
            timedelta(hours=28),
        ),
        (
            timedelta(microseconds=1),
            timedelta(microseconds=2),
        ),
    ],
)
def test_temporal_differences_preserved(
    old_value,
    new_value,
):

    assert compare_values(
        old_value,
        new_value,
    ).status == MISMATCHED


def test_date_and_datetime_remain_distinct():

    assert compare_values(
        date(2026, 1, 1),
        datetime(2026, 1, 1),
    ).status == MISMATCHED


def test_equivalent_duration_values_match():

    assert compare_values(
        timedelta(hours=24),
        timedelta(days=1),
    ).status == MATCHED


def test_date_time_policy_does_not_parse_text():

    assert compare_values(
        "2026-01-01",
        date(2026, 1, 1),
        DATE_TIME,
    ).status == NOT_COMPARABLE


@pytest.mark.parametrize(
    "value",
    [
        datetime(
            2026, 1, 1,
            tzinfo=timezone.utc,
        ),
        time(
            8, 30,
            tzinfo=timezone.utc,
        ),
    ],
)
def test_timezone_aware_values_require_review(value):

    result = compare_values(
        value,
        value,
    )

    assert result.status == NOT_COMPARABLE


def test_temporal_fold_distinction_preserved():

    old = datetime(
        2026, 1, 1, 1, 30,
        fold=0,
    )

    new = datetime(
        2026, 1, 1, 1, 30,
        fold=1,
    )

    assert compare_values(
        old,
        new,
    ).status == MISMATCHED


# ==========================================================
# 16. FORMULA AND EXCEL ERROR PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "comparison_type",
    [
        EXACT,
        NUMERIC,
        TEXT,
        BOOLEAN,
        DATE_TIME,
    ],
)
def test_formula_is_not_automatically_matched(
    comparison_type,
):

    formula = CellData(
        "=A1+B1",
        CellKind.FORMULA,
    )

    result = compare_cells(
        formula,
        formula,
        comparison_type,
    )

    assert result.status == NOT_COMPARABLE


def test_formula_with_cached_result_requires_review():

    formula = CellData(
        value="=A1+B1",
        kind=CellKind.FORMULA,
        formula_cached_value=100,
    )

    result = compare_cells(
        formula,
        CellData(100),
    )

    assert result.status == NOT_COMPARABLE


def test_formula_and_blank_require_review():

    formula = CellData(
        "=A1",
        CellKind.FORMULA,
    )

    assert compare_cells(
        formula,
        CellData(),
    ).status == NOT_COMPARABLE


@pytest.mark.parametrize(
    "error",
    [
        "#N/A",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#NULL!",
    ],
)
def test_identical_excel_errors_require_review(error):

    cell = CellData(
        error,
        CellKind.ERROR,
    )

    result = compare_cells(
        cell,
        cell,
    )

    assert result.status == NOT_COMPARABLE


def test_excel_error_and_numeric_value_require_review():

    error = CellData(
        "#N/A",
        CellKind.ERROR,
    )

    assert compare_cells(
        error,
        CellData(100),
    ).status == NOT_COMPARABLE


def test_excel_error_and_blank_require_review():

    error = CellData(
        "#N/A",
        CellKind.ERROR,
    )

    assert compare_cells(
        error,
        CellData(),
    ).status == NOT_COMPARABLE


def test_formula_like_literal_text_is_comparable():

    cell = CellData("=LITERAL")

    assert cell.kind == CellKind.VALUE

    assert compare_cells(
        cell,
        cell,
    ).status == MATCHED


# ==========================================================
# 17. NONFINITE NUMBERS AND SAFETY LIMITS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        float("inf"),
        float("-inf"),
        float("nan"),
        Decimal("NaN"),
        Decimal("Infinity"),
        Decimal("-Infinity"),
    ],
)
def test_nonfinite_numbers_require_review(value):

    result = compare_values(
        value,
        value,
    )

    assert result.status == NOT_COMPARABLE


def test_nonfinite_number_and_blank_require_review():

    assert compare_values(
        float("inf"),
        None,
    ).status == NOT_COMPARABLE


def test_invalid_raw_numeric_representation_requires_review():

    cell = CellData(
        100,
        raw_numeric_text="INVALID",
    )

    result = compare_cells(
        cell,
        CellData(100),
    )

    assert result.status == NOT_COMPARABLE


@pytest.mark.parametrize(
    "value",
    [
        Decimal("1E+100001"),
        Decimal("1E-100001"),
    ],
)
def test_excessive_numeric_exponent_requires_review(value):

    result = compare_values(
        value,
        1,
    )

    assert result.status == NOT_COMPARABLE


def test_numeric_text_length_limit(monkeypatch):

    monkeypatch.setattr(
        comparator,
        "MAX_NUMERIC_TEXT_LENGTH",
        5,
    )

    with pytest.raises(NotComparableError):

        parse_numeric_text("123456")


def test_decimal_coefficient_limit(monkeypatch):

    monkeypatch.setattr(
        comparator,
        "MAX_DECIMAL_DIGITS",
        5,
    )

    with pytest.raises(NotComparableError):

        parse_numeric_text("123456")


def test_decimal_exponent_limit(monkeypatch):

    monkeypatch.setattr(
        comparator,
        "MAX_DECIMAL_EXPONENT",
        5,
    )

    with pytest.raises(NotComparableError):

        parse_numeric_text("1E+6")


def test_arithmetic_precision_limit(monkeypatch):

    monkeypatch.setattr(
        comparator,
        "MAX_ARITHMETIC_PRECISION",
        5,
    )

    result = compare_values(
        Decimal("123456789"),
        Decimal("123456790"),
    )

    assert result.status == NOT_COMPARABLE

    assert result.numeric_difference is None


# ==========================================================
# 18. CANONICAL NUMERIC REPRESENTATIONS
# ==========================================================

@pytest.mark.parametrize(
    "value,expected",
    [
        ("100", "1E2"),
        ("100.00", "1E2"),
        ("1E+2", "1E2"),
        ("125.7500", "12575E-2"),
        ("-125.7500", "-12575E-2"),
        ("0", "0"),
        ("-0", "0"),
        ("0.00000", "0"),
        ("0.0001", "1E-4"),
        ("123", "123E0"),
        ("1000", "1E3"),
    ],
)
def test_canonical_decimal_representation(value, expected):

    assert canonical_decimal_text(
        Decimal(value)
    ) == expected


def test_canonical_decimal_is_context_independent():

    value = Decimal(
        "123456789012345678901234567890.123456789"
    )

    expected = (
        "123456789012345678901234567890123456789E-9"
    )

    with localcontext() as context:

        context.prec = 3

        assert canonical_decimal_text(
            value
        ) == expected

        assert context.prec == 3


def test_canonical_decimal_preserves_small_difference():

    old = Decimal(
        "1250.12345678901234567"
    )

    new = Decimal(
        "1250.12345678901234568"
    )

    assert canonical_decimal_text(
        old
    ) != canonical_decimal_text(new)


def test_canonical_decimal_rejects_nonfinite_value():

    with pytest.raises(NotComparableError):

        canonical_decimal_text(
            Decimal("NaN")
        )


# ==========================================================
# 19. ZERO-PADDED IDENTIFIER TESTS
# ==========================================================

@pytest.mark.parametrize(
    "value,number_format,expected",
    [
        (110, "00000", "00110"),
        (12, "000000", "000012"),
        (0, "00000", "00000"),
        (1, "00", "01"),
        (123456, "00000", "123456"),
        (Decimal("110.00"), "00000", "00110"),
    ],
)
def test_simple_zero_padding(
    value,
    number_format,
    expected,
):

    cell = CellData(
        value=value,
        number_format=number_format,
    )

    assert get_zero_padded_identifier(
        cell
    ) == expected


@pytest.mark.parametrize(
    "number_format",
    [
        "General",
        "0",
        "0.00",
        "#,##0",
        "000-000",
        "00000;00000",
        "0.00%",
        "00000.00",
    ],
)
def test_complex_padding_formats_not_guessed(number_format):

    cell = CellData(
        value=110,
        number_format=number_format,
    )

    assert get_zero_padded_identifier(
        cell
    ) is None


def test_negative_number_not_interpreted_as_padded_identifier():

    cell = CellData(
        -110,
        number_format="00000",
    )

    assert get_zero_padded_identifier(
        cell
    ) is None


def test_fraction_not_interpreted_as_padded_identifier():

    cell = CellData(
        Decimal("110.5"),
        number_format="00000",
    )

    assert get_zero_padded_identifier(
        cell
    ) is None


def test_text_identifier_is_not_reformatted():

    cell = CellData(
        "00110",
        number_format="00000",
    )

    assert get_zero_padded_identifier(
        cell
    ) is None

    assert cell.value == "00110"


def test_padded_number_and_text_identity_match():

    padded = CellData(
        110,
        number_format="00000",
        raw_numeric_text="110",
    )

    assert build_identity_component(
        padded
    ) == build_identity_component(
        CellData("00110")
    )


def test_padded_identifier_does_not_match_unpadded_text():

    padded = CellData(
        110,
        number_format="00000",
    )

    assert build_identity_component(
        padded
    ) != build_identity_component(
        CellData("110")
    )


def test_identifier_field_comparison_uses_padding():

    padded = CellData(
        110,
        number_format="00000",
    )

    result = compare_cells(
        padded,
        CellData("00110"),
        identifier=True,
    )

    assert result.status == MATCHED


def test_ordinary_field_comparison_does_not_use_padding():

    padded = CellData(
        110,
        number_format="00000",
    )

    result = compare_cells(
        padded,
        CellData("00110"),
    )

    assert result.status == MISMATCHED


def test_padded_identifier_preserves_original_cell():

    cell = CellData(
        110,
        number_format="00000",
        raw_numeric_text="110",
    )

    build_identity_component(cell)

    assert cell.value == 110

    assert cell.number_format == "00000"

    assert cell.raw_numeric_text == "110"


def test_identifier_format_safety_limit(monkeypatch):

    monkeypatch.setattr(
        comparator,
        "MAX_IDENTIFIER_LENGTH",
        4,
    )

    cell = CellData(
        110,
        number_format="00000",
    )

    with pytest.raises(NotComparableError):

        get_zero_padded_identifier(cell)


# ==========================================================
# 20. TYPED IDENTITY COMPONENTS
# ==========================================================

@pytest.mark.parametrize(
    "value,expected",
    [
        ("00110", ("text", "00110")),
        ("110", ("text", "110")),
        (100, ("numeric", "1E2")),
        (Decimal("100.00"), ("numeric", "1E2")),
        (0, ("numeric", "0")),
        (True, ("boolean", "true")),
        (False, ("boolean", "false")),
        (" A ", ("text", " A ")),
    ],
)
def test_exact_identity_components(value, expected):

    assert build_identity_component(
        CellData(value)
    ) == expected


def test_text_and_numeric_identity_are_distinct():

    assert build_identity_component(
        CellData("110")
    ) != build_identity_component(
        CellData(110)
    )


def test_boolean_and_numeric_identity_are_distinct():

    assert build_identity_component(
        CellData(True)
    ) != build_identity_component(
        CellData(1)
    )


def test_leading_zero_identities_are_distinct():

    assert build_identity_component(
        CellData("00110")
    ) != build_identity_component(
        CellData("110")
    )


def test_explicit_numeric_identity_policy():

    assert build_identity_component(
        CellData("00110"),
        NUMERIC,
    ) == build_identity_component(
        CellData("110"),
        NUMERIC,
    )


def test_date_identity_remains_typed():

    component = build_identity_component(
        CellData(date(2026, 1, 1))
    )

    assert component == (
        "date",
        "2026-01-01",
    )


def test_duration_identity_remains_typed():

    component = build_identity_component(
        CellData(timedelta(seconds=1))
    )

    assert component == (
        "duration",
        "1000000",
    )


def test_blank_component_available_for_field_signature():

    component = get_exact_component(
        CellData()
    )

    assert component == (
        "blank",
        "",
    )


@pytest.mark.parametrize(
    "value",
    [
        None,
        "",
        " ",
        "   ",
        "\t",
        "\n",
        float("inf"),
        Decimal("NaN"),
    ],
)
def test_invalid_identity_values_rejected(value):

    with pytest.raises(IdentityValueError):

        build_identity_component(
            CellData(value)
        )


def test_formula_identity_rejected():

    with pytest.raises(IdentityValueError):

        build_identity_component(
            CellData(
                "=A1",
                CellKind.FORMULA,
            )
        )


def test_excel_error_identity_rejected():

    with pytest.raises(IdentityValueError):

        build_identity_component(
            CellData(
                "#N/A",
                CellKind.ERROR,
            )
        )


def test_invalid_numeric_identity_text_rejected():

    with pytest.raises(IdentityValueError):

        build_identity_component(
            CellData("ABC"),
            NUMERIC,
        )


def test_identity_text_length_limit(monkeypatch):

    monkeypatch.setattr(
        comparator,
        "MAX_IDENTIFIER_LENGTH",
        5,
    )

    with pytest.raises(IdentityValueError):

        build_identity_component(
            CellData("ABCDEF")
        )


# ==========================================================
# 21. COMPOSITE RECORD IDENTITIES
# ==========================================================

def test_composite_record_identity():

    result = build_record_identity(
        cells=(
            CellData("00110"),
            CellData("A"),
            CellData("LINE-1"),
        ),
        comparison_types=(
            EXACT,
            EXACT,
            EXACT,
        ),
    )

    assert result == (
        ("text", "00110"),
        ("text", "A"),
        ("text", "LINE-1"),
    )


def test_composite_identity_supports_multiple_types():

    result = build_record_identity(
        cells=(
            CellData("00110"),
            CellData(100),
            CellData(True),
        ),
        comparison_types=(
            EXACT,
            NUMERIC,
            BOOLEAN,
        ),
    )

    assert result == (
        ("text", "00110"),
        ("numeric", "1E2"),
        ("boolean", "true"),
    )


def test_composite_identity_prevents_delimiter_collision():

    first = build_record_identity(
        (
            CellData("A|B"),
            CellData("C"),
        ),
        (EXACT, EXACT),
    )

    second = build_record_identity(
        (
            CellData("A"),
            CellData("B|C"),
        ),
        (EXACT, EXACT),
    )

    assert first != second


def test_composite_identity_order_is_significant():

    first = build_record_identity(
        (
            CellData("A"),
            CellData("B"),
        ),
        (EXACT, EXACT),
    )

    second = build_record_identity(
        (
            CellData("B"),
            CellData("A"),
        ),
        (EXACT, EXACT),
    )

    assert first != second


def test_empty_composite_identity_rejected():

    with pytest.raises(IdentityValueError):

        build_record_identity(
            (),
            (),
        )


def test_blank_component_rejected_in_composite_identity():

    with pytest.raises(IdentityValueError):

        build_record_identity(
            (
                CellData("00110"),
                CellData(),
            ),
            (EXACT, EXACT),
        )


def test_identity_component_count_must_match_types():

    with pytest.raises(ValueComparisonError):

        build_record_identity(
            (CellData("00110"),),
            (EXACT, EXACT),
        )


def test_mutable_identity_cell_collection_rejected():

    with pytest.raises(ValueComparisonError):

        build_record_identity(
            [CellData("00110")],
            (EXACT,),
        )


def test_mutable_identity_type_collection_rejected():

    with pytest.raises(ValueComparisonError):

        build_record_identity(
            (CellData("00110"),),
            [EXACT],
        )


# ==========================================================
# 22. DYNAMIC PHYSICAL IDENTITY COLUMN SELECTION
# ==========================================================

def test_primary_identity_from_different_columns(sample):

    old = build_identity_from_columns(
        sample.old_data,
        sample.old_a,
        (sample.config.primary_key,),
    )

    new = build_identity_from_columns(
        sample.new_data,
        sample.new_a,
        (sample.config.primary_key,),
    )

    assert old == new

    assert old == (
        ("text", "00110"),
    )


def test_item_identity_from_different_columns(sample):

    old = build_identity_from_columns(
        sample.old_data,
        sample.old_a,
        (sample.config.item_key,),
    )

    new = build_identity_from_columns(
        sample.new_data,
        sample.new_a,
        (sample.config.item_key,),
    )

    assert old == new

    assert old == (
        ("text", "A"),
    )


def test_different_item_identity_remains_distinct(sample):

    old = build_identity_from_columns(
        sample.old_data,
        sample.old_a,
        (sample.config.item_key,),
    )

    new = build_identity_from_columns(
        sample.new_data,
        sample.new_c,
        (sample.config.item_key,),
    )

    assert old != new


def test_additional_line_identity_supported(sample):

    pairs = (
        sample.config.item_key,
        ColumnPair(7, 7),
    )

    old = build_identity_from_columns(
        sample.old_data,
        sample.old_a,
        pairs,
    )

    new = build_identity_from_columns(
        sample.new_data,
        sample.new_a,
        pairs,
    )

    assert old == new

    assert old == (
        ("text", "A"),
        ("text", "REF-1"),
    )


def test_duplicate_items_have_distinct_line_identities(sample):

    pairs = (
        sample.config.item_key,
        ColumnPair(7, 7),
    )

    first = build_identity_from_columns(
        sample.old_data,
        sample.old_a,
        pairs,
    )

    duplicate = build_identity_from_columns(
        sample.old_data,
        sample.old_duplicate,
        pairs,
    )

    assert first != duplicate


def test_identity_columns_need_not_be_mapped(sample):

    mapped_old_columns = {
        mapping.old_column.excel_column

        for mapping in sample.plan.mappings

        if mapping.is_resolved
    }

    assert mapped_old_columns == {
        3, 4, 5
    }

    assert sample.config.primary_key.old_excel_column == 1

    assert sample.config.item_key.old_excel_column == 2


def test_empty_physical_identity_pairs_rejected(sample):

    with pytest.raises(IdentityValueError):

        build_identity_from_columns(
            sample.old_data,
            sample.old_a,
            (),
        )


def test_invalid_identity_pair_type_rejected(sample):

    with pytest.raises(ValueComparisonError):

        build_identity_from_columns(
            sample.old_data,
            sample.old_a,
            ("invalid",),
        )


# ==========================================================
# 23. MAPPING-DRIVEN FIELD COMPARISONS
# ==========================================================

def test_integration_mapping_plan_is_valid(sample):

    assert sample.plan.can_compare

    assert sample.plan.resolved_count == 3


def test_every_mapped_field_compared(sample):

    assert len(sample.fields_a) == 3

    assert len(sample.fields_b) == 3

    assert len(sample.fields_c) == 3


def test_only_mapping_authorized_fields_compared(sample):

    assert tuple(
        field.old_column.name
        for field in sample.fields_c
    ) == (
        "qty",
        "rate",
        "amount",
    )


def test_different_physical_column_positions_supported(sample):

    assert tuple(
        (
            field.old_column.excel_column,
            field.new_column.excel_column,
        )

        for field in sample.fields_c
    ) == (
        (3, 5),
        (4, 2),
        (5, 1),
    )


def test_item_a_all_mapped_fields_match(sample):

    assert all(
        field.is_matched
        for field in sample.fields_a
    )


def test_item_b_all_mapped_fields_match(sample):

    assert all(
        field.is_matched
        for field in sample.fields_b
    )


def test_item_c_exact_mismatch_fields(sample):

    assert tuple(
        field.old_column.name

        for field in sample.fields_c

        if field.status == MISMATCHED
    ) == (
        "rate",
        "amount",
    )


def test_item_c_quantity_matches(sample):

    assert sample.fields_c[0].status == MATCHED

    assert sample.fields_c[0].old_cell.value == 5

    assert sample.fields_c[0].new_cell.value == 5


def test_item_c_rate_mismatch(sample):

    field = sample.fields_c[1]

    assert field.status == MISMATCHED

    assert field.old_cell.value == 200

    assert field.new_cell.value == 220

    assert field.numeric_difference == Decimal("20")


def test_item_c_amount_mismatch(sample):

    field = sample.fields_c[2]

    assert field.status == MISMATCHED

    assert field.old_cell.value == 1000

    assert field.new_cell.value == 1100

    assert field.numeric_difference == Decimal("100")


def test_original_field_objects_retained(sample):

    field = sample.fields_c[1]

    assert field.old_cell is sample.old_c.cells[3]

    assert field.new_cell is sample.new_c.cells[1]


def test_unmapped_remarks_do_not_affect_comparison(sample):

    assert (
        sample.old_a.cells[5].value
        != sample.new_a.cells[5].value
    )

    assert all(
        field.is_matched
        for field in sample.fields_a
    )


def test_unmapped_columns_remain_available(sample):

    assert sample.old_c.column_count == 7

    assert sample.new_c.column_count == 7

    assert (
        sample.old_c.cells[5].value
        == "Original C"
    )

    assert (
        sample.new_c.cells[5].value
        == "Updated C"
    )


def test_explicit_mapped_field_comparison(sample):

    mapping = sample.plan.mappings[1]

    field = compare_mapped_field(
        sample.old_c.cells[3],
        sample.new_c.cells[1],
        mapping,
    )

    assert isinstance(
        field,
        FieldDifference,
    )

    assert field.status == MISMATCHED

    assert field.numeric_difference == Decimal("20")


def test_unresolved_mapping_cannot_compare_field():

    mapping = ResolvedColumnMapping(
        mapping=ColumnMapping(
            2,
            "missing",
            "Amount",
        ),
        status=MappingStatus.MISSING_OLD_COLUMN,
    )

    with pytest.raises(ValueComparisonError):

        compare_mapped_field(
            CellData(100),
            CellData(100),
            mapping,
        )


def test_invalid_mapping_object_rejected():

    with pytest.raises(ValueComparisonError):

        compare_mapped_field(
            CellData(100),
            CellData(100),
            None,
        )


def test_blocked_mapping_plan_cannot_compare_records(sample):

    with pytest.raises(ValueComparisonError):

        compare_record_fields(
            sample.old_data,
            sample.new_data,
            sample.old_a,
            sample.new_a,
            ColumnMappingPlan(()),
            sample.config,
        )


def test_incorrect_workbook_roles_rejected(sample):

    with pytest.raises(ValueComparisonError):

        compare_record_fields(
            sample.new_data,
            sample.old_data,
            sample.new_a,
            sample.old_a,
            sample.plan,
            sample.config,
        )


def test_incorrect_original_record_width_rejected(sample):

    incorrect = replace(
        sample.old_a,
        cells=sample.old_a.cells[:-1],
    )

    with pytest.raises(ValueComparisonError):

        compare_record_fields(
            sample.old_data,
            sample.new_data,
            incorrect,
            sample.new_a,
            sample.plan,
            sample.config,
        )


def test_changed_workbook_column_definition_rejected(sample):

    columns = list(
        sample.old_data.columns
    )

    columns[3] = ColumnDefinition(
        "changed_rate",
        4,
    )

    changed = replace(
        sample.old_data,
        columns=tuple(columns),
    )

    with pytest.raises(ValueComparisonError):

        compare_record_fields(
            changed,
            sample.new_data,
            sample.old_a,
            sample.new_a,
            sample.plan,
            sample.config,
        )


# ==========================================================
# 24. SHEET AND VOUCHER VALUE COMPARISON CONSISTENCY
# ==========================================================

def test_both_modes_use_identical_field_comparison(sample):

    voucher_config = replace(
        sample.config,
        mode=ComparisonMode.VOUCHER,
        selected_identity=(
            ("text", "00110"),
        ),
    )

    voucher_plan = build_column_mapping_plan(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        voucher_config,
    )

    voucher_fields = compare_record_fields(
        sample.old_data,
        sample.new_data,
        sample.old_c,
        sample.new_c,
        voucher_plan,
        voucher_config,
    )

    assert voucher_fields == sample.fields_c


# ==========================================================
# 25. EXACT MAPPED-RECORD SIGNATURES
# ==========================================================

def test_equivalent_record_signatures(sample):

    old_signature = build_record_signature(
        sample.old_data,
        sample.old_a,
        sample.plan,
        sample.config,
    )

    new_signature = build_record_signature(
        sample.new_data,
        sample.new_a,
        sample.plan,
        sample.config,
    )

    assert old_signature == new_signature


def test_mismatched_record_signatures_differ(sample):

    old_signature = build_record_signature(
        sample.old_data,
        sample.old_c,
        sample.plan,
        sample.config,
    )

    new_signature = build_record_signature(
        sample.new_data,
        sample.new_c,
        sample.plan,
        sample.config,
    )

    assert old_signature != new_signature


def test_duplicate_records_have_equal_signatures(sample):

    first = build_record_signature(
        sample.old_data,
        sample.old_a,
        sample.plan,
        sample.config,
    )

    duplicate = build_record_signature(
        sample.old_data,
        sample.old_duplicate,
        sample.plan,
        sample.config,
    )

    assert first == duplicate


def test_duplicate_signatures_do_not_remove_records(sample):

    signatures = tuple(
        build_record_signature(
            sample.old_data,
            record,
            sample.plan,
            sample.config,
        )

        for record in sample.old_data.records
    )

    assert len(signatures) == 4

    assert len(set(signatures)) == 3

    assert sample.old_data.row_count == 4

    assert (
        sample.old_a.excel_row
        != sample.old_duplicate.excel_row
    )


def test_record_signature_contains_mapped_fields_only(sample):

    result = build_record_signature(
        sample.old_data,
        sample.old_a,
        sample.plan,
        sample.config,
    )

    assert len(result) == 3

    assert result == (
        ("numeric", "1E1"),
        ("numeric", "1E2"),
        ("numeric", "1E3"),
    )


def test_unmapped_value_changes_do_not_change_signature(sample):

    original = build_record_signature(
        sample.old_data,
        sample.old_a,
        sample.plan,
        sample.config,
    )

    cells = list(
        sample.old_a.cells
    )

    cells[5] = CellData(
        "Completely different remarks"
    )

    changed_record = replace(
        sample.old_a,
        cells=tuple(cells),
    )

    changed_workbook = replace(
        sample.old_data,
        records=(
            changed_record,
            *sample.old_data.records[1:],
        ),
    )

    changed = build_record_signature(
        changed_workbook,
        changed_record,
        sample.plan,
        sample.config,
    )

    assert original == changed


def test_mapped_value_change_changes_signature(sample):

    original = build_record_signature(
        sample.old_data,
        sample.old_a,
        sample.plan,
        sample.config,
    )

    cells = list(
        sample.old_a.cells
    )

    cells[3] = CellData(101)

    changed_record = replace(
        sample.old_a,
        cells=tuple(cells),
    )

    changed_workbook = replace(
        sample.old_data,
        records=(
            changed_record,
            *sample.old_data.records[1:],
        ),
    )

    changed = build_record_signature(
        changed_workbook,
        changed_record,
        sample.plan,
        sample.config,
    )

    assert original != changed


@pytest.mark.parametrize(
    "protected_cell",
    [
        CellData(
            "=A1+B1",
            CellKind.FORMULA,
        ),
        CellData(
            "#N/A",
            CellKind.ERROR,
        ),
        CellData(float("inf")),
    ],
)
def test_protected_mapped_values_cannot_create_signature(
    sample,
    protected_cell,
):

    cells = list(
        sample.old_a.cells
    )

    cells[2] = protected_cell

    protected_record = replace(
        sample.old_a,
        cells=tuple(cells),
    )

    protected_workbook = replace(
        sample.old_data,
        records=(
            protected_record,
            *sample.old_data.records[1:],
        ),
    )

    with pytest.raises(NotComparableError):

        build_record_signature(
            protected_workbook,
            protected_record,
            sample.plan,
            sample.config,
        )


def test_unmapped_formula_does_not_block_signature(sample):

    original = build_record_signature(
        sample.old_data,
        sample.old_a,
        sample.plan,
        sample.config,
    )

    cells = list(
        sample.old_a.cells
    )

    cells[5] = CellData(
        "=A1",
        CellKind.FORMULA,
    )

    changed_record = replace(
        sample.old_a,
        cells=tuple(cells),
    )

    changed_workbook = replace(
        sample.old_data,
        records=(
            changed_record,
            *sample.old_data.records[1:],
        ),
    )

    changed = build_record_signature(
        changed_workbook,
        changed_record,
        sample.plan,
        sample.config,
    )

    assert original == changed


def test_numeric_tolerance_does_not_merge_exact_signatures(
    sample,
):

    rules = list(
        sample.config.field_rules
    )

    rules[1] = replace(
        rules[1],
        numeric_tolerance=Decimal("0.01"),
    )

    config = replace(
        sample.config,
        field_rules=tuple(rules),
    )

    plan = build_column_mapping_plan(
        sample.old_data,
        sample.new_data,
        sample.mapping_data,
        config,
    )

    cells = list(
        sample.new_a.cells
    )

    cells[1] = CellData(
        Decimal("100.001")
    )

    changed_record = replace(
        sample.new_a,
        cells=tuple(cells),
    )

    new_records = list(
        sample.new_data.records
    )

    new_records[1] = changed_record

    changed_workbook = replace(
        sample.new_data,
        records=tuple(new_records),
    )

    old_signature = build_record_signature(
        sample.old_data,
        sample.old_a,
        plan,
        config,
    )

    new_signature = build_record_signature(
        changed_workbook,
        changed_record,
        plan,
        config,
    )

    fields = compare_record_fields(
        sample.old_data,
        changed_workbook,
        sample.old_a,
        changed_record,
        plan,
        config,
    )

    assert fields[1].status == WITHIN_TOLERANCE

    assert old_signature != new_signature


# ==========================================================
# 26. FIELD COMPARISON SUMMARIES
# ==========================================================

def test_matched_record_summary(sample):

    summary = summarize_field_comparisons(
        sample.fields_a
    )

    assert summary == {
        "total_fields": 3,
        "matched_fields": 3,
        "mismatched_fields": 0,
        "within_tolerance_fields": 0,
        "not_comparable_fields": 0,
        "total_differences": 0,
        "all_fields_matched": True,
    }


def test_mismatched_record_summary(sample):

    summary = summarize_field_comparisons(
        sample.fields_c
    )

    assert summary == {
        "total_fields": 3,
        "matched_fields": 1,
        "mismatched_fields": 2,
        "within_tolerance_fields": 0,
        "not_comparable_fields": 0,
        "total_differences": 2,
        "all_fields_matched": False,
    }


def test_empty_field_summary_is_not_fully_matched():

    summary = summarize_field_comparisons(
        ()
    )

    assert summary["total_fields"] == 0

    assert summary["total_differences"] == 0

    assert not summary["all_fields_matched"]


def test_not_comparable_field_count(sample):

    field = compare_mapped_field(
        CellData(
            "=A1",
            CellKind.FORMULA,
        ),
        CellData(100),
        sample.plan.mappings[0],
    )

    summary = summarize_field_comparisons(
        (field,)
    )

    assert summary["not_comparable_fields"] == 1

    assert summary["total_differences"] == 1

    assert not summary["all_fields_matched"]


def test_within_tolerance_field_count(sample):

    mapping = sample.plan.mappings[1]

    rule = replace(
        mapping.rule,
        numeric_tolerance=Decimal("0.01"),
    )

    mapping = replace(
        mapping,
        rule=rule,
    )

    field = compare_mapped_field(
        CellData(Decimal("100")),
        CellData(Decimal("100.001")),
        mapping,
    )

    summary = summarize_field_comparisons(
        (field,)
    )

    assert summary["within_tolerance_fields"] == 1

    assert summary["matched_fields"] == 0

    assert summary["total_differences"] == 1

    assert not summary["all_fields_matched"]


def test_duplicate_field_summary_entries_rejected(sample):

    with pytest.raises(ValueComparisonError):

        summarize_field_comparisons(
            (
                sample.fields_a[0],
                sample.fields_a[0],
            )
        )


def test_invalid_field_summary_collection_rejected(sample):

    with pytest.raises(ValueComparisonError):

        summarize_field_comparisons(
            list(sample.fields_a)
        )


# ==========================================================
# 27. FIELD DIFFERENCE PREVIEWS
# ==========================================================

def test_difference_preview_contains_mismatches_only(sample):

    preview = get_field_difference_preview(
        sample.fields_c
    )

    assert len(preview) == 2

    assert tuple(
        row["Old Column"]
        for row in preview
    ) == (
        "rate",
        "amount",
    )


def test_full_preview_contains_all_mapped_fields(sample):

    preview = get_field_difference_preview(
        sample.fields_c,
        differences_only=False,
    )

    assert len(preview) == 3


def test_matched_record_has_empty_difference_preview(sample):

    assert get_field_difference_preview(
        sample.fields_a
    ) == ()


def test_preview_preserves_original_values(sample):

    preview = get_field_difference_preview(
        sample.fields_c
    )

    assert preview[0]["Old Value"] == 200

    assert preview[0]["New Value"] == 220

    assert preview[1]["Old Value"] == 1000

    assert preview[1]["New Value"] == 1100


def test_preview_preserves_physical_column_positions(sample):

    preview = get_field_difference_preview(
        sample.fields_c
    )

    assert preview[0]["Old Excel Column"] == 4

    assert preview[0]["New Excel Column"] == 2


def test_preview_preserves_numeric_difference_as_text(sample):

    preview = get_field_difference_preview(
        sample.fields_c
    )

    assert preview[0]["Numeric Difference"] == "20"

    assert preview[1]["Numeric Difference"] == "100"


def test_preview_retains_exact_xml_representations(sample):

    field = compare_mapped_field(
        CellData(
            1250.1234567890123,
            raw_numeric_text="1250.12345678901234567",
        ),
        CellData(
            1250.1234567890123,
            raw_numeric_text="1250.12345678901234568",
        ),
        sample.plan.mappings[1],
    )

    preview = get_field_difference_preview(
        (field,)
    )

    assert (
        preview[0]["Old Raw Numeric Value"]
        == "1250.12345678901234567"
    )

    assert (
        preview[0]["New Raw Numeric Value"]
        == "1250.12345678901234568"
    )

    assert Decimal(
        preview[0]["Numeric Difference"]
    ) == Decimal("1E-17")


def test_preview_retains_protected_cell_information(sample):

    field = compare_mapped_field(
        CellData(
            "=A1",
            CellKind.FORMULA,
        ),
        CellData(100),
        sample.plan.mappings[0],
    )

    preview = get_field_difference_preview(
        (field,)
    )

    assert preview[0]["Old Value"] == "=A1"

    assert (
        preview[0]["Old Cell Kind"]
        == CellKind.FORMULA.value
    )

    assert (
        preview[0]["Status"]
        == NOT_COMPARABLE.value
    )

    assert preview[0]["Numeric Difference"] is None


def test_invalid_preview_flag_rejected(sample):

    with pytest.raises(ValueComparisonError):

        get_field_difference_preview(
            sample.fields_c,
            differences_only="True",
        )


# ==========================================================
# 28. INVALID COMPARISON INPUTS
# ==========================================================

@pytest.mark.parametrize(
    "invalid_cell",
    [
        None,
        100,
        "100",
        {},
        [],
    ],
)
def test_invalid_cell_model_rejected(invalid_cell):

    with pytest.raises(ValueComparisonError):

        compare_cells(
            invalid_cell,
            CellData(100),
        )


def test_invalid_comparison_type_rejected():

    with pytest.raises(ValueComparisonError):

        compare_cells(
            CellData(100),
            CellData(100),
            comparison_type="Exact",
        )


def test_invalid_identifier_flag_rejected():

    with pytest.raises(ValueComparisonError):

        compare_cells(
            CellData(100),
            CellData(100),
            identifier="True",
        )


def test_invalid_record_signature_workbook_rejected(sample):

    with pytest.raises(ValueComparisonError):

        build_record_signature(
            None,
            sample.old_a,
            sample.plan,
            sample.config,
        )


def test_invalid_record_signature_plan_rejected(sample):

    with pytest.raises(ValueComparisonError):

        build_record_signature(
            sample.old_data,
            sample.old_a,
            None,
            sample.config,
        )


def test_invalid_record_signature_config_rejected(sample):

    with pytest.raises(ValueComparisonError):

        build_record_signature(
            sample.old_data,
            sample.old_a,
            sample.plan,
            "invalid",
        )


# ==========================================================
# 29. ORIGINAL WORKBOOK AND RECORD PROTECTION
# ==========================================================

def test_original_old_workbook_hash_unchanged(sample):

    compare_record_fields(
        sample.old_data,
        sample.new_data,
        sample.old_c,
        sample.new_c,
        sample.plan,
        sample.config,
    )

    assert calculate_fingerprint(
        sample.old_content
    ) == sample.old_hash


def test_original_new_workbook_hash_unchanged(sample):

    assert calculate_fingerprint(
        sample.new_content
    ) == sample.new_hash


def test_original_mapping_workbook_hash_unchanged(sample):

    assert calculate_fingerprint(
        sample.mapping_content
    ) == sample.mapping_hash


def test_complete_original_old_records_unchanged(sample):

    original = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        "Data",
    )

    assert sample.old_data == original


def test_complete_original_new_records_unchanged(sample):

    original = read_new_workbook(
        sample.new_content,
        "new.xlsx",
        "Data",
    )

    assert sample.new_data == original


def test_complete_original_mapping_records_unchanged(sample):

    original = read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        "Data",
    )

    assert sample.mapping_data == original


def test_original_row_order_preserved(sample):

    assert tuple(
        record.cells[1].value
        for record in sample.old_data.records
    ) == (
        "A", "B", "C", "A"
    )

    assert tuple(
        record.cells[2].value
        for record in sample.new_data.records
    ) == (
        "C", "A", "B", "A"
    )


def test_original_physical_rows_preserved(sample):

    assert sample.old_data.excel_rows == (
        2, 3, 4, 5
    )

    assert sample.new_data.excel_rows == (
        2, 3, 4, 5
    )


def test_original_duplicate_occurrences_retained(sample):

    assert sample.old_data.row_count == 4

    assert sample.new_data.row_count == 4

    assert sample.old_a.excel_row == 2

    assert sample.old_duplicate.excel_row == 5


def test_original_numeric_values_preserved(sample):

    assert sample.old_c.cells[3].value == 200

    assert sample.new_c.cells[1].value == 220

    assert sample.old_c.cells[4].value == 1000

    assert sample.new_c.cells[0].value == 1100


def test_original_leading_zero_identifiers_preserved(sample):

    assert sample.old_a.cells[0].value == "00110"

    assert sample.new_a.cells[3].value == "00110"


def test_repeated_comparisons_are_deterministic(sample):

    first = compare_record_fields(
        sample.old_data,
        sample.new_data,
        sample.old_c,
        sample.new_c,
        sample.plan,
        sample.config,
    )

    second = compare_record_fields(
        sample.old_data,
        sample.new_data,
        sample.old_c,
        sample.new_c,
        sample.plan,
        sample.config,
    )

    assert first == second

    assert first == sample.fields_c


def test_comparator_does_not_create_workbook_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        tmp_path.rglob("*")
    )

    fields = compare_record_fields(
        sample.old_data,
        sample.new_data,
        sample.old_c,
        sample.new_c,
        sample.plan,
        sample.config,
    )

    build_record_signature(
        sample.old_data,
        sample.old_c,
        sample.plan,
        sample.config,
    )

    summarize_field_comparisons(
        fields
    )

    get_field_difference_preview(
        fields
    )

    after = set(
        tmp_path.rglob("*")
    )

    assert before == after
