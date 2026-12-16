
"""
ERP Data Matcher - Static Value Mapping Foundation Tests.

Coverage:
    - Mapping type normalization and classification.
    - Enhanced mapping configuration.
    - Immutable mapping data models.
    - Static value safety.
    - Strict value and type comparison.
    - Numeric precision protection.
    - Mapping assignment validation.

All test data is synthetic.

These tests do not modify existing application files,
uploaded workbooks or existing regression tests.
"""

from dataclasses import FrozenInstanceError, replace
from datetime import date, datetime, time, timedelta
from decimal import Decimal

import pytest

from core.general_migration.models import (
    CellData,
    CellKind,
    WorkbookReference,
    WorkbookRole,
    GeneralMigrationError,
)

from core.static_value_mapping.mapping_types import (
    MappingType,
    MappingTypeError,
    normalize_mapping_type,
    is_valid_mapping_type,
    is_source_mapping,
    is_static_mapping,
)

from core.static_value_mapping.models import (
    EnhancedMappingConfig,
    EnhancedColumnMapping,
    EnhancedMappingData,
    StaticMappingModelError,
)

from core.static_value_mapping.value_safety import (
    StaticValueSafetyError,
    StaticValueSafetyResult,
    inspect_static_value,
    validate_static_value,
    validate_static_assignment,
    validate_all_static_assignments,
    strict_static_cells_equal,
    get_static_lossless_text,
)


MODEL_ERRORS = (
    StaticMappingModelError,
    GeneralMigrationError,
)


# ==========================================================
# 1. SYNTHETIC TEST FIXTURES
# ==========================================================

@pytest.fixture
def mapping_reference():

    return WorkbookReference(
        filename="synthetic_mapping.xlsx",
        sheet_name="Mapping",
        role=WorkbookRole.MAPPING,
    )


@pytest.fixture
def normal_mapping():

    return EnhancedColumnMapping(
        mapping_excel_row=2,
        destination_column_name="Purchase ID",
        source_column_name="po_id",
    )


@pytest.fixture
def zero_mapping():

    return EnhancedColumnMapping(
        mapping_excel_row=3,
        destination_column_name="Supplier Item",
        mapping_type=MappingType.STATIC,
        static_cell=CellData(value=0),
    )


@pytest.fixture
def blank_mapping():

    return EnhancedColumnMapping(
        mapping_excel_row=4,
        destination_column_name="Remarks",
        mapping_type=MappingType.STATIC,
        static_cell=CellData(value=None),
    )


# ==========================================================
# 2. MAPPING TYPE NORMALIZATION
# ==========================================================

@pytest.mark.parametrize(
    "value,expected",
    [
        (None, MappingType.MAP),
        ("", MappingType.MAP),
        ("   ", MappingType.MAP),
        ("Map", MappingType.MAP),
        ("map", MappingType.MAP),
        ("MAP", MappingType.MAP),
        (" Map ", MappingType.MAP),
        ("Static", MappingType.STATIC),
        ("static", MappingType.STATIC),
        ("STATIC", MappingType.STATIC),
        ("Statics", MappingType.STATIC),
        (" statics ", MappingType.STATIC),
        (MappingType.MAP, MappingType.MAP),
        (MappingType.STATIC, MappingType.STATIC),
    ],
)
def test_valid_mapping_types(value, expected):

    assert normalize_mapping_type(value) is expected
    assert is_valid_mapping_type(value)


@pytest.mark.parametrize(
    "value",
    [
        "Unknown",
        "Mapping",
        "Constant",
        "Calculate",
        "0",
        0,
        1,
        False,
        True,
        10.5,
        [],
        {},
    ],
)
def test_invalid_mapping_types(value):

    assert not is_valid_mapping_type(value)

    with pytest.raises(MappingTypeError):

        normalize_mapping_type(value)


@pytest.mark.parametrize(
    "value,source_expected,static_expected",
    [
        (None, True, False),
        ("Map", True, False),
        ("map", True, False),
        ("Static", False, True),
        ("Statics", False, True),
        (" STATIC ", False, True),
    ],
)
def test_mapping_type_classification(
    value,
    source_expected,
    static_expected,
):

    assert is_source_mapping(value) is source_expected
    assert is_static_mapping(value) is static_expected


# ==========================================================
# 3. CONFIGURATION VALIDATION
# ==========================================================

def test_default_configuration():

    config = EnhancedMappingConfig(1, 2, 3)

    assert config.mapping_source_column == 1
    assert config.mapping_destination_column == 2
    assert config.mapping_type_column == 3

    assert config.case_sensitive_headers is True
    assert config.trim_header_whitespace is False
    assert config.block_missing_source_columns is False


@pytest.mark.parametrize(
    "positions",
    [
        (1, 1, 3),
        (1, 2, 2),
        (1, 2, 1),
        (0, 2, 3),
        (1, 0, 3),
        (1, 2, 0),
        (-1, 2, 3),
        (True, 2, 3),
        (1, False, 3),
        (1, 2, True),
        (16385, 2, 3),
        (1, 16385, 3),
        (1, 2, 16385),
        ("1", 2, 3),
        (1.0, 2, 3),
    ],
)
def test_invalid_configuration_positions(positions):

    with pytest.raises(MODEL_ERRORS):

        EnhancedMappingConfig(*positions)


@pytest.mark.parametrize(
    "field",
    [
        "case_sensitive_headers",
        "trim_header_whitespace",
        "block_missing_source_columns",
    ],
)
@pytest.mark.parametrize(
    "value",
    [0, 1, "True", None],
)
def test_invalid_configuration_flags(field, value):

    with pytest.raises(StaticMappingModelError):

        EnhancedMappingConfig(
            1, 2, 3,
            **{field: value},
        )


# ==========================================================
# 4. STANDARD MAPPING MODELS
# ==========================================================

def test_standard_mapping(normal_mapping):

    assert normal_mapping.is_source_mapping
    assert not normal_mapping.is_static_mapping
    assert not normal_mapping.is_blank_static

    assert normal_mapping.mapping_type is MappingType.MAP
    assert normal_mapping.source_column_name == "po_id"
    assert normal_mapping.static_cell is None


@pytest.mark.parametrize(
    "changes",
    [
        {"static_cell": CellData(value=0)},
        {"static_cell": CellData(value=None)},
        {"mapping_type": "Map"},
        {"mapping_type": "Static"},
        {"source_column_name": 0},
        {"destination_column_name": None},
        {"mapping_excel_row": 0},
        {"mapping_excel_row": True},
        {"source_excel_column": 0},
        {"destination_excel_column": 16385},
    ],
)
def test_invalid_standard_mapping(normal_mapping, changes):

    with pytest.raises(MODEL_ERRORS):

        replace(normal_mapping, **changes)


# ==========================================================
# 5. STATIC VALUE DATA MODELS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        0,
        1,
        -100,
        25.75,
        "AED",
        "Draft",
        "000123",
        "0",
        True,
        False,
        None,
        date(2026, 12, 15),
        datetime(2026, 12, 15),
        time(10, 30),
        timedelta(days=1),
        Decimal("12.50"),
    ],
)
def test_static_value_types(value):

    cell = CellData(value=value)

    mapping = EnhancedColumnMapping(
        mapping_excel_row=2,
        destination_column_name="Static Field",
        mapping_type=MappingType.STATIC,
        static_cell=cell,
    )

    assert mapping.is_static_mapping
    assert not mapping.is_source_mapping
    assert mapping.static_cell is cell

    assert type(mapping.static_cell.value) is type(value)
    assert mapping.static_cell.value == value
    assert mapping.is_blank_static is (value is None)

    assert mapping.source_column_name == ""
    assert mapping.source_excel_column is None


@pytest.mark.parametrize(
    "changes",
    [
        {"static_cell": None},
        {"static_cell": 0},
        {"source_column_name": "po_id"},
        {"source_column_name": " "},
        {"source_excel_column": 1},
        {"destination_column_name": ""},
        {"destination_column_name": "   "},
        {
            "static_cell": CellData(
                value="=1+1",
                kind=CellKind.FORMULA,
            )
        },
        {
            "static_cell": CellData(
                value="#REF!",
                kind=CellKind.ERROR,
            )
        },
        {"mapping_type": MappingType.MAP},
    ],
)
def test_invalid_static_mapping(zero_mapping, changes):

    with pytest.raises(MODEL_ERRORS):

        replace(zero_mapping, **changes)


# ==========================================================
# 6. MAPPING WORKBOOK COLLECTIONS
# ==========================================================

def test_mapping_collection(
    mapping_reference,
    normal_mapping,
    zero_mapping,
    blank_mapping,
):

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(
            normal_mapping,
            zero_mapping,
            blank_mapping,
        ),
    )

    assert data.mapping_count == 3
    assert data.source_mapping_count == 1
    assert data.static_mapping_count == 2
    assert data.blank_static_count == 1
    assert data.has_static_mappings

    summary = data.summary()

    assert summary["total_mappings"] == 3
    assert summary["source_mappings"] == 1
    assert summary["static_mappings"] == 2
    assert summary["blank_static_mappings"] == 1


def test_empty_mapping_collection(mapping_reference):

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(),
    )

    assert data.mapping_count == 0
    assert not data.has_static_mappings


@pytest.mark.parametrize(
    "scenario",
    [
        "reverse_order",
        "duplicate_row",
        "list_instead_of_tuple",
        "invalid_mapping_object",
        "wrong_workbook_role",
        "invalid_reference",
        "row_before_data_start",
    ],
)
def test_invalid_mapping_collection(
    scenario,
    mapping_reference,
    normal_mapping,
    zero_mapping,
):

    reference = mapping_reference
    mappings = (normal_mapping, zero_mapping)

    if scenario == "reverse_order":

        mappings = (zero_mapping, normal_mapping)

    elif scenario == "duplicate_row":

        mappings = (normal_mapping, normal_mapping)

    elif scenario == "list_instead_of_tuple":

        mappings = [normal_mapping]

    elif scenario == "invalid_mapping_object":

        mappings = (None,)

    elif scenario == "wrong_workbook_role":

        reference = replace(
            reference,
            role=WorkbookRole.SOURCE,
        )

    elif scenario == "invalid_reference":

        reference = None

    elif scenario == "row_before_data_start":

        reference = replace(
            reference,
            data_start_row=5,
        )

    with pytest.raises(MODEL_ERRORS):

        EnhancedMappingData(
            reference=reference,
            mappings=mappings,
        )


def test_duplicate_destination_retained(
    mapping_reference,
    zero_mapping,
):

    repeated = replace(
        zero_mapping,
        mapping_excel_row=4,
    )

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(zero_mapping, repeated),
    )

    # Conflict resolution belongs to the mapping engine.

    assert data.mapping_count == 2


# ==========================================================
# 7. SAFE STATIC VALUES
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        0,
        1,
        -100,
        25.75,
        "AED",
        "Draft",
        "000123",
        "0",
        True,
        False,
        None,
        date(2026, 12, 15),
        datetime(2026, 12, 15, 10, 30),
        time(10, 30),
        timedelta(days=1),
        Decimal("12.50"),
        "Supplier Name",
        "  Text with spaces  ",
    ],
)
def test_safe_static_values(value):

    cell = CellData(value=value)

    result = validate_static_value(cell)

    assert result.is_valid
    assert result.error is None

    assert type(cell.value) is type(value)
    assert cell.value == value


# ==========================================================
# 8. UNSAFE STATIC VALUES
# ==========================================================

@pytest.mark.parametrize(
    "cell",
    [
        CellData(value=float("nan")),
        CellData(value=float("inf")),
        CellData(value=float("-inf")),
        CellData(value=Decimal("NaN")),
        CellData(value=Decimal("Infinity")),
        CellData(value=""),
        CellData(value="A\x00B"),
        CellData(value="A" * 32768),
        CellData(value=date(1899, 12, 31)),
        CellData(value=time(10, 30, 0, 1)),
        CellData(value=timedelta(days=-1)),
        CellData(
            value="=1+1",
            kind=CellKind.FORMULA,
        ),
        CellData(
            value="#REF!",
            kind=CellKind.ERROR,
        ),
        CellData(value="=SUM(A1:A5)"),
        CellData(value="  =1+1"),
    ],
)
def test_unsafe_static_values(cell):

    result = inspect_static_value(cell)

    assert not result.is_valid
    assert result.error is not None
    assert not result.requires_lossless_text

    with pytest.raises(StaticValueSafetyError):

        validate_static_value(cell)


# ==========================================================
# 9. STRICT STATIC VALUE COMPARISON
# ==========================================================

@pytest.mark.parametrize(
    "expected,actual,outcome",
    [
        (CellData(value=0), CellData(value=0), True),
        (CellData(value=0), CellData(value="0"), False),
        (CellData(value=0), CellData(value=False), False),
        (CellData(value=1), CellData(value=True), False),
        (CellData(value=1), CellData(value=1.0), False),
        (CellData(value=0), CellData(value=None), False),
        (CellData(value="000123"), CellData(value=123), False),
        (CellData(value="AED"), CellData(value="aed"), False),
        (CellData(value="AED"), CellData(value="AED"), True),
        (CellData(value=False), CellData(value=False), True),
        (CellData(value=None), CellData(value=None), True),
        (CellData(value=" A "), CellData(value="A"), False),
        (
            CellData(value=0, number_format="General"),
            CellData(value=0, number_format="@"),
            False,
        ),
        (
            CellData(value=Decimal("1.0")),
            CellData(value=Decimal("1.00")),
            False,
        ),
        (
            CellData(value=-0.0),
            CellData(value=0.0),
            False,
        ),
        (
            CellData(value="=1+1"),
            CellData(value="=1+1"),
            False,
        ),
        (None, CellData(value=0), False),
        (CellData(value=0), None, False),
    ],
)
def test_strict_static_comparison(
    expected,
    actual,
    outcome,
):

    assert strict_static_cells_equal(
        expected,
        actual,
    ) is outcome


# ==========================================================
# 10. NUMERIC PRECISION
# ==========================================================

@pytest.mark.parametrize(
    "value,expected_text",
    [
        (12345678901234567, "12345678901234567"),
        (-12345678901234567, "-12345678901234567"),
        (-0.0, "-0.0"),
        (Decimal("12.500"), "12.500"),
        (Decimal("1E+400"), "1E+400"),
    ],
)
def test_lossless_numeric_representation(
    value,
    expected_text,
):

    cell = CellData(value=value)

    result = validate_static_value(cell)

    assert result.is_valid
    assert result.requires_lossless_text
    assert result.precision_warning is not None

    assert get_static_lossless_text(cell) == expected_text

    # The original value must remain unchanged.

    assert cell.value is value


@pytest.mark.parametrize(
    "value",
    [
        0,
        1,
        -100,
        25.75,
        True,
        False,
        "000123",
        "AED",
        None,
    ],
)
def test_no_unnecessary_numeric_fallback(value):

    cell = CellData(value=value)

    result = validate_static_value(cell)

    assert result.is_valid
    assert not result.requires_lossless_text
    assert result.precision_warning is None

    assert get_static_lossless_text(cell) is None


# ==========================================================
# 11. STATIC ASSIGNMENT VALIDATION
# ==========================================================

def test_valid_static_assignment(zero_mapping):

    assert validate_static_assignment(
        zero_mapping
    ).is_valid


def test_blank_static_assignment(blank_mapping):

    assert validate_static_assignment(
        blank_mapping
    ).is_valid


def test_reject_source_assignment(normal_mapping):

    with pytest.raises(StaticValueSafetyError):

        validate_static_assignment(normal_mapping)


def test_reject_unsafe_static_assignment(zero_mapping):

    unsafe = replace(
        zero_mapping,
        static_cell=CellData(value=float("inf")),
    )

    with pytest.raises(
        StaticValueSafetyError,
        match="Mapping workbook row 3:",
    ):

        validate_static_assignment(unsafe)


def test_validate_all_static_assignments(
    mapping_reference,
    normal_mapping,
    zero_mapping,
    blank_mapping,
):

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(
            normal_mapping,
            zero_mapping,
            blank_mapping,
        ),
    )

    results = validate_all_static_assignments(data)

    assert len(results) == 2

    assert tuple(
        row for row, result in results
    ) == (3, 4)

    assert all(
        result.is_valid
        for row, result in results
    )


def test_validate_all_blocks_unsafe_assignment(
    mapping_reference,
    zero_mapping,
):

    unsafe = replace(
        zero_mapping,
        mapping_excel_row=4,
        static_cell=CellData(value="=1+1"),
    )

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(zero_mapping, unsafe),
    )

    with pytest.raises(
        StaticValueSafetyError,
        match="Mapping workbook row 4:",
    ):

        validate_all_static_assignments(data)


def test_no_static_assignments(
    mapping_reference,
    normal_mapping,
):

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(normal_mapping,),
    )

    assert validate_all_static_assignments(data) == ()


# ==========================================================
# 12. SAFETY RESULT PROTECTION
# ==========================================================

@pytest.mark.parametrize(
    "kwargs",
    [
        {"is_valid": 1},
        {"is_valid": False},
        {"is_valid": True, "error": "Unexpected"},
        {
            "is_valid": True,
            "requires_lossless_text": True,
        },
        {
            "is_valid": True,
            "precision_warning": "Warning",
        },
        {
            "is_valid": False,
            "error": "Invalid",
            "precision_warning": "Warning",
            "requires_lossless_text": True,
        },
        {
            "is_valid": False,
            "error": "",
        },
        {
            "is_valid": True,
            "requires_lossless_text": 1,
        },
    ],
)
def test_invalid_safety_result(kwargs):

    with pytest.raises(StaticValueSafetyError):

        StaticValueSafetyResult(**kwargs)


@pytest.mark.parametrize(
    "value",
    [None, 0, False, "AED", [], {}],
)
def test_invalid_static_cell_input(value):

    result = inspect_static_value(value)

    assert not result.is_valid

    with pytest.raises(StaticValueSafetyError):

        validate_static_value(value)


def test_invalid_assignment_input():

    with pytest.raises(StaticValueSafetyError):

        validate_static_assignment(None)


def test_invalid_mapping_data_input():

    with pytest.raises(StaticValueSafetyError):

        validate_all_static_assignments(None)


# ==========================================================
# 13. IMMUTABILITY
# ==========================================================

def test_configuration_is_immutable():

    config = EnhancedMappingConfig(1, 2, 3)

    with pytest.raises(FrozenInstanceError):

        config.mapping_source_column = 5


def test_mapping_is_immutable(zero_mapping):

    with pytest.raises(FrozenInstanceError):

        zero_mapping.destination_column_name = "Changed"


def test_mapping_collection_is_immutable(
    mapping_reference,
    zero_mapping,
):

    data = EnhancedMappingData(
        reference=mapping_reference,
        mappings=(zero_mapping,),
    )

    with pytest.raises(FrozenInstanceError):

        data.mappings = ()


def test_safety_result_is_immutable():

    result = StaticValueSafetyResult(
        is_valid=True,
    )

    with pytest.raises(FrozenInstanceError):

        result.is_valid = False


def test_static_cell_is_immutable(zero_mapping):

    with pytest.raises(FrozenInstanceError):

        zero_mapping.static_cell.value = 999
