
"""
ERP Matcher - Automated Exact Matching Tests.

Tests safe normalization, exact matching, duplicate
handling, missing values, data types, formula protection,
Excel row references and mapping fallback eligibility.

All Excel workbooks are generated in memory.
No confidential ERP data is required.
"""

from __future__ import annotations

from datetime import date, datetime, time, timedelta
from decimal import Decimal
from io import BytesIO

import pandas as pd
import pytest

from openpyxl import Workbook

from core.excel_reader import SheetData, read_sheet

from core.name_matcher import (
    MatchingError,
    NormalizationConfig,
    SourceIndex,
    MatchResult,
    STATUS_INVALID_COMPARISON,
    STATUS_INVALID_SOURCE,
    is_missing_value,
    is_invalid_number,
    normalize_text,
    normalize_value,
    value_signature,
    is_protected_cell,
    build_source_index,
    find_exact_match,
    match_destination_row,
    get_source_index_summary,
)

from config.settings import (
    METHOD_EXACT,
    METHOD_NONE,
    STATUS_EXACT_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_MISSING_SOURCE,
    STATUS_MISSING_COMPARISON,
)


# ==========================================================
# 1. TEST WORKBOOK HELPERS
# ==========================================================

def create_sheet_data(
    rows: list[list],
    headers: tuple[str, ...] = ("Name", "ID"),
    filename: str = "test.xlsx",
    sheet_name: str = "Data",
    cell_formats: dict[str, str] | None = None,
    text_cells: tuple[str, ...] = (),
) -> SheetData:
    """
    Create an Excel workbook in memory and read it
    through the existing Excel reader.

    This ensures realistic Excel data types and
    physical row references are used.
    """

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = sheet_name

    sheet.append(list(headers))

    for row in rows:

        sheet.append(row)

    # Apply optional Excel number formats.

    if cell_formats:

        for coordinate, number_format in (
            cell_formats.items()
        ):

            sheet[coordinate].number_format = (
                number_format
            )

    # Force selected cells to remain literal text.
    # Useful when testing strings that look like formulas.

    for coordinate in text_cells:

        sheet[coordinate].data_type = "s"

    buffer = BytesIO()

    try:

        workbook.save(buffer)

        content = buffer.getvalue()

    finally:

        workbook.close()

        buffer.close()

    return read_sheet(
        content=content,
        filename=filename,
        sheet_name=sheet_name,
        header_row=1,
    )


def create_source_index(
    rows: list[list],
    headers: tuple[str, ...] = ("Name", "ID"),
) -> SourceIndex:
    """Create a source lookup index from test records."""

    source = create_sheet_data(
        rows=rows,
        headers=headers,
        filename="source.xlsx",
    )

    return build_source_index(
        source=source,
        comparison_column=headers[0],
        retrieval_column=headers[1],
    )


# ==========================================================
# 2. REUSABLE TEST FIXTURE
# ==========================================================

@pytest.fixture
def sample_source_index() -> SourceIndex:
    """Create a standard source index."""

    return create_source_index(
        [
            ["ABC Trading LLC", "0005522"],
            ["Global Industries", "0005523"],
            ["XYZ Solutions", "0005524"],
            ["Sunrise Trading", "0005525"],
        ]
    )


# ==========================================================
# CATEGORY 1 - NORMALIZATION
# 10 TESTS
# ==========================================================


# ==========================================================
# TEST 01 - CASE NORMALIZATION
# ==========================================================

def test_case_normalization():

    assert normalize_value(
        "ABC Trading LLC"
    ) == normalize_value(
        "abc trading llc"
    )

    assert normalize_value(
        "ABC Trading LLC"
    ) == (
        "text",
        "abc trading llc",
    )


# ==========================================================
# TEST 02 - LEADING AND TRAILING SPACES
# ==========================================================

def test_trim_whitespace():

    assert normalize_value(
        "   ABC Trading LLC   "
    ) == normalize_value(
        "ABC Trading LLC"
    )

    assert normalize_text(
        "  Hello  "
    ) == "hello"


# ==========================================================
# TEST 03 - REPEATED INTERNAL SPACES
# ==========================================================

def test_normalize_internal_spaces():

    assert normalize_value(
        "ABC    Trading    LLC"
    ) == normalize_value(
        "ABC Trading LLC"
    )

    assert normalize_value(
        "ABC\tTrading\nLLC"
    ) == (
        "text",
        "abc trading llc",
    )


# ==========================================================
# TEST 04 - UNICODE NORMALIZATION
# ==========================================================

def test_unicode_normalization():

    composed = "Caf\u00e9"

    decomposed = "Cafe\u0301"

    assert normalize_value(
        composed
    ) == normalize_value(
        decomposed
    )

    # Compatibility characters must not be
    # automatically converted into plain numbers.

    assert normalize_value(
        "①"
    ) != normalize_value(
        "1"
    )


# ==========================================================
# TEST 05 - PUNCTUATION AND SUFFIX PROTECTION
# ==========================================================

def test_preserve_punctuation_and_suffixes():

    assert normalize_value(
        "ABC-LLC"
    ) != normalize_value(
        "ABC LLC"
    )

    assert normalize_value(
        "ABC LLC"
    ) != normalize_value(
        "ABC LTD"
    )

    assert normalize_value(
        "ABC LLC"
    ) != normalize_value(
        "ABC"
    )

    assert normalize_value(
        "ABC & XYZ"
    ) != normalize_value(
        "ABC XYZ"
    )


# ==========================================================
# TEST 06 - LEADING ZERO PRESERVATION
# ==========================================================

def test_normalization_preserves_leading_zeros():

    assert normalize_value(
        "0005522"
    ) == (
        "text",
        "0005522",
    )

    assert normalize_value(
        "0005522"
    ) != normalize_value(
        "5522"
    )

    assert normalize_value(
        "001"
    ) != normalize_value(
        1
    )


# ==========================================================
# TEST 07 - NUMERIC AND TEXT SEPARATION
# ==========================================================

def test_numeric_text_type_separation():

    assert normalize_value(
        5522
    ) == (
        "number",
        Decimal("5522"),
    )

    assert normalize_value(
        "5522"
    ) == (
        "text",
        "5522",
    )

    assert normalize_value(
        5522
    ) != normalize_value(
        "5522"
    )


# ==========================================================
# TEST 08 - NUMERIC EQUIVALENCE
# ==========================================================

def test_numeric_equivalence():

    assert normalize_value(
        5522
    ) == normalize_value(
        5522.0
    )

    assert normalize_value(
        5522
    ) == normalize_value(
        Decimal("5522.00")
    )

    assert normalize_value(
        25.75
    ) == normalize_value(
        Decimal("25.75")
    )

    assert normalize_value(
        25.75
    ) != normalize_value(
        25.76
    )


# ==========================================================
# TEST 09 - BOOLEAN AND DATE TYPE SAFETY
# ==========================================================

def test_boolean_and_date_type_safety():

    assert normalize_value(
        True
    ) == (
        "boolean",
        True,
    )

    assert normalize_value(
        True
    ) != normalize_value(
        1
    )

    assert normalize_value(
        False
    ) != normalize_value(
        0
    )

    assert normalize_value(
        date(2026, 1, 7)
    ) == (
        "date",
        "2026-01-07",
    )

    assert normalize_value(
        date(2026, 1, 7)
    ) != normalize_value(
        datetime(2026, 1, 7)
    )

    assert normalize_value(
        time(10, 30)
    ) == (
        "time",
        "10:30:00",
    )

    assert normalize_value(
        timedelta(hours=2)
    ) == (
        "duration",
        timedelta(hours=2),
    )


# ==========================================================
# TEST 10 - CUSTOM NORMALIZATION CONFIGURATION
# ==========================================================

def test_custom_normalization_configuration():

    strict_config = NormalizationConfig(
        normalize_case=False,
        trim_whitespace=False,
        normalize_internal_spaces=False,
        normalize_unicode=False,
    )

    assert normalize_value(
        " ABC  LLC ",
        strict_config,
    ) == (
        "text",
        " ABC  LLC ",
    )

    assert normalize_value(
        "ABC LLC",
        strict_config,
    ) != normalize_value(
        "abc llc",
        strict_config,
    )

    source = create_sheet_data(
        [
            ["ABC LLC", "001"],
        ]
    )

    index = build_source_index(
        source,
        "Name",
        "ID",
        config=strict_config,
    )

    result = find_exact_match(
        "abc llc",
        index,
    )

    assert result.status == STATUS_UNMATCHED


# ==========================================================
# CATEGORY 2 - EXACT MATCHING
# 6 TESTS
# ==========================================================


# ==========================================================
# TEST 11 - UNIQUE EXACT MATCH
# ==========================================================

def test_unique_exact_match(
    sample_source_index,
):

    result = find_exact_match(
        "ABC Trading LLC",
        sample_source_index,
    )

    assert isinstance(result, MatchResult)

    assert result.status == STATUS_EXACT_MATCH

    assert result.method == METHOD_EXACT

    assert result.is_matched is True

    assert result.is_ambiguous is False

    assert result.retrieved_value == "0005522"

    assert result.source_comparison_value == (
        "ABC Trading LLC"
    )

    assert result.source_rows == (2,)

    assert result.duplicate_count == 0

    assert result.can_try_mapping is False


# ==========================================================
# TEST 12 - NORMALIZED EXACT MATCH
# ==========================================================

def test_normalized_exact_match(
    sample_source_index,
):

    result = find_exact_match(
        "  abc   TRADING   llc  ",
        sample_source_index,
    )

    assert result.status == STATUS_EXACT_MATCH

    assert result.retrieved_value == "0005522"

    assert result.normalized_key == (
        "text",
        "abc trading llc",
    )

    assert result.source_rows == (2,)


# ==========================================================
# TEST 13 - NO EXACT MATCH
# ==========================================================

def test_no_exact_match(
    sample_source_index,
):

    result = find_exact_match(
        "Unknown Company",
        sample_source_index,
    )

    assert result.status == STATUS_UNMATCHED

    assert result.method == METHOD_NONE

    assert result.retrieved_value is None

    assert result.source_rows == ()

    assert result.is_matched is False

    assert result.can_try_mapping is True


# ==========================================================
# TEST 14 - NO FUZZY MATCHING
# ==========================================================

def test_no_automatic_fuzzy_matching(
    sample_source_index,
):

    result = find_exact_match(
        "ABC Tradng LLC",
        sample_source_index,
    )

    assert result.status == STATUS_UNMATCHED

    assert result.retrieved_value is None

    assert result.can_try_mapping is True


# ==========================================================
# TEST 15 - NUMERIC COMPARISON VALUES
# ==========================================================

def test_numeric_comparison_values():

    index = create_source_index(
        [
            [5522, "CUSTOMER-A"],
            ["5522", "CUSTOMER-B"],
            ["0005522", "CUSTOMER-C"],
        ]
    )

    numeric_result = find_exact_match(
        5522,
        index,
    )

    text_result = find_exact_match(
        "5522",
        index,
    )

    padded_result = find_exact_match(
        "0005522",
        index,
    )

    assert numeric_result.retrieved_value == (
        "CUSTOMER-A"
    )

    assert text_result.retrieved_value == (
        "CUSTOMER-B"
    )

    assert padded_result.retrieved_value == (
        "CUSTOMER-C"
    )

    assert index.unique_key_count == 3


# ==========================================================
# TEST 16 - ORIGINAL RETRIEVED VALUE PRESERVATION
# ==========================================================

def test_original_retrieved_value_preservation():

    index = create_source_index(
        [
            ["Company A", "  AbC-0001  "],
            ["Company B", 5522],
            ["Company C", 25.75],
            ["Company D", False],
        ]
    )

    text_result = find_exact_match(
        "Company A",
        index,
    )

    number_result = find_exact_match(
        "Company B",
        index,
    )

    decimal_result = find_exact_match(
        "Company C",
        index,
    )

    boolean_result = find_exact_match(
        "Company D",
        index,
    )

    assert text_result.retrieved_value == (
        "  AbC-0001  "
    )

    assert type(
        text_result.retrieved_value
    ) is str

    assert number_result.retrieved_value == 5522

    assert type(
        number_result.retrieved_value
    ) is int

    assert decimal_result.retrieved_value == 25.75

    assert type(
        decimal_result.retrieved_value
    ) is float

    assert boolean_result.retrieved_value is False


# ==========================================================
# CATEGORY 3 - DUPLICATE HANDLING
# 6 TESTS
# ==========================================================


# ==========================================================
# TEST 17 - DUPLICATE IDENTICAL VALUES
# ==========================================================

def test_duplicate_identical_values():

    index = create_source_index(
        [
            ["ABC LLC", "0001"],
            ["ABC LLC", "0001"],
            ["ABC LLC", "0001"],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_EXACT_MATCH

    assert result.retrieved_value == "0001"

    assert result.source_rows == (
        2,
        3,
        4,
    )

    assert result.duplicate_count == 2

    assert index.duplicate_key_count == 1

    assert index.duplicate_row_count == 2


# ==========================================================
# TEST 18 - CONFLICTING DUPLICATE VALUES
# ==========================================================

def test_conflicting_duplicate_values():

    index = create_source_index(
        [
            ["ABC LLC", "0001"],
            ["ABC LLC", "0002"],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_AMBIGUOUS

    assert result.is_ambiguous is True

    assert result.is_matched is False

    assert result.retrieved_value is None

    assert result.source_rows == (2, 3)

    assert result.duplicate_count == 1

    assert result.can_try_mapping is False


# ==========================================================
# TEST 19 - NORMALIZED DUPLICATE KEYS
# ==========================================================

def test_normalized_duplicate_keys():

    index = create_source_index(
        [
            ["ABC LLC", "001"],
            ["abc llc", "002"],
            [" ABC   LLC ", "003"],
        ]
    )

    assert index.unique_key_count == 1

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_AMBIGUOUS

    assert result.retrieved_value is None

    assert result.source_rows == (
        2,
        3,
        4,
    )


# ==========================================================
# TEST 20 - STRICT RETRIEVAL VALUE SIGNATURES
# ==========================================================

def test_strict_retrieval_value_signatures():

    assert value_signature(
        "ABC001"
    ) != value_signature(
        "abc001"
    )

    assert value_signature(
        "001"
    ) != value_signature(
        " 001 "
    )

    assert value_signature(
        "0001"
    ) != value_signature(
        "1"
    )

    assert value_signature(
        "1"
    ) != value_signature(
        1
    )

    index = create_source_index(
        [
            ["ABC LLC", "ID001"],
            ["ABC LLC", "id001"],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_AMBIGUOUS

    assert result.retrieved_value is None


# ==========================================================
# TEST 21 - NUMERIC AND TEXT RETRIEVAL CONFLICT
# ==========================================================

def test_numeric_text_retrieval_conflict():

    index = create_source_index(
        [
            ["ABC LLC", 5522],
            ["ABC LLC", "5522"],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_AMBIGUOUS

    assert result.retrieved_value is None

    assert result.can_try_mapping is False


# ==========================================================
# TEST 22 - VALID AND MISSING DUPLICATE VALUES
# ==========================================================

def test_valid_and_missing_duplicate_values():

    index = create_source_index(
        [
            ["ABC LLC", "001"],
            ["ABC LLC", None],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_AMBIGUOUS

    assert result.retrieved_value is None

    assert result.source_rows == (2, 3)

    assert result.can_try_mapping is False

    assert index.missing_value_rows == (3,)


# ==========================================================
# CATEGORY 4 - MISSING AND INVALID VALUES
# 6 TESTS
# ==========================================================


# ==========================================================
# TEST 23 - MISSING VALUE DETECTION
# ==========================================================

def test_missing_value_detection():

    missing_values = [
        None,
        "",
        "   ",
        "\t\n",
        float("nan"),
        pd.NA,
        pd.NaT,
    ]

    for value in missing_values:

        assert is_missing_value(
            value
        ) is True

        assert normalize_value(
            value
        ) is None

    valid_values = [
        0,
        False,
        True,
        "0",
        "NA",
        "NULL",
        "None",
    ]

    for value in valid_values:

        assert is_missing_value(
            value
        ) is False

    assert normalize_value(
        "NA"
    ) == (
        "text",
        "na",
    )


# ==========================================================
# TEST 24 - MISSING DESTINATION COMPARISON
# ==========================================================

def test_missing_destination_comparison(
    sample_source_index,
):

    for value in [
        None,
        "",
        "  ",
        float("nan"),
        pd.NA,
    ]:

        result = find_exact_match(
            value,
            sample_source_index,
        )

        assert result.status == (
            STATUS_MISSING_COMPARISON
        )

        assert result.retrieved_value is None

        assert result.can_try_mapping is False


# ==========================================================
# TEST 25 - MISSING SOURCE RETRIEVAL VALUE
# ==========================================================

def test_missing_source_retrieval_value():

    index = create_source_index(
        [
            ["ABC LLC", None],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_MISSING_SOURCE

    assert result.method == METHOD_EXACT

    assert result.retrieved_value is None

    assert result.source_rows == (2,)

    assert result.is_matched is False

    assert result.can_try_mapping is False


# ==========================================================
# TEST 26 - ALL DUPLICATE VALUES MISSING
# ==========================================================

def test_all_duplicate_values_missing():

    index = create_source_index(
        [
            ["ABC LLC", None],
            ["ABC LLC", None],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_MISSING_SOURCE

    assert result.source_rows == (2, 3)

    assert result.duplicate_count == 1

    assert result.retrieved_value is None

    assert result.can_try_mapping is False


# ==========================================================
# TEST 27 - ZERO AND FALSE ARE VALID VALUES
# ==========================================================

def test_zero_and_false_are_valid_values():

    index = create_source_index(
        [
            ["Zero Company", 0],
            ["Boolean Company", False],
        ]
    )

    zero_result = find_exact_match(
        "Zero Company",
        index,
    )

    false_result = find_exact_match(
        "Boolean Company",
        index,
    )

    assert zero_result.status == STATUS_EXACT_MATCH

    assert zero_result.retrieved_value == 0

    assert type(
        zero_result.retrieved_value
    ) is int

    assert false_result.status == STATUS_EXACT_MATCH

    assert false_result.retrieved_value is False

    assert index.missing_value_rows == ()


# ==========================================================
# TEST 28 - INVALID AND UNSUPPORTED VALUES
# ==========================================================

def test_invalid_and_unsupported_values(
    sample_source_index,
):

    invalid_values = [
        float("inf"),
        float("-inf"),
        Decimal("Infinity"),
        ["ABC", "LLC"],
        {"name": "ABC LLC"},
        object(),
    ]

    for value in invalid_values:

        assert normalize_value(
            value
        ) is None

        result = find_exact_match(
            value,
            sample_source_index,
        )

        assert result.status == (
            STATUS_INVALID_COMPARISON
        )

        assert result.retrieved_value is None

        assert result.can_try_mapping is False

    assert is_invalid_number(
        float("inf")
    ) is True

    assert is_invalid_number(
        Decimal("Infinity")
    ) is True

    assert is_invalid_number(
        100
    ) is False

    assert is_invalid_number(
        False
    ) is False


# ==========================================================
# CATEGORY 5 - FORMULA AND ERROR PROTECTION
# 5 TESTS
# ==========================================================


# ==========================================================
# TEST 29 - SOURCE COMPARISON FORMULA
# ==========================================================

def test_source_comparison_formula():

    source = create_sheet_data(
        [
            ["=1+1", "001"],
            ["ABC LLC", "002"],
        ]
    )

    index = build_source_index(
        source,
        "Name",
        "ID",
    )

    assert is_protected_cell(
        source,
        2,
        "Name",
    ) is True

    assert index.invalid_comparison_rows == (2,)

    assert index.indexed_source_rows == 1

    assert normalize_value(
        "=1+1"
    ) not in index.records

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.retrieved_value == "002"


# ==========================================================
# TEST 30 - SOURCE RETRIEVAL FORMULA
# ==========================================================

def test_source_retrieval_formula():

    index = create_source_index(
        [
            ["ABC LLC", "=100+200"],
        ]
    )

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_INVALID_SOURCE

    assert result.retrieved_value is None

    assert result.can_try_mapping is False

    assert index.invalid_value_rows == (2,)


# ==========================================================
# TEST 31 - SOURCE EXCEL ERRORS
# ==========================================================

def test_source_excel_errors():

    source = create_sheet_data(
        [
            ["ABC LLC", "#DIV/0!"],
            ["#N/A", "002"],
        ]
    )

    index = build_source_index(
        source,
        "Name",
        "ID",
    )

    assert is_protected_cell(
        source,
        2,
        "ID",
    ) is True

    assert is_protected_cell(
        source,
        3,
        "Name",
    ) is True

    assert index.invalid_value_rows == (2,)

    assert index.invalid_comparison_rows == (3,)

    result = find_exact_match(
        "ABC LLC",
        index,
    )

    assert result.status == STATUS_INVALID_SOURCE

    assert result.retrieved_value is None

    assert result.can_try_mapping is False


# ==========================================================
# TEST 32 - DESTINATION FORMULA AND ERROR PROTECTION
# ==========================================================

def test_destination_formula_and_error_protection(
    sample_source_index,
):

    destination = create_sheet_data(
        [
            ["=1+1", None],
            ["#N/A", None],
            ["ABC Trading LLC", None],
        ],
        filename="destination.xlsx",
    )

    formula_result = match_destination_row(
        destination,
        2,
        "Name",
        sample_source_index,
    )

    error_result = match_destination_row(
        destination,
        3,
        "Name",
        sample_source_index,
    )

    valid_result = match_destination_row(
        destination,
        4,
        "Name",
        sample_source_index,
    )

    assert formula_result.status == (
        STATUS_INVALID_COMPARISON
    )

    assert error_result.status == (
        STATUS_INVALID_COMPARISON
    )

    assert formula_result.can_try_mapping is False

    assert error_result.can_try_mapping is False

    assert valid_result.status == STATUS_EXACT_MATCH

    assert valid_result.retrieved_value == (
        "0005522"
    )


# ==========================================================
# TEST 33 - LITERAL TEXT AND INVALID DUPLICATES
# ==========================================================

def test_literal_text_and_invalid_duplicates():

    source = create_sheet_data(
        [
            ["Literal Company", "=ABC001"],
            ["Duplicate Company", "ID001"],
            ["Duplicate Company", "=1+2"],
        ],
        text_cells=("B2",),
    )

    index = build_source_index(
        source,
        "Name",
        "ID",
    )

    assert is_protected_cell(
        source,
        2,
        "ID",
    ) is False

    assert is_protected_cell(
        source,
        4,
        "ID",
    ) is True

    literal_result = find_exact_match(
        "Literal Company",
        index,
    )

    duplicate_result = find_exact_match(
        "Duplicate Company",
        index,
    )

    assert literal_result.status == (
        STATUS_EXACT_MATCH
    )

    assert literal_result.retrieved_value == (
        "=ABC001"
    )

    assert duplicate_result.status == (
        STATUS_AMBIGUOUS
    )

    assert duplicate_result.retrieved_value is None

    assert duplicate_result.can_try_mapping is False


# ==========================================================
# CATEGORY 6 - INTEGRATION AND VALIDATION
# 7 TESTS
# ==========================================================


# ==========================================================
# TEST 34 - ORIGINAL EXCEL ROW REFERENCES
# ==========================================================

def test_original_excel_row_references():

    source = create_sheet_data(
        [
            ["ABC LLC", "001"],
            [None, None],
            ["XYZ LLC", "002"],
            [None, None],
            ["Global LLC", "003"],
        ]
    )

    index = build_source_index(
        source,
        "Name",
        "ID",
    )

    result = find_exact_match(
        "XYZ LLC",
        index,
    )

    assert result.source_rows == (4,)

    assert result.retrieved_value == "002"

    destination = create_sheet_data(
        [
            ["ABC LLC", None],
            [None, None],
            ["XYZ LLC", None],
        ],
        filename="destination.xlsx",
    )

    destination_result = match_destination_row(
        destination,
        4,
        "Name",
        index,
    )

    assert destination_result.source_rows == (4,)

    assert destination_result.retrieved_value == (
        "002"
    )

    assert list(
        destination.dataframe.index
    ) == [
        2,
        4,
    ]


# ==========================================================
# TEST 35 - DYNAMIC COLUMN SELECTION
# ==========================================================

def test_dynamic_column_selection():

    source = create_sheet_data(
        [
            ["ITM-0001", "Steel Reinforcement"],
            ["ITM-0002", "Ready Mix Concrete"],
        ],
        headers=(
            "Legacy Item Code",
            "Legacy Item Description",
        ),
    )

    destination = create_sheet_data(
        [
            ["steel reinforcement", None],
            ["ready mix concrete", None],
        ],
        headers=(
            "ERPNext Item Name",
            "New Item Code",
        ),
        filename="destination.xlsx",
    )

    index = build_source_index(
        source,
        comparison_column="Legacy Item Description",
        retrieval_column="Legacy Item Code",
    )

    result1 = match_destination_row(
        destination,
        2,
        "ERPNext Item Name",
        index,
    )

    result2 = match_destination_row(
        destination,
        3,
        "ERPNext Item Name",
        index,
    )

    assert result1.retrieved_value == "ITM-0001"

    assert result2.retrieved_value == "ITM-0002"

    assert result1.status == STATUS_EXACT_MATCH

    assert result2.status == STATUS_EXACT_MATCH


# ==========================================================
# TEST 36 - INVALID SOURCE COLUMN CONFIGURATION
# ==========================================================

def test_invalid_source_column_configuration():

    source = create_sheet_data(
        [
            ["ABC LLC", "001"],
        ]
    )

    with pytest.raises(
        MatchingError,
        match="comparison column",
    ):

        build_source_index(
            source,
            "Nonexistent Column",
            "ID",
        )

    with pytest.raises(
        MatchingError,
        match="retrieval column",
    ):

        build_source_index(
            source,
            "Name",
            "Nonexistent ID",
        )

    with pytest.raises(MatchingError):

        build_source_index(
            None,
            "Name",
            "ID",
        )

    # Duplicate physical Excel row references
    # must not be accepted.

    source.dataframe = pd.concat(
        [
            source.dataframe,
            source.dataframe,
        ]
    )

    with pytest.raises(
        MatchingError,
        match="duplicate Excel",
    ):

        build_source_index(
            source,
            "Name",
            "ID",
        )


# ==========================================================
# TEST 37 - INVALID DESTINATION CONFIGURATION
# ==========================================================

def test_invalid_destination_configuration(
    sample_source_index,
):

    destination = create_sheet_data(
        [
            ["ABC Trading LLC", None],
        ]
    )

    with pytest.raises(
        MatchingError,
        match="column does not exist",
    ):

        match_destination_row(
            destination,
            2,
            "Missing Column",
            sample_source_index,
        )

    with pytest.raises(
        MatchingError,
        match="row does not exist",
    ):

        match_destination_row(
            destination,
            999,
            "Name",
            sample_source_index,
        )

    with pytest.raises(
        MatchingError,
        match="Invalid destination Excel row",
    ):

        match_destination_row(
            destination,
            True,
            "Name",
            sample_source_index,
        )

    with pytest.raises(MatchingError):

        find_exact_match(
            "ABC Trading LLC",
            None,
        )


# ==========================================================
# TEST 38 - SOURCE INDEX SUMMARY
# ==========================================================

def test_source_index_summary():

    index = create_source_index(
        [
            ["ABC LLC", "001"],
            ["ABC LLC", "001"],
            ["XYZ LLC", "002"],
            ["Missing ID Company", None],
            [None, "003"],
            ["=1+1", "004"],
            ["Invalid ID Company", "#N/A"],
        ]
    )

    summary = get_source_index_summary(
        index
    )

    assert summary == {

        "total_source_rows": 7,

        "indexed_source_rows": 5,

        "unique_comparison_keys": 4,

        "duplicate_keys": 1,

        "additional_duplicate_rows": 1,

        "missing_comparison_rows": 1,

        "invalid_comparison_rows": 1,

        "missing_source_value_rows": 1,

        "invalid_source_value_rows": 1,

    }

    assert index.missing_comparison_rows == (6,)

    assert index.invalid_comparison_rows == (7,)

    assert index.missing_value_rows == (5,)

    assert index.invalid_value_rows == (8,)


# ==========================================================
# TEST 39 - MAPPING FALLBACK ELIGIBILITY
# ==========================================================

def test_mapping_fallback_eligibility():

    index = create_source_index(
        [
            ["Exact Company", "001"],
            ["Duplicate Company", "002"],
            ["Duplicate Company", "003"],
            ["Missing ID Company", None],
            ["Invalid ID Company", "=1+1"],
        ]
    )

    cases = [

        (
            "Exact Company",
            STATUS_EXACT_MATCH,
            False,
        ),

        (
            "Unknown Company",
            STATUS_UNMATCHED,
            True,
        ),

        (
            "Duplicate Company",
            STATUS_AMBIGUOUS,
            False,
        ),

        (
            "Missing ID Company",
            STATUS_MISSING_SOURCE,
            False,
        ),

        (
            "Invalid ID Company",
            STATUS_INVALID_SOURCE,
            False,
        ),

        (
            None,
            STATUS_MISSING_COMPARISON,
            False,
        ),

        (
            float("inf"),
            STATUS_INVALID_COMPARISON,
            False,
        ),

    ]

    for value, expected_status, fallback in cases:

        result = find_exact_match(
            value,
            index,
        )

        assert result.status == expected_status

        assert result.can_try_mapping is fallback

    protected_result = find_exact_match(
        "Exact Company",
        index,
        comparison_is_protected=True,
    )

    assert protected_result.status == (
        STATUS_INVALID_COMPARISON
    )

    assert protected_result.can_try_mapping is False


# ==========================================================
# TEST 40 - LARGE DATASET AND READ-ONLY PROCESSING
# ==========================================================

def test_large_dataset_and_read_only_processing():

    record_count = 5_000

    rows = [

        [
            f"Company {number}",
            f"ID-{number:07d}",
        ]

        for number in range(
            1,
            record_count + 1,
        )

    ]

    source = create_sheet_data(
        rows=rows,
        filename="large_source.xlsx",
    )

    destination = create_sheet_data(
        rows=[
            ["Company 1", None],
            ["Company 2500", "EXISTING-ID"],
            ["Company 5000", None],
            ["Unknown Company", None],
        ],
        filename="destination.xlsx",
    )

    original_source = (
        source.dataframe.copy(deep=True)
    )

    original_destination = (
        destination.dataframe.copy(deep=True)
    )

    index = build_source_index(
        source,
        "Name",
        "ID",
    )

    assert index.total_source_rows == (
        record_count
    )

    assert index.indexed_source_rows == (
        record_count
    )

    assert index.unique_key_count == (
        record_count
    )

    assert index.duplicate_key_count == 0

    # Verify every indexed source record.

    for number in range(
        1,
        record_count + 1,
    ):

        result = find_exact_match(
            f"Company {number}",
            index,
        )

        assert result.status == STATUS_EXACT_MATCH

        assert result.retrieved_value == (
            f"ID-{number:07d}"
        )

    # Verify destination row matching.

    first_result = match_destination_row(
        destination,
        2,
        "Name",
        index,
    )

    middle_result = match_destination_row(
        destination,
        3,
        "Name",
        index,
    )

    last_result = match_destination_row(
        destination,
        4,
        "Name",
        index,
    )

    unmatched_result = match_destination_row(
        destination,
        5,
        "Name",
        index,
    )

    assert first_result.retrieved_value == (
        "ID-0000001"
    )

    assert middle_result.retrieved_value == (
        "ID-0002500"
    )

    assert last_result.retrieved_value == (
        "ID-0005000"
    )

    assert unmatched_result.status == (
        STATUS_UNMATCHED
    )

    # The exact matching module must never modify
    # source or destination worksheet data.

    pd.testing.assert_frame_equal(
        source.dataframe,
        original_source,
    )

    pd.testing.assert_frame_equal(
        destination.dataframe,
        original_destination,
    )

    assert destination.dataframe.loc[
        3,
        "ID",
    ] == "EXISTING-ID"

    # Verify that the indexed record mapping
    # cannot be modified accidentally.

    with pytest.raises(TypeError):

        index.records[
            ("text", "unauthorized key")
        ] = ()
