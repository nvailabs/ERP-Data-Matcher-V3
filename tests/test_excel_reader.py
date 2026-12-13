
"""
Automated tests for the ERP Matcher Excel reader.

All test workbooks are generated in memory.
No confidential ERP files are required.
"""

from __future__ import annotations

from io import BytesIO

import pytest
from openpyxl import Workbook

from core.excel_reader import (
    ExcelReaderError,
    SheetData,
    WorkbookInfo,
    inspect_workbook,
    read_sheet,
)


# ==========================================================
# 1. TEST WORKBOOK HELPER
# ==========================================================

def workbook_to_bytes(workbook: Workbook) -> bytes:
    """Convert an OpenPyXL workbook into Excel bytes."""

    buffer = BytesIO()

    try:

        workbook.save(buffer)

        return buffer.getvalue()

    finally:

        buffer.close()
        workbook.close()


def create_workbook(
    rows: list[list],
    sheet_name: str = "Sheet1",
) -> bytes:
    """Create an in-memory Excel workbook."""

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = sheet_name

    for row in rows:

        sheet.append(row)

    return workbook_to_bytes(workbook)


# ==========================================================
# 2. REUSABLE TEST FIXTURE
# ==========================================================

@pytest.fixture
def sample_workbook() -> bytes:
    """Create a reusable workbook containing sample ERP data."""

    return create_workbook(
        rows=[
            ["Company Name", "Company ID", "Country"],
            ["ABC LLC", "0005522", "UAE"],
            ["XYZ Trading", "0005523", "India"],
            ["Global Industries", "0005524", "Oman"],
        ],
        sheet_name="Companies",
    )


# ==========================================================
# TEST 01 - MULTIPLE WORKSHEETS
# ==========================================================

def test_inspect_multiple_worksheets():

    workbook = Workbook()

    workbook.active.title = "Customers"

    workbook.create_sheet("Suppliers")

    workbook.create_sheet("Employees")

    content = workbook_to_bytes(workbook)

    result = inspect_workbook(
        content,
        "multiple_sheets.xlsx",
    )

    assert isinstance(result, WorkbookInfo)

    assert result.filename == "multiple_sheets.xlsx"

    assert result.sheet_names == (
        "Customers",
        "Suppliers",
        "Employees",
    )


# ==========================================================
# TEST 02 - WORKSHEET SELECTION
# ==========================================================

def test_read_selected_worksheet():

    workbook = Workbook()

    customers = workbook.active

    customers.title = "Customers"

    customers.append(["Customer", "ID"])

    customers.append(["ABC LLC", "C001"])

    suppliers = workbook.create_sheet("Suppliers")

    suppliers.append(["Supplier", "Code"])

    suppliers.append(["XYZ Trading", "S001"])

    content = workbook_to_bytes(workbook)

    result = read_sheet(
        content=content,
        filename="multiple_sheets.xlsx",
        sheet_name="Suppliers",
    )

    assert isinstance(result, SheetData)

    assert result.sheet_name == "Suppliers"

    assert result.headers == ("Supplier", "Code")

    assert result.row_count == 1

    assert result.column_count == 2

    assert result.dataframe.loc[2, "Supplier"] == (
        "XYZ Trading"
    )

    assert result.dataframe.loc[2, "Code"] == "S001"


# ==========================================================
# TEST 03 - ORIGINAL EXCEL ROW REFERENCES
# ==========================================================

def test_original_excel_row_references():

    content = create_workbook(
        [
            ["Name", "ID"],
            ["ABC LLC", "001"],
            [None, None],
            ["XYZ LLC", "002"],
            [None, None],
            ["Global LLC", "003"],
        ]
    )

    result = read_sheet(
        content,
        "blank_rows.xlsx",
        "Sheet1",
    )

    assert result.row_count == 3

    assert list(result.dataframe.index) == [
        2,
        4,
        6,
    ]

    assert result.dataframe.index.name == "excel_row"

    assert result.dataframe.loc[4, "ID"] == "002"

    assert result.column_numbers == {
        "Name": 1,
        "ID": 2,
    }


# ==========================================================
# TEST 04 - LEADING-ZERO TEXT IDS
# ==========================================================

def test_preserve_leading_zero_text_ids():

    content = create_workbook(
        [
            ["Name", "ID"],
            ["ABC LLC", "0005522"],
            ["XYZ LLC", "001"],
            ["Global LLC", "00000001"],
        ]
    )

    result = read_sheet(
        content,
        "leading_zeros.xlsx",
        "Sheet1",
    )

    assert result.dataframe.loc[2, "ID"] == "0005522"

    assert result.dataframe.loc[3, "ID"] == "001"

    assert result.dataframe.loc[4, "ID"] == "00000001"

    assert isinstance(
        result.dataframe.loc[2, "ID"],
        str,
    )


# ==========================================================
# TEST 05 - NUMERIC ZERO-PADDING
# ==========================================================

def test_preserve_numeric_zero_padding():

    workbook = Workbook()

    sheet = workbook.active

    sheet.append(["Name", "ID"])

    sheet.append(["ABC LLC", 5522])

    sheet.append(["XYZ LLC", 1])

    sheet["B2"].number_format = "0000000"

    sheet["B3"].number_format = "000"

    content = workbook_to_bytes(workbook)

    result = read_sheet(
        content,
        "numeric_padding.xlsx",
        "Sheet",
    )

    assert result.dataframe.loc[2, "ID"] == "0005522"

    assert result.dataframe.loc[3, "ID"] == "001"

    assert result.padded_numeric_cells == frozenset(
        {
            (2, 2),
            (3, 2),
        }
    )


# ==========================================================
# TEST 06 - NATIVE DATA TYPES
# ==========================================================

def test_preserve_native_data_types():

    content = create_workbook(
        [
            [
                "Name",
                "Integer",
                "Decimal",
                "Boolean",
                "Empty",
            ],
            [
                "Test Record",
                5522,
                25.75,
                False,
                None,
            ],
            [
                "Second Record",
                0,
                10.25,
                True,
                None,
            ],
        ]
    )

    result = read_sheet(
        content,
        "native_types.xlsx",
        "Sheet1",
    )

    frame = result.dataframe

    assert frame.loc[2, "Integer"] == 5522

    assert type(frame.loc[2, "Integer"]) is int

    assert frame.loc[2, "Decimal"] == 25.75

    assert type(frame.loc[2, "Decimal"]) is float

    assert frame.loc[2, "Boolean"] is False

    assert frame.loc[3, "Boolean"] is True

    assert frame.loc[3, "Integer"] == 0

    assert frame.loc[2, "Empty"] is None


# ==========================================================
# TEST 07 - FORMULA DETECTION
# ==========================================================

def test_formula_detection():

    content = create_workbook(
        [
            ["Name", "Value"],
            ["ABC LLC", "=1+2"],
            ["XYZ LLC", "=SUM(10,20)"],
            ["Global LLC", "Normal Value"],
        ]
    )

    result = read_sheet(
        content,
        "formulas.xlsx",
        "Sheet1",
    )

    assert result.formula_cells == frozenset(
        {
            (2, 2),
            (3, 2),
        }
    )

    assert result.dataframe.loc[2, "Value"] == "=1+2"

    assert result.dataframe.loc[3, "Value"] == (
        "=SUM(10,20)"
    )

    assert result.dataframe.loc[4, "Value"] == (
        "Normal Value"
    )


# ==========================================================
# TEST 08 - EXCEL ERROR DETECTION
# ==========================================================

def test_excel_error_detection():

    content = create_workbook(
        [
            ["Name", "Value"],
            ["ABC LLC", "#DIV/0!"],
            ["XYZ LLC", "#N/A"],
            ["Global LLC", "#VALUE!"],
        ]
    )

    result = read_sheet(
        content,
        "excel_errors.xlsx",
        "Sheet1",
    )

    assert result.error_cells == frozenset(
        {
            (2, 2),
            (3, 2),
            (4, 2),
        }
    )

    assert result.dataframe.loc[2, "Value"] == (
        "#DIV/0!"
    )

    assert result.dataframe.loc[3, "Value"] == "#N/A"

    assert result.dataframe.loc[4, "Value"] == (
        "#VALUE!"
    )


# ==========================================================
# TEST 09 - DUPLICATE HEADERS
# ==========================================================

def test_duplicate_headers():

    content = create_workbook(
        [
            ["Company Name", " company   name ", "ID"],
            ["ABC LLC", "ABC LLC", "001"],
        ]
    )

    with pytest.raises(
        ExcelReaderError,
        match="Duplicate headers",
    ):

        read_sheet(
            content,
            "duplicate_headers.xlsx",
            "Sheet1",
        )


# ==========================================================
# TEST 10 - MISSING HEADERS
# ==========================================================

def test_missing_headers():

    content = create_workbook(
        [
            ["Name", None, "Country"],
            ["ABC LLC", "001", "UAE"],
        ]
    )

    with pytest.raises(
        ExcelReaderError,
        match="Missing header",
    ):

        read_sheet(
            content,
            "missing_headers.xlsx",
            "Sheet1",
        )


# ==========================================================
# TEST 11 - EMPTY WORKSHEET
# ==========================================================

def test_empty_worksheet():

    workbook = Workbook()

    content = workbook_to_bytes(workbook)

    with pytest.raises(
        ExcelReaderError,
        match="empty",
    ):

        read_sheet(
            content,
            "empty_worksheet.xlsx",
            "Sheet",
        )


# ==========================================================
# TEST 12 - HEADERS WITHOUT DATA
# ==========================================================

def test_headers_without_data():

    content = create_workbook(
        [
            ["Name", "ID", "Country"],
        ]
    )

    with pytest.raises(
        ExcelReaderError,
        match="no data records",
    ):

        read_sheet(
            content,
            "headers_only.xlsx",
            "Sheet1",
        )


# ==========================================================
# TEST 13 - CUSTOM HEADER ROW
# ==========================================================

def test_custom_header_row():

    content = create_workbook(
        [
            ["Company Migration Report"],
            ["Generated for ERPNext"],
            ["Company Name", "Company ID"],
            ["ABC LLC", "001"],
            ["XYZ LLC", "002"],
        ]
    )

    result = read_sheet(
        content=content,
        filename="custom_header.xlsx",
        sheet_name="Sheet1",
        header_row=3,
    )

    assert result.header_row == 3

    assert result.headers == (
        "Company Name",
        "Company ID",
    )

    assert result.row_count == 2

    assert list(result.dataframe.index) == [
        4,
        5,
    ]

    assert result.dataframe.loc[4, "Company ID"] == (
        "001"
    )


# ==========================================================
# TEST 14 - INVALID WORKSHEET SELECTION
# ==========================================================

def test_invalid_worksheet_selection(
    sample_workbook,
):

    with pytest.raises(
        ExcelReaderError,
        match="does not exist",
    ):

        read_sheet(
            sample_workbook,
            "sample.xlsx",
            "Nonexistent Sheet",
        )


# ==========================================================
# TEST 15 - CORRUPTED WORKBOOK
# ==========================================================

def test_corrupted_workbook():

    corrupted_content = (
        b"This is not a valid Excel workbook."
    )

    with pytest.raises(ExcelReaderError):

        inspect_workbook(
            corrupted_content,
            "corrupted.xlsx",
        )


# ==========================================================
# TEST 16 - UNSUPPORTED FILE EXTENSION
# ==========================================================

def test_unsupported_file_extension(
    sample_workbook,
):

    with pytest.raises(
        ExcelReaderError,
        match="Only .xlsx and .xlsm",
    ):

        inspect_workbook(
            sample_workbook,
            "sample.csv",
        )


# ==========================================================
# TEST 17 - EMPTY UPLOADED FILE
# ==========================================================

def test_empty_uploaded_file():

    with pytest.raises(
        ExcelReaderError,
        match="empty or invalid",
    ):

        inspect_workbook(
            b"",
            "empty.xlsx",
        )


# ==========================================================
# TEST 18 - DATA PREVIEW
# ==========================================================

def test_data_preview():

    rows = [["Name", "ID"]]

    for number in range(1, 31):

        rows.append(
            [
                f"Company {number}",
                f"{number:05d}",
            ]
        )

    content = create_workbook(rows)

    result = read_sheet(
        content,
        "preview.xlsx",
        "Sheet1",
    )

    default_preview = result.preview()

    custom_preview = result.preview(limit=5)

    assert result.row_count == 30

    assert len(default_preview) == 20

    assert len(custom_preview) == 5

    assert list(custom_preview.index) == [
        2,
        3,
        4,
        5,
        6,
    ]

    assert len(result.preview(limit=0)) == 0

    # Ensure preview is independent of original data.

    custom_preview.loc[2, "Name"] = "Modified"

    assert result.dataframe.loc[2, "Name"] == (
        "Company 1"
    )

    with pytest.raises(ExcelReaderError):

        result.preview(limit=-1)


# ==========================================================
# TEST 19 - TRAILING FORMATTED COLUMNS
# ==========================================================

def test_ignore_trailing_formatted_columns():

    workbook = Workbook()

    sheet = workbook.active

    sheet.append(["Name", "ID"])

    sheet.append(["ABC LLC", "001"])

    # Apply formatting to an unused column.

    sheet["Z2"].number_format = "000000"

    content = workbook_to_bytes(workbook)

    result = read_sheet(
        content,
        "formatted_columns.xlsx",
        "Sheet",
    )

    assert result.headers == (
        "Name",
        "ID",
    )

    assert result.column_count == 2

    assert result.row_count == 1

    assert result.column_numbers == {
        "Name": 1,
        "ID": 2,
    }


# ==========================================================
# TEST 20 - XLSM EXTENSION ACCEPTANCE
# ==========================================================

def test_xlsm_extension_acceptance(
    sample_workbook,
):

    info = inspect_workbook(
        sample_workbook,
        "sample.xlsm",
    )

    assert info.filename == "sample.xlsm"

    assert info.sheet_names == (
        "Companies",
    )

    result = read_sheet(
        sample_workbook,
        "sample.xlsm",
        "Companies",
    )

    assert result.row_count == 3

    assert result.dataframe.loc[2, "Company ID"] == (
        "0005522"
    )


# ==========================================================
# TEST 21 - FORMULA IN HEADER
# ==========================================================

def test_formula_in_header():

    content = create_workbook(
        [
            ["=1+1", "ID"],
            ["ABC LLC", "001"],
        ]
    )

    with pytest.raises(
        ExcelReaderError,
        match="Formula or error",
    ):

        read_sheet(
            content,
            "formula_header.xlsx",
            "Sheet1",
        )


# ==========================================================
# TEST 22 - INVALID HEADER ROW
# ==========================================================

def test_invalid_header_row(
    sample_workbook,
):

    from core.excel_reader import MAX_ROWS

    invalid_values = [
        0,
        -1,
        MAX_ROWS,
        MAX_ROWS + 1,
        1.5,
        "1",
        True,
    ]

    for invalid_value in invalid_values:

        with pytest.raises(
            ExcelReaderError,
            match="Header row",
        ):

            read_sheet(
                content=sample_workbook,
                filename="invalid_header.xlsx",
                sheet_name="Companies",
                header_row=invalid_value,
            )
