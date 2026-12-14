
"""
Permanent automated tests for the Data Comparison Excel Reader.

Reader version: 1.0.0

All workbooks are synthetic and generated in memory.

Test coverage:
    - Workbook inspection and validation.
    - Old and new ERP workbook reading.
    - Mapping workbook reading.
    - Original record and value preservation.
    - High-precision numeric representations.
    - Duplicate records and headers.
    - Blank cells and internal blank rows.
    - Formula and Excel error preservation.
    - Workbook package safety.
    - Processing safety limits.
    - Original workbook integrity.
"""

from datetime import datetime, time, timedelta
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import hashlib

import pytest

from openpyxl import Workbook

import core.data_comparison.excel_reader as reader

from core.data_comparison.models import (
    WorkbookRole,
    CellKind,
    ModelValidationError,
)

from core.data_comparison.excel_reader import (
    READER_VERSION,
    SUPPORTED_EXTENSIONS,
    ExcelInputError,
    calculate_fingerprint,
    validate_workbook_input,
    validate_workbook_package,
    inspect_workbook,
    inspect_worksheet_columns,
    read_raw_numeric_values,
    read_workbook_data,
    read_old_workbook,
    read_new_workbook,
    read_mapping_workbook,
)


# ==========================================================
# 1. TEST CONSTANTS
# ==========================================================

MAIN_NS = (
    "http://schemas.openxmlformats.org/"
    "spreadsheetml/2006/main"
)

SHEET_PART = "xl/worksheets/sheet1.xml"

HIGH_PRECISION_VALUE = (
    "1250.12345678901234567"
)

OLD_SHEET = "Old Purchase Orders"

NEW_SHEET = "ERPNext Purchase Orders"

MAPPING_SHEET = "Column Mapping"


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def workbook_bytes(workbook):
    """Serialize a synthetic workbook in memory."""

    stream = BytesIO()

    try:

        workbook.save(stream)

        return stream.getvalue()

    finally:

        workbook.close()

        stream.close()


def make_workbook(rows, sheet_name="Data"):
    """Create a simple in-memory Excel workbook."""

    workbook = Workbook()

    worksheet = workbook.active

    worksheet.title = sheet_name

    for row in rows:

        worksheet.append(row)

    return workbook_bytes(workbook)


def replace_zip_member(
    content,
    member_name,
    transform,
):
    """Modify one member in a synthetic ZIP package."""

    destination = BytesIO()

    found = False

    with ZipFile(BytesIO(content), "r") as source:

        with ZipFile(destination, "w") as target:

            for member in source.infolist():

                payload = source.read(
                    member.filename
                )

                if member.filename == member_name:

                    payload = transform(payload)

                    found = True

                target.writestr(
                    member,
                    payload,
                )

    assert found, "Synthetic ZIP member not found"

    return destination.getvalue()


def modify_worksheet_xml(content, transform):
    """Apply a controlled change to synthetic worksheet XML."""

    def modify(payload):

        root = ET.fromstring(payload)

        transform(root)

        return ET.tostring(
            root,
            encoding="utf-8",
        )

    return replace_zip_member(
        content,
        SHEET_PART,
        modify,
    )


def inject_numeric_value(
    content,
    coordinate,
    numeric_text,
):
    """Inject an exact stored numeric representation."""

    def transform(root):

        cell = root.find(
            f".//{{{MAIN_NS}}}c[@r='{coordinate}']"
        )

        assert cell is not None

        value = cell.find(
            f"{{{MAIN_NS}}}v"
        )

        assert value is not None

        value.text = numeric_text

    return modify_worksheet_xml(
        content,
        transform,
    )



def make_zip(members):
    """
    Create a synthetic ZIP package.

    Preserve intentionally unsafe backslash paths
    for cross-platform security testing.
    """

    stream = BytesIO()

    replacements = []

    with ZipFile(stream, "w") as archive:

        for index, (name, content) in enumerate(members):

            if "\\" in name:

                # Use a temporary filename of the same
                # byte length to avoid ZIP path normalization.

                original_name = name.encode("utf-8")

                placeholder = (
                    str(index).zfill(len(original_name))
                )

                archive.writestr(
                    placeholder,
                    content,
                )

                replacements.append(
                    (
                        placeholder.encode("ascii"),
                        original_name,
                    )
                )

            else:

                archive.writestr(
                    name,
                    content,
                )

    payload = stream.getvalue()

    for placeholder, original_name in replacements:

        assert len(placeholder) == len(original_name)

        # The filename occurs in the local file header
        # and the ZIP central directory.

        assert payload.count(placeholder) == 2

        payload = payload.replace(
            placeholder,
            original_name,
        )

    return payload



# ==========================================================
# 3. SHARED SYNTHETIC WORKBOOK FIXTURES
# ==========================================================

@pytest.fixture(scope="module")
def sample():

    # ------------------------------------------------------
    # OLD ERP WORKBOOK
    # ------------------------------------------------------

    old_workbook = Workbook()

    old_sheet = old_workbook.active

    old_sheet.title = OLD_SHEET

    old_sheet.append(
        ["Synthetic original ERP export"]
    )

    old_sheet.append(
        [
            "po_no",
            "item_code",
            "qty",
            "rate",
            "amount",
            "tax",
            "remarks",
            "joining_date",
            "active",
            "reference",
        ]
    )

    old_sheet.append(
        [
            "00110",
            "A",
            10,
            100,
            1000,
            50,
            "Original",
            datetime(2026, 1, 1),
            True,
            "000001",
        ]
    )

    old_sheet.append(
        [
            "00110",
            "B",
            20,
            50,
            1000,
            50,
            "  Keep spaces  ",
            None,
            False,
            "000002",
        ]
    )

    old_sheet.append(
        [
            "00110",
            "C",
            5,
            200,
            1000,
            50,
            "Approved",
            None,
            True,
            "000003",
        ]
    )

    # Parent-child continuation row.

    old_sheet.append(
        [
            None,
            "D",
            2,
            250,
            500,
            25,
            "Child item",
            None,
            True,
            "000004",
        ]
    )

    # Internal blank row.

    old_sheet.append(
        [None] * 10
    )

    # Duplicate business record.

    old_sheet.append(
        [
            "00110",
            "A",
            10,
            100,
            1000,
            50,
            "Original",
            datetime(2026, 1, 1),
            True,
            "000001",
        ]
    )

    # High precision, negatives and explicit empty text.

    old_sheet.append(
        [
            "00111",
            "E",
            -2,
            1250.1234567890123,
            -2500,
            0,
            "",
            None,
            False,
            12,
        ]
    )

    old_sheet["J9"].number_format = "000000"

    # Formula and Excel error.

    old_sheet.append(
        [
            "00112",
            "F",
            1,
            100,
            "=C10*D10",
            "#N/A",
            "Formula test",
            None,
            True,
            "000005",
        ]
    )

    # Formatting-only trailing cell.

    old_sheet["A100"].number_format = "@"

    old_workbook.create_sheet(
        "Instructions"
    )

    old_content = workbook_bytes(
        old_workbook
    )

    old_content = inject_numeric_value(
        old_content,
        "D9",
        HIGH_PRECISION_VALUE,
    )

    # ------------------------------------------------------
    # NEW ERP WORKBOOK
    # ------------------------------------------------------

    new_workbook = Workbook()

    new_sheet = new_workbook.active

    new_sheet.title = NEW_SHEET

    new_sheet.append(
        [
            "Purchase Order ID",
            "Item",
            "Item Quantity",
            "Item Rate",
            "Item Amount",
            "Tax",
            "Description",
            "Date",
            "Active",
            "Reference",
        ]
    )

    # Intentionally different item order.

    new_sheet.append(
        [
            "00110",
            "C",
            5,
            220,
            1100,
            55,
            "Updated",
            None,
            True,
            "000003",
        ]
    )

    new_sheet.append(
        [
            "00110",
            "A",
            10,
            100,
            1000,
            50,
            "Original",
            datetime(2026, 1, 1),
            True,
            "000001",
        ]
    )

    new_sheet.append(
        [
            "00110",
            "B",
            20,
            50,
            1000,
            50,
            "  Keep spaces  ",
            None,
            False,
            "000002",
        ]
    )

    new_sheet.append(
        [
            "00110",
            "D",
            2,
            250,
            500,
            25,
            "Child item",
            None,
            True,
            "000004",
        ]
    )

    new_sheet.append(
        [
            "00110",
            "A",
            10,
            100,
            1000,
            50,
            "Original",
            datetime(2026, 1, 1),
            True,
            "000001",
        ]
    )

    new_content = workbook_bytes(
        new_workbook
    )

    # ------------------------------------------------------
    # MAPPING WORKBOOK
    # ------------------------------------------------------

    mapping_content = make_workbook(
        [
            ["Old Column Name", "New Column Name"],
            ["po_no", "Purchase Order ID"],
            ["item_code", "Item"],
            ["qty", "Item Quantity"],
            ["rate", "Item Rate"],
            ["amount", "Item Amount"],
            ["tax", "Tax"],
            ["rate", "Item Rate"],
            ["discount", None],
            [None, None],
        ],
        MAPPING_SHEET,
    )

    # ------------------------------------------------------
    # READ ALL THREE WORKBOOKS
    # ------------------------------------------------------

    old_data = read_old_workbook(
        content=old_content,
        filename="old.xlsx",
        sheet_name=OLD_SHEET,
        header_row=2,
        data_start_row=3,
    )

    new_data = read_new_workbook(
        content=new_content,
        filename="new.xlsx",
        sheet_name=NEW_SHEET,
    )

    mapping_data = read_mapping_workbook(
        content=mapping_content,
        filename="mapping.xlsx",
        sheet_name=MAPPING_SHEET,
    )

    return SimpleNamespace(
        old_content=old_content,
        new_content=new_content,
        mapping_content=mapping_content,

        old_hash=hashlib.sha256(
            old_content
        ).hexdigest(),

        new_hash=hashlib.sha256(
            new_content
        ).hexdigest(),

        mapping_hash=hashlib.sha256(
            mapping_content
        ).hexdigest(),

        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,

        old_rows={
            record.excel_row: record
            for record in old_data.records
        },

        new_rows={
            record.excel_row: record
            for record in new_data.records
        },
    )


# ==========================================================
# 4. MODULE AND INPUT VALIDATION TESTS
# ==========================================================

def test_reader_version():

    assert READER_VERSION == "1.0.0"


def test_supported_extensions():

    assert SUPPORTED_EXTENSIONS == (
        ".xlsx",
        ".xlsm",
    )


@pytest.mark.parametrize(
    "filename",
    [
        "source.xlsx",
        "source.XLSX",
        "source.xlsm",
        "source.XLSM",
        "folder/source.xlsx",
        r"C:\Synthetic\source.xlsx",
    ],
)
def test_supported_input_filenames(filename):

    validate_workbook_input(
        b"synthetic bytes",
        filename,
    )


@pytest.mark.parametrize(
    "filename",
    [
        "",
        " ",
        "source.csv",
        "source.xls",
        "source.txt",
        "source.pdf",
        "source.xlsx.exe",
        None,
    ],
)
def test_invalid_input_filenames(filename):

    with pytest.raises(ExcelInputError):

        validate_workbook_input(
            b"synthetic bytes",
            filename,
        )


@pytest.mark.parametrize(
    "content",
    [
        b"",
        None,
        "not bytes",
        bytearray(b"synthetic"),
        123,
    ],
)
def test_invalid_input_content(content):

    with pytest.raises(ExcelInputError):

        validate_workbook_input(
            content,
            "source.xlsx",
        )


def test_upload_size_limit(monkeypatch):

    monkeypatch.setattr(
        reader,
        "MAX_UPLOAD_SIZE_BYTES",
        10,
    )

    with pytest.raises(
        ExcelInputError,
        match="upload limit",
    ):

        validate_workbook_input(
            b"x" * 11,
            "source.xlsx",
        )


def test_fingerprint_is_sha256():

    content = b"Synthetic workbook bytes"

    expected = hashlib.sha256(
        content
    ).hexdigest()

    assert (
        calculate_fingerprint(content)
        == expected
    )


def test_fingerprint_rejects_nonbytes():

    with pytest.raises(ExcelInputError):

        calculate_fingerprint(
            "not bytes"
        )


# ==========================================================
# 5. WORKBOOK INSPECTION TESTS
# ==========================================================

def test_inspection_filename(sample):

    inspection = inspect_workbook(
        sample.old_content,
        "old.xlsx",
    )

    assert inspection.filename == "old.xlsx"


def test_inspection_discovers_worksheets(sample):

    inspection = inspect_workbook(
        sample.old_content,
        "old.xlsx",
    )

    assert inspection.sheet_names == (
        OLD_SHEET,
        "Instructions",
    )


def test_inspection_size(sample):

    inspection = inspect_workbook(
        sample.old_content,
        "old.xlsx",
    )

    assert (
        inspection.size_bytes
        == len(sample.old_content)
    )

    assert inspection.size_mb == (
        len(sample.old_content)
        / (1024 * 1024)
    )


def test_inspection_fingerprint(sample):

    inspection = inspect_workbook(
        sample.old_content,
        "old.xlsx",
    )

    assert inspection.fingerprint == sample.old_hash


def test_custom_header_inspection(sample):

    columns = inspect_worksheet_columns(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
        header_row=2,
        data_start_row=3,
    )

    assert len(columns) == 10

    assert columns[0].name == "po_no"

    assert columns[-1].name == "reference"


def test_physical_column_positions(sample):

    columns = inspect_worksheet_columns(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
        header_row=2,
    )

    assert tuple(
        column.excel_column
        for column in columns
    ) == tuple(range(1, 11))


def test_new_workbook_headers(sample):

    columns = inspect_worksheet_columns(
        sample.new_content,
        "new.xlsx",
        NEW_SHEET,
    )

    assert columns[0].name == "Purchase Order ID"

    assert columns[3].name == "Item Rate"


# ==========================================================
# 6. OLD AND NEW WORKBOOK READING TESTS
# ==========================================================

def test_correct_workbook_roles(sample):

    assert (
        sample.old_data.reference.role
        == WorkbookRole.OLD
    )

    assert (
        sample.new_data.reference.role
        == WorkbookRole.NEW
    )

    assert (
        sample.mapping_data.reference.role
        == WorkbookRole.MAPPING
    )


def test_old_record_count(sample):

    assert sample.old_data.row_count == 8


def test_new_record_count(sample):

    assert sample.new_data.row_count == 5


def test_all_original_columns_retained(sample):

    assert sample.old_data.column_count == 10

    assert sample.new_data.column_count == 10


def test_original_old_row_positions(sample):

    assert sample.old_data.excel_rows == (
        3, 4, 5, 6, 7, 8, 9, 10
    )


def test_original_new_row_positions(sample):

    assert sample.new_data.excel_rows == (
        2, 3, 4, 5, 6
    )


def test_different_column_names_preserved(sample):

    assert sample.old_data.headers[0] == "po_no"

    assert (
        sample.new_data.headers[0]
        == "Purchase Order ID"
    )


def test_original_item_order_preserved(sample):

    assert tuple(
        record.cells[1].value
        for record in sample.new_data.records
    ) == (
        "C", "A", "B", "D", "A"
    )


def test_original_header_configuration(sample):

    assert sample.old_data.reference.header_row == 2

    assert sample.old_data.reference.data_start_row == 3


def test_default_data_start_follows_header(sample):

    result = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
        header_row=2,
    )

    assert result.reference.data_start_row == 3

    assert result.row_count == 8


def test_headers_only_mode(sample):

    result = read_workbook_data(
        content=sample.old_content,
        filename="old.xlsx",
        sheet_name=OLD_SHEET,
        role=WorkbookRole.OLD,
        header_row=2,
        headers_only=True,
    )

    assert result.column_count == 10

    assert result.records == ()


# ==========================================================
# 7. ORIGINAL VALUE PRESERVATION TESTS
# ==========================================================

@pytest.mark.parametrize(
    "row,column,expected",
    [
        (3, 1, "00110"),
        (3, 2, "A"),
        (3, 3, 10),
        (3, 4, 100),
        (3, 5, 1000),
        (3, 6, 50),
        (3, 7, "Original"),
        (3, 10, "000001"),
        (4, 7, "  Keep spaces  "),
        (6, 2, "D"),
        (9, 3, -2),
        (9, 5, -2500),
        (9, 6, 0),
        (9, 7, ""),
        (9, 10, 12),
    ],
)
def test_original_cell_values(
    sample,
    row,
    column,
    expected,
):

    cell = sample.old_rows[row].cells[
        column - 1
    ]

    assert cell.value == expected

    assert type(cell.value) is type(expected)


def test_leading_zero_identifier_remains_text(sample):

    cell = sample.old_rows[3].cells[0]

    assert cell.value == "00110"

    assert isinstance(cell.value, str)

    assert not cell.is_numeric


def test_numeric_identifier_format_preserved(sample):

    cell = sample.old_rows[9].cells[9]

    assert cell.value == 12

    assert cell.number_format == "000000"

    assert cell.raw_numeric_text == "12"


def test_original_datetime_preserved(sample):

    cell = sample.old_rows[3].cells[7]

    assert cell.value == datetime(
        2026,
        1,
        1,
    )

    assert isinstance(
        cell.value,
        datetime,
    )


def test_boolean_true_preserved(sample):

    cell = sample.old_rows[3].cells[8]

    assert cell.value is True

    assert not cell.is_numeric


def test_boolean_false_preserved(sample):

    cell = sample.old_rows[4].cells[8]

    assert cell.value is False

    assert not cell.is_numeric


def test_empty_text_and_blank_are_distinct(sample):

    explicit_text = sample.old_rows[9].cells[6]

    blank = sample.old_rows[9].cells[7]

    assert explicit_text.value == ""

    assert not explicit_text.is_blank

    assert blank.value is None

    assert blank.is_blank


def test_zero_is_not_blank(sample):

    cell = sample.old_rows[9].cells[5]

    assert cell.value == 0

    assert not cell.is_blank


def test_parent_child_blank_id_preserved(sample):

    cell = sample.old_rows[6].cells[0]

    assert cell.value is None

    assert cell.is_blank


def test_internal_blank_row_retained(sample):

    row = sample.old_rows[7]

    assert row.is_blank

    assert row.column_count == 10


def test_duplicate_business_records_retained(sample):

    first = sample.old_rows[3]

    duplicate = sample.old_rows[8]

    assert first.cells == duplicate.cells

    assert first.excel_row != duplicate.excel_row


def test_unmapped_original_fields_retained(sample):

    assert (
        sample.old_rows[5].cells[6].value
        == "Approved"
    )

    assert (
        sample.new_rows[2].cells[6].value
        == "Updated"
    )


def test_formatting_only_trailing_row_excluded(sample):

    assert 100 not in sample.old_data.excel_rows

    assert sample.old_data.excel_rows[-1] == 10


def test_time_and_duration_values():

    content = make_workbook(
        [
            ["Time", "Duration"],
            [time(8, 30), timedelta(hours=27)],
        ]
    )

    data = read_old_workbook(
        content,
        "time.xlsx",
        "Data",
    )

    assert (
        data.records[0].cells[0].value
        == time(8, 30)
    )

    assert (
        data.records[0].cells[1].value
        == timedelta(hours=27)
    )


def test_formula_like_literal_text_preserved():

    workbook = Workbook()

    sheet = workbook.active

    sheet.append(["Reference"])

    sheet["A2"] = "=LITERAL"

    # Explicitly store the value as text.

    sheet["A2"].data_type = "s"

    content = workbook_bytes(workbook)

    data = read_old_workbook(
        content,
        "literal.xlsx",
        "Sheet",
    )

    cell = data.records[0].cells[0]

    assert cell.value == "=LITERAL"

    assert cell.kind == CellKind.VALUE

    assert not cell.is_protected


# ==========================================================
# 8. RAW NUMERIC PRECISION TESTS
# ==========================================================

def test_high_precision_xml_representation(sample):

    cell = sample.old_rows[9].cells[3]

    assert (
        cell.raw_numeric_text
        == HIGH_PRECISION_VALUE
    )


def test_exact_stored_numeric_value_recoverable(sample):

    cell = sample.old_rows[9].cells[3]

    assert Decimal(
        cell.raw_numeric_text
    ) == Decimal(
        HIGH_PRECISION_VALUE
    )


def test_raw_numeric_coordinates(sample):

    values = read_raw_numeric_values(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
    )

    assert values[(9, 4)] == HIGH_PRECISION_VALUE

    assert values[(3, 3)] == "10"


def test_text_identifier_not_in_raw_numbers(sample):

    values = read_raw_numeric_values(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
    )

    assert (3, 1) not in values

    assert (3, 10) not in values


def test_formula_not_in_raw_numbers(sample):

    values = read_raw_numeric_values(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
    )

    assert (10, 5) not in values


@pytest.mark.parametrize(
    "stored_value",
    [
        "123456789012345678901234567890",
        "0.000000000000000000123456789",
        "-9876543210.12345678901234567",
        "1.234567890123456789E+25",
        "-0",
        "100.000000000000000000",
    ],
)
def test_exact_numeric_xml_text_preserved(
    stored_value,
):

    content = make_workbook(
        [
            ["Amount"],
            [100],
        ]
    )

    content = inject_numeric_value(
        content,
        "A2",
        stored_value,
    )

    data = read_old_workbook(
        content,
        "precision.xlsx",
        "Data",
    )

    cell = data.records[0].cells[0]

    assert (
        cell.raw_numeric_text
        == stored_value
    )

    assert Decimal(
        cell.raw_numeric_text
    ).as_tuple() == Decimal(
        stored_value
    ).as_tuple()


def test_high_precision_text_not_converted_to_float():

    original = (
        "1234567890.1234567890123456789"
    )

    content = make_workbook(
        [
            ["Amount"],
            [original],
        ]
    )

    data = read_old_workbook(
        content,
        "precision_text.xlsx",
        "Data",
    )

    cell = data.records[0].cells[0]

    assert cell.value == original

    assert isinstance(cell.value, str)

    assert cell.raw_numeric_text is None


# ==========================================================
# 9. FORMULA AND EXCEL ERROR TESTS
# ==========================================================

def test_formula_expression_preserved(sample):

    cell = sample.old_rows[10].cells[4]

    assert cell.kind == CellKind.FORMULA

    assert cell.value == "=C10*D10"

    assert cell.is_protected


def test_formula_not_executed(sample):

    cell = sample.old_rows[10].cells[4]

    assert cell.formula_cached_value is None


def test_excel_error_preserved(sample):

    cell = sample.old_rows[10].cells[5]

    assert cell.kind == CellKind.ERROR

    assert cell.value == "#N/A"

    assert cell.is_protected


@pytest.mark.parametrize(
    "excel_error",
    [
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#NULL!",
    ],
)
def test_different_excel_errors_preserved(
    excel_error,
):

    content = make_workbook(
        [
            ["Result"],
            [excel_error],
        ]
    )

    data = read_old_workbook(
        content,
        "error.xlsx",
        "Data",
    )

    cell = data.records[0].cells[0]

    assert cell.kind == CellKind.ERROR

    assert cell.value == excel_error


def test_formula_header_rejected():

    content = make_workbook(
        [
            ["=1+1"],
            [100],
        ]
    )

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            content,
            "formula_header.xlsx",
            "Data",
        )


def test_excel_error_header_rejected():

    content = make_workbook(
        [
            ["#N/A"],
            [100],
        ]
    )

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            content,
            "error_header.xlsx",
            "Data",
        )


# ==========================================================
# 10. MAPPING WORKBOOK TESTS
# ==========================================================

def test_mapping_count(sample):

    assert sample.mapping_data.mapping_count == 8


def test_original_mapping_names(sample):

    mapping = sample.mapping_data.mappings[0]

    assert mapping.old_column_name == "po_no"

    assert (
        mapping.new_column_name
        == "Purchase Order ID"
    )


def test_mapping_duplicates_retained(sample):

    rate_mappings = tuple(
        mapping

        for mapping in sample.mapping_data.mappings

        if mapping.old_column_name == "rate"
    )

    assert len(rate_mappings) == 2

    assert tuple(
        mapping.mapping_excel_row
        for mapping in rate_mappings
    ) == (5, 8)


def test_one_sided_mapping_retained(sample):

    mapping = sample.mapping_data.mappings[-1]

    assert mapping.old_column_name == "discount"

    assert mapping.new_column_name == ""

    assert mapping.mapping_excel_row == 9


def test_mapping_column_order_configurable():

    content = make_workbook(
        [
            ["New", "Old"],
            ["Item Quantity", "qty"],
            ["Item Rate", "rate"],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
        mapping_old_column=2,
        mapping_new_column=1,
    )

    assert result.mapping_count == 2

    assert (
        result.mappings[0].old_column_name
        == "qty"
    )

    assert (
        result.mappings[0].new_column_name
        == "Item Quantity"
    )


def test_nonadjacent_mapping_columns_supported():

    content = make_workbook(
        [
            ["Notes", "Old", "Other", "New"],
            ["Synthetic", "qty", None, "Quantity"],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
        mapping_old_column=2,
        mapping_new_column=4,
    )

    assert result.mapping_count == 1

    assert (
        result.mappings[0].old_column_name
        == "qty"
    )

    assert (
        result.mappings[0].new_column_name
        == "Quantity"
    )


def test_custom_mapping_header_row():

    content = make_workbook(
        [
            ["Mapping instructions"],
            ["Old", "New"],
            ["rate", "Item Rate"],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
        header_row=2,
    )

    assert result.reference.header_row == 2

    assert result.reference.data_start_row == 3

    assert result.mappings[0].mapping_excel_row == 3


def test_empty_mapping_rows_ignored():

    content = make_workbook(
        [
            ["Old", "New"],
            ["qty", "Quantity"],
            [None, None],
            ["rate", "Rate"],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
    )

    assert result.mapping_count == 2

    assert tuple(
        mapping.mapping_excel_row
        for mapping in result.mappings
    ) == (2, 4)


def test_mapping_whitespace_preserved():

    content = make_workbook(
        [
            ["Old", "New"],
            [" qty ", " Item Quantity "],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
    )

    mapping = result.mappings[0]

    assert mapping.old_column_name == " qty "

    assert (
        mapping.new_column_name
        == " Item Quantity "
    )


def test_missing_old_mapping_reference_retained():

    content = make_workbook(
        [
            ["Old", "New"],
            [None, "Quantity"],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
    )

    assert result.mapping_count == 1

    assert result.mappings[0].old_column_name == ""

    assert (
        result.mappings[0].new_column_name
        == "Quantity"
    )


def test_mapping_with_headers_but_no_relationships():

    content = make_workbook(
        [
            ["Old", "New"],
        ]
    )

    result = read_mapping_workbook(
        content,
        "mapping.xlsx",
        "Data",
    )

    assert result.mapping_count == 0


@pytest.mark.parametrize(
    "protected_value",
    [
        "=A1",
        "#N/A",
    ],
)
def test_protected_mapping_reference_rejected(
    protected_value,
):

    content = make_workbook(
        [
            ["Old", "New"],
            [protected_value, "Quantity"],
        ]
    )

    with pytest.raises(ExcelInputError):

        read_mapping_workbook(
            content,
            "mapping.xlsx",
            "Data",
        )


def test_same_mapping_reference_columns_rejected(sample):

    with pytest.raises(ExcelInputError):

        read_mapping_workbook(
            sample.mapping_content,
            "mapping.xlsx",
            MAPPING_SHEET,
            mapping_old_column=1,
            mapping_new_column=1,
        )


def test_unavailable_mapping_column_rejected(sample):

    with pytest.raises(ModelValidationError):

        read_mapping_workbook(
            sample.mapping_content,
            "mapping.xlsx",
            MAPPING_SHEET,
            mapping_old_column=1,
            mapping_new_column=100,
        )


# ==========================================================
# 11. HEADER AND DATA BOUNDARY TESTS
# ==========================================================

def test_duplicate_and_blank_headers_preserved():

    content = make_workbook(
        [
            ["Item", "Item", None],
            ["A", "B", 100],
        ]
    )

    result = read_old_workbook(
        content,
        "headers.xlsx",
        "Data",
    )

    assert result.headers == (
        "Item",
        "Item",
        "",
    )

    assert result.column_count == 3

    assert result.records[0].cells[2].value == 100


def test_header_whitespace_preserved():

    content = make_workbook(
        [
            [" Item Code ", "Rate"],
            ["A", 100],
        ]
    )

    result = read_old_workbook(
        content,
        "headers.xlsx",
        "Data",
    )

    assert result.headers[0] == " Item Code "


def test_header_only_workbook_supported():

    content = make_workbook(
        [
            ["ID", "Item", "Rate"],
        ]
    )

    result = read_old_workbook(
        content,
        "empty_data.xlsx",
        "Data",
    )

    assert result.column_count == 3

    assert result.row_count == 0


def test_empty_worksheet_rejected():

    content = make_workbook([])

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            content,
            "empty.xlsx",
            "Data",
        )


def test_blank_header_row_rejected():

    content = make_workbook(
        [
            [None, None],
            ["A", 100],
        ]
    )

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            content,
            "blank_header.xlsx",
            "Data",
        )


def test_data_beyond_last_named_header_retained():

    content = make_workbook(
        [
            ["ID", "Item"],
            ["110", "A", 100, "Remarks"],
        ]
    )

    result = read_old_workbook(
        content,
        "wide.xlsx",
        "Data",
    )

    assert result.column_count == 4

    assert result.headers == (
        "ID", "Item", "", ""
    )

    assert (
        result.records[0].cells[3].value
        == "Remarks"
    )


def test_custom_data_start_row():

    content = make_workbook(
        [
            ["ID", "Item"],
            ["Instruction", "Ignore this row"],
            ["110", "A"],
            ["111", "B"],
        ]
    )

    result = read_old_workbook(
        content,
        "custom_start.xlsx",
        "Data",
        header_row=1,
        data_start_row=3,
    )

    assert result.excel_rows == (3, 4)

    assert (
        result.records[0].cells[0].value
        == "110"
    )


def test_multiple_internal_blank_rows_preserved():

    content = make_workbook(
        [
            ["ID", "Item"],
            ["110", "A"],
            [None, None],
            [None, None],
            ["111", "B"],
        ]
    )

    result = read_old_workbook(
        content,
        "blank_rows.xlsx",
        "Data",
    )

    assert result.excel_rows == (2, 3, 4, 5)

    assert result.records[1].is_blank

    assert result.records[2].is_blank


def test_explicit_larger_column_boundary_supported():

    content = make_workbook(
        [
            ["ID", "Item"],
            ["110", "A"],
        ]
    )

    result = read_old_workbook(
        content,
        "columns.xlsx",
        "Data",
        last_column=4,
    )

    assert result.column_count == 4

    assert result.records[0].cells[2].is_blank

    assert result.records[0].cells[3].is_blank


def test_column_truncation_rejected(sample):

    with pytest.raises(
        ExcelInputError,
        match="exclude original data",
    ):

        read_old_workbook(
            sample.old_content,
            "old.xlsx",
            OLD_SHEET,
            header_row=2,
            last_column=5,
        )


def test_incorrect_worksheet_dimensions_do_not_drop_data():

    content = make_workbook(
        [
            ["ID", "Item", "Amount"],
            ["110", "A", 100],
            ["111", "B", 200],
        ]
    )

    def transform(root):

        dimension = root.find(
            f"{{{MAIN_NS}}}dimension"
        )

        assert dimension is not None

        dimension.set(
            "ref",
            "A1:A1",
        )

    content = modify_worksheet_xml(
        content,
        transform,
    )

    result = read_old_workbook(
        content,
        "dimensions.xlsx",
        "Data",
    )

    assert result.column_count == 3

    assert result.row_count == 2

    assert result.records[-1].cells[2].value == 200


# ==========================================================
# 12. INVALID WORKBOOK SETTINGS
# ==========================================================

def test_unknown_worksheet_rejected(sample):

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            sample.old_content,
            "old.xlsx",
            "Missing Worksheet",
        )


@pytest.mark.parametrize(
    "header_row",
    [
        0,
        -1,
        1_048_577,
        True,
        1.5,
    ],
)
def test_invalid_header_row_rejected(
    sample,
    header_row,
):

    with pytest.raises(ModelValidationError):

        read_old_workbook(
            sample.old_content,
            "old.xlsx",
            OLD_SHEET,
            header_row=header_row,
        )


@pytest.mark.parametrize(
    "data_start_row",
    [
        1,
        2,
    ],
)
def test_data_start_must_follow_header(
    sample,
    data_start_row,
):

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            sample.old_content,
            "old.xlsx",
            OLD_SHEET,
            header_row=2,
            data_start_row=data_start_row,
        )


def test_invalid_workbook_role_rejected(sample):

    with pytest.raises(ExcelInputError):

        read_workbook_data(
            sample.old_content,
            "old.xlsx",
            OLD_SHEET,
            role="Old",
        )


def test_mapping_role_requires_mapping_reader(sample):

    with pytest.raises(ExcelInputError):

        read_workbook_data(
            sample.old_content,
            "old.xlsx",
            OLD_SHEET,
            role=WorkbookRole.MAPPING,
        )


def test_raw_numeric_unknown_sheet_rejected(sample):

    with pytest.raises(ExcelInputError):

        read_raw_numeric_values(
            sample.old_content,
            "old.xlsx",
            "Missing Worksheet",
        )


# ==========================================================
# 13. ZIP AND XML PACKAGE SAFETY TESTS
# ==========================================================

@pytest.mark.parametrize(
    "content",
    [
        b"Not an Excel workbook",
        b"PK",
        b"Invalid ZIP data",
    ],
)
def test_invalid_zip_package_rejected(content):

    with pytest.raises(ExcelInputError):

        validate_workbook_package(content)


def test_valid_workbook_package_accepted(sample):

    validate_workbook_package(
        sample.old_content
    )


def test_incomplete_excel_package_rejected():

    content = make_zip(
        [
            ("example.xml", "<root/>"),
        ]
    )

    with pytest.raises(
        ExcelInputError,
        match="workbook package",
    ):

        validate_workbook_package(
            content
        )


@pytest.mark.parametrize(
    "member_name",
    [
        "../unsafe.xml",
        "/absolute.xml",
        "xl/../../unsafe.xml",
        r"xl\unsafe.xml",
    ],
)
def test_unsafe_zip_member_rejected(
    member_name,
):

    content = make_zip(
        [
            (member_name, "<root/>"),
        ]
    )

    with pytest.raises(
        ExcelInputError,
        match="unsafe",
    ):

        validate_workbook_package(
            content
        )


def test_duplicate_zip_members_rejected():

    stream = BytesIO()

    with ZipFile(stream, "w") as archive:

        archive.writestr(
            "duplicate.xml",
            "<root/>",
        )

        # zipfile issues a warning when creating a
        # duplicate member. Capture this expected warning.

        with pytest.warns(
            UserWarning,
            match="Duplicate name",
        ):

            archive.writestr(
                "duplicate.xml",
                "<other/>",
            )

    with pytest.raises(
        ExcelInputError,
        match="duplicate",
    ):

        validate_workbook_package(
            stream.getvalue()
        )


@pytest.mark.parametrize(
    "encoding",
    [
        "utf-8",
        "utf-16-le",
        "utf-16-be",
    ],
)
def test_unsafe_xml_declaration_rejected(
    encoding,
):

    unsafe_xml = (
        '<!DOCTYPE root ['
        '<!ENTITY x "synthetic">]>'
        '<root>&x;</root>'
    ).encode(encoding)

    content = make_zip(
        [
            ("unsafe.xml", unsafe_xml),
        ]
    )

    with pytest.raises(
        ExcelInputError,
        match="Unsafe XML",
    ):

        validate_workbook_package(
            content
        )


def test_malformed_worksheet_xml_rejected():

    content = make_workbook(
        [
            ["ID"],
            ["110"],
        ]
    )

    content = replace_zip_member(
        content,
        SHEET_PART,
        lambda payload: b"<invalid",
    )

    with pytest.raises(ExcelInputError):

        read_old_workbook(
            content,
            "malformed.xlsx",
            "Data",
        )


def test_duplicate_physical_cell_coordinate_rejected():

    content = make_workbook(
        [
            ["ID", "Item"],
            ["110", "A"],
        ]
    )

    def transform(root):

        first_cell = root.find(
            f".//{{{MAIN_NS}}}c[@r='A2']"
        )

        second_cell = root.find(
            f".//{{{MAIN_NS}}}c[@r='B2']"
        )

        assert first_cell is not None

        assert second_cell is not None

        second_cell.set("r", "A2")

    content = modify_worksheet_xml(
        content,
        transform,
    )

    with pytest.raises(
        ExcelInputError,
        match="Duplicate physical cell",
    ):

        read_old_workbook(
            content,
            "duplicate_cell.xlsx",
            "Data",
        )


def test_missing_physical_cell_coordinate_rejected():

    content = make_workbook(
        [
            ["ID"],
            ["110"],
        ]
    )

    def transform(root):

        cell = root.find(
            f".//{{{MAIN_NS}}}c[@r='A2']"
        )

        assert cell is not None

        del cell.attrib["r"]

    content = modify_worksheet_xml(
        content,
        transform,
    )

    with pytest.raises(
        ExcelInputError,
        match="physical Excel coordinate",
    ):

        read_old_workbook(
            content,
            "missing_coordinate.xlsx",
            "Data",
        )


# ==========================================================
# 14. PROCESSING SAFETY LIMIT TESTS
# ==========================================================

def test_zip_member_limit(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        reader,
        "MAX_ZIP_MEMBERS",
        1,
    )

    with pytest.raises(
        ExcelInputError,
        match="too many ZIP members",
    ):

        validate_workbook_package(
            sample.old_content
        )


def test_expanded_zip_size_limit(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        reader,
        "MAX_EXPANDED_BYTES",
        10,
    )

    with pytest.raises(
        ExcelInputError,
        match="Expanded workbook",
    ):

        validate_workbook_package(
            sample.old_content
        )


def test_individual_xml_size_limit(
    sample,
    monkeypatch,
):

    monkeypatch.setattr(
        reader,
        "MAX_XML_PART_BYTES",
        10,
    )

    with pytest.raises(ExcelInputError):

        validate_workbook_package(
            sample.old_content
        )


def test_source_record_count_limit(
    monkeypatch,
):

    content = make_workbook(
        [
            ["ID", "Item"],
            ["110", "A"],
            ["111", "B"],
            ["112", "C"],
        ]
    )

    monkeypatch.setattr(
        reader,
        "MAX_SOURCE_RECORDS",
        2,
    )

    with pytest.raises(
        ExcelInputError,
        match="record safety limit",
    ):

        read_old_workbook(
            content,
            "record_limit.xlsx",
            "Data",
        )


def test_physical_cell_scan_limit(
    monkeypatch,
):

    content = make_workbook(
        [
            ["ID", "Item"],
            ["110", "A"],
        ]
    )

    monkeypatch.setattr(
        reader,
        "MAX_SCANNED_CELLS",
        3,
    )

    with pytest.raises(
        ExcelInputError,
        match="cell scan limit",
    ):

        read_old_workbook(
            content,
            "scan_limit.xlsx",
            "Data",
        )


def test_sparse_worksheet_boundary_limit(
    monkeypatch,
):

    workbook = Workbook()

    sheet = workbook.active

    sheet["A1"] = "ID"

    sheet["J10"] = 100

    content = workbook_bytes(
        workbook
    )

    monkeypatch.setattr(
        reader,
        "MAX_SCANNED_CELLS",
        20,
    )

    with pytest.raises(
        ExcelInputError,
        match="cell reading limit",
    ):

        read_old_workbook(
            content,
            "sparse_limit.xlsx",
            "Sheet",
        )


# ==========================================================
# 15. WORKBOOK INTEGRITY TESTS
# ==========================================================

def test_old_workbook_fingerprint_unchanged(sample):

    before = sample.old_hash

    read_old_workbook(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
        header_row=2,
    )

    after = calculate_fingerprint(
        sample.old_content
    )

    assert before == after


def test_new_workbook_fingerprint_unchanged(sample):

    before = sample.new_hash

    read_new_workbook(
        sample.new_content,
        "new.xlsx",
        NEW_SHEET,
    )

    after = calculate_fingerprint(
        sample.new_content
    )

    assert before == after


def test_mapping_workbook_fingerprint_unchanged(sample):

    before = sample.mapping_hash

    read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        MAPPING_SHEET,
    )

    after = calculate_fingerprint(
        sample.mapping_content
    )

    assert before == after


def test_parsed_workbook_references_match_inputs(sample):

    assert (
        sample.old_data.reference.fingerprint
        == sample.old_hash
    )

    assert (
        sample.new_data.reference.fingerprint
        == sample.new_hash
    )

    assert (
        sample.mapping_data.reference.fingerprint
        == sample.mapping_hash
    )


def test_repeated_read_produces_same_records(sample):

    first = sample.old_data

    second = read_old_workbook(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
        header_row=2,
    )

    assert first == second


def test_reader_does_not_create_workbook_files(
    sample,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        tmp_path.rglob("*")
    )

    read_old_workbook(
        sample.old_content,
        "old.xlsx",
        OLD_SHEET,
        header_row=2,
    )

    read_new_workbook(
        sample.new_content,
        "new.xlsx",
        NEW_SHEET,
    )

    read_mapping_workbook(
        sample.mapping_content,
        "mapping.xlsx",
        MAPPING_SHEET,
    )

    after = set(
        tmp_path.rglob("*")
    )

    assert before == after
