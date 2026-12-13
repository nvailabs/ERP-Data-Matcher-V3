"""
ERP Matcher - Excel Exporter Automated Tests.

60 automated tests covering:
- Export configuration and filename safety
- Excel value and data type protection
- Original workbook preservation
- Approved physical cell updates
- Formula, error and merged cell protection
- Validation and warning acknowledgement
- Separate formatted matching report
- XLSX and XLSM package handling
- Post-export integrity verification

All workbooks are generated in memory.
"""

from __future__ import annotations

from dataclasses import replace
from datetime import datetime, timezone
from decimal import Decimal
from io import BytesIO
from zipfile import ZipFile

import pytest

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill

from config.settings import (
    REPORT_FILE_PREFIX,
    UPDATED_FILE_SUFFIX,
)

from core.excel_reader import read_sheet

from core.mapping_engine import (
    MigrationConfig,
    run_migration,
)

from core.validator import (
    ValidationOptions,
    validate_migration,
)

from core.match_report import (
    REPORT_SHEET_ORDER,
    generate_match_report,
)

from core.exporter import (
    EXPORT_VERSION,
    XLSX_MIME_TYPE,
    XLSM_MIME_TYPE,
    REPORT_HEADER_COLOR,
    REPORT_SUCCESS_COLOR,
    EXCEL_MAX_TEXT_LENGTH,
    ExportError,
    ExportOptions,
    ExportedFile,
    ExportResult,
    validate_export_options,
    validate_output_filename,
    build_destination_filename,
    build_report_filename,
    get_mime_type,
    inspect_export_package,
    get_vba_parts,
    validate_excel_text,
    validate_excel_number,
    prepare_excel_value,
    write_safe_cell,
    workbook_snapshot,
    exported_values_equal,
    verify_destination_input,
    verify_exported_workbook,
    verify_exported_report,
    export_destination_workbook,
    export_matching_report,
    export_migration,
)

from tests.test_matching import create_sheet_data


# ==========================================================
# TEST HELPERS
# ==========================================================

def workbook_bytes(workbook):
    """Serialize a workbook without writing to disk."""

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def create_source():
    """Source data including safe literal text values."""

    return create_sheet_data(
        rows=[
            ["Old ABC LLC", "0005522"],
            ["XYZ LLC", "0005523"],
            ["Sunrise LLC", "0005524"],
            ["Literal Formula", "=1+2"],
            ["Literal Error", "#N/A"],
        ],
        headers=("Legacy Name", "Legacy ID"),
        filename="source.xlsx",
        sheet_name="Source",
        text_cells=("B5", "B6"),
    )


def create_mapping():

    return create_sheet_data(
        rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
        headers=("Old Name", "New Name"),
        filename="mapping.xlsx",
        sheet_name="Mapping",
    )


def create_config(overwrite_existing=False):

    return MigrationConfig(
        source_compare_column="Legacy Name",
        source_retrieve_column="Legacy ID",
        destination_compare_column="Customer Name",
        destination_target_column="Account Code",
        mapping_old_column="Old Name",
        mapping_new_column="New Name",
        overwrite_existing=overwrite_existing,
    )


def create_strict_options():

    return ValidationOptions(
        required_destination_columns=(
            "ID",
            "Customer Name",
            "Account Code",
            "Territory",
        ),
        unique_destination_columns=("ID",),
        block_unresolved_records=True,
    )


def create_destination_workbook():
    """Create a formatted ERPNext-like destination workbook."""

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Customer"

    rows = [
        [
            "ID",
            "Customer Name",
            "Account Code",
            "Territory",
            "Notes",
        ],
        [
            "CUST-001",
            "ABC LLC",
            None,
            "UAE",
            "Original note",
        ],
        [
            "CUST-002",
            "XYZ LLC",
            "EXISTING-ID",
            "Dubai",
            "=1+1",
        ],
        [
            "CUST-003",
            "Sunrise LLC",
            "   ",
            "Abu Dhabi",
            None,
        ],
        [None, None, None, None, None],
        [
            "CUST-004",
            "Literal Formula",
            None,
            "UAE",
            None,
        ],
        [
            "CUST-005",
            "Literal Error",
            None,
            "UAE",
            None,
        ],
    ]

    for row in rows:
        worksheet.append(row)

    for cell in worksheet[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF",
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="166534",
        )

    worksheet["C2"].fill = PatternFill(
        fill_type="solid",
        fgColor="FFF2CC",
    )

    worksheet["C2"].number_format = "@"

    worksheet.column_dimensions["A"].width = 20
    worksheet.column_dimensions["B"].width = 35
    worksheet.column_dimensions["C"].width = 22

    worksheet.row_dimensions[2].height = 25

    worksheet.freeze_panes = "B2"
    worksheet.auto_filter.ref = "A1:E7"

    reference = workbook.create_sheet("Reference")

    reference["A1"] = "Reference Information"
    reference["A2"] = "KEEP-REFERENCE"
    reference["B2"] = "=10+20"

    reference["A4"] = "Merged reference"
    reference.merge_cells("A4:B4")

    reference.column_dimensions["A"].width = 35
    reference.sheet_state = "hidden"

    return workbook


def create_export_case(
    modify_workbook=None,
    overwrite_existing=False,
    filename="ERPNext_Customers.xlsx",
    content_transform=None,
):
    """Prepare all inputs required for an export."""

    workbook = create_destination_workbook()

    try:

        if modify_workbook is not None:
            modify_workbook(workbook)

        content = workbook_bytes(workbook)

    finally:

        workbook.close()

    if content_transform is not None:
        content = content_transform(content)

    source = create_source()
    mapping = create_mapping()

    destination = read_sheet(
        content=content,
        filename=filename,
        sheet_name="Customer",
        header_row=1,
    )

    config = create_config(
        overwrite_existing=overwrite_existing,
    )

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    return {
        "destination_content": content,
        "source": source,
        "destination": destination,
        "mapping": mapping,
        "config": config,
        "result": result,
    }


@pytest.fixture
def export_case():

    return create_export_case()


@pytest.fixture
def exported(export_case):

    return export_migration(
        **export_case,
        validation_options=create_strict_options(),
    )


@pytest.fixture
def updated_workbook(exported):

    workbook = load_workbook(
        BytesIO(
            exported.destination_file.content
        ),
        data_only=False,
    )

    try:
        yield workbook

    finally:
        workbook.close()


@pytest.fixture
def report_workbook(exported):

    workbook = load_workbook(
        BytesIO(
            exported.report_file.content
        ),
        data_only=False,
    )

    try:
        yield workbook

    finally:
        workbook.close()


@pytest.fixture
def warning_case():

    def modify(workbook):

        workbook["Customer"]["B7"] = (
            "Unknown Company"
        )

    return create_export_case(
        modify_workbook=modify,
    )


def acknowledge_warnings():

    return ExportOptions(
        warnings_acknowledged=True,
    )


def report_headers(worksheet):

    return {
        cell.value: cell.column
        for cell in worksheet[1]
    }


def rewrite_zip(content, replacements=None, additions=None):
    """Rewrite selected ZIP entries for package tests."""

    replacements = replacements or {}
    additions = additions or {}

    output = BytesIO()

    with ZipFile(BytesIO(content), "r") as source:

        with ZipFile(output, "w") as target:

            for member in source.infolist():

                data = replacements.get(
                    member.filename,
                    source.read(member.filename),
                )

                target.writestr(member, data)

            for name, data in additions.items():

                target.writestr(name, data)

    return output.getvalue()


def make_macro_enabled_container(content):
    """
    Create a macro-enabled XLSM package without VBA code.

    This tests the macro-enabled container format only.
    It does not create a VBA project.
    """

    with ZipFile(BytesIO(content)) as archive:

        types = archive.read(
            "[Content_Types].xml"
        )

    old_type = (
        b"application/vnd.openxmlformats-officedocument."
        b"spreadsheetml.sheet.main+xml"
    )

    new_type = (
        b"application/vnd.ms-excel."
        b"sheet.macroEnabled.main+xml"
    )

    assert old_type in types

    return rewrite_zip(
        content,
        replacements={
            "[Content_Types].xml":
                types.replace(old_type, new_type),
        },
    )


# ==========================================================
# CATEGORY 1 - EXPORT MODELS AND FILENAME SAFETY
# 10 TESTS
# ==========================================================


# TEST 01
def test_export_options_defaults():

    options = ExportOptions()

    assert options.warnings_acknowledged is False

    assert options.destination_output_filename is None

    assert options.report_output_filename is None

    validate_export_options(options)


# TEST 02
def test_exported_file_size_properties():

    file = ExportedFile(
        filename="test.xlsx",
        content=b"A" * 2048,
        mime_type=XLSX_MIME_TYPE,
    )

    assert file.size_bytes == 2048
    assert file.size_kb == 2.0
    assert file.size_mb == round(2048 / 1048576, 2)


# TEST 03
def test_default_destination_filename():

    expected = (
        "Customers"
        + UPDATED_FILE_SUFFIX
        + ".xlsx"
    )

    assert build_destination_filename(
        "Customers.xlsx"
    ) == expected

    assert build_destination_filename(
        "Customers.xlsm"
    ).endswith(".xlsm")


# TEST 04
def test_default_report_filename():

    expected = (
        REPORT_FILE_PREFIX
        + "_Customers.xlsx"
    )

    assert build_report_filename(
        "Customers.xlsx"
    ) == expected

    assert build_report_filename(
        "Customers.xlsm"
    ) == expected


# TEST 05
def test_custom_output_filenames():

    assert build_destination_filename(
        "Customers.xlsx",
        "Updated Customers.xlsx",
    ) == "Updated Customers.xlsx"

    assert build_report_filename(
        "Customers.xlsx",
        "Migration Report.xlsx",
    ) == "Migration Report.xlsx"


# TEST 06
def test_excel_mime_types():

    assert get_mime_type(
        "file.xlsx"
    ) == XLSX_MIME_TYPE

    assert get_mime_type(
        "file.XLSX"
    ) == XLSX_MIME_TYPE

    assert get_mime_type(
        "file.xlsm"
    ) == XLSM_MIME_TYPE

    with pytest.raises(ExportError):

        get_mime_type("file.csv")


# TEST 07
def test_invalid_export_filenames():

    invalid_names = [
        "",
        " ",
        "../file.xlsx",
        "folder/file.xlsx",
        "folder\\file.xlsx",
        "file?.xlsx",
        "file*.xlsx",
        "file:.xlsx",
        "file\x00.xlsx",
        "file.xlsx ",
        "file.xlsx.",
        "file.xls",
        "file.csv",
        "A" * 241 + ".xlsx",
        None,
        123,
    ]

    for filename in invalid_names:

        with pytest.raises(ExportError):

            validate_output_filename(filename)


# TEST 08
def test_reserved_windows_filenames():

    reserved = [
        "CON.xlsx",
        "PRN.xlsx",
        "AUX.xlsx",
        "NUL.xlsx",
        "COM1.xlsx",
        "COM9.xlsm",
        "LPT1.xlsx",
        "LPT9.xlsx",
    ]

    for filename in reserved:

        with pytest.raises(ExportError):

            validate_output_filename(filename)


# TEST 09
def test_original_filename_and_extension_protection():

    with pytest.raises(ExportError):

        build_destination_filename(
            "Customers.xlsx",
            "customers.xlsx",
        )

    with pytest.raises(ExportError):

        build_destination_filename(
            "Customers.xlsx",
            "Customers_updated.xlsm",
        )

    with pytest.raises(ExportError):

        build_destination_filename(
            "Customers.xlsm",
            "Customers_updated.xlsx",
        )

    with pytest.raises(ExportError):

        build_report_filename(
            "Customers.xlsx",
            "Report.xlsm",
        )


# TEST 10
def test_invalid_export_options():

    invalid_options = [
        None,
        "INVALID",
        ExportOptions(
            warnings_acknowledged=1,
        ),
        ExportOptions(
            warnings_acknowledged="yes",
        ),
        ExportOptions(
            destination_output_filename="../file.xlsx",
        ),
        ExportOptions(
            report_output_filename="bad?.xlsx",
        ),
    ]

    for options in invalid_options:

        with pytest.raises(ExportError):

            validate_export_options(options)


# ==========================================================
# CATEGORY 2 - EXCEL VALUE AND DATA TYPE PROTECTION
# 10 TESTS
# ==========================================================


# TEST 11
def test_excel_text_length_limit():

    validate_excel_text(
        "A" * EXCEL_MAX_TEXT_LENGTH
    )

    with pytest.raises(ExportError):

        validate_excel_text(
            "A" * (EXCEL_MAX_TEXT_LENGTH + 1)
        )


# TEST 12
def test_excel_text_unicode_length_limit():

    # Each emoji occupies two UTF-16 code units.

    validate_excel_text(
        "😀" * 16383
    )

    with pytest.raises(ExportError):

        validate_excel_text(
            "😀" * 16384
        )


# TEST 13
def test_invalid_excel_text_characters():

    invalid_values = [
        "Invalid\x00Text",
        "Invalid\x01Text",
        "Invalid\x0bText",
        "Invalid\ufffeText",
        "Invalid\uffffText",
        "\ud800",
    ]

    for value in invalid_values:

        with pytest.raises(ExportError):

            validate_excel_text(value)

    validate_excel_text("Line 1\nLine 2")
    validate_excel_text("Column A\tColumn B")


# TEST 14
def test_missing_excel_values():

    assert prepare_excel_value(None) is None

    assert prepare_excel_value(
        float("nan")
    ) is None

    assert prepare_excel_value("") == ""

    assert prepare_excel_value("   ") == "   "

    for value in (
        None,
        "",
        "   ",
        float("nan"),
    ):

        with pytest.raises(ExportError):

            prepare_excel_value(
                value,
                allow_missing=False,
            )


# TEST 15
def test_zero_and_boolean_values_are_preserved():

    assert prepare_excel_value(
        0,
        allow_missing=False,
    ) == 0

    assert type(
        prepare_excel_value(0)
    ) is int

    assert prepare_excel_value(
        False,
        allow_missing=False,
    ) is False

    assert prepare_excel_value(True) is True


# TEST 16
def test_numeric_precision_protection():

    validate_excel_number(
        123456789012345
    )

    with pytest.raises(ExportError):

        validate_excel_number(
            1234567890123456
        )

    with pytest.raises(ExportError):

        prepare_excel_value(
            1234567890123456,
            allow_missing=False,
        )

    assert prepare_excel_value(
        "1234567890123456"
    ) == "1234567890123456"

    assert prepare_excel_value(
        Decimal("12.50")
    ) == 12.5


# TEST 17
def test_nonfinite_and_out_of_range_numbers():

    for value in (
        float("inf"),
        float("-inf"),
        Decimal("Infinity"),
        Decimal("1e400"),
        Decimal("1e-400"),
    ):

        with pytest.raises(ExportError):

            validate_excel_number(value)

    with pytest.raises(ExportError):

        prepare_excel_value(
            float("inf"),
            allow_missing=False,
        )


# TEST 18
def test_datetime_and_unsupported_value_protection():

    valid = datetime(
        2026, 12, 13, 10, 30, 0, 123000
    )

    assert prepare_excel_value(valid) == valid

    with pytest.raises(ExportError):

        prepare_excel_value(
            datetime(
                2026, 12, 13,
                tzinfo=timezone.utc,
            )
        )

    with pytest.raises(ExportError):

        prepare_excel_value(
            datetime(
                2026, 12, 13,
                microsecond=123456,
            )
        )

    with pytest.raises(ExportError):

        prepare_excel_value(
            {"unsupported": True}
        )


# TEST 19
def test_safe_literal_text_roundtrip():

    workbook = Workbook()
    worksheet = workbook.active

    values = [
        "000123",
        "=1+2",
        "#N/A",
        "#DIV/0!",
        "+SUM(A1:A2)",
        "-123",
        "@example",
    ]

    try:

        for row, value in enumerate(
            values,
            start=1,
        ):

            write_safe_cell(
                worksheet.cell(row, 1),
                value,
            )

        content = workbook_bytes(workbook)

    finally:

        workbook.close()

    reopened = load_workbook(
        BytesIO(content),
        data_only=False,
    )

    try:

        for row, expected in enumerate(
            values,
            start=1,
        ):

            cell = reopened.active.cell(row, 1)

            assert cell.value == expected
            assert cell.data_type == "s"

    finally:

        reopened.close()


# TEST 20
def test_roundtrip_value_comparison():

    assert exported_values_equal(
        "000123", "000123"
    )

    assert not exported_values_equal(
        "000123", 123
    )

    assert not exported_values_equal(
        False, 0
    )

    assert exported_values_equal(
        100, 100.0
    )

    assert exported_values_equal(
        None, None
    )

    assert not exported_values_equal(
        None, ""
    )

    assert exported_values_equal(
        "", None
    )

    assert not exported_values_equal(
        "ABC", "abc"
    )


# ==========================================================
# CATEGORY 3 - DESTINATION WORKBOOK PRESERVATION
# 12 TESTS
# ==========================================================


# TEST 21
def test_complete_export_result(exported):

    assert isinstance(exported, ExportResult)

    assert isinstance(
        exported.destination_file,
        ExportedFile,
    )

    assert isinstance(
        exported.report_file,
        ExportedFile,
    )

    assert exported.integrity_verified is True

    assert exported.updated_cells == 4

    assert exported.validation.error_count == 0

    assert exported.validation.warning_count == 0

    assert exported.destination_file.content

    assert exported.report_file.content

    assert exported.destination_file.mime_type == (
        XLSX_MIME_TYPE
    )


# TEST 22
def test_approved_destination_cell_updates(
    updated_workbook,
):

    worksheet = updated_workbook["Customer"]

    expected = {
        "C2": "0005522",
        "C4": "0005524",
        "C6": "=1+2",
        "C7": "#N/A",
    }

    for address, value in expected.items():

        assert worksheet[address].value == value

        assert worksheet[address].data_type == "s"


# TEST 23
def test_existing_destination_value_is_preserved(
    updated_workbook,
):

    cell = updated_workbook["Customer"]["C3"]

    assert cell.value == "EXISTING-ID"

    assert cell.data_type == "s"


# TEST 24
def test_physical_excel_rows_and_blank_rows(
    export_case,
    updated_workbook,
):

    result = export_case["result"]

    assert list(
        export_case["destination"].dataframe.index
    ) == [2, 3, 4, 6, 7]

    assert [
        update.excel_row
        for update in result.cell_updates
    ] == [2, 4, 6, 7]

    assert all(
        update.excel_column == 3
        for update in result.cell_updates
    )

    worksheet = updated_workbook["Customer"]

    assert all(
        worksheet.cell(5, column).value is None
        for column in range(1, 6)
    )


# TEST 25
def test_destination_headers_and_dimensions(
    updated_workbook,
):

    worksheet = updated_workbook["Customer"]

    assert [
        cell.value
        for cell in worksheet[1]
    ] == [
        "ID",
        "Customer Name",
        "Account Code",
        "Territory",
        "Notes",
    ]

    assert worksheet.max_row == 7
    assert worksheet.max_column == 5

    assert updated_workbook.sheetnames == [
        "Customer",
        "Reference",
    ]


# TEST 26
def test_original_unrelated_data_is_preserved(
    export_case,
    updated_workbook,
):

    original = load_workbook(
        BytesIO(
            export_case["destination_content"]
        ),
        data_only=False,
    )

    try:

        before = original["Customer"]
        after = updated_workbook["Customer"]

        approved = {
            (update.excel_row, update.excel_column)
            for update in export_case[
                "result"
            ].cell_updates
        }

        for row in range(1, 8):

            for column in range(1, 6):

                if (row, column) in approved:
                    continue

                first = before.cell(row, column)
                second = after.cell(row, column)

                assert first.value == second.value

                assert first.data_type == second.data_type

    finally:

        original.close()


# TEST 27
def test_existing_formula_expressions_are_preserved(
    updated_workbook,
):

    customer = updated_workbook["Customer"]

    reference = updated_workbook["Reference"]

    assert customer["E3"].value == "=1+1"

    assert customer["E3"].data_type == "f"

    assert reference["B2"].value == "=10+20"

    assert reference["B2"].data_type == "f"


# TEST 28
def test_header_and_target_cell_formatting(
    updated_workbook,
):

    worksheet = updated_workbook["Customer"]

    assert worksheet["A1"].font.bold is True

    assert worksheet["A1"].fill.fgColor.rgb.endswith(
        "166534"
    )

    assert worksheet["C2"].fill.fgColor.rgb.endswith(
        "FFF2CC"
    )

    assert worksheet["C2"].number_format == "@"

    assert worksheet["C4"].value == "0005524"


# TEST 29
def test_column_widths_and_row_heights(
    updated_workbook,
):

    worksheet = updated_workbook["Customer"]

    assert worksheet.column_dimensions["A"].width == 20

    assert worksheet.column_dimensions["B"].width == 35

    assert worksheet.column_dimensions["C"].width == 22

    assert worksheet.row_dimensions[2].height == 25


# TEST 30
def test_freeze_panes_and_filter_preservation(
    updated_workbook,
):

    worksheet = updated_workbook["Customer"]

    assert worksheet.freeze_panes == "B2"

    assert worksheet.auto_filter.ref == "A1:E7"


# TEST 31
def test_additional_hidden_and_merged_worksheet(
    updated_workbook,
):

    worksheet = updated_workbook["Reference"]

    assert worksheet.sheet_state == "hidden"

    assert worksheet["A2"].value == "KEEP-REFERENCE"

    assert worksheet["A4"].value == "Merged reference"

    assert "A4:B4" in {
        str(item)
        for item in worksheet.merged_cells.ranges
    }

    assert worksheet.column_dimensions["A"].width == 35


# TEST 32
def test_original_workbook_bytes_remain_unchanged(
    export_case,
    exported,
):

    original_content = export_case[
        "destination_content"
    ]

    assert original_content != (
        exported.destination_file.content
    )

    original = load_workbook(
        BytesIO(original_content),
        data_only=False,
    )

    try:

        worksheet = original["Customer"]

        assert worksheet["C2"].value is None

        assert worksheet["C3"].value == "EXISTING-ID"

        assert worksheet["C4"].value == "   "

        assert worksheet["C6"].value is None

        assert worksheet["C7"].value is None

    finally:

        original.close()


# ==========================================================
# CATEGORY 4 - INTEGRITY AND EXPORT AUTHORIZATION
# 10 TESTS
# ==========================================================


# TEST 33
def test_existing_value_overwrite_requires_configuration():

    case = create_export_case(
        overwrite_existing=True,
    )

    exported = export_migration(**case)

    assert exported.updated_cells == 5

    workbook = load_workbook(
        BytesIO(
            exported.destination_file.content
        )
    )

    try:

        assert workbook["Customer"]["C3"].value == (
            "0005523"
        )

        assert exported.report.summary[
            "overwritten_cells"
        ] == 1

    finally:

        workbook.close()


# TEST 34
def test_tampered_migration_summary_is_blocked(
    export_case,
):

    result = export_case["result"]

    summary = dict(result.summary)

    summary["updated_cells"] = 999

    modified = replace(
        result,
        summary=summary,
    )

    case = {
        **export_case,
        "result": modified,
    }

    with pytest.raises(ExportError):

        export_migration(**case)


# TEST 35
def test_unauthorized_cell_coordinates_are_blocked(
    export_case,
):

    result = export_case["result"]

    invalid_update = replace(
        result.cell_updates[0],
        excel_column=4,
    )

    modified = replace(
        result,
        cell_updates=(
            invalid_update,
            *result.cell_updates[1:],
        ),
    )

    case = {
        **export_case,
        "result": modified,
    }

    with pytest.raises(ExportError):

        export_destination_workbook(**case)


# TEST 36
def test_modified_original_destination_is_blocked(
    export_case,
):

    workbook = load_workbook(
        BytesIO(
            export_case["destination_content"]
        )
    )

    try:

        workbook["Customer"]["D2"] = (
            "Unauthorized Change"
        )

        modified_content = workbook_bytes(
            workbook
        )

    finally:

        workbook.close()

    case = {
        **export_case,
        "destination_content": modified_content,
    }

    with pytest.raises(
        ExportError,
        match="no longer matches",
    ):

        export_migration(**case)


# TEST 37
def test_formula_and_excel_error_targets_are_protected():

    def modify(workbook):

        worksheet = workbook["Customer"]

        worksheet["C2"] = "=10+20"

        worksheet["C4"] = "#DIV/0!"

    case = create_export_case(
        modify_workbook=modify,
        overwrite_existing=True,
    )

    updates = case["result"].cell_updates

    assert all(
        update.excel_row not in (2, 4)
        for update in updates
    )

    exported = export_destination_workbook(
        **case,
        export_options=acknowledge_warnings(),
    )

    workbook = load_workbook(
        BytesIO(exported.content),
        data_only=False,
    )

    try:

        worksheet = workbook["Customer"]

        assert worksheet["C2"].value == "=10+20"

        assert worksheet["C2"].data_type == "f"

        assert worksheet["C4"].value == "#DIV/0!"

        assert worksheet["C4"].data_type == "e"

    finally:

        workbook.close()


# TEST 38
def test_merged_target_cell_update_is_blocked():

    def modify(workbook):

        workbook["Customer"].merge_cells(
            "C2:D2"
        )

    case = create_export_case(
        modify_workbook=modify,
    )

    assert any(
        update.excel_row == 2
        for update in case["result"].cell_updates
    )

    with pytest.raises(
        ExportError,
        match="merged cell",
    ):

        export_destination_workbook(
            **case,
            export_options=acknowledge_warnings(),
        )


# TEST 39
def test_locked_protected_worksheet_is_blocked():

    def modify(workbook):

        worksheet = workbook["Customer"]

        worksheet.protection.sheet = True

    case = create_export_case(
        modify_workbook=modify,
    )

    with pytest.raises(
        ExportError,
        match="locked cell",
    ):

        export_destination_workbook(
            **case,
            export_options=acknowledge_warnings(),
        )


# TEST 40
def test_unacknowledged_validation_warnings_block_export(
    warning_case,
):

    with pytest.raises(
        ExportError,
        match="authorization failed",
    ):

        export_migration(**warning_case)


# TEST 41
def test_acknowledged_warnings_allow_flexible_export(
    warning_case,
):

    exported = export_migration(
        **warning_case,
        export_options=acknowledge_warnings(),
    )

    assert exported.integrity_verified is True

    assert exported.updated_cells == 3

    assert exported.validation.warning_count > 0

    assert exported.validation.error_count == 0

    workbook = load_workbook(
        BytesIO(
            exported.destination_file.content
        )
    )

    try:

        assert workbook["Customer"]["C7"].value is None

    finally:

        workbook.close()


# TEST 42
def test_strict_validation_cannot_be_bypassed(
    warning_case,
):

    with pytest.raises(
        ExportError,
        match="authorization failed",
    ):

        export_migration(
            **warning_case,
            validation_options=create_strict_options(),
            export_options=acknowledge_warnings(),
        )


# ==========================================================
# CATEGORY 5 - SEPARATE MATCHING REPORT
# 8 TESTS
# ==========================================================


# TEST 43
def test_matching_report_has_nine_worksheets(
    report_workbook,
):

    assert len(report_workbook.sheetnames) == 9

    assert tuple(
        report_workbook.sheetnames
    ) == REPORT_SHEET_ORDER


# TEST 44
def test_matching_report_dimensions_and_headers(
    report_workbook,
):

    worksheet = report_workbook["Matching Report"]

    assert worksheet.max_row == 6

    assert worksheet.max_column == 35

    headers = report_headers(worksheet)

    assert "Matching Status" in headers

    assert "Source Excel Rows" in headers

    assert "Mapping Excel Rows" in headers

    assert "Final Destination Value" in headers


# TEST 45
def test_report_headers_freeze_panes_and_filters(
    report_workbook,
):

    for worksheet in report_workbook.worksheets:

        assert worksheet.freeze_panes == "A2"

        assert worksheet.auto_filter.ref is not None

        assert worksheet.sheet_view.showGridLines is False

        for cell in worksheet[1]:

            assert cell.font.bold is True

            assert cell.fill.fgColor.rgb.endswith(
                REPORT_HEADER_COLOR
            )


# TEST 46
def test_report_matching_status_colors(
    report_workbook,
):

    worksheet = report_workbook["Matching Report"]

    headers = report_headers(worksheet)

    status_column = headers[
        "Matching Status"
    ]

    mapping_cell = worksheet.cell(
        row=2,
        column=status_column,
    )

    assert mapping_cell.value == "Mapping Match"

    assert mapping_cell.fill.fgColor.rgb.endswith(
        REPORT_SUCCESS_COLOR
    )

    exact_cell = worksheet.cell(
        row=4,
        column=status_column,
    )

    assert exact_cell.value == "Exact Match"

    assert exact_cell.fill.fgColor.rgb.endswith(
        REPORT_SUCCESS_COLOR
    )


# TEST 47
def test_report_preserves_literal_text_and_leading_zeros(
    report_workbook,
):

    worksheet = report_workbook["Matching Report"]

    headers = report_headers(worksheet)

    column = headers["Final Destination Value"]

    expected = {
        2: "0005522",
        4: "0005524",
        5: "=1+2",
        6: "#N/A",
    }

    for row, value in expected.items():

        cell = worksheet.cell(row, column)

        assert cell.value == value

        assert cell.data_type == "s"

        assert cell.number_format == "@"


# TEST 48
def test_report_source_and_mapping_provenance(
    report_workbook,
):

    worksheet = report_workbook["Matching Report"]

    headers = report_headers(worksheet)

    assert worksheet.cell(
        2,
        headers["Destination Excel Row"],
    ).value == 2

    assert worksheet.cell(
        2,
        headers["Source Excel Rows"],
    ).value == "2"

    assert worksheet.cell(
        2,
        headers["Mapping Excel Rows"],
    ).value == "2"

    assert worksheet.cell(
        2,
        headers["Mapping Old Value"],
    ).value == "Old ABC LLC"

    assert worksheet.cell(
        2,
        headers["Mapping New Value"],
    ).value == "ABC LLC"


# TEST 49
def test_matching_report_is_separate_from_destination(
    updated_workbook,
    report_workbook,
):

    assert "Matching Report" not in (
        updated_workbook.sheetnames
    )

    assert "Validation Issues" not in (
        updated_workbook.sheetnames
    )

    assert "Customer" not in (
        report_workbook.sheetnames
    )

    assert "Reference" not in (
        report_workbook.sheetnames
    )

    worksheet = updated_workbook["Customer"]

    headers = [
        cell.value
        for cell in worksheet[1]
    ]

    assert "Matching Status" not in headers

    assert "Source Excel Rows" not in headers

    assert "Mapping Excel Rows" not in headers


# TEST 50
def test_blocked_migration_can_export_audit_report(
    warning_case,
):

    validation = validate_migration(
        warning_case["source"],
        warning_case["destination"],
        warning_case["mapping"],
        warning_case["config"],
        warning_case["result"],
        create_strict_options(),
    )

    assert validation.can_export is False

    report = generate_match_report(
        warning_case["result"],
        validation,
    )

    file = export_matching_report(
        report,
        filename="Blocked_Report.xlsx",
    )

    assert file.filename == "Blocked_Report.xlsx"

    assert file.content

    workbook = load_workbook(
        BytesIO(file.content),
        data_only=False,
    )

    try:

        issues = workbook["Validation Issues"]

        headers = report_headers(issues)

        severity_column = headers["Severity"]

        severities = [
            issues.cell(
                row,
                severity_column,
            ).value
            for row in range(
                2,
                issues.max_row + 1,
            )
        ]

        assert "ERROR" in severities

    finally:

        workbook.close()


# ==========================================================
# CATEGORY 6 - WORKBOOK PACKAGE AND XLSM COMPATIBILITY
# 6 TESTS
# ==========================================================


# TEST 51
def test_invalid_excel_package_is_rejected():

    for content in (
        b"",
        b"Not an Excel file",
        None,
        "Invalid content",
    ):

        with pytest.raises(ExportError):

            inspect_export_package(
                content,
                "test.xlsx",
            )


# TEST 52
def test_valid_xlsx_package_and_extension_mismatch(
    export_case,
):

    content = export_case[
        "destination_content"
    ]

    inspect_export_package(
        content,
        "test.xlsx",
    )

    assert get_vba_parts(content) == {}

    with pytest.raises(ExportError):

        inspect_export_package(
            content,
            "test.xlsm",
        )


# TEST 53
def test_unsupported_chart_workbook_is_rejected():

    workbook = create_destination_workbook()

    try:

        worksheet = workbook["Reference"]

        worksheet["D1"] = "Values"
        worksheet["D2"] = 10
        worksheet["D3"] = 20

        chart = BarChart()

        chart.add_data(
            Reference(
                worksheet,
                min_col=4,
                min_row=1,
                max_row=3,
            ),
            titles_from_data=True,
        )

        worksheet.add_chart(chart, "F2")

        content = workbook_bytes(workbook)

    finally:

        workbook.close()

    with pytest.raises(
        ExportError,
        match="unsupported",
    ):

        inspect_export_package(
            content,
            "chart_workbook.xlsx",
        )


# TEST 54
def test_unsupported_workbook_package_parts_are_rejected(
    export_case,
):

    content = export_case[
        "destination_content"
    ]

    unsupported_parts = (
        "xl/activeX/control1.xml",
        "xl/embeddings/object1.bin",
        "xl/externalLinks/externalLink1.xml",
        "xl/pivotCache/pivotCacheDefinition1.xml",
        "customXml/item1.xml",
        "xl/vbaProjectSignature.bin",
    )

    for part_name in unsupported_parts:

        modified = rewrite_zip(
            content,
            additions={
                part_name: b"TEST PACKAGE CONTENT",
            },
        )

        with pytest.raises(
            ExportError,
            match="unsupported",
        ):

            inspect_export_package(
                modified,
                "test.xlsx",
            )


# TEST 55
def test_macro_enabled_container_format(
    export_case,
):

    original = export_case[
        "destination_content"
    ]

    macro_content = make_macro_enabled_container(
        original
    )

    inspect_export_package(
        macro_content,
        "Customers.xlsm",
    )

    with pytest.raises(ExportError):

        inspect_export_package(
            macro_content,
            "Customers.xlsx",
        )

    assert get_vba_parts(macro_content) == {}

    workbook = load_workbook(
        BytesIO(macro_content),
        keep_vba=True,
        data_only=False,
    )

    try:

        assert workbook.sheetnames == [
            "Customer",
            "Reference",
        ]

        assert workbook["Customer"]["A2"].value == (
            "CUST-001"
        )

    finally:

        workbook.close()

        if workbook.vba_archive is not None:
            workbook.vba_archive.close()


# TEST 56
def test_xlsm_no_update_export_preserves_package_bytes():

    def modify(workbook):

        worksheet = workbook["Customer"]

        for row in (2, 3, 4, 6, 7):

            worksheet.cell(
                row,
                3,
                f"EXISTING-{row}",
            )

    case = create_export_case(
        modify_workbook=modify,
        filename="Customers.xlsm",
        content_transform=make_macro_enabled_container,
    )

    assert case["result"].total_updates == 0

    file = export_destination_workbook(
        **case,
        validation_options=create_strict_options(),
    )

    assert file.filename == (
        "Customers"
        + UPDATED_FILE_SUFFIX
        + ".xlsm"
    )

    assert file.mime_type == XLSM_MIME_TYPE

    assert file.content == (
        case["destination_content"]
    )

    assert get_vba_parts(file.content) == {}


# ==========================================================
# CATEGORY 7 - POST-EXPORT VERIFICATION
# 4 TESTS
# ==========================================================


# TEST 57
def test_xlsx_no_update_export_preserves_original_bytes():

    def modify(workbook):

        worksheet = workbook["Customer"]

        for row in (2, 3, 4, 6, 7):

            worksheet.cell(
                row,
                3,
                f"EXISTING-{row}",
            )

    case = create_export_case(
        modify_workbook=modify,
    )

    assert case["result"].total_updates == 0

    exported = export_migration(
        **case,
        validation_options=create_strict_options(),
    )

    assert exported.updated_cells == 0

    assert exported.integrity_verified is True

    assert exported.destination_file.content == (
        case["destination_content"]
    )

    assert exported.report_file.content


# TEST 58
def test_post_export_verification_detects_cell_tampering(
    export_case,
    exported,
):

    original = load_workbook(
        BytesIO(
            export_case["destination_content"]
        ),
        data_only=False,
        rich_text=True,
    )

    try:

        snapshot = workbook_snapshot(original)

    finally:

        original.close()

    modified = load_workbook(
        BytesIO(
            exported.destination_file.content
        ),
        data_only=False,
    )

    try:

        modified["Customer"]["D2"] = (
            "Unauthorized Change"
        )

        tampered_content = workbook_bytes(modified)

    finally:

        modified.close()

    with pytest.raises(
        ExportError,
        match="Unauthorized cell change",
    ):

        verify_exported_workbook(
            original_content=export_case[
                "destination_content"
            ],
            exported_content=tampered_content,
            filename=exported.destination_file.filename,
            original_snapshot=snapshot,
            result=export_case["result"],
        )


# TEST 59
def test_post_export_report_verification_detects_tampering(
    exported,
):

    workbook = load_workbook(
        BytesIO(
            exported.report_file.content
        ),
        data_only=False,
    )

    try:

        worksheet = workbook["Matching Report"]

        headers = report_headers(worksheet)

        worksheet.cell(
            2,
            headers["Final Destination Value"],
            "WRONG-ID",
        )

        tampered_content = workbook_bytes(workbook)

    finally:

        workbook.close()

    with pytest.raises(
        ExportError,
        match="Report value mismatch",
    ):

        verify_exported_report(
            tampered_content,
            exported.report.get_report_tables(),
        )


# TEST 60
def test_complete_export_summary_and_filename_collisions(
    export_case,
):

    exported = export_migration(
        **export_case,
        validation_options=create_strict_options(),
        export_options=ExportOptions(
            destination_output_filename="ERPNext_Final.xlsx",
            report_output_filename="Migration_Audit.xlsx",
        ),
    )

    summary = exported.summary()

    assert summary["export_version"] == EXPORT_VERSION

    assert summary["destination_filename"] == (
        "ERPNext_Final.xlsx"
    )

    assert summary["report_filename"] == (
        "Migration_Audit.xlsx"
    )

    assert summary["updated_cells"] == 4

    assert summary["validation_errors"] == 0

    assert summary["validation_warnings"] == 0

    assert summary["integrity_verified"] is True

    assert exported.total_size_bytes == (
        len(exported.destination_file.content)
        + len(exported.report_file.content)
    )

    invalid_options = [
        ExportOptions(
            destination_output_filename="source.xlsx",
        ),
        ExportOptions(
            report_output_filename="mapping.xlsx",
        ),
        ExportOptions(
            report_output_filename="ERPNext_Customers.xlsx",
        ),
        ExportOptions(
            destination_output_filename="Same.xlsx",
            report_output_filename="same.xlsx",
        ),
    ]

    for options in invalid_options:

        with pytest.raises(ExportError):

            export_migration(
                **export_case,
                export_options=options,
            )