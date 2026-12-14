
"""
ERP Data Migration Assistant - Data Comparison Excel Reader.

Version: 1.0.0

Independent, in-memory Excel reading for:

    1. Old ERP workbooks.
    2. New ERP workbooks.
    3. Column mapping workbooks.

Preserves original records, physical Excel positions,
duplicate records, blank rows within the data boundary,
cell values, formats and stored numeric representations.

No source workbook is modified.
No workbook is automatically written to disk.
No formula or macro is executed.
"""

from __future__ import annotations

import hashlib
import posixpath

from contextlib import contextmanager
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

from core.data_comparison.models import (
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    DataComparisonError,
    WorkbookRole,
    CellKind,
    WorkbookReference,
    ColumnDefinition,
    CellData,
    SourceRecord,
    WorkbookData,
    ColumnMapping,
    MappingData,
    validate_excel_row,
    validate_excel_column,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

READER_VERSION = "1.0.0"

SUPPORTED_EXTENSIONS = (
    ".xlsx",
    ".xlsm",
)

MAX_UPLOAD_SIZE_BYTES = 200 * 1024 * 1024

MAX_EXPANDED_BYTES = 512 * 1024 * 1024

MAX_XML_PART_BYTES = 128 * 1024 * 1024

MAX_ZIP_MEMBERS = 10_000

MAX_SCANNED_CELLS = 5_000_000

MAX_SOURCE_RECORDS = 250_000

MAIN_NS = (
    "http://schemas.openxmlformats.org/"
    "spreadsheetml/2006/main"
)

OFFICE_REL_NS = (
    "http://schemas.openxmlformats.org/"
    "officeDocument/2006/relationships"
)

PACKAGE_REL_NS = (
    "http://schemas.openxmlformats.org/"
    "package/2006/relationships"
)


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class ExcelInputError(DataComparisonError):
    """Raised when an Excel input cannot be read safely."""


# ==========================================================
# 3. WORKBOOK INSPECTION MODELS
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkbookInspection:

    filename: str

    sheet_names: tuple[str, ...]

    size_bytes: int

    fingerprint: str

    @property
    def size_mb(self) -> float:

        return self.size_bytes / (1024 * 1024)


@dataclass(frozen=True, slots=True)
class RawCellInformation:

    excel_row: int

    excel_column: int

    xml_type: str

    raw_numeric_text: str | None = None

    has_formula: bool = False

    formula_text: str | None = None

    explicit_empty_text: bool = False


# ==========================================================
# 4. COMMON HELPERS
# ==========================================================

def xml_tag(namespace: str, name: str) -> str:

    return f"{{{namespace}}}{name}"


def calculate_fingerprint(content: bytes) -> str:

    if not isinstance(content, bytes):

        raise ExcelInputError(
            "Workbook content must be bytes."
        )

    return hashlib.sha256(content).hexdigest()


def validate_workbook_input(
    content: bytes,
    filename: str,
) -> None:

    if not isinstance(content, bytes):

        raise ExcelInputError(
            "Workbook content must be bytes."
        )

    if not content:

        raise ExcelInputError(
            "The uploaded workbook is empty."
        )

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        raise ExcelInputError(
            "Workbook exceeds the 200 MB upload limit."
        )

    if (
        not isinstance(filename, str)
        or not filename.strip()
    ):

        raise ExcelInputError(
            "A workbook filename is required."
        )

    extension = PurePosixPath(
        filename.replace("\\", "/")
    ).suffix.lower()

    if extension not in SUPPORTED_EXTENSIONS:

        raise ExcelInputError(
            "Only XLSX and XLSM workbooks are supported."
        )


# ==========================================================
# 5. XML AND ZIP PACKAGE SAFETY
# ==========================================================

def reject_unsafe_xml(content: bytes) -> None:

    # Also detects common UTF-16/UTF-32 encodings.
    # XML entity declarations are not required for XLSX.
    normalized = content.replace(
        b"\x00",
        b"",
    ).upper()

    if (
        b"<!DOCTYPE" in normalized
        or b"<!ENTITY" in normalized
    ):

        raise ExcelInputError(
            "Unsafe XML declarations are not supported."
        )


def read_xml_part(
    archive: ZipFile,
    member: str,
) -> ET.Element:

    try:

        information = archive.getinfo(member)

        if information.file_size > MAX_XML_PART_BYTES:

            raise ExcelInputError(
                "An Excel XML part exceeds the safety limit."
            )

        content = archive.read(member)

        reject_unsafe_xml(content)

        return ET.fromstring(content)

    except ExcelInputError:

        raise

    except Exception:

        raise ExcelInputError(
            "An Excel XML part is missing or invalid."
        ) from None


def validate_workbook_package(
    content: bytes,
) -> None:

    try:

        with ZipFile(BytesIO(content)) as archive:

            members = archive.infolist()

            if len(members) > MAX_ZIP_MEMBERS:

                raise ExcelInputError(
                    "Workbook contains too many ZIP members."
                )

            total_size = 0

            names = set()

            for member in members:

                name = member.orig_filename

                path = PurePosixPath(name)

                if (
                    name.startswith("/")
                    or "\\" in name
                    or ".." in path.parts
                    or name in names
                ):

                    raise ExcelInputError(
                        "Workbook contains an unsafe "
                        "or duplicate ZIP member."
                    )

                names.add(name)

                if member.flag_bits & 0x1:

                    raise ExcelInputError(
                        "Encrypted workbook members "
                        "are not supported."
                    )

                total_size += member.file_size

                if total_size > MAX_EXPANDED_BYTES:

                    raise ExcelInputError(
                        "Expanded workbook exceeds "
                        "the 512 MB safety limit."
                    )

                if name.lower().endswith(
                    (".xml", ".rels")
                ):

                    if (
                        member.file_size
                        > MAX_XML_PART_BYTES
                    ):

                        raise ExcelInputError(
                            "An XML part exceeds "
                            "the safety limit."
                        )

                    reject_unsafe_xml(
                        archive.read(member)
                    )

            required = {
                "[Content_Types].xml",
                "xl/workbook.xml",
                "xl/_rels/workbook.xml.rels",
            }

            if not required.issubset(names):

                raise ExcelInputError(
                    "The uploaded file is not a "
                    "supported Excel workbook package."
                )

    except ExcelInputError:

        raise

    except (BadZipFile, OSError, RuntimeError):

        raise ExcelInputError(
            "The workbook is damaged, encrypted "
            "or not a valid Excel file."
        ) from None

    except Exception:

        raise ExcelInputError(
            "Excel package validation failed."
        ) from None


# ==========================================================
# 6. WORKSHEET XML RELATIONSHIPS
# ==========================================================

def resolve_relationship_target(
    target: str,
) -> str:

    if (
        not target
        or "\\" in target
        or "://" in target
        or "?" in target
        or "#" in target
    ):

        raise ExcelInputError(
            "Invalid worksheet relationship target."
        )

    if target.startswith("/"):

        result = posixpath.normpath(
            target.lstrip("/")
        )

    else:

        result = posixpath.normpath(
            posixpath.join("xl", target)
        )

    if (
        not result.startswith("xl/")
        or ".." in PurePosixPath(result).parts
    ):

        raise ExcelInputError(
            "Worksheet relationship is outside "
            "the supported workbook structure."
        )

    return result


def get_worksheet_parts(
    archive: ZipFile,
) -> dict[str, str]:

    workbook_root = read_xml_part(
        archive,
        "xl/workbook.xml",
    )

    relationship_root = read_xml_part(
        archive,
        "xl/_rels/workbook.xml.rels",
    )

    relationships = {}

    for relationship in relationship_root.findall(
        xml_tag(PACKAGE_REL_NS, "Relationship")
    ):

        relationship_id = relationship.get("Id")

        relationship_type = relationship.get(
            "Type",
            "",
        )

        if not relationship_type.endswith(
            "/worksheet"
        ):

            continue

        if relationship.get(
            "TargetMode",
            "Internal",
        ) == "External":

            raise ExcelInputError(
                "External worksheet relationships "
                "are not supported."
            )

        if (
            not relationship_id
            or relationship_id in relationships
        ):

            raise ExcelInputError(
                "Invalid worksheet relationship ID."
            )

        relationships[relationship_id] = (
            resolve_relationship_target(
                relationship.get("Target", "")
            )
        )

    sheet_parts = {}

    sheets = workbook_root.find(
        xml_tag(MAIN_NS, "sheets")
    )

    if sheets is None:

        raise ExcelInputError(
            "Workbook does not contain worksheets."
        )

    archive_names = set(archive.namelist())

    for sheet in sheets.findall(
        xml_tag(MAIN_NS, "sheet")
    ):

        name = sheet.get("name")

        relationship_id = sheet.get(
            xml_tag(OFFICE_REL_NS, "id")
        )

        # Ignore non-worksheet entries such as chart sheets.

        if relationship_id not in relationships:

            continue

        member = relationships[relationship_id]

        if (
            not name
            or name in sheet_parts
            or member not in archive_names
        ):

            raise ExcelInputError(
                "Invalid worksheet definition."
            )

        sheet_parts[name] = member

    if not sheet_parts:

        raise ExcelInputError(
            "No supported worksheets were found."
        )

    return sheet_parts


# ==========================================================
# 7. ORIGINAL XML CELL REPRESENTATIONS
# ==========================================================

def scan_worksheet_xml(
    archive: ZipFile,
    worksheet_part: str,
    minimum_row: int = 1,
) -> dict[tuple[int, int], RawCellInformation]:

    validate_excel_row(minimum_row)

    root = read_xml_part(
        archive,
        worksheet_part,
    )

    sheet_data = root.find(
        xml_tag(MAIN_NS, "sheetData")
    )

    if sheet_data is None:

        return {}

    result = {}

    seen_coordinates = set()

    scanned_cells = 0

    for row_element in sheet_data.findall(
        xml_tag(MAIN_NS, "row")
    ):

        for element in row_element.findall(
            xml_tag(MAIN_NS, "c")
        ):

            scanned_cells += 1

            if scanned_cells > MAX_SCANNED_CELLS:

                raise ExcelInputError(
                    "Worksheet exceeds the cell scan limit."
                )

            coordinate = element.get("r")

            if not coordinate:

                raise ExcelInputError(
                    "A worksheet cell has no "
                    "physical Excel coordinate."
                )

            try:

                row, column = coordinate_to_tuple(
                    coordinate
                )

                validate_excel_row(row)

                validate_excel_column(column)

            except Exception:

                raise ExcelInputError(
                    "Invalid worksheet cell coordinate."
                ) from None

            position = (row, column)

            if position in seen_coordinates:

                raise ExcelInputError(
                    "Duplicate physical cell coordinate."
                )

            seen_coordinates.add(position)

            if row < minimum_row:

                continue

            xml_type = element.get("t", "n")

            value_element = element.find(
                xml_tag(MAIN_NS, "v")
            )

            formula_element = element.find(
                xml_tag(MAIN_NS, "f")
            )

            inline_element = element.find(
                xml_tag(MAIN_NS, "is")
            )

            raw_value = (
                value_element.text
                if value_element is not None
                else None
            )

            has_formula = formula_element is not None

            explicit_empty_text = (
                not has_formula
                and (
                    (
                        xml_type == "inlineStr"
                        and (
                            inline_element is None
                            or not any(
                                part.text
                                for part in inline_element.iter(
                                    xml_tag(MAIN_NS, "t")
                                )
                            )
                        )
                    )
                    or (
                        xml_type == "str"
                        and raw_value in (None, "")
                    )
                )
            )

            meaningful = (
                has_formula
                or raw_value is not None
                or inline_element is not None
                or explicit_empty_text
            )

            # Formatting-only cells do not establish
            # the boundary of the actual data.

            if not meaningful:

                continue

            raw_numeric_text = None

            if (
                not has_formula
                and xml_type == "n"
                and raw_value is not None
            ):

                raw_numeric_text = raw_value

            result[position] = RawCellInformation(
                excel_row=row,
                excel_column=column,
                xml_type=xml_type,
                raw_numeric_text=raw_numeric_text,
                has_formula=has_formula,
                formula_text=(
                    formula_element.text
                    if has_formula
                    else None
                ),
                explicit_empty_text=explicit_empty_text,
            )

    return result


def read_raw_numeric_values(
    content: bytes,
    filename: str,
    sheet_name: str,
) -> dict[tuple[int, int], str]:

    validate_workbook_input(
        content,
        filename,
    )

    validate_workbook_package(content)

    with ZipFile(BytesIO(content)) as archive:

        parts = get_worksheet_parts(archive)

        if sheet_name not in parts:

            raise ExcelInputError(
                "Selected worksheet was not found."
            )

        cells = scan_worksheet_xml(
            archive,
            parts[sheet_name],
        )

    return {
        position: information.raw_numeric_text

        for position, information in cells.items()

        if information.raw_numeric_text is not None
    }


# ==========================================================
# 8. IN-MEMORY WORKBOOK CONTEXT
# ==========================================================

@contextmanager
def open_input_workbook(
    content: bytes,
    filename: str,
):

    validate_workbook_input(
        content,
        filename,
    )

    validate_workbook_package(content)

    workbook = None

    try:

        workbook = load_workbook(
            filename=BytesIO(content),
            read_only=True,
            data_only=False,
            keep_vba=False,
            keep_links=False,
        )

        yield workbook

    except ExcelInputError:

        raise

    except Exception:

        # Do not include original cell contents
        # or sensitive workbook values in errors.

        raise ExcelInputError(
            "Unable to read the selected Excel workbook."
        ) from None

    finally:

        if workbook is not None:

            workbook.close()


# ==========================================================
# 9. WORKBOOK INSPECTION
# ==========================================================

def inspect_workbook(
    content: bytes,
    filename: str,
) -> WorkbookInspection:

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        with ZipFile(BytesIO(content)) as archive:

            parts = get_worksheet_parts(archive)

        sheet_names = tuple(
            sheet_name

            for sheet_name in workbook.sheetnames

            if sheet_name in parts
        )

        if not sheet_names:

            raise ExcelInputError(
                "Workbook has no supported worksheets."
            )

        return WorkbookInspection(
            filename=filename,
            sheet_names=sheet_names,
            size_bytes=len(content),
            fingerprint=calculate_fingerprint(content),
        )


# ==========================================================
# 10. ORIGINAL DATA BOUNDARY
# ==========================================================

def validate_read_settings(
    header_row: int,
    data_start_row: int | None,
) -> int:

    validate_excel_row(
        header_row,
        "Header row",
    )

    if data_start_row is None:

        data_start_row = header_row + 1

    validate_excel_row(
        data_start_row,
        "Data start row",
    )

    if data_start_row <= header_row:

        raise ExcelInputError(
            "Data must start after the header row."
        )

    return data_start_row


def calculate_data_boundary(
    raw_cells: dict[
        tuple[int, int],
        RawCellInformation,
    ],
    header_row: int,
    data_start_row: int,
    last_column: int | None = None,
) -> tuple[int, int]:

    relevant_positions = (
        (row, column)

        for row, column in raw_cells

        if row == header_row
        or row >= data_start_row
    )

    detected_last_column = 0

    detected_last_row = data_start_row - 1

    for row, column in relevant_positions:

        detected_last_column = max(
            detected_last_column,
            column,
        )

        if row >= data_start_row:

            detected_last_row = max(
                detected_last_row,
                row,
            )

    if last_column is not None:

        validate_excel_column(
            last_column,
            "Last column",
        )

        if last_column < detected_last_column:

            raise ExcelInputError(
                "Selected column boundary would "
                "exclude original data."
            )

        detected_last_column = last_column

    if detected_last_column == 0:

        raise ExcelInputError(
            "No readable columns were found."
        )

    record_count = max(
        0,
        detected_last_row - data_start_row + 1,
    )

    if record_count > MAX_SOURCE_RECORDS:

        raise ExcelInputError(
            "Worksheet exceeds the "
            "250,000-record safety limit."
        )

    # Include the header-to-data interval because
    # read-only worksheet iteration traverses it.

    scanned_rows = max(
        1,
        detected_last_row - header_row + 1,
    )

    if (
        scanned_rows * detected_last_column
        > MAX_SCANNED_CELLS
    ):

        raise ExcelInputError(
            "Worksheet exceeds the "
            "5,000,000-cell reading limit."
        )

    return (
        detected_last_column,
        detected_last_row,
    )


# ==========================================================
# 11. CELL DATA CONVERSION
# ==========================================================

def read_original_cell(
    cell,
    information: RawCellInformation | None = None,
) -> CellData:

    value = getattr(
        cell,
        "value",
        None,
    )

    number_format = (
        getattr(cell, "number_format", None)
        or "General"
    )

    data_type = getattr(
        cell,
        "data_type",
        None,
    )

    if (
        data_type == "f"
        or (
            information is not None
            and information.has_formula
        )
    ):

        if not isinstance(value, str):

            # Array formulas may be represented by
            # an openpyxl formula object.

            value = getattr(
                value,
                "text",
                None,
            )

        if not value:

            if (
                information is not None
                and information.formula_text
            ):

                value = (
                    "=" + information.formula_text
                )

            else:

                raise ExcelInputError(
                    "An unsupported formula structure "
                    "requires review."
                )

        return CellData(
            value=value,
            kind=CellKind.FORMULA,
            number_format=number_format,
        )

    if data_type == "e":

        return CellData(
            value=value,
            kind=CellKind.ERROR,
            number_format=number_format,
        )

    if (
        value is None
        and information is not None
        and information.explicit_empty_text
    ):

        value = ""

    if value is None:

        if (
            information is not None
            and not information.explicit_empty_text
        ):

            raise ExcelInputError(
                "A stored Excel cell could not be "
                "decoded without losing its value."
            )

        return CellData(
            value=None,
            kind=CellKind.BLANK,
            number_format=number_format,
        )

    raw_numeric_text = None

    if (
        information is not None
        and information.raw_numeric_text is not None
        and type(value) in (int, float, Decimal)
    ):

        raw_numeric_text = (
            information.raw_numeric_text
        )

        try:

            numeric_value = Decimal(
                raw_numeric_text
            )

        except InvalidOperation:

            raise ExcelInputError(
                "Invalid stored numeric representation."
            ) from None

        if not numeric_value.is_finite():

            raise ExcelInputError(
                "A stored numeric value is not finite."
            )

    return CellData(
        value=value,
        kind=CellKind.VALUE,
        number_format=number_format,
        raw_numeric_text=raw_numeric_text,
    )


# ==========================================================
# 12. HEADER READING
# ==========================================================

def read_header_columns(
    worksheet,
    raw_cells: dict,
    header_row: int,
    column_count: int,
) -> tuple[ColumnDefinition, ...]:

    rows = worksheet.iter_rows(
        min_row=header_row,
        max_row=header_row,
        min_col=1,
        max_col=column_count,
    )

    try:

        row = next(rows, ())

        if not row:

            raise ExcelInputError(
                "Selected header row could not be read."
            )

        columns = []

        for position, cell in enumerate(
            row,
            start=1,
        ):

            original = read_original_cell(
                cell,
                raw_cells.get(
                    (header_row, position)
                ),
            )

            if original.is_protected:

                raise ExcelInputError(
                    "Formula or error cells cannot "
                    "be used as column headers."
                )

            if original.is_blank:

                name = ""

            elif isinstance(original.value, str):

                name = original.value

            else:

                name = str(original.value)

            columns.append(
                ColumnDefinition(
                    name=name,
                    excel_column=position,
                    number_format=original.number_format,
                )
            )

        if not any(
            column.has_header
            for column in columns
        ):

            raise ExcelInputError(
                "Selected header row has no usable names."
            )

        return tuple(columns)

    finally:

        rows.close()


def inspect_worksheet_columns(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = 1,
    data_start_row: int | None = None,
) -> tuple[ColumnDefinition, ...]:

    return read_workbook_data(
        content=content,
        filename=filename,
        sheet_name=sheet_name,
        role=WorkbookRole.OLD,
        header_row=header_row,
        data_start_row=data_start_row,
        headers_only=True,
    ).columns


# ==========================================================
# 13. COMPLETE ORIGINAL WORKBOOK READING
# ==========================================================

def read_workbook_data(
    content: bytes,
    filename: str,
    sheet_name: str,
    role: WorkbookRole,
    header_row: int = 1,
    data_start_row: int | None = None,
    last_column: int | None = None,
    headers_only: bool = False,
) -> WorkbookData:

    if not isinstance(role, WorkbookRole):

        raise ExcelInputError(
            "Invalid workbook role."
        )

    if role == WorkbookRole.MAPPING:

        raise ExcelInputError(
            "Use read_mapping_workbook for mapping data."
        )

    data_start_row = validate_read_settings(
        header_row,
        data_start_row,
    )

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        with ZipFile(BytesIO(content)) as archive:

            sheet_parts = get_worksheet_parts(
                archive
            )

            if (
                sheet_name not in sheet_parts
                or sheet_name not in workbook.sheetnames
            ):

                raise ExcelInputError(
                    "Selected worksheet was not found."
                )

            raw_cells = scan_worksheet_xml(
                archive,
                sheet_parts[sheet_name],
                minimum_row=header_row,
            )

        column_count, final_row = (
            calculate_data_boundary(
                raw_cells,
                header_row,
                data_start_row,
                last_column,
            )
        )

        worksheet = workbook[sheet_name]

        # Some Excel exporters supply incorrect
        # worksheet dimensions. Use our inspected
        # physical data boundary instead.

        worksheet.reset_dimensions()

        columns = read_header_columns(
            worksheet,
            raw_cells,
            header_row,
            column_count,
        )

        records = []

        if (
            not headers_only
            and final_row >= data_start_row
        ):

            rows = worksheet.iter_rows(
                min_row=data_start_row,
                max_row=final_row,
                min_col=1,
                max_col=column_count,
            )

            try:

                for excel_row, row in enumerate(
                    rows,
                    start=data_start_row,
                ):

                    if len(row) != column_count:

                        raise ExcelInputError(
                            "Decoded row width does not "
                            "match the worksheet boundary."
                        )

                    cells = tuple(
                        read_original_cell(
                            cell,
                            raw_cells.get(
                                (excel_row, excel_column)
                            ),
                        )

                        for excel_column, cell in enumerate(
                            row,
                            start=1,
                        )
                    )

                    records.append(
                        SourceRecord(
                            excel_row=excel_row,
                            cells=cells,
                        )
                    )

            finally:

                rows.close()

            expected_count = (
                final_row - data_start_row + 1
            )

            if len(records) != expected_count:

                raise ExcelInputError(
                    "Decoded record coverage does not "
                    "match the original data boundary."
                )

        reference = WorkbookReference(
            filename=filename,
            sheet_name=sheet_name,
            role=role,
            header_row=header_row,
            data_start_row=data_start_row,
            fingerprint=calculate_fingerprint(
                content
            ),
        )

        return WorkbookData(
            reference=reference,
            columns=columns,
            records=tuple(records),
        )


def read_old_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = 1,
    data_start_row: int | None = None,
    last_column: int | None = None,
) -> WorkbookData:

    return read_workbook_data(
        content=content,
        filename=filename,
        sheet_name=sheet_name,
        role=WorkbookRole.OLD,
        header_row=header_row,
        data_start_row=data_start_row,
        last_column=last_column,
    )


def read_new_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = 1,
    data_start_row: int | None = None,
    last_column: int | None = None,
) -> WorkbookData:

    return read_workbook_data(
        content=content,
        filename=filename,
        sheet_name=sheet_name,
        role=WorkbookRole.NEW,
        header_row=header_row,
        data_start_row=data_start_row,
        last_column=last_column,
    )


# ==========================================================
# 14. MAPPING WORKBOOK READING
# ==========================================================

def read_mapping_reference(
    cell: CellData,
) -> str:

    if cell.is_blank:

        return ""

    if cell.is_protected:

        raise ExcelInputError(
            "Mapping column references cannot "
            "contain formulas or Excel errors."
        )

    if isinstance(cell.value, str):

        return cell.value

    if (
        cell.is_numeric
        and cell.raw_numeric_text is not None
    ):

        return cell.raw_numeric_text

    return str(cell.value)


def read_mapping_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    mapping_old_column: int = 1,
    mapping_new_column: int = 2,
    header_row: int = 1,
    data_start_row: int | None = None,
) -> MappingData:

    validate_excel_column(
        mapping_old_column,
        "Old mapping reference column",
    )

    validate_excel_column(
        mapping_new_column,
        "New mapping reference column",
    )

    if mapping_old_column == mapping_new_column:

        raise ExcelInputError(
            "Old and new mapping reference "
            "columns must differ."
        )

    # Use the same original-record reader.
    # Only the final mapping model has the MAPPING role.

    parsed = read_workbook_data(
        content=content,
        filename=filename,
        sheet_name=sheet_name,
        role=WorkbookRole.OLD,
        header_row=header_row,
        data_start_row=data_start_row,
    )

    old_index = parsed.get_column_index(
        mapping_old_column
    )

    new_index = parsed.get_column_index(
        mapping_new_column
    )

    mappings = []

    for record in parsed.records:

        old_name = read_mapping_reference(
            record.cells[old_index]
        )

        new_name = read_mapping_reference(
            record.cells[new_index]
        )

        # A completely empty mapping relationship
        # does not describe any field.
        #
        # One-sided mappings and duplicates are
        # retained for the mapping validator.

        if old_name == "" and new_name == "":

            continue

        mappings.append(
            ColumnMapping(
                mapping_excel_row=record.excel_row,
                old_column_name=old_name,
                new_column_name=new_name,
            )
        )

    reference = WorkbookReference(
        filename=parsed.reference.filename,
        sheet_name=parsed.reference.sheet_name,
        role=WorkbookRole.MAPPING,
        header_row=parsed.reference.header_row,
        data_start_row=parsed.reference.data_start_row,
        fingerprint=parsed.reference.fingerprint,
    )

    return MappingData(
        reference=reference,
        mappings=tuple(mappings),
    )


# ==========================================================
# 15. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "READER_VERSION",
    "SUPPORTED_EXTENSIONS",
    "MAX_UPLOAD_SIZE_BYTES",
    "MAX_EXPANDED_BYTES",
    "MAX_XML_PART_BYTES",
    "MAX_ZIP_MEMBERS",
    "MAX_SCANNED_CELLS",
    "MAX_SOURCE_RECORDS",
    "ExcelInputError",
    "WorkbookInspection",
    "RawCellInformation",
    "calculate_fingerprint",
    "validate_workbook_input",
    "validate_workbook_package",
    "open_input_workbook",
    "inspect_workbook",
    "inspect_worksheet_columns",
    "read_raw_numeric_values",
    "read_workbook_data",
    "read_old_workbook",
    "read_new_workbook",
    "read_mapping_workbook",
]
