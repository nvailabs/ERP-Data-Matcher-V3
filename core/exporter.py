"""
ERP Matcher - Excel Export Engine.

Responsibilities:
- Revalidate migration results before export
- Verify original destination workbook contents
- Apply approved cell-level updates only
- Preserve existing destination data and formatting
- Protect formulas, Excel errors and merged cells
- Preserve leading-zero identifiers
- Safely write literal text
- Support XLSX and supported XLSM workbooks
- Generate a separate formatted matching report
- Verify generated Excel workbook integrity
- Return downloadable files as bytes

Original input files are never overwritten.
"""

from __future__ import annotations

import logging
import math
import re
import warnings

from copy import copy
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from io import BytesIO
from numbers import Integral, Real
from pathlib import Path
from typing import Any
from zipfile import ZipFile, BadZipFile

import pandas as pd

from openpyxl import Workbook, load_workbook

from openpyxl.cell.cell import (
    MergedCell,
    ILLEGAL_CHARACTERS_RE,
)

from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.xml.functions import tostring

from config.settings import (
    UPDATED_FILE_SUFFIX,
    REPORT_FILE_PREFIX,
    MAX_UPLOAD_SIZE_BYTES,
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_EXISTING,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_PROTECTED_FORMULA,
)

from core.excel_reader import (
    SheetData,
    read_sheet,
)

from core.name_matcher import (
    is_missing_value,
    value_signature,
)

from core.mapping_engine import (
    MigrationConfig,
    MigrationResult,
    CellUpdate,
)

from core.validator import (
    ValidationOptions,
    MigrationValidationResult,
    DEFAULT_VALIDATION_OPTIONS,
    validate_migration,
    values_equal,
    unchanged_values_equal,
)

from core.match_report import (
    MatchReport,
    REPORT_SHEET_ORDER,
    generate_match_report,
)


logger = logging.getLogger("erp_matcher.exporter")


# ==========================================================
# 1. EXPORT CONSTANTS
# ==========================================================

EXPORT_VERSION = "1.0.0"

XLSX_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument"
    ".spreadsheetml.sheet"
)

XLSM_MIME_TYPE = (
    "application/vnd.ms-excel.sheet.macroEnabled.12"
)

SUPPORTED_EXTENSIONS = (
    ".xlsx",
    ".xlsm",
)

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
EXCEL_MAX_TEXT_LENGTH = 32_767

MAX_EXPANDED_WORKBOOK_BYTES = 512 * 1024 * 1024

MAX_REPORT_CELLS = 5_000_000

REPORT_HEADER_COLOR = "166534"
REPORT_HEADER_TEXT_COLOR = "FFFFFF"

REPORT_BORDER_COLOR = "D1D5DB"

REPORT_SUCCESS_COLOR = "DCFCE7"
REPORT_WARNING_COLOR = "FEF3C7"
REPORT_ERROR_COLOR = "FEE2E2"
REPORT_INFO_COLOR = "DBEAFE"
REPORT_NEUTRAL_COLOR = "F1F5F9"


# Features that are not safely round-tripped by
# this version of the exporter.

UNSUPPORTED_PART_PREFIXES = (
    "xl/activex/",
    "xl/ctrlprops/",
    "xl/embeddings/",
    "xl/drawings/",
    "xl/charts/",
    "xl/diagrams/",
    "xl/pivottables/",
    "xl/pivotcache/",
    "xl/slicers/",
    "xl/slicercaches/",
    "xl/timelines/",
    "xl/timelinecaches/",
    "xl/externallinks/",
    "xl/querytables/",
    "xl/threadedcomments/",
    "xl/comments/",
    "xl/persons/",
    "xl/richdata/",
    "customxml/",
    "customui/",
    "_xmlsignatures/",
)

UNSUPPORTED_PART_NAMES = (
    "xl/connections.xml",
    "xl/metadata.xml",
    "xl/vbaprojectsignature.bin",
    "xl/vbaprojectsignatureagile.bin",
    "xl/vbaprojectsignaturev3.bin",
    "xl/model/item.data",
)


# ==========================================================
# 2. EXPORT EXCEPTION
# ==========================================================

class ExportError(ValueError):
    """Raised when a workbook cannot be exported safely."""


# ==========================================================
# 3. EXPORT OPTIONS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ExportOptions:
    """Options used during workbook export."""

    warnings_acknowledged: bool = False

    destination_output_filename: str | None = None

    report_output_filename: str | None = None


DEFAULT_EXPORT_OPTIONS = ExportOptions()


# ==========================================================
# 4. DOWNLOADABLE FILE MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class ExportedFile:
    """An Excel file prepared for download."""

    filename: str

    content: bytes

    mime_type: str

    @property
    def size_bytes(self) -> int:

        return len(self.content)

    @property
    def size_kb(self) -> float:

        return round(
            self.size_bytes / 1024,
            2,
        )

    @property
    def size_mb(self) -> float:

        return round(
            self.size_bytes / (1024 * 1024),
            2,
        )


# ==========================================================
# 5. COMPLETE EXPORT RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class ExportResult:
    """Updated destination file and separate audit report."""

    destination_file: ExportedFile

    report_file: ExportedFile

    validation: MigrationValidationResult

    report: MatchReport

    updated_cells: int

    integrity_verified: bool

    @property
    def total_size_bytes(self) -> int:

        return (
            self.destination_file.size_bytes
            + self.report_file.size_bytes
        )

    def summary(self) -> dict[str, Any]:

        return {
            "export_version": EXPORT_VERSION,

            "destination_filename":
                self.destination_file.filename,

            "destination_size_bytes":
                self.destination_file.size_bytes,

            "report_filename":
                self.report_file.filename,

            "report_size_bytes":
                self.report_file.size_bytes,

            "updated_cells":
                self.updated_cells,

            "validation_errors":
                self.validation.error_count,

            "validation_warnings":
                self.validation.warning_count,

            "integrity_verified":
                self.integrity_verified,
        }


# ==========================================================
# 6. VALIDATE EXPORT OPTIONS
# ==========================================================

def validate_export_options(
    options: ExportOptions,
) -> None:

    if not isinstance(options, ExportOptions):

        raise ExportError(
            "Invalid export options."
        )

    if type(options.warnings_acknowledged) is not bool:

        raise ExportError(
            "warnings_acknowledged must be boolean."
        )

    for filename in (
        options.destination_output_filename,
        options.report_output_filename,
    ):

        if filename is not None:

            validate_output_filename(filename)


# ==========================================================
# 7. SAFE OUTPUT FILENAMES
# ==========================================================

def validate_output_filename(
    filename: str,
) -> str:

    if not isinstance(filename, str):

        raise ExportError(
            "Output filename must be a string."
        )

    if (
        not filename.strip()
        or filename != filename.strip()
    ):

        raise ExportError(
            "Invalid output filename."
        )

    if re.search(
        r'[<>:"/\\|?*\x00-\x1f]',
        filename,
    ):

        raise ExportError(
            "Output filename contains invalid characters."
        )

    if filename.endswith((".", " ")):

        raise ExportError(
            "Invalid filename ending."
        )

    reserved_names = {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }

    if filename.split(".")[0].upper() in reserved_names:

        raise ExportError(
            "Reserved Windows filename."
        )

    if len(filename) > 240:

        raise ExportError(
            "Output filename is too long."
        )

    if Path(filename).suffix.lower() not in (
        SUPPORTED_EXTENSIONS
    ):

        raise ExportError(
            "Unsupported output file extension."
        )

    return filename


def build_destination_filename(
    original_filename: str,
    requested_filename: str | None = None,
) -> str:

    original = validate_output_filename(
        original_filename
    )

    extension = Path(original).suffix.lower()

    if requested_filename is None:

        filename = (
            Path(original).stem
            + UPDATED_FILE_SUFFIX
            + extension
        )

    else:

        filename = requested_filename

    validate_output_filename(filename)

    if Path(filename).suffix.lower() != extension:

        raise ExportError(
            "Destination export must retain "
            "the original workbook extension."
        )

    if filename.casefold() == original.casefold():

        raise ExportError(
            "The export filename must differ "
            "from the original filename."
        )

    return filename


def build_report_filename(
    destination_filename: str,
    requested_filename: str | None = None,
) -> str:

    if requested_filename is None:

        filename = (
            REPORT_FILE_PREFIX
            + "_"
            + Path(destination_filename).stem
            + ".xlsx"
        )

    else:

        filename = requested_filename

    validate_output_filename(filename)

    if Path(filename).suffix.lower() != ".xlsx":

        raise ExportError(
            "Matching reports must use XLSX format."
        )

    return filename


def get_mime_type(filename: str) -> str:

    extension = Path(filename).suffix.lower()

    if extension == ".xlsx":

        return XLSX_MIME_TYPE

    if extension == ".xlsm":

        return XLSM_MIME_TYPE

    raise ExportError(
        "Unsupported Excel extension."
    )


# ==========================================================
# 8. WORKBOOK PACKAGE PROTECTION
# ==========================================================

def inspect_export_package(
    content: bytes,
    filename: str,
) -> None:
    """
    Reject workbook features that cannot be safely
    preserved by this exporter.
    """

    if not isinstance(content, bytes):

        raise ExportError(
            "Workbook content must be bytes."
        )

    if not content:

        raise ExportError(
            "The workbook is empty."
        )

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        raise ExportError(
            "The workbook exceeds the upload size limit."
        )

    try:

        with ZipFile(BytesIO(content)) as archive:

            members = archive.infolist()

            if len(members) > 10_000:

                raise ExportError(
                    "Workbook contains too many package entries."
                )

            if sum(
                member.file_size
                for member in members
            ) > MAX_EXPANDED_WORKBOOK_BYTES:

                raise ExportError(
                    "Expanded workbook exceeds "
                    "the permitted size limit."
                )

            names = archive.namelist()

            lower_names = [
                name.lower()
                for name in names
            ]

            if len(lower_names) != len(set(lower_names)):

                raise ExportError(
                    "Workbook contains duplicate package entries."
                )

            if (
                "[Content_Types].xml" not in names
                or "xl/workbook.xml" not in names
            ):

                raise ExportError(
                    "Invalid Excel workbook package."
                )

            for name in lower_names:

                if (
                    name.startswith(
                        UNSUPPORTED_PART_PREFIXES
                    )
                    or name in UNSUPPORTED_PART_NAMES
                    or name.endswith(".vml")
                    or "vbaprojectsignature" in name
                ):

                    raise ExportError(
                        "Workbook contains an unsupported "
                        f"feature: {name}"
                    )

            content_types = archive.read(
                "[Content_Types].xml"
            )

            has_macros = (
                "xl/vbaproject.bin" in lower_names
            )

            is_macro_enabled = (
                b"macroEnabled.main+xml"
                in content_types
            )

            extension = Path(
                filename
            ).suffix.lower()

            if extension == ".xlsx":

                if has_macros or is_macro_enabled:

                    raise ExportError(
                        "Macro-enabled content cannot "
                        "be exported as XLSX."
                    )

            elif extension == ".xlsm":

                if not is_macro_enabled:

                    raise ExportError(
                        "The XLSM workbook does not have "
                        "a macro-enabled workbook content type."
                    )

            else:

                raise ExportError(
                    "Unsupported workbook extension."
                )

    except ExportError:

        raise

    except (
        BadZipFile,
        OSError,
        KeyError,
        RuntimeError,
    ) as exc:

        raise ExportError(
            "The Excel workbook package is invalid."
        ) from exc


def get_vba_parts(
    content: bytes,
) -> dict[str, bytes]:
    """Read VBA binary components for integrity checks."""

    with ZipFile(BytesIO(content)) as archive:

        return {
            name: archive.read(name)
            for name in archive.namelist()
            if (
                name.lower().startswith("xl/vba")
                and name.lower().endswith(".bin")
            )
        }


# ==========================================================
# 9. SAFE WORKBOOK LOADING AND SAVING
# ==========================================================

def close_export_workbook(workbook) -> None:
    """
    Safely close workbook resources, including the
    separate VBA ZIP archive used by XLSM workbooks.
    """

    try:

        vba_archive = getattr(
            workbook,
            "vba_archive",
            None,
        )

        if vba_archive is not None:

            try:

                vba_archive.close()

            finally:

                workbook.vba_archive = None

    finally:

        workbook.close()


def load_export_workbook(
    content: bytes,
    filename: str,
):
    """Load the workbook without silently ignoring warnings."""

    keep_vba = (
        Path(filename).suffix.lower() == ".xlsm"
    )

    try:

        with warnings.catch_warnings(record=True) as found:

            warnings.simplefilter("always")

            workbook = load_workbook(
                filename=BytesIO(content),
                read_only=False,
                data_only=False,
                keep_vba=keep_vba,
                keep_links=True,
                rich_text=True,
            )

        if found:

            close_export_workbook(workbook)

            messages = "; ".join(
                str(item.message)
                for item in found
            )

            raise ExportError(
                "Workbook loading produced warnings: "
                + messages
            )

        return workbook

    except ExportError:

        raise

    except Exception as exc:

        raise ExportError(
            "Unable to load the Excel workbook safely."
        ) from exc


def save_workbook_bytes(workbook) -> bytes:
    """Save an Excel workbook entirely in memory."""

    output = BytesIO()

    try:

        with warnings.catch_warnings(record=True) as found:

            warnings.simplefilter("always")

            workbook.save(output)

        if found:

            messages = "; ".join(
                str(item.message)
                for item in found
            )

            raise ExportError(
                "Workbook saving produced warnings: "
                + messages
            )

        content = output.getvalue()

        if not content:

            raise ExportError(
                "The generated workbook is empty."
            )

        return content

    except ExportError:

        raise

    except Exception as exc:

        raise ExportError(
            "Unable to save the generated workbook."
        ) from exc

    finally:

        output.close()


# ==========================================================
# 10. VERIFY THE ORIGINAL DESTINATION WORKBOOK
# ==========================================================

def verify_destination_input(
    destination_content: bytes,
    destination: SheetData,
) -> SheetData:
    """
    Read the original uploaded workbook again.

    Confirm that the current migration destination
    still represents the original workbook.
    """

    if not isinstance(destination, SheetData):

        raise ExportError(
            "Invalid original destination worksheet."
        )

    inspect_export_package(
        destination_content,
        destination.filename,
    )

    try:

        fresh_destination = read_sheet(
            content=destination_content,
            filename=destination.filename,
            sheet_name=destination.sheet_name,
            header_row=destination.header_row,
        )

        pd.testing.assert_frame_equal(
            fresh_destination.dataframe,
            destination.dataframe,
            check_dtype=True,
            check_exact=True,
        )

    except Exception as exc:

        raise ExportError(
            "The original destination workbook no longer "
            "matches the migration input data."
        ) from exc

    checks = (
        (
            fresh_destination.column_numbers
            == destination.column_numbers
        ),
        (
            fresh_destination.formula_cells
            == destination.formula_cells
        ),
        (
            fresh_destination.error_cells
            == destination.error_cells
        ),
        (
            fresh_destination.padded_numeric_cells
            == destination.padded_numeric_cells
        ),
    )

    if not all(checks):

        raise ExportError(
            "Original destination worksheet metadata "
            "does not match the migration input."
        )

    return fresh_destination


# ==========================================================
# 11. PRE-EXPORT MIGRATION REVALIDATION
# ==========================================================

def revalidate_before_export(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
    validation_options: ValidationOptions,
    export_options: ExportOptions,
) -> MigrationValidationResult:

    validate_export_options(export_options)

    try:

        validation = validate_migration(
            source,
            destination,
            mapping,
            config,
            result,
            validation_options,
        )

        validation.authorize_export(
            warnings_acknowledged=(
                export_options.warnings_acknowledged
            )
        )

    except Exception as exc:

        raise ExportError(
            f"Export authorization failed: {exc}"
        ) from exc

    return validation


# ==========================================================
# 12. EXCEL VALUE PROTECTION
# ==========================================================

def validate_excel_text(value: str) -> None:
    """Reject invalid or oversized Excel text."""

    if not isinstance(value, str):

        raise ExportError(
            "Expected a text value."
        )

    try:

        utf16_length = (
            len(value.encode("utf-16-le")) // 2
        )

    except UnicodeEncodeError as exc:

        raise ExportError(
            "Text contains invalid Unicode characters."
        ) from exc

    if (
        len(value) > EXCEL_MAX_TEXT_LENGTH
        or utf16_length > EXCEL_MAX_TEXT_LENGTH
    ):

        raise ExportError(
            "Excel text exceeds the 32,767-character "
            "cell limit. Export was blocked to prevent "
            "silent data truncation."
        )

    if ILLEGAL_CHARACTERS_RE.search(value):

        raise ExportError(
            "Text contains characters that cannot "
            "be stored in an Excel cell."
        )

    # XML cannot store these code points.

    if "\ufffe" in value or "\uffff" in value:

        raise ExportError(
            "Text contains invalid XML characters."
        )


def validate_excel_number(value) -> None:
    """
    Reject non-finite numbers and numeric values
    beyond the conservative Excel precision policy.

    Long identifiers should be supplied as text.
    """

    try:

        decimal_value = Decimal(str(value))

    except Exception as exc:

        raise ExportError(
            "Invalid Excel numeric value."
        ) from exc

    if not decimal_value.is_finite():

        raise ExportError(
            "Excel cannot store non-finite numeric values."
        )

    if decimal_value != 0:

        significant_digits = len(
            decimal_value.normalize().as_tuple().digits
        )

        if significant_digits > 15:

            raise ExportError(
                "Numeric value exceeds Excel's "
                "15-digit precision policy. "
                "Store long identifiers as text."
            )

    try:

        numeric_value = float(decimal_value)

    except (OverflowError, ValueError) as exc:

        raise ExportError(
            "Numeric value exceeds the Excel range."
        ) from exc

    if not math.isfinite(numeric_value):

        raise ExportError(
            "Numeric value exceeds the Excel range."
        )

    if decimal_value != 0 and numeric_value == 0:

        raise ExportError(
            "Numeric value would underflow in Excel."
        )

    if (
        decimal_value != 0
        and abs(decimal_value) < Decimal("2.2251e-308")
    ):

        raise ExportError(
            "Numeric value is below the supported Excel range."
        )


def prepare_excel_value(
    value: Any,
    allow_missing: bool = True,
) -> Any:
    """Convert supported Python values into Excel-safe values."""

    # Handle text before missing-value detection so that
    # literal whitespace can be retained in reports.

    if isinstance(value, str):

        validate_excel_text(value)

        if not allow_missing and is_missing_value(value):

            raise ExportError(
                "An approved update cannot contain blank text."
            )

        return value

    if is_missing_value(value):

        if allow_missing:

            return None

        raise ExportError(
            "An approved update cannot contain a missing value."
        )

    if isinstance(value, bool):

        return value

    if isinstance(value, Integral):

        value = int(value)

        validate_excel_number(value)

        return value

    if isinstance(value, (Real, Decimal)):

        validate_excel_number(value)

        if isinstance(value, Decimal):

            if value == value.to_integral_value():

                return int(value)

        return float(value)

    if isinstance(value, datetime):

        if value.tzinfo is not None:

            raise ExportError(
                "Timezone-aware datetimes cannot "
                "be stored safely in Excel."
            )

        if value.microsecond % 1000:

            raise ExportError(
                "Excel datetime precision is limited "
                "to milliseconds."
            )

        return value

    if isinstance(value, date):

        return value

    if isinstance(value, time):

        if value.tzinfo is not None:

            raise ExportError(
                "Timezone-aware time values "
                "are not supported."
            )

        if value.microsecond % 1000:

            raise ExportError(
                "Excel time precision is limited "
                "to milliseconds."
            )

        return value

    if isinstance(value, timedelta):

        if value.microseconds % 1000:

            raise ExportError(
                "Excel duration precision is limited "
                "to milliseconds."
            )

        return value

    raise ExportError(
        f"Unsupported Excel value type: "
        f"{type(value).__name__}."
    )


def write_safe_cell(
    cell,
    value: Any,
    allow_missing: bool = True,
    preserve_style: bool = False,
) -> None:
    """
    Write a cell without allowing formula injection.

    All string values are explicitly stored as strings,
    including strings beginning with '=' and Excel error
    literals such as '#N/A'.
    """

    prepared = prepare_excel_value(
        value,
        allow_missing=allow_missing,
    )

    original_style = (
        copy(cell._style)
        if preserve_style
        else None
    )

    try:

        cell.value = prepared

        if isinstance(prepared, str):

            cell.data_type = "s"

        if preserve_style:

            cell._style = original_style

    except Exception as exc:

        raise ExportError(
            f"Unable to write cell {cell.coordinate} safely."
        ) from exc


# ==========================================================
# 13. WORKBOOK SNAPSHOT HELPERS
# ==========================================================

def style_signature(cell) -> tuple:
    """Capture semantic cell formatting."""

    return (
        copy(cell.font),
        copy(cell.fill),
        copy(cell.border),
        copy(cell.alignment),
        cell.number_format,
        copy(cell.protection),
    )


def cell_snapshot(cell) -> tuple:
    """Capture cell data, formatting and hyperlink properties."""

    if cell.data_type == "f":

        if not isinstance(cell.value, str):

            raise ExportError(
                "Array formulas and advanced formula "
                "objects are not supported by this exporter."
            )

    hyperlink = cell.hyperlink

    hyperlink_signature = None

    if hyperlink is not None:

        hyperlink_signature = (
            hyperlink.target,
            hyperlink.location,
            hyperlink.display,
            hyperlink.tooltip,
        )

    if cell.comment is not None:

        raise ExportError(
            "Workbook cell comments are not supported "
            "by the current preservation policy."
        )

    return (
        copy(cell.value),
        cell.data_type,
        style_signature(cell),
        hyperlink_signature,
        isinstance(cell, MergedCell),
    )


def xml_signature(value):
    """Serialize OpenPyXL metadata for comparison."""

    if value is None:

        return None

    return tostring(value.to_tree())


def named_ranges_snapshot(defined_names) -> tuple:

    return tuple(
        sorted(
            (
                name,
                xml_signature(value),
            )
            for name, value in defined_names.items()
        )
    )


def dimensions_snapshot(dimensions) -> tuple:

    return tuple(
        (
            key,
            tuple(sorted(dict(dimension).items())),
            style_signature(dimension),
        )
        for key, dimension in sorted(
            dimensions.items()
        )
    )


def conditional_formatting_snapshot(
    worksheet,
) -> tuple:

    return tuple(
        (
            str(group.sqref),
            tuple(
                xml_signature(rule)
                for rule in worksheet.conditional_formatting[
                    group
                ]
            ),
        )
        for group in worksheet.conditional_formatting
    )


def worksheet_snapshot(
    worksheet,
) -> dict[str, Any]:
    """Capture worksheet structure and stored cell contents."""

    if not isinstance(worksheet, Worksheet):

        raise ExportError(
            "Unsupported worksheet type detected."
        )

    cells = {}

    # _cells avoids iterating enormous blank ranges.
    # Its behaviour must be regression-tested when
    # changing OpenPyXL versions.

    for coordinate, cell in worksheet._cells.items():

        if (
            cell.value is None
            and not cell.has_style
            and cell.hyperlink is None
            and cell.comment is None
            and not isinstance(cell, MergedCell)
        ):

            continue

        cells[coordinate] = cell_snapshot(cell)

    tables = tuple(
        sorted(
            (
                name,
                xml_signature(
                    worksheet.tables[name]
                ),
            )
            for name in worksheet.tables.keys()
        )
    )

    metadata = {
        "sheet_state": worksheet.sheet_state,

        "freeze_panes": worksheet.freeze_panes,

        "merged_ranges": tuple(
            sorted(
                str(item)
                for item in worksheet.merged_cells.ranges
            )
        ),

        "row_dimensions":
            dimensions_snapshot(
                worksheet.row_dimensions
            ),

        "column_dimensions":
            dimensions_snapshot(
                worksheet.column_dimensions
            ),

        "auto_filter":
            xml_signature(
                worksheet.auto_filter
            ),

        "data_validations":
            xml_signature(
                worksheet.data_validations
            ),

        "sheet_properties":
            xml_signature(
                worksheet.sheet_properties
            ),

        "sheet_format":
            xml_signature(
                worksheet.sheet_format
            ),

        "sheet_views":
            xml_signature(
                worksheet.views
            ),

        "protection":
            xml_signature(
                worksheet.protection
            ),

        "page_setup":
            xml_signature(
                worksheet.page_setup
            ),

        "page_margins":
            xml_signature(
                worksheet.page_margins
            ),

        "print_options":
            xml_signature(
                worksheet.print_options
            ),

        "print_area":
            str(worksheet.print_area),

        "print_title_rows":
            worksheet.print_title_rows,

        "print_title_cols":
            worksheet.print_title_cols,

        "tables":
            tables,

        "conditional_formatting":
            conditional_formatting_snapshot(
                worksheet
            ),

        "defined_names":
            named_ranges_snapshot(
                worksheet.defined_names
            ),
    }

    return {
        "metadata": metadata,
        "cells": cells,
    }


def workbook_snapshot(
    workbook,
) -> dict[str, Any]:
    """Capture workbook structure before approved updates."""

    return {
        "sheet_names":
            tuple(workbook.sheetnames),

        "active_sheet":
            (
                workbook.active.title
                if workbook.active is not None
                else None
            ),

        "epoch":
            workbook.epoch,

        "defined_names":
            named_ranges_snapshot(
                workbook.defined_names
            ),

        "security":
            xml_signature(
                workbook.security
            ),

        "sheets": {
            worksheet.title:
                worksheet_snapshot(worksheet)
            for worksheet in workbook.worksheets
        },
    }


# ==========================================================
# 14. VERIFY APPROVED CELL COORDINATES
# ==========================================================

def verify_approved_updates(
    workbook,
    destination: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
) -> None:
    """Verify every update before modifying the workbook."""

    if destination.sheet_name not in workbook.sheetnames:

        raise ExportError(
            "Destination worksheet was not found."
        )

    worksheet = workbook[
        destination.sheet_name
    ]

    if not isinstance(worksheet, Worksheet):

        raise ExportError(
            "Invalid destination worksheet type."
        )

    target_column = destination.column_numbers[
        config.destination_target_column
    ]

    seen = set()

    merged_ranges = tuple(
        worksheet.merged_cells.ranges
    )

    for update in result.cell_updates:

        if not isinstance(update, CellUpdate):

            raise ExportError(
                "Invalid approved update."
            )

        row = update.excel_row
        column = update.excel_column

        if (
            not isinstance(row, Integral)
            or isinstance(row, bool)
            or not isinstance(column, Integral)
            or isinstance(column, bool)
        ):

            raise ExportError(
                "Invalid Excel row or column reference."
            )

        if (
            row <= destination.header_row
            or row > EXCEL_MAX_ROWS
            or column < 1
            or column > EXCEL_MAX_COLUMNS
        ):

            raise ExportError(
                "Approved update has an invalid cell coordinate."
            )

        coordinate = (
            int(row),
            int(column),
        )

        if coordinate in seen:

            raise ExportError(
                "Duplicate approved update detected."
            )

        seen.add(coordinate)

        if (
            update.sheet_name != destination.sheet_name
            or update.column_name
            != config.destination_target_column
            or column != target_column
            or row not in destination.dataframe.index
        ):

            raise ExportError(
                "Approved update targets an unauthorized cell."
            )

        cell = worksheet.cell(
            row=int(row),
            column=int(column),
        )

        if (
            isinstance(cell, MergedCell)
            or any(
                merged.min_row <= row <= merged.max_row
                and merged.min_col <= column <= merged.max_col
                for merged in merged_ranges
            )
        ):

            raise ExportError(
                f"Cannot update merged cell {cell.coordinate}."
            )

        if (
            worksheet.protection.sheet
            and cell.protection.locked
        ):

            raise ExportError(
                f"Cannot update locked cell {cell.coordinate} "
                "in a protected worksheet."
            )

        if (
            cell.data_type in ("f", "e")
            or coordinate in destination.formula_cells
            or coordinate in destination.error_cells
        ):

            raise ExportError(
                f"Cannot update protected cell "
                f"{cell.coordinate}."
            )

        if cell.hyperlink is not None:

            raise ExportError(
                f"Cannot update hyperlink cell "
                f"{cell.coordinate}."
            )

        original = destination.dataframe.at[
            row,
            config.destination_target_column,
        ]

        if not values_equal(
            original,
            update.original_value,
        ):

            raise ExportError(
                f"Original value mismatch at "
                f"{cell.coordinate}."
            )

        if (
            not config.overwrite_existing
            and not is_missing_value(cell.value)
        ):

            raise ExportError(
                f"Unauthorized existing value overwrite "
                f"at {cell.coordinate}."
            )

        # Verify the physical cell value using the
        # same normalization as the Excel reader.

        physical_value = cell.value

        if coordinate in destination.padded_numeric_cells:

            # The fresh Excel reader has already verified
            # the displayed zero-padded representation.
            physical_value = original

        if not values_equal(
            physical_value,
            original,
        ):

            raise ExportError(
                f"Physical Excel value mismatch at "
                f"{cell.coordinate}."
            )

        prepare_excel_value(
            update.new_value,
            allow_missing=False,
        )


# ==========================================================
# 15. APPLY APPROVED CELL UPDATES
# ==========================================================

def apply_approved_updates(
    workbook,
    result: MigrationResult,
) -> None:
    """Modify only the cells approved by the migration engine."""

    for update in result.cell_updates:

        worksheet = workbook[
            update.sheet_name
        ]

        cell = worksheet.cell(
            row=update.excel_row,
            column=update.excel_column,
        )

        write_safe_cell(
            cell,
            update.new_value,
            allow_missing=False,
            preserve_style=True,
        )


# ==========================================================
# 16. COMPARE EXCEL ROUND-TRIP VALUES
# ==========================================================

def exported_values_equal(
    expected: Any,
    actual: Any,
) -> bool:
    """Compare values after an Excel save and reload."""

    if expected is None:

        return actual is None

    if isinstance(expected, str):

        if expected == "" and actual is None:

            return True

        return (
            isinstance(actual, str)
            and expected == actual
        )

    if isinstance(expected, bool):

        return (
            isinstance(actual, bool)
            and expected is actual
        )

    if isinstance(expected, datetime):

        return (
            isinstance(actual, datetime)
            and expected == actual
        )

    if (
        isinstance(expected, date)
        and not isinstance(expected, datetime)
    ):

        if isinstance(actual, datetime):

            return (
                actual.time() == time(0, 0)
                and actual.date() == expected
            )

        return expected == actual

    if isinstance(expected, (time, timedelta)):

        return (
            type(expected) is type(actual)
            and expected == actual
        )

    if isinstance(expected, (Integral, Real, Decimal)):

        if isinstance(actual, bool):

            return False

        return values_equal(
            expected,
            actual,
        )

    # Existing rich text and other unchanged
    # OpenPyXL cell values.

    return (
        type(expected) is type(actual)
        and expected == actual
    )


# ==========================================================
# 17. POST-EXPORT WORKBOOK INTEGRITY
# ==========================================================

def verify_exported_workbook(
    original_content: bytes,
    exported_content: bytes,
    filename: str,
    original_snapshot: dict[str, Any],
    result: MigrationResult,
) -> None:
    """
    Reopen the generated workbook and verify its
    structure, approved updates and unchanged cells.
    """

    inspect_export_package(
        exported_content,
        filename,
    )

    if Path(filename).suffix.lower() == ".xlsm":

        if get_vba_parts(original_content) != get_vba_parts(
            exported_content
        ):

            raise ExportError(
                "VBA binary preservation verification failed."
            )

    workbook = load_export_workbook(
        exported_content,
        filename,
    )

    try:

        exported_snapshot = workbook_snapshot(
            workbook
        )

        for key in (
            "sheet_names",
            "active_sheet",
            "epoch",
            "defined_names",
            "security",
        ):

            if (
                original_snapshot[key]
                != exported_snapshot[key]
            ):

                raise ExportError(
                    f"Workbook integrity failed: {key} changed."
                )

        approved = {
            (
                update.sheet_name,
                update.excel_row,
                update.excel_column,
            ): update
            for update in result.cell_updates
        }

        for sheet_name in original_snapshot["sheet_names"]:

            original_sheet = original_snapshot[
                "sheets"
            ][sheet_name]

            exported_sheet = exported_snapshot[
                "sheets"
            ][sheet_name]

            original_metadata = original_sheet[
                "metadata"
            ]

            exported_metadata = exported_sheet[
                "metadata"
            ]

            for key in original_metadata:

                if (
                    original_metadata[key]
                    != exported_metadata[key]
                ):

                    raise ExportError(
                        f"Worksheet '{sheet_name}' "
                        f"metadata changed: {key}."
                    )

            original_cells = original_sheet["cells"]

            exported_cells = exported_sheet["cells"]

            coordinates = (
                set(original_cells)
                | set(exported_cells)
            )

            coordinates.update(
                (row, column)
                for name, row, column in approved
                if name == sheet_name
            )

            for row, column in coordinates:

                coordinate = (
                    row,
                    column,
                )

                before = original_cells.get(
                    coordinate
                )

                after = exported_cells.get(
                    coordinate
                )

                update = approved.get(
                    (
                        sheet_name,
                        row,
                        column,
                    )
                )

                address = (
                    f"{sheet_name}!"
                    f"{get_column_letter(column)}"
                    f"{row}"
                )

                if update is None:

                    if before is None or after is None:

                        if before is not after:

                            raise ExportError(
                                f"Unexpected cell creation or "
                                f"removal at {address}."
                            )

                        continue

                    if (
                        not exported_values_equal(
                            before[0],
                            after[0],
                        )
                        or before[1:] != after[1:]
                    ):

                        raise ExportError(
                            f"Unauthorized cell change "
                            f"detected at {address}."
                        )

                    continue

                if after is None:

                    raise ExportError(
                        f"Approved update missing at {address}."
                    )

                expected = prepare_excel_value(
                    update.new_value,
                    allow_missing=False,
                )

                if not exported_values_equal(
                    expected,
                    after[0],
                ):

                    raise ExportError(
                        f"Exported value does not match "
                        f"approved update at {address}."
                    )

                if isinstance(expected, str):

                    if after[1] != "s":

                        raise ExportError(
                            f"Unsafe text conversion at {address}."
                        )

                if after[1] in ("f", "e"):

                    raise ExportError(
                        f"Unexpected formula or Excel error "
                        f"created at {address}."
                    )

                if before is not None:

                    if before[2:] != after[2:]:

                        raise ExportError(
                            f"Approved update changed "
                            f"cell formatting at {address}."
                        )

                else:

                    # An originally empty cell should
                    # retain default worksheet formatting.

                    if workbook[sheet_name].cell(
                        row=row,
                        column=column,
                    ).has_style:

                        raise ExportError(
                            f"Unexpected formatting change "
                            f"at {address}."
                        )

    finally:

        close_export_workbook(workbook)


# ==========================================================
# 18. INTERNAL DESTINATION WORKBOOK GENERATION
# ==========================================================

def _build_destination_export(
    destination_content: bytes,
    destination: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
    output_filename: str,
) -> ExportedFile:
    """Generate the destination workbook after revalidation."""

    workbook = load_export_workbook(
        destination_content,
        destination.filename,
    )

    try:

        original_snapshot = workbook_snapshot(
            workbook
        )

        verify_approved_updates(
            workbook,
            destination,
            config,
            result,
        )

        if not result.cell_updates:

            # A no-op export retains the original bytes.
            # Avoid an unnecessary workbook rewrite.

            exported_content = destination_content

        else:

            apply_approved_updates(
                workbook,
                result,
            )

            exported_content = save_workbook_bytes(
                workbook
            )

    finally:

        close_export_workbook(workbook)

    verify_exported_workbook(
        original_content=destination_content,
        exported_content=exported_content,
        filename=output_filename,
        original_snapshot=original_snapshot,
        result=result,
    )

    return ExportedFile(
        filename=output_filename,
        content=exported_content,
        mime_type=get_mime_type(
            output_filename
        ),
    )


# ==========================================================
# 19. PUBLIC DESTINATION WORKBOOK EXPORT
# ==========================================================

def export_destination_workbook(
    destination_content: bytes,
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
    validation_options: ValidationOptions = (
        DEFAULT_VALIDATION_OPTIONS
    ),
    export_options: ExportOptions = DEFAULT_EXPORT_OPTIONS,
) -> ExportedFile:
    """Export only the updated ERPNext destination workbook."""

    validate_export_options(
        export_options
    )

    fresh_destination = verify_destination_input(
        destination_content,
        destination,
    )

    revalidate_before_export(
        source,
        fresh_destination,
        mapping,
        config,
        result,
        validation_options,
        export_options,
    )

    filename = build_destination_filename(
        destination.filename,
        export_options.destination_output_filename,
    )

    exported = _build_destination_export(
        destination_content,
        fresh_destination,
        config,
        result,
        filename,
    )

    logger.info(
        "Destination workbook exported. "
        "Updated cells=%d, size=%d bytes",
        result.total_updates,
        exported.size_bytes,
    )

    return exported


# ==========================================================
# 20. MATCHING REPORT FORMATTING
# ==========================================================

def get_report_status_color(
    value: Any,
) -> str | None:

    if not isinstance(value, str):

        return None

    if value in (
        STATUS_EXACT_MATCH,
        STATUS_MAPPING_MATCH,
        "Passed",
    ):

        return REPORT_SUCCESS_COLOR

    if value in (
        STATUS_UNMATCHED,
        "WARNING",
        "Review Required",
        "Not Validated",
        "Missing Source Value",
        "Missing Comparison Value",
        STATUS_PROTECTED_FORMULA,
        "Protected Excel Error",
    ):

        return REPORT_WARNING_COLOR

    if value in (
        STATUS_AMBIGUOUS,
        "ERROR",
        "Blocked",
        "Invalid Mapping",
        "Invalid Comparison Value",
        "Invalid Source Value",
        "Invalid Destination Value",
    ):

        return REPORT_ERROR_COLOR

    if value == "INFO":

        return REPORT_INFO_COLOR

    if value == STATUS_EXISTING:

        return REPORT_NEUTRAL_COLOR

    return None


def format_report_worksheet(
    worksheet,
    dataframe: pd.DataFrame,
) -> None:
    """Apply consistent Excel report formatting."""

    worksheet.freeze_panes = "A2"

    worksheet.sheet_view.showGridLines = False

    worksheet.sheet_properties.pageSetUpPr.fitToPage = True

    worksheet.row_dimensions[1].height = 30

    last_column = get_column_letter(
        len(dataframe.columns)
    )

    worksheet.auto_filter.ref = (
        f"A1:{last_column}{len(dataframe) + 1}"
    )

    header_fill = PatternFill(
        fill_type="solid",
        fgColor=REPORT_HEADER_COLOR,
    )

    header_font = Font(
        name="Calibri",
        size=11,
        bold=True,
        color=REPORT_HEADER_TEXT_COLOR,
    )

    header_border = Border(
        bottom=Side(
            style="thin",
            color=REPORT_BORDER_COLOR,
        )
    )

    for cell in worksheet[1]:

        cell.fill = header_fill
        cell.font = header_font
        cell.border = header_border

        cell.alignment = Alignment(
            vertical="center",
            wrap_text=True,
        )

    headers = list(dataframe.columns)

    status_columns = {
        "Matching Status",
        "Severity",
    }

    wrap_columns = {
        "Details",
        "Message",
        "Recommendation",
        "Description",
        "Text",
    }

    wide_columns = {
        "Destination Comparison Value",
        "Original Destination Value",
        "Final Destination Value",
        "Retrieved Source Value",
        "Source Comparison Value",
        "Mapping Old Value",
        "Mapping New Value",
    }

    for column_number, header in enumerate(
        headers,
        start=1,
    ):

        column_letter = get_column_letter(
            column_number
        )

        sample_values = dataframe[
            header
        ].head(200)

        maximum_length = len(str(header))

        for value in sample_values:

            if value is not None:

                maximum_length = max(
                    maximum_length,
                    min(len(str(value)), 60),
                )

        if header in wrap_columns:

            width = 55

        elif header in wide_columns:

            width = max(
                25,
                min(maximum_length + 3, 45),
            )

        else:

            width = max(
                12,
                min(maximum_length + 3, 38),
            )

        worksheet.column_dimensions[
            column_letter
        ].width = width

    body_font = Font(
        name="Calibri",
        size=11,
        color="1F2937",
    )

    standard_alignment = Alignment(
        vertical="top",
    )

    wrapped_alignment = Alignment(
        vertical="top",
        wrap_text=True,
    )

    fills = {
        color: PatternFill(
            fill_type="solid",
            fgColor=color,
        )
        for color in (
            REPORT_SUCCESS_COLOR,
            REPORT_WARNING_COLOR,
            REPORT_ERROR_COLOR,
            REPORT_INFO_COLOR,
            REPORT_NEUTRAL_COLOR,
        )
    }

    for row_number, values in enumerate(
        dataframe.itertuples(
            index=False,
            name=None,
        ),
        start=2,
    ):

        for column_number, value in enumerate(
            values,
            start=1,
        ):

            cell = worksheet.cell(
                row=row_number,
                column=column_number,
            )

            header = headers[
                column_number - 1
            ]

            cell.font = body_font

            cell.alignment = (
                wrapped_alignment
                if header in wrap_columns
                else standard_alignment
            )

            if isinstance(value, str):

                cell.number_format = "@"

            if header in status_columns:

                color = get_report_status_color(
                    value
                )

                if color:

                    cell.fill = fills[color]

            if (
                header == "Requires Review"
                and value is True
            ):

                cell.fill = fills[
                    REPORT_WARNING_COLOR
                ]

            if (
                header == "Write Required"
                and value is True
            ):

                cell.fill = fills[
                    REPORT_SUCCESS_COLOR
                ]

            if (
                header == "Has Duplicates"
                and value is True
            ):

                cell.fill = fills[
                    REPORT_WARNING_COLOR
                ]

            if (
                header == "Value"
                and worksheet.title == "Summary"
            ):

                color = get_report_status_color(
                    value
                )

                if color:

                    cell.fill = fills[color]

    worksheet.sheet_properties.tabColor = (
        "F59E0B"
        if worksheet.title in (
            "Review Required",
            "Unmatched Records",
            "Validation Issues",
            "Mapping Issues",
            "Report Text Overflow",
        )
        else "EF4444"
        if worksheet.title == "Ambiguous Records"
        else "166534"
    )


# ==========================================================
# 21. WRITE REPORT DATAFRAME
# ==========================================================

def write_report_dataframe(
    worksheet,
    dataframe: pd.DataFrame,
) -> None:
    """Write report cells with safe data types."""

    if not isinstance(dataframe, pd.DataFrame):

        raise ExportError(
            "Invalid matching report table."
        )

    if not dataframe.columns.is_unique:

        raise ExportError(
            "Matching report contains duplicate columns."
        )

    if len(dataframe.columns) == 0:

        raise ExportError(
            "Report worksheet contains no columns."
        )

    if (
        len(dataframe) + 1 > EXCEL_MAX_ROWS
        or len(dataframe.columns) > EXCEL_MAX_COLUMNS
    ):

        raise ExportError(
            "Report exceeds Excel worksheet size limits."
        )

    for column_number, header in enumerate(
        dataframe.columns,
        start=1,
    ):

        write_safe_cell(
            worksheet.cell(
                row=1,
                column=column_number,
            ),
            str(header),
        )

    for row_number, values in enumerate(
        dataframe.itertuples(
            index=False,
            name=None,
        ),
        start=2,
    ):

        for column_number, value in enumerate(
            values,
            start=1,
        ):

            try:

                write_safe_cell(
                    worksheet.cell(
                        row=row_number,
                        column=column_number,
                    ),
                    value,
                )

            except ExportError as exc:

                address = (
                    f"{worksheet.title}!"
                    f"{get_column_letter(column_number)}"
                    f"{row_number}"
                )

                raise ExportError(
                    f"Report export failed at "
                    f"{address}: {exc}"
                ) from exc

    format_report_worksheet(
        worksheet,
        dataframe,
    )


# ==========================================================
# 22. VERIFY EXPORTED MATCHING REPORT
# ==========================================================

REPORT_OVERFLOW_SHEET = "Report Text Overflow"
REPORT_TEXT_CHUNK_UNITS = 30000


def split_report_text(value: str) -> list[str]:
    """Split text losslessly at Unicode character boundaries."""
    parts = []
    start = 0
    units = 0
    for index, character in enumerate(value):
        width = 2 if ord(character) > 0xFFFF else 1
        if units + width > REPORT_TEXT_CHUNK_UNITS:
            parts.append(value[start:index])
            start = index
            units = 0
        units += width
    parts.append(value[start:])
    for part in parts:
        validate_excel_text(part)
    if "".join(parts) != value:
        raise ExportError("Report text reconstruction failed.")
    return parts


def prepare_report_export_tables(tables: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    """Externalize oversized report body text without modifying the source report."""
    if tuple(tables) != REPORT_SHEET_ORDER:
        raise ExportError("Invalid matching report worksheet order.")
    prepared = {}
    overflow = []
    total_cells = sum((len(frame) + 1) * len(frame.columns) for frame in tables.values())
    if total_cells > MAX_REPORT_CELLS:
        raise ExportError("Matching report exceeds the configured 5-million-cell safety limit.")
    for sheet_name, frame in tables.items():
        output = frame
        for row_index, values in enumerate(frame.itertuples(index=False, name=None)):
            for column_index, value in enumerate(values):
                if not isinstance(value, str):
                    continue
                # Every Unicode character consumes at most two UTF-16 units.
                if len(value) <= EXCEL_MAX_TEXT_LENGTH // 2:
                    continue
                try:
                    units = len(value.encode("utf-16-le")) // 2
                except UnicodeEncodeError as exc:
                    raise ExportError("Report text contains invalid Unicode characters.") from exc
                if units <= EXCEL_MAX_TEXT_LENGTH:
                    continue
                parts = split_report_text(value)
                address = f"{get_column_letter(column_index + 1)}{row_index + 2}"
                first_row = len(overflow) + 2
                last_row = first_row + len(parts) - 1
                if (last_row > EXCEL_MAX_ROWS or
                        total_cells + (len(overflow) + len(parts) + 1) * 5 > MAX_REPORT_CELLS):
                    raise ExportError("Report text overflow exceeds Excel or report safety limits.")
                for number, part in enumerate(parts, start=1):
                    overflow.append((sheet_name, address, number, len(parts), part))
                if output is frame:
                    output = frame.copy(deep=True)
                output.iat[row_index, column_index] = (
                    f"Full text: {REPORT_OVERFLOW_SHEET}, rows {first_row}-{last_row} "
                    f"({len(parts)} parts; {units} UTF-16 units)"
                )
        prepared[sheet_name] = output
    if overflow:
        prepared[REPORT_OVERFLOW_SHEET] = pd.DataFrame(
            overflow, columns=["Original Sheet", "Original Cell", "Part", "Total Parts", "Text"]
        )
    return prepared


def verify_exported_report(
    content: bytes,
    tables: dict[str, pd.DataFrame],
) -> None:
    """Reopen the report and compare every exported value and overflow part."""

    tables = prepare_report_export_tables(tables)

    workbook = load_export_workbook(
        content,
        "matching_report.xlsx",
    )

    try:

        if tuple(workbook.sheetnames) != tuple(tables):

            raise ExportError(
                "Matching report worksheet structure changed."
            )

        for sheet_name, dataframe in tables.items():

            worksheet = workbook[
                sheet_name
            ]

            if worksheet.max_row != len(dataframe) + 1:

                raise ExportError(
                    f"Report row count mismatch: {sheet_name}."
                )

            if worksheet.max_column != len(
                dataframe.columns
            ):

                raise ExportError(
                    f"Report column count mismatch: {sheet_name}."
                )

            if worksheet.freeze_panes != "A2":

                raise ExportError(
                    f"Report header freeze failed: {sheet_name}."
                )

            expected_filter = (
                f"A1:"
                f"{get_column_letter(len(dataframe.columns))}"
                f"{len(dataframe) + 1}"
            )

            if worksheet.auto_filter.ref != expected_filter:

                raise ExportError(
                    f"Report auto-filter mismatch: {sheet_name}."
                )

            for column_number, header in enumerate(
                dataframe.columns,
                start=1,
            ):

                cell = worksheet.cell(
                    row=1,
                    column=column_number,
                )

                if (
                    cell.value != str(header)
                    or cell.data_type != "s"
                ):

                    raise ExportError(
                        f"Report header mismatch: {sheet_name}."
                    )

            for row_number, values in enumerate(
                dataframe.itertuples(
                    index=False,
                    name=None,
                ),
                start=2,
            ):

                for column_number, value in enumerate(
                    values,
                    start=1,
                ):

                    expected = prepare_excel_value(
                        value
                    )

                    cell = worksheet.cell(
                        row=row_number,
                        column=column_number,
                    )

                    if not exported_values_equal(
                        expected,
                        cell.value,
                    ):

                        raise ExportError(
                            f"Report value mismatch at "
                            f"{sheet_name}!{cell.coordinate}."
                        )

                    if cell.data_type in ("f", "e"):

                        raise ExportError(
                            f"Unsafe report value at "
                            f"{sheet_name}!{cell.coordinate}."
                        )

                    if (
                        isinstance(expected, str)
                        and expected != ""
                        and cell.data_type != "s"
                    ):

                        raise ExportError(
                            f"Report text type changed at "
                            f"{sheet_name}!{cell.coordinate}."
                        )

    finally:

        close_export_workbook(workbook)


# ==========================================================
# 23. EXPORT SEPARATE MATCHING REPORT
# ==========================================================

def export_matching_report(
    report: MatchReport,
    filename: str | None = None,
) -> ExportedFile:
    """
    Generate the nine-sheet report, with an overflow sheet when required.

    Reports may also be generated for blocked
    migrations. They never authorize ERPNext export.
    """

    if not isinstance(report, MatchReport):

        raise ExportError(
            "A valid MatchReport is required."
        )

    output_filename = build_report_filename(
        report.summary["destination_filename"],
        filename,
    )

    original_tables = report.get_report_tables()

    tables = prepare_report_export_tables(original_tables)

    total_cells = sum(
        (len(frame) + 1) * len(frame.columns)
        for frame in tables.values()
    )

    if total_cells > MAX_REPORT_CELLS:

        raise ExportError(
            "Matching report exceeds the configured "
            "5-million-cell safety limit."
        )

    workbook = Workbook()

    try:

        workbook.remove(
            workbook.active
        )

        workbook.properties.creator = "ERP Matcher"

        workbook.properties.title = (
            "ERP Migration Matching Report"
        )

        workbook.properties.description = (
            "Separate migration audit and validation report."
        )

        for sheet_name, dataframe in tables.items():

            worksheet = workbook.create_sheet(
                title=sheet_name
            )

            write_report_dataframe(
                worksheet,
                dataframe,
            )

        workbook.active = 0

        content = save_workbook_bytes(
            workbook
        )

    finally:

        close_export_workbook(workbook)

    verify_exported_report(
        content,
        original_tables,
    )

    logger.info(
        "Matching report exported. "
        "Records=%d, worksheets=%d, size=%d bytes",
        report.total_records,
        len(tables),
        len(content),
    )

    return ExportedFile(
        filename=output_filename,
        content=content,
        mime_type=XLSX_MIME_TYPE,
    )


# ==========================================================
# 24. COMPLETE ERPNext EXPORT WORKFLOW
# ==========================================================

def export_migration(
    destination_content: bytes,
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
    validation_options: ValidationOptions = (
        DEFAULT_VALIDATION_OPTIONS
    ),
    export_options: ExportOptions = DEFAULT_EXPORT_OPTIONS,
) -> ExportResult:
    """
    Generate both downloadable output files.

    Workflow:
    1. Verify the original destination workbook.
    2. Revalidate the current migration.
    3. Enforce errors and warning acknowledgement.
    4. Generate a fresh matching report.
    5. Apply approved destination updates.
    6. Verify destination workbook integrity.
    7. Generate and verify the separate report.
    8. Return both Excel files as bytes.
    """

    validate_export_options(
        export_options
    )

    destination_filename = build_destination_filename(
        destination.filename,
        export_options.destination_output_filename,
    )

    report_filename = build_report_filename(
        destination.filename,
        export_options.report_output_filename,
    )

    reserved_filenames = {
        source.filename.casefold(),
        destination.filename.casefold(),
        mapping.filename.casefold(),
    }

    if (
        destination_filename.casefold()
        in reserved_filenames
        or report_filename.casefold()
        in reserved_filenames
        or destination_filename.casefold()
        == report_filename.casefold()
    ):

        raise ExportError(
            "Export filenames conflict with an "
            "input workbook or each other."
        )

    fresh_destination = verify_destination_input(
        destination_content,
        destination,
    )

    validation = revalidate_before_export(
        source,
        fresh_destination,
        mapping,
        config,
        result,
        validation_options,
        export_options,
    )

    # Generate a fresh report to prevent use of
    # stale validation findings.

    report = generate_match_report(
        result,
        validation,
    )

    destination_file = _build_destination_export(
        destination_content,
        fresh_destination,
        config,
        result,
        destination_filename,
    )

    report_file = export_matching_report(
        report,
        report_filename,
    )

    export_result = ExportResult(
        destination_file=destination_file,
        report_file=report_file,
        validation=validation,
        report=report,
        updated_cells=result.total_updates,
        integrity_verified=True,
    )

    logger.info(
        "Complete migration export successful. "
        "Updated cells=%d, total size=%d bytes",
        export_result.updated_cells,
        export_result.total_size_bytes,
    )

    return export_result