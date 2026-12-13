
"""Read Excel workbooks without modifying them; retain physical row coordinates."""

from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any
from zipfile import BadZipFile, ZipFile
import re

import pandas as pd
from openpyxl import load_workbook

from config.settings import (
    DEFAULT_HEADER_ROW,
    MAX_UPLOAD_SIZE_BYTES,
    PREVIEW_ROW_COUNT,
    SUPPORTED_EXCEL_EXTENSIONS,
)


# ==========================================================
# 1. WORKBOOK PROCESSING LIMITS
# ==========================================================
MAX_EXPANDED_BYTES = 1024 * 1024 * 1024

# Maximum physical Excel rows
MAX_ROWS = 1_048_576

# Maximum physical Excel columns
MAX_COLUMNS = 16_384

# Maximum scanned cells: 25 million
MAX_SCANNED_CELLS = 25_000_000

# Maximum internal ZIP package entries
MAX_ZIP_MEMBERS = 10_000

# ==========================================================
# 2. CUSTOM EXCEPTION
# ==========================================================

class ExcelReaderError(ValueError):
    """Safe, user-facing workbook validation or reading error."""


# ==========================================================
# 3. WORKBOOK INFORMATION MODEL
# ==========================================================

@dataclass(frozen=True)
class WorkbookInfo:

    filename: str

    sheet_names: tuple[str, ...]


# ==========================================================
# 4. WORKSHEET DATA MODEL
# ==========================================================

@dataclass
class SheetData:

    filename: str

    sheet_name: str

    header_row: int

    dataframe: pd.DataFrame

    column_numbers: dict[str, int]

    formula_cells: frozenset[tuple[int, int]]

    error_cells: frozenset[tuple[int, int]]

    padded_numeric_cells: frozenset[tuple[int, int]]

    @property
    def row_count(self) -> int:
        return len(self.dataframe)

    @property
    def column_count(self) -> int:
        return len(self.column_numbers)

    @property
    def headers(self) -> tuple[str, ...]:
        return tuple(self.column_numbers)

    def preview(
        self,
        limit: int = PREVIEW_ROW_COUNT,
    ) -> pd.DataFrame:

        if not isinstance(limit, int) or limit < 0:

            raise ExcelReaderError(
                "Preview limit must be a non-negative integer."
            )

        return self.dataframe.head(limit).copy()


# ==========================================================
# 5. FILE VALIDATION
# ==========================================================

def _validate_file(
    content: bytes,
    filename: str,
) -> None:

    if not isinstance(content, bytes) or not content:

        raise ExcelReaderError(
            "The uploaded workbook is empty or invalid."
        )

    if (
        Path(filename).suffix.lower()
        not in SUPPORTED_EXCEL_EXTENSIONS
    ):

        raise ExcelReaderError(
            "Only .xlsx and .xlsm workbooks are supported."
        )

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        raise ExcelReaderError(
            "The workbook exceeds the upload size limit."
        )

    try:

        with ZipFile(BytesIO(content)) as archive:

            members = archive.infolist()

            if len(members) > MAX_ZIP_MEMBERS:

                raise ExcelReaderError(
                    "Workbook contains too many internal files."
                )

            expanded_size = sum(
                member.file_size
                for member in members
            )

            if expanded_size > MAX_EXPANDED_BYTES:

                raise ExcelReaderError(
                    "Expanded workbook exceeds "
                    "the processing size limit."
                )

            if any(
                member.flag_bits & 1
                for member in members
            ):

                raise ExcelReaderError(
                    "Encrypted workbooks are not supported."
                )

            names = set(archive.namelist())

            if len(names) != len(members):

                raise ExcelReaderError(
                    "Workbook contains duplicate internal files."
                )

            required_files = {
                "[Content_Types].xml",
                "xl/workbook.xml",
            }

            if not required_files <= names:

                raise ExcelReaderError(
                    "The file is not a supported Excel workbook."
                )

    except (BadZipFile, OSError, RuntimeError) as exc:

        raise ExcelReaderError(
            "Cannot open workbook. "
            "It may be damaged or encrypted."
        ) from exc


# ==========================================================
# 6. OPEN WORKBOOK
# ==========================================================

def _open_workbook(
    content: bytes,
    filename: str,
):

    _validate_file(content, filename)

    try:

        return load_workbook(
            BytesIO(content),
            read_only=True,
            data_only=False,
            keep_links=False,
        )

    except Exception as exc:

        raise ExcelReaderError(
            "Unable to read workbook. "
            "Check that it opens in Excel."
        ) from exc


# ==========================================================
# 7. INSPECT AVAILABLE WORKSHEETS
# ==========================================================

def inspect_workbook(
    content: bytes,
    filename: str,
) -> WorkbookInfo:
    """Return worksheet names for dynamic selection."""

    workbook = _open_workbook(
        content,
        filename,
    )

    try:

        names = tuple(
            sheet.title
            for sheet in workbook.worksheets
        )

        if not names:

            raise ExcelReaderError(
                "Workbook contains no readable worksheets."
            )

        return WorkbookInfo(
            filename=filename,
            sheet_names=names,
        )

    finally:

        workbook.close()


# ==========================================================
# 8. EMPTY VALUE DETECTION
# ==========================================================

def _blank(value: Any) -> bool:

    return (
        value is None
        or (
            isinstance(value, str)
            and not value.strip()
        )
    )


# ==========================================================
# 9. HEADER NORMALIZATION
# ==========================================================

def _header_key(value: str) -> str:

    return " ".join(
        value.split()
    ).casefold()


# ==========================================================
# 10. CELL VALUE EXTRACTION
# ==========================================================

def _cell_value(
    cell: Any,
) -> tuple[Any, bool]:
    """
    Preserve native Excel values and simple numeric
    zero-padding formats.

    Returns:
        Extracted value
        Whether numeric zero-padding was applied
    """

    value = cell.value

    data_type = getattr(
        cell,
        "data_type",
        None,
    )

    # Preserve formula and Excel error representations
    # for inspection without calculating formulas.

    if data_type in {"f", "e"}:

        if isinstance(value, str):

            return value, False

        return (
            str(
                getattr(
                    value,
                    "text",
                    "[Excel formula]",
                )
            ),
            False,
        )

    number_format = (
        getattr(
            cell,
            "number_format",
            None,
        )
        or ""
    )

    # Example:
    # Numeric value: 5522
    # Excel format:  0000000
    # Extracted ID:  0005522

    if (
        type(value) in (int, float)
        and value >= 0
        and re.fullmatch(
            r"0{2,255}",
            number_format,
        )
        and value == int(value)
    ):

        text = str(
            int(value)
        ).zfill(
            len(number_format)
        )

        return text, True

    return value, False


# ==========================================================
# 11. READ SELECTED WORKSHEET
# ==========================================================

def read_sheet(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = DEFAULT_HEADER_ROW,
) -> SheetData:
    """
    Read a selected Excel worksheet.

    Features:
    - Dynamic worksheet selection
    - Custom header row
    - Duplicate header detection
    - Missing header detection
    - Original Excel row references
    - Original column positions
    - Leading-zero preservation
    - Formula and error detection
    - Native Excel value preservation

    Blank physical rows are omitted from the DataFrame,
    but the original workbook is never modified.
    """

    # ------------------------------------------------------
    # Validate header row
    # ------------------------------------------------------

    if (
        type(header_row) is not int
        or not 1 <= header_row < MAX_ROWS
    ):

        raise ExcelReaderError(
            "Header row must be a valid "
            "positive Excel row number."
        )

    workbook = _open_workbook(
        content,
        filename,
    )

    try:

        # --------------------------------------------------
        # Validate worksheet
        # --------------------------------------------------

        available_sheets = {
            sheet.title
            for sheet in workbook.worksheets
        }

        if sheet_name not in available_sheets:

            raise ExcelReaderError(
                "Selected worksheet does not exist."
            )

        sheet = workbook[sheet_name]

        # Ignore unreliable worksheet dimensions
        # saved by third-party Excel writers.

        sheet.reset_dimensions()

        # --------------------------------------------------
        # Initialize worksheet containers
        # --------------------------------------------------

        header: list[Any] | None = None

        rows: list[list[Any]] = []

        row_numbers: list[int] = []

        formulas: set[tuple[int, int]] = set()

        errors: set[tuple[int, int]] = set()

        padded: set[tuple[int, int]] = set()

        last_column = 0

        scanned = 0

        # --------------------------------------------------
        # Iterate over worksheet rows
        # --------------------------------------------------

        for row_number, cells in enumerate(
            sheet.iter_rows(min_row=header_row),
            start=header_row,
        ):

            scanned += len(cells)

            # Check workbook processing limits

            if (
                row_number > MAX_ROWS
                or len(cells) > MAX_COLUMNS
                or scanned > MAX_SCANNED_CELLS
            ):

                raise ExcelReaderError(
                    "Worksheet exceeds the configured "
                    "row, column or cell processing limit."
                )

            # ----------------------------------------------
            # Read the header row
            # ----------------------------------------------

            if row_number == header_row:

                header = []

                for column, cell in enumerate(
                    cells,
                    start=1,
                ):

                    data_type = getattr(
                        cell,
                        "data_type",
                        None,
                    )

                    if data_type in {"f", "e"}:

                        raise ExcelReaderError(
                            f"Formula or error in "
                            f"header column {column}."
                        )

                    value, _ = _cell_value(cell)

                    header.append(value)

                    if not _blank(value):

                        last_column = column

                continue

            # ----------------------------------------------
            # Read worksheet data rows
            # ----------------------------------------------

            values: list[Any] = []

            used = 0

            for column, cell in enumerate(
                cells,
                start=1,
            ):

                value, was_padded = _cell_value(
                    cell
                )

                data_type = getattr(
                    cell,
                    "data_type",
                    None,
                )

                # Track formula coordinates

                if data_type == "f":

                    formulas.add(
                        (row_number, column)
                    )

                # Track Excel error coordinates

                elif data_type == "e":

                    errors.add(
                        (row_number, column)
                    )

                # Track numeric zero-padding

                if was_padded:

                    padded.add(
                        (row_number, column)
                    )

                # Determine the last used column

                if (
                    not _blank(value)
                    or data_type in {"f", "e"}
                ):

                    used = column

                values.append(value)

            # Preserve physical Excel row references
            # while ignoring completely blank rows.

            if used:

                last_column = max(
                    last_column,
                    used,
                )

                rows.append(
                    values[:used]
                )

                row_numbers.append(
                    row_number
                )

        # --------------------------------------------------
        # Validate worksheet contents
        # --------------------------------------------------

        if header is None or not last_column:

            raise ExcelReaderError(
                "Selected worksheet or header row is empty."
            )

        # Expand headers when data contains additional
        # columns beyond the original header row.

        header += [None] * max(
            0,
            last_column - len(header),
        )

        headers: list[str] = []

        seen: dict[str, int] = {}

        # --------------------------------------------------
        # Validate column headers
        # --------------------------------------------------

        for column, value in enumerate(
            header[:last_column],
            start=1,
        ):

            if _blank(value):

                raise ExcelReaderError(
                    f"Missing header in Excel "
                    f"column {column}."
                )

            label = str(value).strip()

            key = _header_key(label)

            if key in seen:

                raise ExcelReaderError(
                    "Duplicate headers in Excel columns "
                    f"{seen[key]} and {column}."
                )

            seen[key] = column

            headers.append(label)

        # --------------------------------------------------
        # Validate data records
        # --------------------------------------------------

        if not rows:

            raise ExcelReaderError(
                "Selected worksheet contains "
                "headers but no data records."
            )

        if (
            len(rows) * last_column
            > MAX_SCANNED_CELLS
        ):

            raise ExcelReaderError(
                "Rectangular data exceeds the "
                "configured cell processing limit."
            )

        # --------------------------------------------------
        # Build Pandas DataFrame
        # --------------------------------------------------

        frame = pd.DataFrame(

            [
                row + [None] * (
                    last_column - len(row)
                )
                for row in rows
            ],

            columns=headers,

            dtype=object,

            index=pd.Index(
                row_numbers,
                name="excel_row",
            ),

        )

        # --------------------------------------------------
        # Return structured worksheet information
        # --------------------------------------------------

        return SheetData(

            filename=filename,

            sheet_name=sheet_name,

            header_row=header_row,

            dataframe=frame,

            column_numbers=dict(
                zip(
                    headers,
                    range(
                        1,
                        last_column + 1,
                    ),
                )
            ),

            formula_cells=frozenset(
                formulas
            ),

            error_cells=frozenset(
                errors
            ),

            padded_numeric_cells=frozenset(
                padded
            ),

        )

    except ExcelReaderError:

        raise

    except Exception as exc:

        raise ExcelReaderError(
            "Unable to read the selected worksheet."
        ) from exc

    finally:

        workbook.close()
