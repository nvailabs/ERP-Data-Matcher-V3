
"""
Verified Excel Comparison Report Generator.

Version: 1.0.0

Responsibilities:
    - Require fresh independent export authorization.
    - Generate separate Sheet and Voucher report structures.
    - Preserve every original physical source record.
    - Preserve duplicate and ambiguous occurrences.
    - Include exact mapped field differences.
    - Highlight only actual differing mapped source cells.
    - Preserve high-precision numerical values.
    - Prevent executable Excel formulas from source values.
    - Include original mapping and verification diagnostics.
    - Enforce worksheet and report resource limits.
    - Reopen and verify generated Excel content.
    - Return downloadable bytes without permanent file storage.

The report artifact is not a transferable security credential.
Public verification requires the original inputs again.

All original workbook data remains unchanged.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from io import BytesIO
import json
import math
import re

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookRole,
    CellKind,
    FieldStatus,
    MatchStatus,
    ComparisonResult,
)

from core.data_comparison.comparison_engine import (
    ComparisonExecution,
)

from core.data_comparison.validator import (
    ComparisonProvenance,
    authorize_verified_export,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

COMPARISON_REPORT_VERSION = "1.0.0"

EXCEL_MAX_ROWS = 1_048_576

EXCEL_MAX_COLUMNS = 16_384

EXCEL_MAX_TEXT_LENGTH = 32_767

DEFAULT_MAX_REPORT_CELLS = 5_000_000

DEFAULT_MAX_REPORT_BYTES = 100 * 1024 * 1024

REPORT_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)

HEADER_COLOR = "166534"

HEADER_FONT_COLOR = "FFFFFF"

MISMATCH_COLOR = "FECACA"

TOLERANCE_COLOR = "FEF3C7"

NOT_COMPARABLE_COLOR = "E0E7FF"

FIELD_HIGHLIGHTS = {
    FieldStatus.MISMATCHED: MISMATCH_COLOR,

    FieldStatus.WITHIN_TOLERANCE: TOLERANCE_COLOR,

    FieldStatus.NOT_COMPARABLE: NOT_COMPARABLE_COLOR,
}

ILLEGAL_XML_CHARACTERS = re.compile(
    r"[\x00-\x08\x0B\x0C\x0E-\x1F"
    r"\uD800-\uDFFF\uFFFE\uFFFF]"
)

SHEET_REPORT_NAMES = (
    "Summary",
    "Transaction Status",
    "Matched Records",
    "Mismatched Records",
    "Old Mismatched Rows",
    "New Mismatched Rows",
    "Missing Records",
    "Extra Records",
    "Ambiguous Records",
    "Unassigned Records",
    "Field Differences",
    "Old Original Data",
    "New Original Data",
    "Column Mapping",
    "Validation Findings",
    "Integrity Verification",
    "Cell Representation",
)

VOUCHER_REPORT_NAMES = (
    "Summary",
    "Transaction Status",
    "Old Voucher Data",
    "New Voucher Data",
    "Matched Records",
    "Mismatched Records",
    "Old Mismatched Rows",
    "New Mismatched Rows",
    "Field Differences",
    "Total Comparison",
    "Aggregate Audit",
    "Missing Items",
    "Extra Items",
    "Ambiguous Records",
    "Unassigned Records",
    "Unselected Records",
    "Old Original Data",
    "New Original Data",
    "Column Mapping",
    "Validation Findings",
    "Integrity Verification",
    "Cell Representation",
)


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class ComparisonReportError(DataComparisonError):
    """Invalid report generation request."""


class ReportLimitError(ComparisonReportError):
    """Report would exceed an approved resource limit."""


class ReportVerificationError(ComparisonReportError):
    """Generated report failed content verification."""


def require(condition, message):

    if not condition:

        raise ReportVerificationError(message)


# ==========================================================
# 3. REPORT OPTIONS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ComparisonReportOptions:

    max_rows_per_sheet: int = EXCEL_MAX_ROWS

    max_columns_per_sheet: int = EXCEL_MAX_COLUMNS

    max_total_cells: int = DEFAULT_MAX_REPORT_CELLS

    max_output_bytes: int = DEFAULT_MAX_REPORT_BYTES

    def __post_init__(self):

        for name, value, maximum in (
            (
                "max_rows_per_sheet",

                self.max_rows_per_sheet,

                EXCEL_MAX_ROWS,
            ),
            (
                "max_columns_per_sheet",

                self.max_columns_per_sheet,

                EXCEL_MAX_COLUMNS,
            ),
            (
                "max_total_cells",

                self.max_total_cells,

                DEFAULT_MAX_REPORT_CELLS,
            ),
            (
                "max_output_bytes",

                self.max_output_bytes,

                DEFAULT_MAX_REPORT_BYTES,
            ),
        ):

            if (
                type(value) is not int

                or value < 1

                or value > maximum
            ):

                raise ComparisonReportError(
                    f"Invalid report option: {name}."
                )


# ==========================================================
# 4. REPORT ARTIFACT
# ==========================================================

@dataclass(frozen=True, slots=True)
class ComparisonReportArtifact:

    content: bytes

    filename: str

    mime_type: str

    comparison_mode: str

    comparison_status: str

    worksheet_names: tuple[str, ...]

    worksheet_row_counts: tuple[tuple[str, int], ...]

    old_original_record_count: int

    new_original_record_count: int

    represented_cell_count: int

    verified_cell_count: int

    fingerprint: str

    reopen_verified: bool

    @property
    def size_bytes(self):

        return len(self.content)


# ==========================================================
# 5. INTERNAL REPORT CELL AND WORKSHEET MODELS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ReportCell:

    value: object = None

    highlight: str | None = None

    source_role: str = ""

    source_row: int | None = None

    source_column: int | None = None

    original_kind: str = ""

    original_number_format: str = ""

    raw_numeric_text: str | None = None


@dataclass(frozen=True, slots=True)
class EncodedCell:

    value: object

    representation: str = ""

    highlight: str | None = None


@dataclass(frozen=True, slots=True)
class WorksheetPlan:

    name: str

    headers: tuple

    rows: tuple

    @property
    def row_count(self):

        return len(self.rows) + 1

    @property
    def column_count(self):

        return len(self.headers)


# ==========================================================
# 6. SAFE TEXT REPRESENTATION
# ==========================================================

def check_text_length(value):

    # Excel length is conservatively checked using UTF-16
    # code units as well as Python character count.

    units = len(
        value.encode(
            "utf-16-le",

            errors="surrogatepass",
        )
    ) // 2

    if (
        len(value) > EXCEL_MAX_TEXT_LENGTH

        or units > EXCEL_MAX_TEXT_LENGTH
    ):

        raise ReportLimitError(
            "A report cell exceeds Excel's text length limit."
        )

    return value


def encode_text(value):

    if ILLEGAL_XML_CHARACTERS.search(value):

        # Reversible representation, rather than silently
        # deleting unsupported XML characters.

        encoded = json.dumps(
            value,

            ensure_ascii=True,
        )

        return (
            check_text_length(encoded),

            "JSON_ESCAPED_TEXT",
        )

    if value == "":

        # Excel readers may collapse an empty inline string
        # into None. Preserve the distinction explicitly.

        return (
            '""',

            "EMPTY_TEXT_JSON",
        )

    if value.lstrip().startswith(
        ("=", "+", "-", "@")
    ):

        return (
            check_text_length(value),

            "INERT_FORMULA_LIKE_TEXT",
        )

    return (
        check_text_length(value),

        "",
    )


def identity_text(identity):

    if identity is None:

        return None

    # Keep typed identity components. Display labels alone
    # are not sufficient to distinguish numeric and text IDs.

    return json.dumps(
        identity,

        ensure_ascii=True,

        separators=(",", ":"),
    )


# ==========================================================
# 7. EXACT DECIMAL REPRESENTATION
# ==========================================================

def decimal_can_be_excel_number(value):
    """
    Conservative policy for Excel's numeric precision.

    Use numeric cells only for values that fit within
    15 significant decimal digits and can survive the
    chosen numeric representation.
    """

    if not value.is_finite():

        return False

    parts = value.as_tuple()

    if value.is_zero():

        # Preserve signed zero or significant decimal scale
        # as text rather than losing the representation.

        return (
            parts.sign == 0

            and parts.exponent == 0
        )

    if len(parts.digits) > 15:

        return False

    if not -307 <= value.adjusted() <= 307:

        return False

    try:

        candidate = float(value)

    except (OverflowError, ValueError):

        return False

    if not math.isfinite(candidate):

        return False

    # Use the serialization precision employed by Excel
    # writing libraries as an additional conservative check.

    try:

        serialized = Decimal(
            format(candidate, ".15g")
        )

    except InvalidOperation:

        return False

    return serialized == value


def encode_decimal(value, preserve_scale=True):

    if not value.is_finite():

        return (
            check_text_length(str(value)),

            "NONFINITE_NUMERIC_TEXT",
        )

    if (
        preserve_scale

        and value.as_tuple().exponent != 0
    ):

        return (
            check_text_length(str(value)),

            "EXACT_DECIMAL_TEXT",
        )

    if decimal_can_be_excel_number(value):

        if value == value.to_integral_value():

            # Extremely large integral Decimals should
            # avoid conversion into enormous Python ints.

            if value.adjusted() <= 14:

                return int(value), ""

        return float(value), ""

    return (
        check_text_length(str(value)),

        "EXACT_DECIMAL_TEXT",
    )


# ==========================================================
# 8. ORIGINAL SOURCE CELL REPRESENTATION
# ==========================================================

def source_cell(
    cell,

    role,

    row,

    column,

    highlight=None,
):

    return ReportCell(
        value=cell.value,

        highlight=highlight,

        source_role=role.value,

        source_row=row,

        source_column=column,

        original_kind=cell.kind.value,

        original_number_format=cell.number_format,

        raw_numeric_text=cell.raw_numeric_text,
    )


def encode_cell(cell):
    """
    Encode a value without executing formulas or silently
    rounding an original numeric value.
    """

    if not isinstance(cell, ReportCell):

        cell = ReportCell(cell)

    value = cell.value

    representation = ""

    if cell.original_kind == CellKind.FORMULA.value:

        value, _ = encode_text(str(value))

        representation = "ORIGINAL_FORMULA_TEXT"

        if ILLEGAL_XML_CHARACTERS.search(
            str(cell.value)
        ):

            representation = "ORIGINAL_FORMULA_JSON"

    elif cell.original_kind == CellKind.ERROR.value:

        value, _ = encode_text(str(value))

        representation = "ORIGINAL_EXCEL_ERROR_TEXT"

        if ILLEGAL_XML_CHARACTERS.search(
            str(cell.value)
        ):

            representation = "ORIGINAL_EXCEL_ERROR_JSON"

    elif value is None:

        value = None

    elif isinstance(value, bool):

        value = value

    elif cell.raw_numeric_text is not None:

        raw = cell.raw_numeric_text

        try:

            exact = Decimal(raw)

        except InvalidOperation:

            raise ComparisonReportError(
                "Original numeric representation is invalid."
            ) from None

        # Retain numeric identifiers formatted with
        # leading zeros as displayed text.

        fmt = cell.original_number_format

        if (
            re.fullmatch(r"0{2,}", fmt or "")

            and exact.is_finite()

            and exact >= 0

            and exact == exact.to_integral_value()

            and exact.adjusted() < EXCEL_MAX_TEXT_LENGTH
        ):

            digits = str(int(exact))

            value = check_text_length(
                digits.zfill(len(fmt))
            )

            representation = "ZERO_PADDED_IDENTIFIER_TEXT"

        else:

            value, representation = encode_decimal(exact)

            if representation:

                value = check_text_length(raw)

                representation = "ORIGINAL_NUMERIC_TEXT"

    elif isinstance(value, str):

        value, representation = encode_text(value)

    elif isinstance(value, Decimal):

        value, representation = encode_decimal(value)

    elif isinstance(value, int):

        if len(str(abs(value))) <= 15:

            value = value

        else:

            value = check_text_length(str(value))

            representation = "EXACT_INTEGER_TEXT"

    elif isinstance(value, float):

        exact = Decimal(repr(value))

        value, representation = encode_decimal(
            exact,

            preserve_scale=False,
        )

    elif isinstance(value, datetime):

        # Text retains microseconds and avoids Excel's
        # datetime precision and timezone limitations.

        value = value.isoformat(
            timespec="microseconds"
        )

        representation = "DATETIME_ISO_TEXT"

    elif isinstance(value, date):

        value = value.isoformat()

        representation = "DATE_ISO_TEXT"

    elif isinstance(value, time):

        value = value.isoformat(
            timespec="microseconds"
        )

        representation = "TIME_ISO_TEXT"

    elif isinstance(value, timedelta):

        value = json.dumps(
            {
                "days": value.days,

                "seconds": value.seconds,

                "microseconds": value.microseconds,
            },

            separators=(",", ":"),
        )

        representation = "DURATION_JSON"

    else:

        raise ComparisonReportError(
            "Unsupported report cell value type."
        )

    if isinstance(value, str):

        check_text_length(value)

    return EncodedCell(
        value=value,

        representation=representation,

        highlight=cell.highlight,
    )


# ==========================================================
# 9. PHYSICAL SOURCE RECORD HEADERS
# ==========================================================

SOURCE_METADATA_HEADERS = (
    "Workbook Role",

    "Original Excel Row",

    "Transaction Identity",

    "Item Identity",

    "Line Identity",

    "Inherited Parent Row",

    "Accounting Category",

    "Match Status",

    "Counterpart Excel Row",
)


def original_headers(workbook, prefix=""):

    return tuple(
        (
            f"{prefix}[{get_column_letter(column.excel_column)}] "
            f"{column.name}"
        )

        for column in workbook.columns
    )


def source_headers(workbook):

    return (
        *SOURCE_METADATA_HEADERS,

        *original_headers(workbook),
    )


def field_highlight_index(result):

    old_highlights = {}

    new_highlights = {}

    for match in result.record_matches:

        if (
            match.old_record is None

            or match.new_record is None
        ):

            continue

        for field in match.fields:

            color = FIELD_HIGHLIGHTS.get(
                field.status
            )

            if color is None:

                continue

            old_highlights[
                (
                    match.old_record.excel_row,

                    field.old_column.excel_column,
                )
            ] = color

            new_highlights[
                (
                    match.new_record.excel_row,

                    field.new_column.excel_column,
                )
            ] = color

    return old_highlights, new_highlights


def original_values(
    workbook,

    record,

    highlights,
):

    if record is None:

        return (None,) * workbook.column_count

    return tuple(
        source_cell(
            cell,

            workbook.reference.role,

            record.excel_row,

            column.excel_column,

            highlights.get(
                (
                    record.excel_row,

                    column.excel_column,
                )
            ),
        )

        for column, cell in zip(
            workbook.columns,

            record.cells,

            strict=True,
        )
    )


# ==========================================================
# 10. COMPLETE ORIGINAL RECORD ACCOUNTING
# ==========================================================

@dataclass(frozen=True, slots=True)
class SourceAccountingEntry:

    model: object

    category: str

    match_status: str = ""

    counterpart_row: int | None = None


def collect_source_accounting(execution, result):

    old = {}

    new = {}

    def register(index, model, category, status="", other=None):

        if model is None:

            return

        if model.excel_row in index:

            raise ReportVerificationError(
                "An original source row was reused."
            )

        index[model.excel_row] = SourceAccountingEntry(
            model=model,

            category=category,

            match_status=status,

            counterpart_row=other,
        )

    for match in result.record_matches:

        register(
            old,

            match.old_record,

            "Compared",

            match.status.value,

            match.new_excel_row,
        )

        register(
            new,

            match.new_record,

            "Compared",

            match.status.value,

            match.old_excel_row,
        )

    for model in result.old_unassigned_records:

        register(
            old,

            model,

            "Unassigned",
        )

    for model in result.new_unassigned_records:

        register(
            new,

            model,

            "Unassigned",
        )

    for model in execution.old_unselected_records:

        register(
            old,

            model,

            "Unselected",
        )

    for model in execution.new_unselected_records:

        register(
            new,

            model,

            "Unselected",
        )

    for workbook, index in (
        (execution.workbooks.old_data, old),

        (execution.workbooks.new_data, new),
    ):

        require(
            set(index) == set(workbook.excel_rows),

            "Complete original row accounting is unavailable.",
        )

        for record in workbook.records:

            require(
                index[record.excel_row].model.record is record,

                "Report accounting does not retain original records.",
            )

    return old, new


def source_record_row(
    workbook,

    entry,

    highlights,
):

    model = entry.model

    return (
        workbook.reference.role.value,

        model.excel_row,

        identity_text(
            model.transaction_identity
        ),

        identity_text(
            model.item_identity
        ),

        identity_text(
            model.line_identity
        ),

        model.inherited_parent_row,

        entry.category,

        entry.match_status or None,

        entry.counterpart_row,

        *original_values(
            workbook,

            model.record,

            highlights,
        ),
    )


def source_rows(
    workbook,

    accounting,

    highlights,

    predicate=None,
):

    rows = []

    for record in workbook.records:

        entry = accounting[record.excel_row]

        if predicate is not None:

            if not predicate(entry):

                continue

        rows.append(
            source_record_row(
                workbook,

                entry,

                highlights,
            )
        )

    return tuple(rows)


# ==========================================================
# 11. PAIRED AND UNPAIRED COMPARISON ROWS
# ==========================================================

MATCH_METADATA_HEADERS = (
    "Transaction Identity",

    "Match Status",

    "Match Method",

    "Old Excel Row",

    "New Excel Row",

    "Item Identity",

    "Line Identity",

    "Mapped Fields",

    "Differing Fields",

    "Details",
)


def match_headers(old_workbook, new_workbook):

    return (
        *MATCH_METADATA_HEADERS,

        *original_headers(
            old_workbook,

            prefix="Old ",
        ),

        *original_headers(
            new_workbook,

            prefix="New ",
        ),
    )


def match_row(
    match,

    old_workbook,

    new_workbook,

    old_highlights,

    new_highlights,
):

    model = (
        match.old_record

        if match.old_record is not None

        else match.new_record
    )

    return (
        identity_text(
            model.transaction_identity
        ),

        match.status.value,

        match.method.value,

        match.old_excel_row,

        match.new_excel_row,

        identity_text(
            model.item_identity
        ),

        identity_text(
            model.line_identity
        ),

        len(match.fields),

        sum(
            field.status != FieldStatus.MATCHED

            for field in match.fields
        ),

        match.details or None,

        *original_values(
            old_workbook,

            (
                match.old_record.record

                if match.old_record is not None

                else None
            ),

            old_highlights,
        ),

        *original_values(
            new_workbook,

            (
                match.new_record.record

                if match.new_record is not None

                else None
            ),

            new_highlights,
        ),
    )


# ==========================================================
# 12. COMBINED UNASSIGNED AND UNSELECTED ROWS
# ==========================================================

def combined_source_rows(
    execution,

    old_accounting,

    new_accounting,

    old_highlights,

    new_highlights,

    category,
):

    old_workbook = execution.workbooks.old_data

    new_workbook = execution.workbooks.new_data

    rows = []

    for workbook, index, highlights in (
        (
            old_workbook,

            old_accounting,

            old_highlights,
        ),
        (
            new_workbook,

            new_accounting,

            new_highlights,
        ),
    ):

        for record in workbook.records:

            entry = index[record.excel_row]

            if entry.category != category:

                continue

            original_row = source_record_row(
                workbook,

                entry,

                highlights,
            )

            metadata = original_row[
                :len(SOURCE_METADATA_HEADERS)
            ]

            values = original_row[
                len(SOURCE_METADATA_HEADERS):
            ]

            if workbook.reference.role == WorkbookRole.OLD:

                combined = (
                    *metadata,

                    *values,

                    *((None,) * new_workbook.column_count),
                )

            else:

                combined = (
                    *metadata,

                    *((None,) * old_workbook.column_count),

                    *values,
                )

            rows.append(combined)

    return tuple(rows)


# ==========================================================
# 13. SUMMARY WORKSHEET
# ==========================================================

def build_summary(execution, result):

    old_workbook = execution.workbooks.old_data

    new_workbook = execution.workbooks.new_data

    report = result.integrity_report

    rows = (
        ("Report Version", COMPARISON_REPORT_VERSION),

        ("Comparison Mode", result.config.mode.value),

        ("Comparison Status", result.status.value),

        ("Integrity Verified", result.integrity_verified),

        ("Verification Completed", report.verification_completed),

        ("Integrity Checks", report.total_checks),

        ("Passed Integrity Checks", report.passed_checks),

        ("Failed Integrity Checks", report.failed_checks),

        ("Fully Matched", result.is_fully_matched),

        ("Old Workbook", old_workbook.reference.filename),

        ("Old Worksheet", old_workbook.reference.sheet_name),

        ("Old Fingerprint", old_workbook.reference.fingerprint),

        ("New Workbook", new_workbook.reference.filename),

        ("New Worksheet", new_workbook.reference.sheet_name),

        ("New Fingerprint", new_workbook.reference.fingerprint),

        ("Mapping Workbook", result.mapping_reference.filename),

        ("Mapping Worksheet", result.mapping_reference.sheet_name),

        ("Mapping Fingerprint", result.mapping_reference.fingerprint),

        (
            "Selected Transaction",

            identity_text(
                result.config.selected_identity
            ),
        ),

        ("Old Original Records", old_workbook.row_count),

        ("New Original Records", new_workbook.row_count),

        ("Old Compared Records", result.old_compared_records),

        ("New Compared Records", result.new_compared_records),

        (
            "Old Unassigned Records",

            len(result.old_unassigned_records),
        ),

        (
            "New Unassigned Records",

            len(result.new_unassigned_records),
        ),

        (
            "Old Unselected Records",

            len(execution.old_unselected_records),
        ),

        (
            "New Unselected Records",

            len(execution.new_unselected_records),
        ),

        (
            "Old Accounted Records",

            execution.old_original_accounted_records,
        ),

        (
            "New Accounted Records",

            execution.new_original_accounted_records,
        ),

        ("Transactions", len(result.transactions)),

        ("Matched Pairs", result.matched_records),

        ("Mismatched Pairs", result.mismatched_records),

        ("Missing Records", result.missing_records),

        ("Extra Records", result.extra_records),

        ("Ambiguous Records", result.ambiguous_records),

        ("Not Comparable Records", result.not_comparable_records),

        ("Within Tolerance Records", result.within_tolerance_records),

        ("Resolved Mappings", result.mapping_plan.resolved_count),

        ("Unresolved Mappings", result.mapping_plan.unresolved_count),

        (
            "Aggregation Enabled",

            result.config.is_voucher_comparison,
        ),

        (
            "Aggregate Fields Calculated",

            sum(
                len(transaction.aggregates)

                for transaction in result.transactions
            ),
        ),

        ("Old Parent Inheritance", result.config.inherit_old_parent_id),

        ("New Parent Inheritance", result.config.inherit_new_parent_id),

        (
            "Verification Meaning",

            "Verified comparison does not imply equal ERP data.",
        ),

        (
            "Numeric Representation",

            "Exact values may be stored as text to prevent Excel rounding.",
        ),

        (
            "Protected Values",

            "Original formulas and Excel errors are exported as inert text.",
        ),

        (
            "Highlight Legend",

            "Red: mismatch; amber: within tolerance; violet: not comparable.",
        ),

        (
            "Original Data Coverage",

            "Original Data worksheets contain every original physical row.",
        ),

        (
            "Scope Notice",

            "Unselected records are outside the comparison, not missing.",
        ),
    )

    return WorksheetPlan(
        "Summary",

        ("Property", "Value"),

        rows,
    )


# ==========================================================
# 14. TRANSACTION STATUS
# ==========================================================

def build_transaction_status(result):

    rows = []

    for transaction in result.transactions:

        rows.append(
            (
                identity_text(
                    transaction.identity
                ),

                transaction.status.value,

                transaction.old_record_count,

                transaction.new_record_count,

                transaction.matched_count,

                transaction.mismatched_count,

                transaction.missing_count,

                transaction.extra_count,

                transaction.ambiguous_count,

                sum(
                    match.status == MatchStatus.NOT_COMPARABLE

                    for match in transaction.record_matches
                ),

                sum(
                    match.status == MatchStatus.WITHIN_TOLERANCE

                    for match in transaction.record_matches
                ),

                len(transaction.aggregates),

                transaction.is_fully_matched,
            )
        )

    return WorksheetPlan(
        "Transaction Status",

        (
            "Transaction Identity",
            "Status",
            "Old Records",
            "New Records",
            "Matched Pairs",
            "Mismatched Pairs",
            "Missing Records",
            "Extra Records",
            "Ambiguous Records",
            "Not Comparable",
            "Within Tolerance",
            "Aggregate Fields",
            "Fully Matched",
        ),

        tuple(rows),
    )


# ==========================================================
# 15. MAPPED FIELD DIFFERENCES
# ==========================================================

def build_field_differences(result):

    rows = []

    for transaction in result.transactions:

        for match in transaction.record_matches:

            if (
                match.old_record is None

                or match.new_record is None
            ):

                continue

            for field in match.fields:

                if field.status == FieldStatus.MATCHED:

                    continue

                color = FIELD_HIGHLIGHTS.get(
                    field.status
                )

                rows.append(
                    (
                        identity_text(
                            transaction.identity
                        ),

                        match.old_excel_row,

                        match.new_excel_row,

                        field.old_column.name,

                        field.new_column.name,

                        field.old_column.excel_column,

                        field.new_column.excel_column,

                        source_cell(
                            field.old_cell,

                            WorkbookRole.OLD,

                            match.old_excel_row,

                            field.old_column.excel_column,

                            color,
                        ),

                        source_cell(
                            field.new_cell,

                            WorkbookRole.NEW,

                            match.new_excel_row,

                            field.new_column.excel_column,

                            color,
                        ),

                        field.status.value,

                        ReportCell(
                            field.numeric_difference,

                            highlight=color,
                        ),

                        field.details or None,
                    )
                )

    return WorksheetPlan(
        "Field Differences",

        (
            "Transaction Identity",

            "Old Excel Row",

            "New Excel Row",

            "Old Field",

            "New Field",

            "Old Excel Column",

            "New Excel Column",

            "Old Value",

            "New Value",

            "Field Status",

            "Numeric Difference (New - Old)",

            "Details",
        ),

        tuple(rows),
    )


# ==========================================================
# 16. VOUCHER AGGREGATE TOTALS
# ==========================================================

def build_total_comparison(result):

    rows = []

    for transaction in result.transactions:

        for aggregate in transaction.aggregates:

            color = FIELD_HIGHLIGHTS.get(
                aggregate.status
            )

            rows.append(
                (
                    identity_text(
                        transaction.identity
                    ),

                    aggregate.old_column.name,

                    aggregate.new_column.name,

                    aggregate.old_column.excel_column,

                    aggregate.new_column.excel_column,

                    aggregate.method.value,

                    ReportCell(
                        aggregate.old_value,

                        highlight=color,
                    ),

                    ReportCell(
                        aggregate.new_value,

                        highlight=color,
                    ),

                    aggregate.status.value,

                    ReportCell(
                        aggregate.difference,

                        highlight=color,
                    ),

                    aggregate.old_contributing_records,

                    aggregate.new_contributing_records,

                    aggregate.details or None,
                )
            )

    return WorksheetPlan(
        "Total Comparison",

        (
            "Transaction Identity",

            "Old Field",

            "New Field",

            "Old Excel Column",

            "New Excel Column",

            "Aggregation Method",

            "Old Total",

            "New Total",

            "Status",

            "Difference (New - Old)",

            "Old Contributing Records",

            "New Contributing Records",

            "Details",
        ),

        tuple(rows),
    )


# ==========================================================
# 17. AGGREGATE PHYSICAL ROW AUDIT
# ==========================================================

def build_aggregate_audit(execution, result):
    """
    Use one audit row per examined source occurrence.

    Avoid serializing thousands of Excel row references
    into a single cell, which could exceed Excel's text
    limit.
    """

    rows = []

    for transaction, audit in zip(
        result.transactions,

        execution.aggregation_result.transaction_audits,

        strict=True,
    ):

        require(
            transaction.identity == audit.identity,

            "Aggregate audit transaction identity differs.",
        )

        for aggregate, field_audit in zip(
            transaction.aggregates,

            audit.fields,

            strict=True,
        ):

            for column, side in (
                (
                    aggregate.old_column,

                    field_audit.old_audit,
                ),
                (
                    aggregate.new_column,

                    field_audit.new_audit,
                ),
            ):

                contributing = set(
                    side.contributing_rows
                )

                missing = set(
                    side.missing_rows
                )

                invalid = set(
                    side.invalid_rows
                )

                # Always include a side summary, including
                # absent source transactions.

                rows.append(
                    (
                        identity_text(
                            transaction.identity
                        ),

                        side.role.value,

                        column.name,

                        column.excel_column,

                        aggregate.method.value,

                        "Side Summary",

                        None,

                        side.status.value,

                        side.value,

                        side.examined_count,

                        side.contributing_count,

                        side.missing_count,

                        side.invalid_count,
                    )
                )

                for row in side.examined_rows:

                    categories = []

                    if row in contributing:

                        categories.append(
                            "Contributing"
                        )

                    if row in missing:

                        categories.append(
                            "Missing"
                        )

                    if row in invalid:

                        categories.append(
                            "Invalid"
                        )

                    rows.append(
                        (
                            identity_text(
                                transaction.identity
                            ),

                            side.role.value,

                            column.name,

                            column.excel_column,

                            aggregate.method.value,

                            "Source Occurrence",

                            row,

                            ", ".join(categories)
                            or "Examined",

                            None,

                            None,

                            None,

                            None,

                            None,
                        )
                    )

    return WorksheetPlan(
        "Aggregate Audit",

        (
            "Transaction Identity",

            "Workbook Role",

            "Field",

            "Excel Column",

            "Aggregation Method",

            "Audit Row Type",

            "Original Excel Row",

            "Status",

            "Side Value",

            "Examined Count",

            "Contributing Count",

            "Missing Count",

            "Invalid Count",
        ),

        tuple(rows),
    )


# ==========================================================
# 18. ORIGINAL MAPPING AND AUTHORIZATION
# ==========================================================

def build_mapping_report(execution, result):

    rows = []

    resolved_pairs = set()

    for mapped in result.mapping_plan.mappings:

        mapping = mapped.mapping

        old_column = mapped.old_column

        new_column = mapped.new_column

        rule = mapped.rule

        if mapped.is_resolved:

            resolved_pairs.add(
                (
                    old_column.excel_column,

                    new_column.excel_column,
                )
            )

        rows.append(
            (
                mapping.mapping_excel_row,

                mapping.old_column_name,

                mapping.new_column_name,

                mapping.old_excel_column,

                mapping.new_excel_column,

                (
                    old_column.excel_column

                    if old_column is not None

                    else None
                ),

                (
                    new_column.excel_column

                    if new_column is not None

                    else None
                ),

                mapped.status.value,

                (
                    rule.comparison_type.value

                    if rule is not None

                    else None
                ),

                (
                    rule.numeric_tolerance

                    if rule is not None

                    else None
                ),

                (
                    rule.aggregation_method.value

                    if rule is not None

                    else None
                ),

                mapped.details or None,

                "Authorized Plan",
            )
        )

    represented_mapping_rows = {
        mapped.mapping.mapping_excel_row

        for mapped in result.mapping_plan.mappings
    }

    # Mapping entries consolidated by the authorization
    # layer must not disappear from the original audit.

    for mapping in execution.workbooks.mapping_data.mappings:

        if (
            mapping.mapping_excel_row
            in represented_mapping_rows
        ):

            continue

        rows.append(
            (
                mapping.mapping_excel_row,

                mapping.old_column_name,

                mapping.new_column_name,

                mapping.old_excel_column,

                mapping.new_excel_column,

                None,

                None,

                "See Authorized Plan",

                None,

                None,

                None,

                "Original mapping entry retained separately.",

                "Original Mapping",
            )
        )

    rows.sort(
        key=lambda row: row[0]
    )

    require(
        {
            row[0]

            for row in rows
        } == {
            mapping.mapping_excel_row

            for mapping in execution.workbooks.mapping_data.mappings
        },

        "Original mapping row coverage differs.",
    )

    return WorksheetPlan(
        "Column Mapping",

        (
            "Original Mapping Excel Row",

            "Requested Old Header",

            "Requested New Header",

            "Requested Old Position",

            "Requested New Position",

            "Resolved Old Position",

            "Resolved New Position",

            "Mapping Status",

            "Comparison Type",

            "Numeric Tolerance",

            "Aggregation Method",

            "Details",

            "Record Type",
        ),

        tuple(rows),
    )


# ==========================================================
# 19. VALIDATION FINDINGS
# ==========================================================

def build_findings_report(result):

    # Existing model consolidates transaction, mapping
    # and result-level findings.

    findings = tuple(
        dict.fromkeys(
            (
                *result.all_findings,

                *result.integrity_report.findings,
            )
        )
    )

    rows = tuple(
        (
            finding.severity.value,

            finding.code,

            finding.message,

            finding.old_excel_row,

            finding.new_excel_row,

            finding.old_excel_column,

            finding.new_excel_column,

            finding.mapping_excel_row,

            finding.recommendation or None,
        )

        for finding in findings
    )

    return WorksheetPlan(
        "Validation Findings",

        (
            "Severity",

            "Code",

            "Message",

            "Old Excel Row",

            "New Excel Row",

            "Old Excel Column",

            "New Excel Column",

            "Mapping Excel Row",

            "Recommendation",
        ),

        rows,
    )


# ==========================================================
# 20. INTEGRITY VERIFICATION
# ==========================================================

def build_integrity_report(result):

    report = result.integrity_report

    rows = tuple(
        (
            check.code,

            check.description,

            check.passed,

            check.critical,

            check.details or None,
        )

        for check in report.checks
    )

    return WorksheetPlan(
        "Integrity Verification",

        (
            "Check Code",

            "Description",

            "Passed",

            "Critical",

            "Details",
        ),

        rows,
    )


# ==========================================================
# 21. COMPLETE MODE-SPECIFIC REPORT PLAN
# ==========================================================

def build_report_plan(execution, result, options):

    old_workbook = execution.workbooks.old_data

    new_workbook = execution.workbooks.new_data

    old_accounting, new_accounting = (
        collect_source_accounting(
            execution,

            result,
        )
    )

    old_highlights, new_highlights = (
        field_highlight_index(result)
    )

    plans = {}

    total_cells = 0

    def add(plan):

        nonlocal total_cells

        validate_worksheet_plan(
            plan,

            options,
        )

        if plan.name in plans:

            raise ComparisonReportError(
                "Duplicate report worksheet."
            )

        total_cells += (
            plan.row_count * plan.column_count
        )

        if total_cells > options.max_total_cells:

            raise ReportLimitError(
                "Report exceeds the configured total cell limit."
            )

        plans[plan.name] = plan

    add(
        build_summary(
            execution,

            result,
        )
    )

    add(
        build_transaction_status(result)
    )

    combined_headers = match_headers(
        old_workbook,

        new_workbook,
    )

    # Check combined width before building wide report rows.

    if (
        len(combined_headers)
        > options.max_columns_per_sheet
    ):

        raise ReportLimitError(
            "Combined original row width exceeds Excel report limits."
        )

    voucher = result.config.is_voucher_comparison

    missing_name = (
        "Missing Items"

        if voucher

        else "Missing Records"
    )

    extra_name = (
        "Extra Items"

        if voucher

        else "Extra Records"
    )

    buckets = {
        "Matched Records": [],

        "Mismatched Records": [],

        missing_name: [],

        extra_name: [],

        "Ambiguous Records": [],
    }

    for match in result.record_matches:

        if match.status == MatchStatus.MATCHED:

            name = "Matched Records"

        elif match.status == MatchStatus.MISSING_IN_NEW:

            name = missing_name

        elif match.status == MatchStatus.EXTRA_IN_NEW:

            name = extra_name

        elif match.status == MatchStatus.AMBIGUOUS:

            name = "Ambiguous Records"

        else:

            # Includes paired mismatches, within-tolerance
            # outcomes and not-comparable results.

            name = "Mismatched Records"

        buckets[name].append(
            match_row(
                match,

                old_workbook,

                new_workbook,

                old_highlights,

                new_highlights,
            )
        )

    for name, rows in buckets.items():

        add(
            WorksheetPlan(
                name,

                combined_headers,

                tuple(rows),
            )
        )

    def has_paired_difference(entry):

        return (
            entry.category == "Compared"

            and entry.counterpart_row is not None

            and entry.match_status
            != MatchStatus.MATCHED.value
        )

    add(
        WorksheetPlan(
            "Old Mismatched Rows",

            source_headers(old_workbook),

            source_rows(
                old_workbook,

                old_accounting,

                old_highlights,

                has_paired_difference,
            ),
        )
    )

    add(
        WorksheetPlan(
            "New Mismatched Rows",

            source_headers(new_workbook),

            source_rows(
                new_workbook,

                new_accounting,

                new_highlights,

                has_paired_difference,
            ),
        )
    )

    separate_headers = (
        *SOURCE_METADATA_HEADERS,

        *original_headers(
            old_workbook,

            prefix="Old ",
        ),

        *original_headers(
            new_workbook,

            prefix="New ",
        ),
    )

    add(
        WorksheetPlan(
            "Unassigned Records",

            separate_headers,

            combined_source_rows(
                execution,

                old_accounting,

                new_accounting,

                old_highlights,

                new_highlights,

                "Unassigned",
            ),
        )
    )

    if voucher:

        add(
            WorksheetPlan(
                "Unselected Records",

                separate_headers,

                combined_source_rows(
                    execution,

                    old_accounting,

                    new_accounting,

                    old_highlights,

                    new_highlights,

                    "Unselected",
                ),
            )
        )

        for name, workbook, index, highlights in (
            (
                "Old Voucher Data",

                old_workbook,

                old_accounting,

                old_highlights,
            ),
            (
                "New Voucher Data",

                new_workbook,

                new_accounting,

                new_highlights,
            ),
        ):

            add(
                WorksheetPlan(
                    name,

                    source_headers(workbook),

                    source_rows(
                        workbook,

                        index,

                        highlights,

                        lambda entry: (
                            entry.category == "Compared"
                        ),
                    ),
                )
            )

        add(
            build_total_comparison(result)
        )

        add(
            build_aggregate_audit(
                execution,

                result,
            )
        )

    else:

        require(
            all(
                not transaction.aggregates

                for transaction in result.transactions
            ),

            "Sheet report cannot contain financial aggregates.",
        )

    add(
        build_field_differences(result)
    )

    add(
        WorksheetPlan(
            "Old Original Data",

            source_headers(old_workbook),

            source_rows(
                old_workbook,

                old_accounting,

                old_highlights,
            ),
        )
    )

    add(
        WorksheetPlan(
            "New Original Data",

            source_headers(new_workbook),

            source_rows(
                new_workbook,

                new_accounting,

                new_highlights,
            ),
        )
    )

    add(
        build_mapping_report(
            execution,

            result,
        )
    )

    add(
        build_findings_report(result)
    )

    add(
        build_integrity_report(result)
    )

    names = (
        VOUCHER_REPORT_NAMES

        if voucher

        else SHEET_REPORT_NAMES
    )

    expected = set(names) - {
        "Cell Representation"
    }

    require(
        set(plans) == expected,

        "Mode-specific worksheet structure differs.",
    )

    ordered = tuple(
        plans[name]

        for name in names

        if name != "Cell Representation"
    )

    return append_representation_plan(
        ordered,

        options,
    )


# ==========================================================
# 22. WORKSHEET LIMIT VALIDATION
# ==========================================================

def validate_worksheet_plan(plan, options):

    if not plan.name or len(plan.name) > 31:

        raise ComparisonReportError(
            "Invalid Excel worksheet name."
        )

    if not plan.headers:

        raise ComparisonReportError(
            "Report worksheet has no headers."
        )

    if plan.row_count > options.max_rows_per_sheet:

        raise ReportLimitError(
            f"Worksheet row limit exceeded: {plan.name}."
        )

    if plan.column_count > options.max_columns_per_sheet:

        raise ReportLimitError(
            f"Worksheet column limit exceeded: {plan.name}."
        )

    for row in plan.rows:

        if len(row) != plan.column_count:

            raise ReportVerificationError(
                f"Inconsistent report row width: {plan.name}."
            )


def validate_total_plan(plans, options):

    total_cells = 0

    names = set()

    for plan in plans:

        validate_worksheet_plan(
            plan,

            options,
        )

        if plan.name in names:

            raise ReportVerificationError(
                "Duplicate report worksheet name."
            )

        names.add(plan.name)

        total_cells += (
            plan.row_count * plan.column_count
        )

        if total_cells > options.max_total_cells:

            raise ReportLimitError(
                "Report exceeds the configured total cell limit."
            )

    return total_cells


# ==========================================================
# 23. CELL REPRESENTATION AUDIT
# ==========================================================

REPRESENTATION_HEADERS = (
    "Report Worksheet",

    "Report Excel Row",

    "Report Excel Column",

    "Source Workbook Role",

    "Source Excel Row",

    "Source Excel Column",

    "Original Cell Kind",

    "Original Number Format",

    "Original Raw Numeric Text",

    "Representation",

    "Exported Value",
)


def append_representation_plan(plans, options):

    representations = []

    for plan in plans:

        for row_number, row in enumerate(
            (plan.headers, *plan.rows),

            start=1,
        ):

            for column_number, value in enumerate(
                row,

                start=1,
            ):

                raw = (
                    value

                    if isinstance(value, ReportCell)

                    else ReportCell(value)
                )

                encoded = encode_cell(raw)

                if not encoded.representation:

                    continue

                representations.append(
                    (
                        plan.name,

                        row_number,

                        column_number,

                        raw.source_role or None,

                        raw.source_row,

                        raw.source_column,

                        raw.original_kind or None,

                        raw.original_number_format or None,

                        raw.raw_numeric_text,

                        encoded.representation,

                        (
                            str(encoded.value)

                            if encoded.value is not None

                            else None
                        ),
                    )
                )

                if (
                    len(representations) + 1
                    > options.max_rows_per_sheet
                ):

                    raise ReportLimitError(
                        "Cell Representation worksheet exceeds row limit."
                    )

    result = (
        *plans,

        WorksheetPlan(
            "Cell Representation",

            REPRESENTATION_HEADERS,

            tuple(representations),
        ),
    )

    validate_total_plan(
        result,

        options,
    )

    return result


# ==========================================================
# 24. EXCEL WRITER
# ==========================================================

def write_cell(worksheet, encoded, header=False):

    cell = WriteOnlyCell(
        worksheet,

        value=encoded.value,
    )

    # openpyxl automatically interprets certain strings
    # as formulas or Excel errors. Override that behaviour.

    if isinstance(encoded.value, str):

        cell.data_type = "s"

        cell.number_format = "@"

    if header:

        cell.font = Font(
            bold=True,

            color=HEADER_FONT_COLOR,
        )

        cell.fill = PatternFill(
            fill_type="solid",

            fgColor=HEADER_COLOR,
        )

        cell.alignment = Alignment(
            vertical="center",

            wrap_text=True,
        )

    elif encoded.highlight:

        cell.fill = PatternFill(
            fill_type="solid",

            fgColor=encoded.highlight,
        )

    return cell


def write_workbook(plans, options):

    validate_total_plan(
        plans,

        options,
    )

    workbook = Workbook(
        write_only=True
    )

    stream = BytesIO()

    try:

        workbook.properties.title = (
            "Verified ERP Data Comparison Report"
        )

        workbook.properties.creator = (
            "Data Comparison"
        )

        for plan in plans:

            worksheet = workbook.create_sheet(
                title=plan.name
            )

            worksheet.freeze_panes = "A2"

            worksheet.auto_filter.ref = (
                "A1:"
                + get_column_letter(
                    plan.column_count
                )
                + str(plan.row_count)
            )

            worksheet.sheet_view.showGridLines = False

            # Width is based on header size only. Avoid
            # scanning all original data just for styling.

            for position, header in enumerate(
                plan.headers,

                start=1,
            ):

                width = min(
                    42,

                    max(
                        14,

                        len(str(header)) + 3,
                    ),
                )

                worksheet.column_dimensions[
                    get_column_letter(position)
                ].width = width

            worksheet.append(
                [
                    write_cell(
                        worksheet,

                        encode_cell(header),

                        header=True,
                    )

                    for header in plan.headers
                ]
            )

            for row in plan.rows:

                worksheet.append(
                    [
                        write_cell(
                            worksheet,

                            encode_cell(value),
                        )

                        for value in row
                    ]
                )

            worksheet.close()

        workbook.save(stream)

        content = stream.getvalue()

        if len(content) > options.max_output_bytes:

            raise ReportLimitError(
                "Generated workbook exceeds the output byte limit."
            )

        return content

    finally:

        workbook.close()

        stream.close()


# ==========================================================
# 25. REOPEN VERIFICATION HELPERS
# ==========================================================

def values_equal(actual, expected):

    if expected is None:

        return actual is None

    if isinstance(expected, bool):

        return (
            type(actual) is bool

            and actual == expected
        )

    if isinstance(expected, str):

        return (
            type(actual) is str

            and actual == expected
        )

    if isinstance(expected, (int, float)):

        if type(actual) not in (int, float):

            return False

        # Do not accept a text cell merely because it
        # could be converted to the expected number.

        return (
            Decimal(str(actual))
            == Decimal(str(expected))
        )

    return False


def expected_color(encoded, header=False):

    if header:

        return HEADER_COLOR

    return encoded.highlight


def actual_fill_color(cell):

    fill = getattr(
        cell,

        "fill",

        None,
    )

    if fill is None:

        return None

    if fill.patternType != "solid":

        return None

    color = fill.fgColor

    if color.type != "rgb":

        return None

    return color.rgb[-6:].upper()


# ==========================================================
# 26. REOPEN AND VERIFY EVERY REPORT CELL
# ==========================================================

def verify_reopened_workbook(
    content,

    plans,

    options,
):

    if not isinstance(content, bytes) or not content:

        raise ReportVerificationError(
            "Report content must be nonempty Excel bytes."
        )

    if len(content) > options.max_output_bytes:

        raise ReportLimitError(
            "Report exceeds the output byte limit."
        )

    validate_total_plan(
        plans,

        options,
    )

    # Validate the ZIP package before openpyxl reads it.
    # Reuse the existing workbook package safety boundary.

    from core.data_comparison.excel_reader import (
        validate_workbook_package,
    )

    validate_workbook_package(content)

    stream = BytesIO(content)

    workbook = None

    verified_cells = 0

    try:

        workbook = load_workbook(
            stream,

            read_only=True,

            data_only=False,

            keep_links=False,
        )

        expected_names = [
            plan.name

            for plan in plans
        ]

        require(
            workbook.sheetnames == expected_names,

            "Reopened workbook worksheet structure differs.",
        )

        for plan in plans:

            worksheet = workbook[plan.name]

            actual_rows = worksheet.iter_rows()

            expected_rows = (
                plan.headers,

                *plan.rows,
            )

            for row_number, expected_row in enumerate(
                expected_rows,

                start=1,
            ):

                actual_row = next(
                    actual_rows,

                    None,
                )

                require(
                    actual_row is not None,

                    f"Missing report row in {plan.name}.",
                )

                require(
                    len(actual_row) <= plan.column_count,

                    f"Unexpected report column in {plan.name}.",
                )

                for column_number, expected_value in enumerate(
                    expected_row,

                    start=1,
                ):

                    encoded = encode_cell(
                        expected_value
                    )

                    actual_cell = (
                        actual_row[column_number - 1]

                        if column_number <= len(actual_row)

                        else None
                    )

                    actual_value = (
                        actual_cell.value

                        if actual_cell is not None

                        else None
                    )

                    require(
                        values_equal(
                            actual_value,

                            encoded.value,
                        ),

                        (
                            f"Reopened report value differs: "
                            f"{plan.name}, row {row_number}, "
                            f"column {column_number}."
                        ),
                    )

                    if actual_cell is not None:

                        require(
                            getattr(
                                actual_cell,

                                "data_type",

                                None,
                            ) not in ("f", "e"),

                            "Executable formula or active error in report.",
                        )

                    if isinstance(encoded.value, str):

                        require(
                            actual_cell is not None

                            and actual_cell.data_type == "s",

                            "Original report text lost its text cell type.",
                        )

                    expected_fill = expected_color(
                        encoded,

                        header=row_number == 1,
                    )

                    require(
                        actual_fill_color(actual_cell)
                        == expected_fill,

                        (
                            f"Report cell highlighting differs: "
                            f"{plan.name}, row {row_number}, "
                            f"column {column_number}."
                        ),
                    )

                    verified_cells += 1

            require(
                next(actual_rows, None) is None,

                f"Unexpected additional report row: {plan.name}.",
            )

    finally:

        if workbook is not None:

            workbook.close()

        stream.close()

    return verified_cells


# ==========================================================
# 27. INDEPENDENT SOURCE ACCOUNTING REOPEN CHECK
# ==========================================================

def verify_original_data_sheets(
    content,

    execution,

    result,
):
    """
    Verify original physical row coverage directly from
    the reopened Excel workbook, rather than relying only
    on the report writer's worksheet row plan.
    """

    stream = BytesIO(content)

    workbook = load_workbook(
        stream,

        read_only=True,

        data_only=False,

        keep_links=False,
    )

    try:

        for name, original, unassigned, unselected in (
            (
                "Old Original Data",

                execution.workbooks.old_data,

                result.old_unassigned_records,

                execution.old_unselected_records,
            ),
            (
                "New Original Data",

                execution.workbooks.new_data,

                result.new_unassigned_records,

                execution.new_unselected_records,
            ),
        ):

            expected_unassigned = {
                record.excel_row

                for record in unassigned
            }

            expected_unselected = {
                record.excel_row

                for record in unselected
            }

            expected_records = {
                record.excel_row: record

                for record in original.records
            }

            rows_seen = []

            worksheet = workbook[name]

            for values in worksheet.iter_rows(
                min_row=2,

                max_col=(
                    len(SOURCE_METADATA_HEADERS)

                    + original.column_count
                ),

                values_only=True,
            ):

                role = values[0]

                physical_row = values[1]

                category = values[6]

                require(
                    role == original.reference.role.value,

                    "Reopened original source role differs.",
                )

                require(
                    type(physical_row) is int

                    and physical_row in expected_records,

                    "Reopened original physical row is invalid.",
                )

                rows_seen.append(
                    physical_row
                )

                expected_category = (
                    "Unassigned"

                    if physical_row in expected_unassigned

                    else (
                        "Unselected"

                        if physical_row in expected_unselected

                        else "Compared"
                    )
                )

                require(
                    category == expected_category,

                    "Reopened original accounting category differs.",
                )

                source = expected_records[
                    physical_row
                ]

                for offset, (column, cell) in enumerate(
                    zip(
                        original.columns,

                        source.cells,

                        strict=True,
                    ),

                    start=len(SOURCE_METADATA_HEADERS),
                ):

                    expected = encode_cell(
                        source_cell(
                            cell,

                            original.reference.role,

                            physical_row,

                            column.excel_column,
                        )
                    )

                    require(
                        values_equal(
                            values[offset],

                            expected.value,
                        ),

                        "Reopened original source cell differs.",
                    )

            require(
                Counter(rows_seen)
                == Counter(original.excel_rows),

                "Reopened original physical row coverage differs.",
            )

            require(
                tuple(rows_seen) == original.excel_rows,

                "Reopened original source row order differs.",
            )

    finally:

        workbook.close()

        stream.close()


# ==========================================================
# 28. REPORT FILENAME
# ==========================================================

def make_report_filename(result):

    if result.config.is_sheet_comparison:

        return "ERP_Sheet_Comparison_Verified.xlsx"

    identity = result.config.selected_identity

    label = "_".join(
        str(component[1])

        for component in identity
    )

    label = re.sub(
        r"[^A-Za-z0-9_-]+",

        "_",

        label,
    ).strip("_")

    label = label[:60] or "Selected"

    return (
        f"ERP_Voucher_{label}_Verified.xlsx"
    )


# ==========================================================
# 29. PUBLIC REQUEST VALIDATION
# ==========================================================

def normalize_options(options):

    if options is None:

        return ComparisonReportOptions()

    if not isinstance(
        options,

        ComparisonReportOptions,
    ):

        raise ComparisonReportError(
            "Invalid comparison report options."
        )

    return options


def authorize_report_request(
    execution,

    provenance,

    certified_result,
):

    if not isinstance(
        execution,

        ComparisonExecution,
    ):

        raise ComparisonReportError(
            "Complete comparison execution is required."
        )

    if not isinstance(
        provenance,

        ComparisonProvenance,
    ):

        raise ComparisonReportError(
            "Original workbook provenance is required."
        )

    if not isinstance(
        certified_result,

        ComparisonResult,
    ):

        raise ComparisonReportError(
            "Certified comparison result is required."
        )

    # Mandatory fresh authorization. No Boolean bypass,
    # optional bypass flag or report-only shortcut.

    authorized = authorize_verified_export(
        execution,

        provenance,

        certified_result,
    )

    require(
        authorized.integrity_verified

        and authorized.can_export_report,

        "Independent export authorization was unsuccessful.",
    )

    return authorized


# ==========================================================
# 30. PUBLIC REPORT GENERATION
# ==========================================================

def generate_comparison_report(
    execution: ComparisonExecution,

    provenance: ComparisonProvenance,

    certified_result: ComparisonResult,

    options: ComparisonReportOptions | None = None,
) -> ComparisonReportArtifact:
    """
    Generate verified Excel bytes.

    Does not save the generated workbook to a permanent
    file and does not retain a migration history.
    """

    options = normalize_options(options)

    authorized = authorize_report_request(
        execution,

        provenance,

        certified_result,
    )

    plans = build_report_plan(
        execution,

        authorized,

        options,
    )

    content = write_workbook(
        plans,

        options,
    )

    verified_cells = verify_reopened_workbook(
        content,

        plans,

        options,
    )

    verify_original_data_sheets(
        content,

        execution,

        authorized,
    )

    return ComparisonReportArtifact(
        content=content,

        filename=make_report_filename(
            authorized
        ),

        mime_type=REPORT_MIME_TYPE,

        comparison_mode=authorized.config.mode.value,

        comparison_status=authorized.status.value,

        worksheet_names=tuple(
            plan.name

            for plan in plans
        ),

        worksheet_row_counts=tuple(
            (
                plan.name,

                plan.row_count,
            )

            for plan in plans
        ),

        old_original_record_count=(
            execution.workbooks.old_record_count
        ),

        new_original_record_count=(
            execution.workbooks.new_record_count
        ),

        represented_cell_count=(
            len(plans[-1].rows)
        ),

        verified_cell_count=verified_cells,

        fingerprint=sha256(content).hexdigest(),

        reopen_verified=True,
    )


# ==========================================================
# 31. PUBLIC INDEPENDENT REPORT REOPEN VERIFICATION
# ==========================================================

def verify_comparison_report(
    content: bytes,

    execution: ComparisonExecution,

    provenance: ComparisonProvenance,

    certified_result: ComparisonResult,

    options: ComparisonReportOptions | None = None,
) -> int:
    """
    Reauthorize, reconstruct expected report content,
    reopen supplied bytes and verify every report cell.

    Returns the number of verified report cells.
    Raises an error if verification fails.
    """

    options = normalize_options(options)

    authorized = authorize_report_request(
        execution,

        provenance,

        certified_result,
    )

    plans = build_report_plan(
        execution,

        authorized,

        options,
    )

    verified = verify_reopened_workbook(
        content,

        plans,

        options,
    )

    verify_original_data_sheets(
        content,

        execution,

        authorized,
    )

    return verified


# ==========================================================
# 32. REPORT SUMMARY
# ==========================================================

def get_report_summary(artifact):

    if not isinstance(
        artifact,

        ComparisonReportArtifact,
    ):

        raise ComparisonReportError(
            "Invalid comparison report artifact."
        )

    return {
        "report_version": COMPARISON_REPORT_VERSION,

        "filename": artifact.filename,

        "mime_type": artifact.mime_type,

        "comparison_mode": artifact.comparison_mode,

        "comparison_status": artifact.comparison_status,

        "worksheet_count": len(
            artifact.worksheet_names
        ),

        "old_original_records": (
            artifact.old_original_record_count
        ),

        "new_original_records": (
            artifact.new_original_record_count
        ),

        "represented_cells": artifact.represented_cell_count,

        "verified_cells": artifact.verified_cell_count,

        "size_bytes": artifact.size_bytes,

        "fingerprint": artifact.fingerprint,

        "reopen_verified": artifact.reopen_verified,
    }


# ==========================================================
# 33. PUBLIC INTERFACE
# ==========================================================

__all__ = [
    "COMPARISON_REPORT_VERSION",

    "REPORT_MIME_TYPE",

    "SHEET_REPORT_NAMES",

    "VOUCHER_REPORT_NAMES",

    "ComparisonReportError",

    "ReportLimitError",

    "ReportVerificationError",

    "ComparisonReportOptions",

    "ComparisonReportArtifact",

    "generate_comparison_report",

    "verify_comparison_report",

    "get_report_summary",
]
