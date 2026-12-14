
"""
ERP Data Migration Assistant - Data Comparison Models.

Version: 1.0.0

Immutable data models supporting:

    1. Sheet Comparison.
    2. Voucher Comparison.
    3. Original workbook preservation.
    4. Dynamic primary and secondary comparison keys.
    5. Additional line identity columns.
    6. Old-to-new column mapping.
    7. Exact field-level comparison.
    8. Duplicate record preservation.
    9. Missing and additional record detection.
    10. Ambiguous matching relationships.
    11. Voucher-only aggregate totals.
    12. Independent integrity verification.

This module contains data structures only.

No Excel files are opened, modified or saved.
No application session state is created.
No external network access is performed.
"""

from __future__ import annotations

import math

from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from enum import Enum
from typing import TypeAlias

from core.data_comparison import (
    SHEET_COMPARISON,
    VOUCHER_COMPARISON,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

MODEL_VERSION = "1.0.0"

EXCEL_MAX_ROWS = 1_048_576

EXCEL_MAX_COLUMNS = 16_384

DEFAULT_HEADER_ROW = 1

DEFAULT_NUMERIC_TOLERANCE = Decimal("0")


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class DataComparisonError(ValueError):
    """Base exception for Data Comparison."""


class ModelValidationError(DataComparisonError):
    """Raised when a data model is invalid."""


# ==========================================================
# 3. ENUMERATIONS
# ==========================================================

class ComparisonMode(str, Enum):

    SHEET = SHEET_COMPARISON

    VOUCHER = VOUCHER_COMPARISON


class WorkbookRole(str, Enum):

    OLD = "Old"

    NEW = "New"

    MAPPING = "Mapping"


class CellKind(str, Enum):

    VALUE = "Value"

    BLANK = "Blank"

    FORMULA = "Formula"

    ERROR = "Excel Error"


class ValueComparisonType(str, Enum):

    EXACT = "Exact"

    NUMERIC = "Numeric"

    TEXT = "Text"

    DATE_TIME = "Date and Time"

    BOOLEAN = "Boolean"


class AggregationMethod(str, Enum):

    NONE = "None"

    SUM = "Sum"

    CONSISTENT_VALUE = "Consistent Value"

    COUNT = "Count"


class MappingStatus(str, Enum):

    RESOLVED = "Resolved"

    MISSING_OLD_COLUMN = "Missing Old Column"

    MISSING_NEW_COLUMN = "Missing New Column"

    AMBIGUOUS_OLD_COLUMN = "Ambiguous Old Column"

    AMBIGUOUS_NEW_COLUMN = "Ambiguous New Column"

    CONFLICTING = "Conflicting"

    INVALID = "Invalid"


class FieldStatus(str, Enum):

    MATCHED = "Matched"

    WITHIN_TOLERANCE = "Within Tolerance"

    MISMATCHED = "Mismatched"

    NOT_COMPARABLE = "Not Comparable"


class MatchStatus(str, Enum):

    MATCHED = "Matched"

    WITHIN_TOLERANCE = "Within Tolerance"

    MISMATCHED = "Mismatched"

    MISSING_IN_NEW = "Missing in New"

    EXTRA_IN_NEW = "Extra in New"

    AMBIGUOUS = "Ambiguous"

    NOT_COMPARABLE = "Not Comparable"


class MatchMethod(str, Enum):

    EXACT_SIGNATURE = "Exact Record Signature"

    UNIQUE_LINE_ID = "Unique Line ID"

    UNIQUE_ITEM_KEY = "Unique Item Key"

    UNIQUE_REMAINING_RECORD = "Unique Remaining Record"

    NONE = "None"


class ValidationSeverity(str, Enum):

    ERROR = "ERROR"

    WARNING = "WARNING"

    INFO = "INFO"


class ComparisonStatus(str, Enum):

    NOT_STARTED = "Not Started"

    FULLY_MATCHED = "Fully Matched"

    DIFFERENCES_FOUND = "Differences Found"

    REVIEW_REQUIRED = "Review Required"

    BLOCKED = "Blocked"


# ==========================================================
# 4. TYPE ALIASES
# ==========================================================

CellValue: TypeAlias = (
    str
    | int
    | float
    | Decimal
    | bool
    | date
    | datetime
    | time
    | timedelta
    | None
)


# Canonical key components are produced by the future
# value comparator and record grouping modules.
#
# Type tags prevent accidental collisions such as:
#
#   text "00110"
#   text "110"
#   number 110
#   boolean True

IdentityComponent: TypeAlias = tuple[str, str]

RecordIdentity: TypeAlias = tuple[
    IdentityComponent,
    ...,
]


# ==========================================================
# 5. COMMON VALIDATION HELPERS
# ==========================================================

def require_nonempty_text(
    value: str,
    field_name: str,
) -> None:

    if (
        not isinstance(value, str)
        or not value.strip()
    ):

        raise ModelValidationError(
            f"{field_name} must contain text."
        )


def require_boolean(
    value: bool,
    field_name: str,
) -> None:

    if type(value) is not bool:

        raise ModelValidationError(
            f"{field_name} must be boolean."
        )


def require_enum(
    value,
    enum_type,
    field_name: str,
) -> None:

    if not isinstance(value, enum_type):

        raise ModelValidationError(
            f"{field_name} must be a valid "
            f"{enum_type.__name__}."
        )


def require_tuple(
    value,
    field_name: str,
) -> None:

    if not isinstance(value, tuple):

        raise ModelValidationError(
            f"{field_name} must be an immutable tuple."
        )


def require_tuple_items(
    value,
    item_type,
    field_name: str,
) -> None:

    require_tuple(value, field_name)

    if not all(
        isinstance(item, item_type)
        for item in value
    ):

        raise ModelValidationError(
            f"{field_name} contains an invalid item."
        )


def validate_excel_row(
    value: int,
    field_name: str = "Excel row",
) -> None:

    if (
        type(value) is not int
        or not 1 <= value <= EXCEL_MAX_ROWS
    ):

        raise ModelValidationError(
            f"{field_name} is outside Excel row limits."
        )


def validate_excel_column(
    value: int,
    field_name: str = "Excel column",
) -> None:

    if (
        type(value) is not int
        or not 1 <= value <= EXCEL_MAX_COLUMNS
    ):

        raise ModelValidationError(
            f"{field_name} is outside Excel column limits."
        )


def validate_nonnegative_integer(
    value: int,
    field_name: str,
) -> None:

    if type(value) is not int or value < 0:

        raise ModelValidationError(
            f"{field_name} must be a nonnegative integer."
        )


def validate_decimal(
    value: Decimal,
    field_name: str,
    nonnegative: bool = False,
) -> None:

    if not isinstance(value, Decimal):

        raise ModelValidationError(
            f"{field_name} must be Decimal."
        )

    if not value.is_finite():

        raise ModelValidationError(
            f"{field_name} must be finite."
        )

    if nonnegative and value < 0:

        raise ModelValidationError(
            f"{field_name} cannot be negative."
        )


def validate_identity(
    identity: RecordIdentity,
    field_name: str,
    allow_empty: bool = False,
) -> None:

    require_tuple(identity, field_name)

    if not identity and not allow_empty:

        raise ModelValidationError(
            f"{field_name} cannot be empty."
        )

    for component in identity:

        if (
            not isinstance(component, tuple)
            or len(component) != 2
            or not all(
                isinstance(value, str)
                for value in component
            )
            or not component[0]
        ):

            raise ModelValidationError(
                f"{field_name} contains an "
                "invalid identity component."
            )


# ==========================================================
# 6. WORKBOOK REFERENCE
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkbookReference:
    """
    Identifies the original workbook and selected worksheet.

    The fingerprint will bind parsed data to the
    exact uploaded workbook bytes.
    """

    filename: str

    sheet_name: str

    role: WorkbookRole

    header_row: int = DEFAULT_HEADER_ROW

    data_start_row: int = 2

    fingerprint: str = ""

    def __post_init__(self) -> None:

        require_nonempty_text(
            self.filename,
            "Workbook filename",
        )

        require_nonempty_text(
            self.sheet_name,
            "Worksheet name",
        )

        require_enum(
            self.role,
            WorkbookRole,
            "Workbook role",
        )

        validate_excel_row(
            self.header_row,
            "Header row",
        )

        validate_excel_row(
            self.data_start_row,
            "Data start row",
        )

        if self.data_start_row <= self.header_row:

            raise ModelValidationError(
                "Data start row must follow the header row."
            )

        if not isinstance(self.fingerprint, str):

            raise ModelValidationError(
                "Workbook fingerprint must be text."
            )

        if self.fingerprint:

            if (
                len(self.fingerprint) != 64
                or any(
                    character not in "0123456789abcdef"
                    for character in self.fingerprint
                )
            ):

                raise ModelValidationError(
                    "Workbook fingerprint must be "
                    "a lowercase SHA-256 hexadecimal value."
                )


# ==========================================================
# 7. COLUMN DEFINITION
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnDefinition:
    """
    Original worksheet column information.

    Duplicate or blank column names are retained.
    Physical column positions identify columns uniquely.
    """

    name: str

    excel_column: int

    number_format: str = "General"

    def __post_init__(self) -> None:

        if not isinstance(self.name, str):

            raise ModelValidationError(
                "Column name must be text."
            )

        validate_excel_column(
            self.excel_column,
        )

        require_nonempty_text(
            self.number_format,
            "Column number format",
        )

    @property
    def has_header(self) -> bool:

        return bool(self.name.strip())


# ==========================================================
# 8. CELL DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class CellData:
    """
    Preserves original cell values without rounding.

    raw_numeric_text may contain the original
    numeric XML representation when available.

    This allows the future Excel reader to retain
    more information than a parsed floating-point
    value alone.

    formula_cached_value is optional and does not
    automatically authorize formula comparison.
    """

    value: CellValue = None

    kind: CellKind = CellKind.VALUE

    number_format: str = "General"

    raw_numeric_text: str | None = None

    formula_cached_value: CellValue = None

    def __post_init__(self) -> None:

        require_enum(
            self.kind,
            CellKind,
            "Cell kind",
        )

        require_nonempty_text(
            self.number_format,
            "Cell number format",
        )

        allowed_types = (
            str,
            int,
            float,
            Decimal,
            bool,
            date,
            datetime,
            time,
            timedelta,
            type(None),
        )

        if type(self.value) not in allowed_types:

            raise ModelValidationError(
                "Unsupported cell value type."
            )

        if (
            type(self.formula_cached_value)
            not in allowed_types
        ):

            raise ModelValidationError(
                "Unsupported cached formula value type."
            )

        if (
            self.value is None
            and self.kind == CellKind.VALUE
        ):

            object.__setattr__(
                self,
                "kind",
                CellKind.BLANK,
            )

        if (
            self.kind == CellKind.BLANK
            and self.value is not None
        ):

            raise ModelValidationError(
                "Blank cells cannot contain a value."
            )

        if self.kind in (
            CellKind.FORMULA,
            CellKind.ERROR,
        ):

            require_nonempty_text(
                self.value,
                "Formula or Excel error",
            )

        if (
            self.kind != CellKind.FORMULA
            and self.formula_cached_value is not None
        ):

            raise ModelValidationError(
                "Only formula cells may contain "
                "a cached formula value."
            )

        if self.raw_numeric_text is not None:

            require_nonempty_text(
                self.raw_numeric_text,
                "Original numeric representation",
            )

            if (
                not self.is_numeric
                or self.kind != CellKind.VALUE
            ):

                raise ModelValidationError(
                    "Raw numeric text requires "
                    "an ordinary numeric cell."
                )

    @property
    def is_blank(self) -> bool:

        return self.kind == CellKind.BLANK

    @property
    def is_numeric(self) -> bool:

        return (
            self.kind == CellKind.VALUE
            and type(self.value)
            in (int, float, Decimal)
        )

    @property
    def is_finite_numeric(self) -> bool:

        if not self.is_numeric:
            return False

        if isinstance(self.value, float):

            return math.isfinite(self.value)

        if isinstance(self.value, Decimal):

            return self.value.is_finite()

        return True

    @property
    def is_protected(self) -> bool:

        return self.kind in (
            CellKind.FORMULA,
            CellKind.ERROR,
        )


# ==========================================================
# 9. COMPLETE ORIGINAL SOURCE RECORD
# ==========================================================

@dataclass(frozen=True, slots=True)
class SourceRecord:
    """
    One complete original Excel record.

    All original cells are retained, including fields
    that are not included in the mapping workbook.
    """

    excel_row: int

    cells: tuple[CellData, ...]

    def __post_init__(self) -> None:

        validate_excel_row(
            self.excel_row,
        )

        require_tuple_items(
            self.cells,
            CellData,
            "Record cells",
        )

        if not self.cells:

            raise ModelValidationError(
                "A source record requires at least one cell."
            )

        if len(self.cells) > EXCEL_MAX_COLUMNS:

            raise ModelValidationError(
                "Record exceeds Excel column limits."
            )

    @property
    def column_count(self) -> int:

        return len(self.cells)

    @property
    def is_blank(self) -> bool:

        return all(
            cell.is_blank
            for cell in self.cells
        )


# ==========================================================
# 10. PARSED WORKBOOK DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkbookData:
    """
    Complete parsed worksheet data.

    All records and original column positions
    are preserved in their original order.
    """

    reference: WorkbookReference

    columns: tuple[ColumnDefinition, ...]

    records: tuple[SourceRecord, ...]

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):

            raise ModelValidationError(
                "Invalid workbook reference."
            )

        require_tuple_items(
            self.columns,
            ColumnDefinition,
            "Workbook columns",
        )

        require_tuple_items(
            self.records,
            SourceRecord,
            "Workbook records",
        )

        if not self.columns:

            raise ModelValidationError(
                "Workbook requires at least one column."
            )

        positions = tuple(
            column.excel_column
            for column in self.columns
        )

        if (
            len(set(positions)) != len(positions)
            or positions != tuple(sorted(positions))
        ):

            raise ModelValidationError(
                "Workbook column positions must be "
                "unique and ordered."
            )

        previous_row = (
            self.reference.data_start_row - 1
        )

        for record in self.records:

            if record.excel_row <= previous_row:

                raise ModelValidationError(
                    "Workbook row positions must be "
                    "unique and strictly increasing."
                )

            if record.column_count != len(self.columns):

                raise ModelValidationError(
                    "Workbook record width does not "
                    "match the column definitions."
                )

            previous_row = record.excel_row

    @property
    def row_count(self) -> int:

        return len(self.records)

    @property
    def column_count(self) -> int:

        return len(self.columns)

    @property
    def headers(self) -> tuple[str, ...]:

        return tuple(
            column.name
            for column in self.columns
        )

    @property
    def excel_rows(self) -> tuple[int, ...]:

        return tuple(
            record.excel_row
            for record in self.records
        )

    def get_column_index(
        self,
        excel_column: int,
    ) -> int:

        validate_excel_column(excel_column)

        for index, column in enumerate(self.columns):

            if column.excel_column == excel_column:
                return index

        raise ModelValidationError(
            f"Worksheet column {excel_column} "
            "is not available."
        )

    def get_column(
        self,
        excel_column: int,
    ) -> ColumnDefinition:

        return self.columns[
            self.get_column_index(excel_column)
        ]

    def get_cell(
        self,
        record: SourceRecord,
        excel_column: int,
    ) -> CellData:

        if record.column_count != self.column_count:

            raise ModelValidationError(
                "Record width does not match workbook."
            )

        return record.cells[
            self.get_column_index(excel_column)
        ]


# ==========================================================
# 11. OLD-TO-NEW COLUMN MAPPING
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnMapping:
    """
    One relationship from the mapping workbook.

    Optional physical column references allow
    duplicate header names to be resolved explicitly.
    """

    mapping_excel_row: int

    old_column_name: str

    new_column_name: str

    old_excel_column: int | None = None

    new_excel_column: int | None = None

    def __post_init__(self) -> None:

        validate_excel_row(
            self.mapping_excel_row,
        )

        if not isinstance(
            self.old_column_name,
            str,
        ):

            raise ModelValidationError(
                "Old column name must be text."
            )

        if not isinstance(
            self.new_column_name,
            str,
        ):

            raise ModelValidationError(
                "New column name must be text."
            )

        # Empty names are retained for the mapping
        # validator to report, rather than discarded.

        if self.old_excel_column is not None:

            validate_excel_column(
                self.old_excel_column,
            )

        if self.new_excel_column is not None:

            validate_excel_column(
                self.new_excel_column,
            )


@dataclass(frozen=True, slots=True)
class MappingData:

    reference: WorkbookReference

    mappings: tuple[ColumnMapping, ...]

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):

            raise ModelValidationError(
                "Invalid mapping workbook reference."
            )

        if self.reference.role != WorkbookRole.MAPPING:

            raise ModelValidationError(
                "Mapping data requires a Mapping workbook."
            )

        require_tuple_items(
            self.mappings,
            ColumnMapping,
            "Column mappings",
        )

        previous_row = (
            self.reference.data_start_row - 1
        )

        for mapping in self.mappings:

            if mapping.mapping_excel_row <= previous_row:

                raise ModelValidationError(
                    "Mapping row positions must be "
                    "unique and ordered."
                )

            previous_row = mapping.mapping_excel_row

    @property
    def mapping_count(self) -> int:

        return len(self.mappings)


# ==========================================================
# 12. COMPARISON KEY COLUMN PAIR
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnPair:
    """
    Independently selected old and new physical columns.

    Used for:
        - Primary transaction key.
        - Secondary item key.
        - Additional line identifiers.

    Exact comparison is the default.
    Numeric identity comparison must be explicitly selected.
    """

    old_excel_column: int

    new_excel_column: int

    comparison_type: ValueComparisonType = (
        ValueComparisonType.EXACT
    )

    def __post_init__(self) -> None:

        validate_excel_column(
            self.old_excel_column,
            "Old comparison column",
        )

        validate_excel_column(
            self.new_excel_column,
            "New comparison column",
        )

        require_enum(
            self.comparison_type,
            ValueComparisonType,
            "Identity comparison type",
        )


# ==========================================================
# 13. FIELD COMPARISON RULE
# ==========================================================

@dataclass(frozen=True, slots=True)
class FieldComparisonRule:
    """
    Comparison policy for a mapped column pair.

    Aggregation is applicable only in Voucher
    Comparison mode.

    Numeric tolerance defaults to zero.
    """

    column_pair: ColumnPair

    numeric_tolerance: Decimal = (
        DEFAULT_NUMERIC_TOLERANCE
    )

    aggregation_method: AggregationMethod = (
        AggregationMethod.NONE
    )

    def __post_init__(self) -> None:

        if not isinstance(
            self.column_pair,
            ColumnPair,
        ):

            raise ModelValidationError(
                "Invalid field column pair."
            )

        validate_decimal(
            self.numeric_tolerance,
            "Numeric tolerance",
            nonnegative=True,
        )

        require_enum(
            self.aggregation_method,
            AggregationMethod,
            "Aggregation method",
        )

        if (
            self.numeric_tolerance != 0
            and self.column_pair.comparison_type
            != ValueComparisonType.NUMERIC
        ):

            raise ModelValidationError(
                "Numeric tolerance requires "
                "numeric comparison mode."
            )

        if (
            self.aggregation_method
            == AggregationMethod.SUM
            and self.column_pair.comparison_type
            != ValueComparisonType.NUMERIC
        ):

            raise ModelValidationError(
                "Sum aggregation requires "
                "numeric comparison mode."
            )

    @property
    def comparison_type(
        self,
    ) -> ValueComparisonType:

        return self.column_pair.comparison_type


# ==========================================================
# 14. COMPARISON CONFIGURATION
# ==========================================================

@dataclass(frozen=True, slots=True)
class ComparisonConfig:
    """
    Shared configuration for both comparison modes.

    Voucher mode requires a selected canonical
    transaction identity.

    Sheet mode compares all available transactions.
    """

    mode: ComparisonMode

    primary_key: ColumnPair

    item_key: ColumnPair | None = None

    line_identity_columns: tuple[ColumnPair, ...] = ()

    field_rules: tuple[FieldComparisonRule, ...] = ()

    selected_identity: RecordIdentity | None = None

    mapping_old_column: int = 1

    mapping_new_column: int = 2

    inherit_old_parent_id: bool = False

    inherit_new_parent_id: bool = False

    case_sensitive_headers: bool = True

    trim_header_whitespace: bool = False

    def __post_init__(self) -> None:

        require_enum(
            self.mode,
            ComparisonMode,
            "Comparison mode",
        )

        if not isinstance(
            self.primary_key,
            ColumnPair,
        ):

            raise ModelValidationError(
                "Primary comparison key is required."
            )

        if (
            self.item_key is not None
            and not isinstance(
                self.item_key,
                ColumnPair,
            )
        ):

            raise ModelValidationError(
                "Invalid secondary item key."
            )

        require_tuple_items(
            self.line_identity_columns,
            ColumnPair,
            "Additional line identity columns",
        )

        require_tuple_items(
            self.field_rules,
            FieldComparisonRule,
            "Field comparison rules",
        )

        validate_excel_column(
            self.mapping_old_column,
        )

        validate_excel_column(
            self.mapping_new_column,
        )

        if (
            self.mapping_old_column
            == self.mapping_new_column
        ):

            raise ModelValidationError(
                "Mapping reference columns must differ."
            )

        for name in (
            "inherit_old_parent_id",
            "inherit_new_parent_id",
            "case_sensitive_headers",
            "trim_header_whitespace",
        ):

            require_boolean(
                getattr(self, name),
                name,
            )

        if self.mode == ComparisonMode.SHEET:

            if self.selected_identity is not None:

                raise ModelValidationError(
                    "Sheet Comparison cannot have "
                    "a selected voucher identity."
                )

        elif self.mode == ComparisonMode.VOUCHER:

            if self.selected_identity is None:

                raise ModelValidationError(
                    "Voucher Comparison requires "
                    "a selected identity."
                )

            validate_identity(
                self.selected_identity,
                "Selected voucher identity",
            )

            if len(self.selected_identity) != 1:

                raise ModelValidationError(
                    "Selected voucher identity must "
                    "represent one primary key value."
                )

        identities = (
            (self.primary_key,)
            + (
                (self.item_key,)
                if self.item_key is not None
                else ()
            )
            + self.line_identity_columns
        )

        old_positions = tuple(
            pair.old_excel_column
            for pair in identities
        )

        new_positions = tuple(
            pair.new_excel_column
            for pair in identities
        )

        if (
            len(set(old_positions)) != len(old_positions)
            or len(set(new_positions)) != len(new_positions)
        ):

            raise ModelValidationError(
                "Comparison identity columns "
                "cannot be repeated."
            )

        rule_pairs = tuple(
            (
                rule.column_pair.old_excel_column,
                rule.column_pair.new_excel_column,
            )
            for rule in self.field_rules
        )

        if len(set(rule_pairs)) != len(rule_pairs):

            raise ModelValidationError(
                "Duplicate field comparison rules."
            )

    @property
    def is_sheet_comparison(self) -> bool:

        return self.mode == ComparisonMode.SHEET

    @property
    def is_voucher_comparison(self) -> bool:

        return self.mode == ComparisonMode.VOUCHER

    @property
    def aggregation_enabled(self) -> bool:

        return self.is_voucher_comparison


# ==========================================================
# 15. VALIDATION FINDING
# ==========================================================

@dataclass(frozen=True, slots=True)
class ValidationFinding:

    severity: ValidationSeverity

    code: str

    message: str

    old_excel_row: int | None = None

    new_excel_row: int | None = None

    old_excel_column: int | None = None

    new_excel_column: int | None = None

    mapping_excel_row: int | None = None

    recommendation: str = ""

    def __post_init__(self) -> None:

        require_enum(
            self.severity,
            ValidationSeverity,
            "Validation severity",
        )

        require_nonempty_text(
            self.code,
            "Validation code",
        )

        require_nonempty_text(
            self.message,
            "Validation message",
        )

        for value in (
            self.old_excel_row,
            self.new_excel_row,
            self.mapping_excel_row,
        ):

            if value is not None:

                validate_excel_row(value)

        for value in (
            self.old_excel_column,
            self.new_excel_column,
        ):

            if value is not None:

                validate_excel_column(value)

        if not isinstance(
            self.recommendation,
            str,
        ):

            raise ModelValidationError(
                "Recommendation must be text."
            )


# ==========================================================
# 16. RESOLVED COLUMN MAPPING
# ==========================================================

@dataclass(frozen=True, slots=True)
class ResolvedColumnMapping:

    mapping: ColumnMapping

    status: MappingStatus

    old_column: ColumnDefinition | None = None

    new_column: ColumnDefinition | None = None

    rule: FieldComparisonRule | None = None

    details: str = ""

    def __post_init__(self) -> None:

        if not isinstance(
            self.mapping,
            ColumnMapping,
        ):

            raise ModelValidationError(
                "Invalid original column mapping."
            )

        require_enum(
            self.status,
            MappingStatus,
            "Mapping status",
        )

        for column in (
            self.old_column,
            self.new_column,
        ):

            if (
                column is not None
                and not isinstance(
                    column,
                    ColumnDefinition,
                )
            ):

                raise ModelValidationError(
                    "Invalid resolved column definition."
                )

        if self.status == MappingStatus.RESOLVED:

            if (
                self.old_column is None
                or self.new_column is None
                or not isinstance(
                    self.rule,
                    FieldComparisonRule,
                )
            ):

                raise ModelValidationError(
                    "Resolved mappings require both "
                    "columns and a comparison rule."
                )

            if (
                self.rule.column_pair.old_excel_column
                != self.old_column.excel_column
                or
                self.rule.column_pair.new_excel_column
                != self.new_column.excel_column
            ):

                raise ModelValidationError(
                    "Comparison rule does not match "
                    "the resolved columns."
                )

        elif self.rule is not None:

            raise ModelValidationError(
                "Unresolved mappings cannot have "
                "an authorized field comparison rule."
            )

        if not isinstance(self.details, str):

            raise ModelValidationError(
                "Mapping details must be text."
            )

    @property
    def is_resolved(self) -> bool:

        return self.status == MappingStatus.RESOLVED


# ==========================================================
# 17. COLUMN MAPPING PLAN
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnMappingPlan:

    mappings: tuple[ResolvedColumnMapping, ...]

    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self) -> None:

        require_tuple_items(
            self.mappings,
            ResolvedColumnMapping,
            "Resolved column mappings",
        )

        require_tuple_items(
            self.findings,
            ValidationFinding,
            "Mapping findings",
        )

        pairs = tuple(
            (
                mapping.old_column.excel_column,
                mapping.new_column.excel_column,
            )
            for mapping in self.mappings
            if mapping.is_resolved
        )

        if len(set(pairs)) != len(pairs):

            raise ModelValidationError(
                "Resolved mapping plan contains "
                "duplicate column relationships."
            )

    @property
    def total_mappings(self) -> int:

        return len(self.mappings)

    @property
    def resolved_count(self) -> int:

        return sum(
            mapping.is_resolved
            for mapping in self.mappings
        )

    @property
    def unresolved_count(self) -> int:

        return (
            self.total_mappings
            - self.resolved_count
        )

    @property
    def error_count(self) -> int:

        return sum(
            finding.severity
            == ValidationSeverity.ERROR
            for finding in self.findings
        )

    @property
    def can_compare(self) -> bool:

        blocking_statuses = (
            MappingStatus.CONFLICTING,
            MappingStatus.INVALID,
            MappingStatus.AMBIGUOUS_OLD_COLUMN,
            MappingStatus.AMBIGUOUS_NEW_COLUMN,
        )

        return (
            self.resolved_count > 0
            and self.error_count == 0
            and not any(
                mapping.status in blocking_statuses
                for mapping in self.mappings
            )
        )


# ==========================================================
# 18. GROUPED ORIGINAL RECORD
# ==========================================================

@dataclass(frozen=True, slots=True)
class GroupedRecord:
    """
    A logical transaction membership.

    Parent-child inheritance is represented separately
    from the original record and never overwrites
    the original blank transaction ID cell.
    """

    role: WorkbookRole

    record: SourceRecord

    transaction_identity: RecordIdentity | None

    item_identity: RecordIdentity = ()

    line_identity: RecordIdentity = ()

    inherited_parent_row: int | None = None

    def __post_init__(self) -> None:

        require_enum(
            self.role,
            WorkbookRole,
            "Grouped record role",
        )

        if self.role == WorkbookRole.MAPPING:

            raise ModelValidationError(
                "Mapping records cannot be "
                "transaction records."
            )

        if not isinstance(
            self.record,
            SourceRecord,
        ):

            raise ModelValidationError(
                "Invalid original grouped record."
            )

        if self.transaction_identity is not None:

            validate_identity(
                self.transaction_identity,
                "Transaction identity",
            )

            if len(self.transaction_identity) != 1:

                raise ModelValidationError(
                    "Transaction identity must contain "
                    "one primary key component."
                )

        validate_identity(
            self.item_identity,
            "Item identity",
            allow_empty=True,
        )

        validate_identity(
            self.line_identity,
            "Line identity",
            allow_empty=True,
        )

        if self.inherited_parent_row is not None:

            validate_excel_row(
                self.inherited_parent_row,
            )

            if (
                self.inherited_parent_row
                >= self.record.excel_row
                or self.transaction_identity is None
            ):

                raise ModelValidationError(
                    "Invalid inherited parent relationship."
                )

    @property
    def excel_row(self) -> int:

        return self.record.excel_row

    @property
    def is_inherited(self) -> bool:

        return self.inherited_parent_row is not None

    @property
    def has_transaction_identity(self) -> bool:

        return self.transaction_identity is not None


# ==========================================================
# 19. TRANSACTION GROUP
# ==========================================================

@dataclass(frozen=True, slots=True)
class TransactionGroup:
    """
    All original records associated with one
    transaction identity in one workbook.
    """

    role: WorkbookRole

    identity: RecordIdentity

    records: tuple[GroupedRecord, ...]

    def __post_init__(self) -> None:

        require_enum(
            self.role,
            WorkbookRole,
            "Transaction group role",
        )

        if self.role == WorkbookRole.MAPPING:

            raise ModelValidationError(
                "Mapping workbook cannot be grouped."
            )

        validate_identity(
            self.identity,
            "Transaction group identity",
        )

        require_tuple_items(
            self.records,
            GroupedRecord,
            "Grouped records",
        )

        if not self.records:

            raise ModelValidationError(
                "Transaction group requires records."
            )

        previous_row = 0

        for record in self.records:

            if record.role != self.role:

                raise ModelValidationError(
                    "Transaction group contains "
                    "an incorrect workbook role."
                )

            if record.transaction_identity != self.identity:

                raise ModelValidationError(
                    "Record belongs to a different "
                    "transaction identity."
                )

            if record.excel_row <= previous_row:

                raise ModelValidationError(
                    "Grouped row positions must be "
                    "unique and ordered."
                )

            previous_row = record.excel_row

    @property
    def row_count(self) -> int:

        return len(self.records)

    @property
    def excel_rows(self) -> tuple[int, ...]:

        return tuple(
            record.excel_row
            for record in self.records
        )


# ==========================================================
# 20. GROUPING RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class GroupingResult:

    reference: WorkbookReference

    groups: tuple[TransactionGroup, ...]

    unassigned_records: tuple[GroupedRecord, ...] = ()

    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):

            raise ModelValidationError(
                "Invalid grouping workbook reference."
            )

        if self.reference.role == WorkbookRole.MAPPING:

            raise ModelValidationError(
                "Mapping workbook cannot have "
                "a transaction grouping result."
            )

        require_tuple_items(
            self.groups,
            TransactionGroup,
            "Transaction groups",
        )

        require_tuple_items(
            self.unassigned_records,
            GroupedRecord,
            "Unassigned records",
        )

        require_tuple_items(
            self.findings,
            ValidationFinding,
            "Grouping findings",
        )

        identities = tuple(
            group.identity
            for group in self.groups
        )

        if len(set(identities)) != len(identities):

            raise ModelValidationError(
                "Duplicate transaction groups."
            )

        used_rows = set()

        for group in self.groups:

            if group.role != self.reference.role:

                raise ModelValidationError(
                    "Incorrect grouping workbook role."
                )

            for record in group.records:

                if record.excel_row in used_rows:

                    raise ModelValidationError(
                        "Source record assigned "
                        "more than once."
                    )

                used_rows.add(record.excel_row)

        for record in self.unassigned_records:

            if (
                record.role != self.reference.role
                or record.has_transaction_identity
            ):

                raise ModelValidationError(
                    "Invalid unassigned record."
                )

            if record.excel_row in used_rows:

                raise ModelValidationError(
                    "Source record assigned "
                    "more than once."
                )

            used_rows.add(record.excel_row)

    @property
    def total_records(self) -> int:

        return (
            sum(
                group.row_count
                for group in self.groups
            )
            + len(self.unassigned_records)
        )

    @property
    def unique_transactions(self) -> int:

        return len(self.groups)


# ==========================================================
# 21. INDIVIDUAL FIELD COMPARISON
# ==========================================================

@dataclass(frozen=True, slots=True)
class FieldDifference:
    """
    Comparison outcome for one mapped field.

    Both matching and mismatching values are retained.

    numeric_difference follows:
        new value - old value
    """

    old_column: ColumnDefinition

    new_column: ColumnDefinition

    old_cell: CellData

    new_cell: CellData

    status: FieldStatus

    numeric_difference: Decimal | None = None

    details: str = ""

    def __post_init__(self) -> None:

        for column in (
            self.old_column,
            self.new_column,
        ):

            if not isinstance(
                column,
                ColumnDefinition,
            ):

                raise ModelValidationError(
                    "Invalid compared column definition."
                )

        for cell in (
            self.old_cell,
            self.new_cell,
        ):

            if not isinstance(cell, CellData):

                raise ModelValidationError(
                    "Invalid compared cell data."
                )

        require_enum(
            self.status,
            FieldStatus,
            "Field comparison status",
        )

        if self.numeric_difference is not None:

            validate_decimal(
                self.numeric_difference,
                "Numeric difference",
            )

            if (
                self.status == FieldStatus.MATCHED
                and self.numeric_difference != 0
            ):

                raise ModelValidationError(
                    "An exact numeric match "
                    "must have zero difference."
                )

        if not isinstance(self.details, str):

            raise ModelValidationError(
                "Field comparison details must be text."
            )

    @property
    def is_matched(self) -> bool:

        return self.status == FieldStatus.MATCHED

    @property
    def requires_review(self) -> bool:

        return self.status != FieldStatus.MATCHED


# ==========================================================
# 22. INDIVIDUAL RECORD MATCH
# ==========================================================

@dataclass(frozen=True, slots=True)
class RecordMatch:
    """
    One record relationship between old and new data.

    Complete original rows remain available through
    old_record.record and new_record.record.
    """

    status: MatchStatus

    method: MatchMethod

    old_record: GroupedRecord | None = None

    new_record: GroupedRecord | None = None

    fields: tuple[FieldDifference, ...] = ()

    details: str = ""

    def __post_init__(self) -> None:

        require_enum(
            self.status,
            MatchStatus,
            "Record match status",
        )

        require_enum(
            self.method,
            MatchMethod,
            "Record matching method",
        )

        require_tuple_items(
            self.fields,
            FieldDifference,
            "Compared record fields",
        )

        if self.old_record is not None:

            if (
                not isinstance(
                    self.old_record,
                    GroupedRecord,
                )
                or self.old_record.role
                != WorkbookRole.OLD
            ):

                raise ModelValidationError(
                    "Invalid old comparison record."
                )

        if self.new_record is not None:

            if (
                not isinstance(
                    self.new_record,
                    GroupedRecord,
                )
                or self.new_record.role
                != WorkbookRole.NEW
            ):

                raise ModelValidationError(
                    "Invalid new comparison record."
                )

        if (
            self.old_record is None
            and self.new_record is None
        ):

            raise ModelValidationError(
                "A record match requires "
                "at least one original record."
            )

        paired = (
            self.old_record is not None
            and self.new_record is not None
        )

        if paired:

            if (
                self.old_record.transaction_identity
                != self.new_record.transaction_identity
            ):

                raise ModelValidationError(
                    "Cannot pair records from "
                    "different transactions."
                )

            if (
                self.old_record.transaction_identity
                is None
            ):

                raise ModelValidationError(
                    "Cannot pair records without "
                    "a transaction identity."
                )

            if (
                self.old_record.item_identity
                != self.new_record.item_identity
            ):

                raise ModelValidationError(
                    "Cannot pair different item identities."
                )

            if (
                self.old_record.line_identity
                != self.new_record.line_identity
            ):

                raise ModelValidationError(
                    "Cannot pair different line identities."
                )

            if self.status in (
                MatchStatus.MISSING_IN_NEW,
                MatchStatus.EXTRA_IN_NEW,
                MatchStatus.AMBIGUOUS,
            ):

                raise ModelValidationError(
                    "Invalid status for a paired record."
                )

            if self.method == MatchMethod.NONE:

                raise ModelValidationError(
                    "Paired records require "
                    "a matching method."
                )

        else:

            if self.fields:

                raise ModelValidationError(
                    "Unpaired records cannot contain "
                    "paired field comparisons."
                )

            if self.method != MatchMethod.NONE:

                raise ModelValidationError(
                    "Unpaired records cannot have "
                    "a successful matching method."
                )

            if self.status in (
                MatchStatus.MATCHED,
                MatchStatus.WITHIN_TOLERANCE,
                MatchStatus.MISMATCHED,
            ):

                raise ModelValidationError(
                    "Record comparison requires "
                    "both original records."
                )

        if self.status == MatchStatus.MISSING_IN_NEW:

            if (
                self.old_record is None
                or self.new_record is not None
            ):

                raise ModelValidationError(
                    "Missing record must exist "
                    "only in the old file."
                )

        if self.status == MatchStatus.EXTRA_IN_NEW:

            if (
                self.old_record is not None
                or self.new_record is None
            ):

                raise ModelValidationError(
                    "Extra record must exist "
                    "only in the new file."
                )

        field_pairs = tuple(
            (
                item.old_column.excel_column,
                item.new_column.excel_column,
            )
            for item in self.fields
        )

        if len(set(field_pairs)) != len(field_pairs):

            raise ModelValidationError(
                "Duplicate field comparisons."
            )

        if paired:

            statuses = {
                item.status
                for item in self.fields
            }

            if (
                not self.fields
                or FieldStatus.NOT_COMPARABLE in statuses
            ):

                expected_status = (
                    MatchStatus.NOT_COMPARABLE
                )

            elif FieldStatus.MISMATCHED in statuses:

                expected_status = (
                    MatchStatus.MISMATCHED
                )

            elif FieldStatus.WITHIN_TOLERANCE in statuses:

                expected_status = (
                    MatchStatus.WITHIN_TOLERANCE
                )

            else:

                expected_status = MatchStatus.MATCHED

            if self.status != expected_status:

                raise ModelValidationError(
                    "Record status does not match "
                    "its field comparison outcomes."
                )

        if not isinstance(self.details, str):

            raise ModelValidationError(
                "Record match details must be text."
            )

    @property
    def old_excel_row(self) -> int | None:

        return (
            self.old_record.excel_row
            if self.old_record is not None
            else None
        )

    @property
    def new_excel_row(self) -> int | None:

        return (
            self.new_record.excel_row
            if self.new_record is not None
            else None
        )

    @property
    def is_matched(self) -> bool:

        return self.status == MatchStatus.MATCHED

    @property
    def differing_fields(
        self,
    ) -> tuple[FieldDifference, ...]:

        return tuple(
            item
            for item in self.fields
            if not item.is_matched
        )

    @property
    def difference_count(self) -> int:

        return len(self.differing_fields)

    @property
    def old_original_row(
        self,
    ) -> SourceRecord | None:

        return (
            self.old_record.record
            if self.old_record is not None
            else None
        )

    @property
    def new_original_row(
        self,
    ) -> SourceRecord | None:

        return (
            self.new_record.record
            if self.new_record is not None
            else None
        )


# ==========================================================
# 23. VOUCHER AGGREGATE RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class AggregateResult:
    """
    Configured aggregate comparison.

    Numeric totals and differences use Decimal.
    None indicates unavailable or invalid totals,
    rather than an automatically substituted zero.
    """

    old_column: ColumnDefinition

    new_column: ColumnDefinition

    method: AggregationMethod

    old_value: CellValue

    new_value: CellValue

    status: FieldStatus

    difference: Decimal | None = None

    old_contributing_records: int = 0

    new_contributing_records: int = 0

    details: str = ""

    def __post_init__(self) -> None:

        for column in (
            self.old_column,
            self.new_column,
        ):

            if not isinstance(
                column,
                ColumnDefinition,
            ):

                raise ModelValidationError(
                    "Invalid aggregate column."
                )

        require_enum(
            self.method,
            AggregationMethod,
            "Aggregate method",
        )

        if self.method == AggregationMethod.NONE:

            raise ModelValidationError(
                "Aggregate result requires "
                "an aggregation method."
            )

        require_enum(
            self.status,
            FieldStatus,
            "Aggregate comparison status",
        )

        validate_nonnegative_integer(
            self.old_contributing_records,
            "Old contributing record count",
        )

        validate_nonnegative_integer(
            self.new_contributing_records,
            "New contributing record count",
        )

        if self.method in (
            AggregationMethod.SUM,
            AggregationMethod.COUNT,
        ):

            for value in (
                self.old_value,
                self.new_value,
            ):

                if value is not None:

                    validate_decimal(
                        value,
                        "Numeric aggregate value",
                    )

        else:

            # Validate supported immutable value types.

            CellData(self.old_value)

            CellData(self.new_value)

        if self.difference is not None:

            validate_decimal(
                self.difference,
                "Aggregate difference",
            )

            if (
                self.old_value is None
                or self.new_value is None
            ):

                raise ModelValidationError(
                    "Missing aggregate values cannot "
                    "produce a numeric difference."
                )

            if (
                self.status == FieldStatus.MATCHED
                and self.difference != 0
            ):

                raise ModelValidationError(
                    "Matched aggregate must "
                    "have zero difference."
                )

        if not isinstance(self.details, str):

            raise ModelValidationError(
                "Aggregate details must be text."
            )

    @property
    def is_matched(self) -> bool:

        return self.status == FieldStatus.MATCHED


# ==========================================================
# 24. TRANSACTION COMPARISON RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class TransactionComparison:
    """
    Complete comparison of one transaction identity.

    Sheet Comparison uses record_matches only.
    Voucher Comparison may also contain aggregates.
    """

    identity: RecordIdentity

    record_matches: tuple[RecordMatch, ...]

    aggregates: tuple[AggregateResult, ...] = ()

    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self) -> None:

        validate_identity(
            self.identity,
            "Compared transaction identity",
        )

        require_tuple_items(
            self.record_matches,
            RecordMatch,
            "Transaction record matches",
        )

        require_tuple_items(
            self.aggregates,
            AggregateResult,
            "Transaction aggregates",
        )

        require_tuple_items(
            self.findings,
            ValidationFinding,
            "Transaction findings",
        )

        if not self.record_matches:

            raise ModelValidationError(
                "Transaction comparison requires records."
            )

        old_rows = set()

        new_rows = set()

        for match in self.record_matches:

            for record, used_rows in (
                (match.old_record, old_rows),
                (match.new_record, new_rows),
            ):

                if record is None:
                    continue

                if (
                    record.transaction_identity
                    != self.identity
                ):

                    raise ModelValidationError(
                        "Compared record belongs to "
                        "a different transaction."
                    )

                if record.excel_row in used_rows:

                    raise ModelValidationError(
                        "Record cannot be matched "
                        "more than once."
                    )

                used_rows.add(record.excel_row)

        aggregate_pairs = tuple(
            (
                result.old_column.excel_column,
                result.new_column.excel_column,
            )
            for result in self.aggregates
        )

        if (
            len(set(aggregate_pairs))
            != len(aggregate_pairs)
        ):

            raise ModelValidationError(
                "Duplicate aggregate results."
            )

    @property
    def old_record_count(self) -> int:

        return sum(
            match.old_record is not None
            for match in self.record_matches
        )

    @property
    def new_record_count(self) -> int:

        return sum(
            match.new_record is not None
            for match in self.record_matches
        )

    def count_by_status(
        self,
        status: MatchStatus,
    ) -> int:

        return sum(
            match.status == status
            for match in self.record_matches
        )

    @property
    def matched_count(self) -> int:

        return self.count_by_status(
            MatchStatus.MATCHED
        )

    @property
    def mismatched_count(self) -> int:

        return self.count_by_status(
            MatchStatus.MISMATCHED
        )

    @property
    def missing_count(self) -> int:

        return self.count_by_status(
            MatchStatus.MISSING_IN_NEW
        )

    @property
    def extra_count(self) -> int:

        return self.count_by_status(
            MatchStatus.EXTRA_IN_NEW
        )

    @property
    def ambiguous_count(self) -> int:

        return self.count_by_status(
            MatchStatus.AMBIGUOUS
        )

    @property
    def status(self) -> MatchStatus:

        if self.old_record_count == 0:

            return MatchStatus.EXTRA_IN_NEW

        if self.new_record_count == 0:

            return MatchStatus.MISSING_IN_NEW

        if any(
            finding.severity == ValidationSeverity.ERROR
            for finding in self.findings
        ):

            return MatchStatus.NOT_COMPARABLE

        record_statuses = {
            match.status
            for match in self.record_matches
        }

        aggregate_statuses = {
            aggregate.status
            for aggregate in self.aggregates
        }

        if MatchStatus.AMBIGUOUS in record_statuses:

            return MatchStatus.AMBIGUOUS

        if (
            MatchStatus.NOT_COMPARABLE
            in record_statuses
            or FieldStatus.NOT_COMPARABLE
            in aggregate_statuses
        ):

            return MatchStatus.NOT_COMPARABLE

        if (
            record_statuses.intersection({
                MatchStatus.MISMATCHED,
                MatchStatus.MISSING_IN_NEW,
                MatchStatus.EXTRA_IN_NEW,
            })
            or FieldStatus.MISMATCHED
            in aggregate_statuses
        ):

            return MatchStatus.MISMATCHED

        if (
            MatchStatus.WITHIN_TOLERANCE
            in record_statuses
            or FieldStatus.WITHIN_TOLERANCE
            in aggregate_statuses
        ):

            return MatchStatus.WITHIN_TOLERANCE

        return MatchStatus.MATCHED

    @property
    def is_fully_matched(self) -> bool:

        return self.status == MatchStatus.MATCHED


# ==========================================================
# 25. INDEPENDENT INTEGRITY CHECK
# ==========================================================

@dataclass(frozen=True, slots=True)
class IntegrityCheck:

    code: str

    description: str

    passed: bool

    critical: bool = True

    details: str = ""

    def __post_init__(self) -> None:

        require_nonempty_text(
            self.code,
            "Integrity check code",
        )

        require_nonempty_text(
            self.description,
            "Integrity check description",
        )

        require_boolean(
            self.passed,
            "Integrity check status",
        )

        require_boolean(
            self.critical,
            "Critical check indicator",
        )

        if not isinstance(self.details, str):

            raise ModelValidationError(
                "Integrity check details must be text."
            )


# ==========================================================
# 26. INTEGRITY REPORT
# ==========================================================

@dataclass(frozen=True, slots=True)
class IntegrityReport:

    checks: tuple[IntegrityCheck, ...] = ()

    findings: tuple[ValidationFinding, ...] = ()

    verification_completed: bool = False

    def __post_init__(self) -> None:

        require_tuple_items(
            self.checks,
            IntegrityCheck,
            "Integrity checks",
        )

        require_tuple_items(
            self.findings,
            ValidationFinding,
            "Integrity findings",
        )

        require_boolean(
            self.verification_completed,
            "Verification completion indicator",
        )

        codes = tuple(
            check.code
            for check in self.checks
        )

        if len(set(codes)) != len(codes):

            raise ModelValidationError(
                "Integrity check codes must be unique."
            )

        if (
            self.verification_completed
            and not self.checks
        ):

            raise ModelValidationError(
                "Completed verification "
                "requires integrity checks."
            )

    @property
    def total_checks(self) -> int:

        return len(self.checks)

    @property
    def passed_checks(self) -> int:

        return sum(
            check.passed
            for check in self.checks
        )

    @property
    def failed_checks(self) -> int:

        return (
            self.total_checks
            - self.passed_checks
        )

    @property
    def integrity_verified(self) -> bool:

        critical_checks = tuple(
            check
            for check in self.checks
            if check.critical
        )

        return (
            self.verification_completed
            and bool(critical_checks)
            and all(
                check.passed
                for check in critical_checks
            )
            and not any(
                finding.severity
                == ValidationSeverity.ERROR
                for finding in self.findings
            )
        )


# ==========================================================
# 27. COMPLETE COMPARISON RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class ComparisonResult:
    """
    Complete result for Sheet or Voucher Comparison.

    The result retains workbook references,
    mapping configuration, compared records,
    unassigned records and integrity verification.
    """

    old_reference: WorkbookReference

    new_reference: WorkbookReference

    mapping_reference: WorkbookReference

    config: ComparisonConfig

    mapping_plan: ColumnMappingPlan

    transactions: tuple[TransactionComparison, ...]

    old_unassigned_records: tuple[GroupedRecord, ...] = ()

    new_unassigned_records: tuple[GroupedRecord, ...] = ()

    findings: tuple[ValidationFinding, ...] = ()

    integrity_report: IntegrityReport = field(
        default_factory=IntegrityReport
    )

    def __post_init__(self) -> None:

        references = (
            (
                self.old_reference,
                WorkbookRole.OLD,
            ),
            (
                self.new_reference,
                WorkbookRole.NEW,
            ),
            (
                self.mapping_reference,
                WorkbookRole.MAPPING,
            ),
        )

        for reference, role in references:

            if (
                not isinstance(
                    reference,
                    WorkbookReference,
                )
                or reference.role != role
            ):

                raise ModelValidationError(
                    "Invalid comparison workbook role."
                )

        if not isinstance(
            self.config,
            ComparisonConfig,
        ):

            raise ModelValidationError(
                "Invalid comparison configuration."
            )

        if not isinstance(
            self.mapping_plan,
            ColumnMappingPlan,
        ):

            raise ModelValidationError(
                "Invalid comparison mapping plan."
            )

        require_tuple_items(
            self.transactions,
            TransactionComparison,
            "Compared transactions",
        )

        require_tuple_items(
            self.old_unassigned_records,
            GroupedRecord,
            "Old unassigned records",
        )

        require_tuple_items(
            self.new_unassigned_records,
            GroupedRecord,
            "New unassigned records",
        )

        require_tuple_items(
            self.findings,
            ValidationFinding,
            "Comparison findings",
        )

        if not isinstance(
            self.integrity_report,
            IntegrityReport,
        ):

            raise ModelValidationError(
                "Invalid comparison integrity report."
            )

        identities = tuple(
            transaction.identity
            for transaction in self.transactions
        )

        if len(set(identities)) != len(identities):

            raise ModelValidationError(
                "Duplicate transaction comparison results."
            )

        if self.config.is_sheet_comparison:

            if any(
                transaction.aggregates
                for transaction in self.transactions
            ):

                raise ModelValidationError(
                    "Sheet Comparison cannot contain "
                    "aggregate calculation results."
                )

        elif self.config.is_voucher_comparison:

            if any(
                identity != self.config.selected_identity
                for identity in identities
            ):

                raise ModelValidationError(
                    "Voucher Comparison contains "
                    "an unrelated transaction."
                )

        authorized_field_pairs = {
            (
                mapping.old_column.excel_column,
                mapping.new_column.excel_column,
            )

            for mapping in self.mapping_plan.mappings

            if mapping.is_resolved
        }

        aggregate_rules = {
            (
                mapping.old_column.excel_column,
                mapping.new_column.excel_column,
            ): mapping.rule.aggregation_method

            for mapping in self.mapping_plan.mappings

            if mapping.is_resolved

            and mapping.rule.aggregation_method
            != AggregationMethod.NONE
        }

        old_used_rows = set()

        new_used_rows = set()

        for transaction in self.transactions:

            for match in transaction.record_matches:

                if (
                    match.old_record is not None
                    and match.new_record is not None
                ):

                    actual_pairs = {
                        (
                            item.old_column.excel_column,
                            item.new_column.excel_column,
                        )
                        for item in match.fields
                    }

                    if actual_pairs != authorized_field_pairs:

                        raise ModelValidationError(
                            "Paired record does not contain "
                            "every authorized mapped field."
                        )

                for record, used_rows in (
                    (
                        match.old_record,
                        old_used_rows,
                    ),
                    (
                        match.new_record,
                        new_used_rows,
                    ),
                ):

                    if record is None:
                        continue

                    if record.excel_row in used_rows:

                        raise ModelValidationError(
                            "Original record appears "
                            "in multiple comparisons."
                        )

                    used_rows.add(record.excel_row)

            if self.config.is_voucher_comparison:

                actual_aggregates = {
                    (
                        aggregate.old_column.excel_column,
                        aggregate.new_column.excel_column,
                    ): aggregate.method

                    for aggregate in transaction.aggregates
                }

                if actual_aggregates != aggregate_rules:

                    raise ModelValidationError(
                        "Voucher aggregates do not match "
                        "the authorized aggregation rules."
                    )

        for records, role, used_rows in (
            (
                self.old_unassigned_records,
                WorkbookRole.OLD,
                old_used_rows,
            ),
            (
                self.new_unassigned_records,
                WorkbookRole.NEW,
                new_used_rows,
            ),
        ):

            for record in records:

                if (
                    record.role != role
                    or record.has_transaction_identity
                ):

                    raise ModelValidationError(
                        "Invalid unassigned comparison record."
                    )

                if record.excel_row in used_rows:

                    raise ModelValidationError(
                        "Unassigned record already appears "
                        "in a comparison result."
                    )

                used_rows.add(record.excel_row)

    @property
    def mode(self) -> ComparisonMode:

        return self.config.mode

    @property
    def total_transactions(self) -> int:

        return len(self.transactions)

    @property
    def old_compared_records(self) -> int:

        return sum(
            transaction.old_record_count
            for transaction in self.transactions
        )

    @property
    def new_compared_records(self) -> int:

        return sum(
            transaction.new_record_count
            for transaction in self.transactions
        )

    @property
    def old_accounted_records(self) -> int:

        return (
            self.old_compared_records
            + len(self.old_unassigned_records)
        )

    @property
    def new_accounted_records(self) -> int:

        return (
            self.new_compared_records
            + len(self.new_unassigned_records)
        )

    @property
    def matched_transactions(self) -> int:

        return sum(
            transaction.is_fully_matched
            for transaction in self.transactions
        )

    @property
    def record_matches(self) -> tuple[RecordMatch, ...]:

        return tuple(
            match

            for transaction in self.transactions

            for match in transaction.record_matches
        )

    def count_records_by_status(
        self,
        status: MatchStatus,
    ) -> int:

        return sum(
            transaction.count_by_status(status)
            for transaction in self.transactions
        )

    @property
    def matched_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.MATCHED
        )

    @property
    def mismatched_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.MISMATCHED
        )

    @property
    def missing_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.MISSING_IN_NEW
        )

    @property
    def extra_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.EXTRA_IN_NEW
        )

    @property
    def ambiguous_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.AMBIGUOUS
        )

    @property
    def not_comparable_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.NOT_COMPARABLE
        )

    @property
    def within_tolerance_records(self) -> int:

        return self.count_records_by_status(
            MatchStatus.WITHIN_TOLERANCE
        )

    @property
    def total_field_differences(self) -> int:

        return sum(
            match.difference_count

            for transaction in self.transactions

            for match in transaction.record_matches
        )

    @property
    def all_findings(self) -> tuple[ValidationFinding, ...]:

        return (
            self.mapping_plan.findings
            + self.findings
            + tuple(
                finding
                for transaction in self.transactions
                for finding in transaction.findings
            )
            + self.integrity_report.findings
        )

    @property
    def error_count(self) -> int:

        return sum(
            finding.severity == ValidationSeverity.ERROR
            for finding in self.all_findings
        )

    @property
    def warning_count(self) -> int:

        return sum(
            finding.severity == ValidationSeverity.WARNING
            for finding in self.all_findings
        )

    @property
    def integrity_verified(self) -> bool:

        return self.integrity_report.integrity_verified

    @property
    def can_export_report(self) -> bool:
        """
        Discrepancies are allowed in a comparison report.

        A verified report may contain missing, extra,
        mismatched or ambiguous records.

        The integrity validator and report exporter must
        independently confirm the required checks.
        """

        return (
            self.integrity_verified
            and bool(
                self.transactions
                or self.old_unassigned_records
                or self.new_unassigned_records
            )
        )

    @property
    def status(self) -> ComparisonStatus:

        if not self.mapping_plan.can_compare:

            return ComparisonStatus.BLOCKED

        if (
            self.integrity_report.verification_completed
            and not self.integrity_verified
        ):

            return ComparisonStatus.BLOCKED

        if (
            not self.transactions
            and not self.old_unassigned_records
            and not self.new_unassigned_records
        ):

            return ComparisonStatus.NOT_STARTED

        if (
            not self.integrity_verified
            or self.error_count > 0
            or self.mapping_plan.unresolved_count > 0
            or self.old_unassigned_records
            or self.new_unassigned_records
            or self.ambiguous_records > 0
            or self.not_comparable_records > 0
            or any(
                transaction.status in (
                    MatchStatus.AMBIGUOUS,
                    MatchStatus.NOT_COMPARABLE,
                )
                for transaction in self.transactions
            )
        ):

            return ComparisonStatus.REVIEW_REQUIRED

        if any(
            not transaction.is_fully_matched
            for transaction in self.transactions
        ):

            return ComparisonStatus.DIFFERENCES_FOUND

        return ComparisonStatus.FULLY_MATCHED

    @property
    def is_fully_matched(self) -> bool:

        return (
            self.status
            == ComparisonStatus.FULLY_MATCHED
        )

    def summary(self) -> dict[str, object]:

        return {
            "model_version":
                MODEL_VERSION,

            "comparison_mode":
                self.mode.value,

            "comparison_status":
                self.status.value,

            "total_transactions":
                self.total_transactions,

            "matched_transactions":
                self.matched_transactions,

            "old_compared_records":
                self.old_compared_records,

            "new_compared_records":
                self.new_compared_records,

            "old_accounted_records":
                self.old_accounted_records,

            "new_accounted_records":
                self.new_accounted_records,

            "matched_records":
                self.matched_records,

            "mismatched_records":
                self.mismatched_records,

            "missing_records":
                self.missing_records,

            "extra_records":
                self.extra_records,

            "ambiguous_records":
                self.ambiguous_records,

            "not_comparable_records":
                self.not_comparable_records,

            "within_tolerance_records":
                self.within_tolerance_records,

            "old_unassigned_records":
                len(self.old_unassigned_records),

            "new_unassigned_records":
                len(self.new_unassigned_records),

            "total_field_differences":
                self.total_field_differences,

            "resolved_mappings":
                self.mapping_plan.resolved_count,

            "unresolved_mappings":
                self.mapping_plan.unresolved_count,

            "aggregate_calculations_enabled":
                self.config.aggregation_enabled,

            "error_count":
                self.error_count,

            "warning_count":
                self.warning_count,

            "integrity_verified":
                self.integrity_verified,

            "can_export_report":
                self.can_export_report,

            "fully_matched":
                self.is_fully_matched,
        }


# ==========================================================
# 28. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "MODEL_VERSION",
    "EXCEL_MAX_ROWS",
    "EXCEL_MAX_COLUMNS",
    "DEFAULT_HEADER_ROW",
    "DEFAULT_NUMERIC_TOLERANCE",
    "DataComparisonError",
    "ModelValidationError",
    "ComparisonMode",
    "WorkbookRole",
    "CellKind",
    "ValueComparisonType",
    "AggregationMethod",
    "MappingStatus",
    "FieldStatus",
    "MatchStatus",
    "MatchMethod",
    "ValidationSeverity",
    "ComparisonStatus",
    "CellValue",
    "IdentityComponent",
    "RecordIdentity",
    "WorkbookReference",
    "ColumnDefinition",
    "CellData",
    "SourceRecord",
    "WorkbookData",
    "ColumnMapping",
    "MappingData",
    "ColumnPair",
    "FieldComparisonRule",
    "ComparisonConfig",
    "ValidationFinding",
    "ResolvedColumnMapping",
    "ColumnMappingPlan",
    "GroupedRecord",
    "TransactionGroup",
    "GroupingResult",
    "FieldDifference",
    "RecordMatch",
    "AggregateResult",
    "TransactionComparison",
    "IntegrityCheck",
    "IntegrityReport",
    "ComparisonResult",
]
