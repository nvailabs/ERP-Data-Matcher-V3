
"""
ERP Data Migration Assistant - General Migration Integrity Validator.

Responsibilities:
    - Independently verify migrated records.
    - Reconstruct authorized column relationships.
    - Verify source and destination row positions.
    - Compare every mapped cell against its source value.
    - Preserve blank cells, data types and identifiers.
    - Detect unauthorized data modifications.
    - Validate Excel serialization safety.
    - Prevent export when critical integrity checks fail.

This module does not:
    - Generate Excel workbooks.
    - Modify original source data.
    - Correct invalid migration results automatically.
    - Store migration data permanently.
    - Modify existing Target Migration components.

Final serialized workbook verification must also be
performed by the future General Migration exporter.
"""

from __future__ import annotations

import math

from dataclasses import replace
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    EXCEL_MAX_TEXT_LENGTH,
    CellData,
    CellKind,
    GeneralMigrationConfig,
    GeneralMigrationError,
    GeneralMigrationResult,
    IntegrityCheck,
    IntegrityReport,
    MappingData,
    SourceData,
    TemplateData,
    ValidationFinding,
    ValidationSeverity,
)

from core.general_migration.column_mapper import (
    build_column_mapping_plan,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

VALIDATOR_VERSION = "1.0.0"

MAX_MIGRATION_RECORDS = 250_000

MAX_MIGRATION_CELLS = 5_000_000

MAX_EXCEL_SIGNIFICANT_DIGITS = 15

MAX_DETAILED_FINDINGS_PER_CHECK = 20

MIN_EXCEL_NUMBER = Decimal("2.2251e-308")

MAX_EXCEL_NUMBER = Decimal("1.7976931348623157e308")


REQUIRED_INTEGRITY_CHECKS = (
    "WORKBOOK_REFERENCES",
    "MAPPING_AUTHORIZATION",
    "TEMPLATE_STRUCTURE",
    "TEMPLATE_DATA_PROTECTION",
    "OUTPUT_SIZE",
    "RECORD_COUNT",
    "SOURCE_ROW_SEQUENCE",
    "DESTINATION_ROW_SEQUENCE",
    "RECORD_WIDTH",
    "MAPPED_CELL_VALUES",
    "UNMAPPED_CELL_VALUES",
    "BLANK_CELL_POSITIONS",
    "CELL_DATA_TYPES",
    "CELL_NUMBER_FORMATS",
    "EXCEL_VALUE_SAFETY",
)


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class MigrationIntegrityError(GeneralMigrationError):
    """Raised when migration integrity cannot be verified."""


# ==========================================================
# 3. VALIDATION CHECK COLLECTOR
# ==========================================================

class ValidationCollector:
    """
    Collect integrity results without generating
    excessively large validation report cells.

    Every failure is counted.

    Detailed findings are limited per check to
    control memory and report size.
    """

    def __init__(self) -> None:

        self.checks = []

        self.findings = []

    def add_check(
        self,
        code: str,
        description: str,
        failure_count: int = 0,
        details: str = "",
    ) -> None:

        passed = failure_count == 0

        if passed:

            message = details or "Verification passed."

        else:

            message = (
                f"{failure_count} integrity failure(s)."
            )

            if details:

                message += f" {details}"

        self.checks.append(
            IntegrityCheck(
                code=code,
                description=description,
                passed=passed,
                critical=True,
                details=message,
            )
        )

        if not passed:

            self.findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.ERROR,
                    code=code,
                    message=message,
                    recommendation=(
                        "Correct the underlying issue "
                        "and process the migration again."
                    ),
                )
            )

    def build_report(self) -> IntegrityReport:

        return IntegrityReport(
            checks=tuple(self.checks),
            findings=tuple(self.findings),
            verification_completed=True,
        )


# ==========================================================
# 4. DETAILED FAILURE TRACKER
# ==========================================================

class FailureTracker:

    def __init__(
        self,
        code: str,
    ) -> None:

        self.code = code

        self.count = 0

        self.findings = []

    def record(
        self,
        message: str,
        source_excel_row: int | None = None,
        source_excel_column: int | None = None,
        destination_excel_row: int | None = None,
        destination_excel_column: int | None = None,
    ) -> None:

        self.count += 1

        if len(self.findings) >= (
            MAX_DETAILED_FINDINGS_PER_CHECK
        ):

            return

        self.findings.append(
            ValidationFinding(
                severity=ValidationSeverity.ERROR,
                code=self.code + "_DETAIL",
                message=message,
                source_excel_row=source_excel_row,
                source_excel_column=source_excel_column,
                destination_excel_row=destination_excel_row,
                destination_excel_column=destination_excel_column,
            )
        )

    def publish(
        self,
        collector: ValidationCollector,
        description: str,
    ) -> None:

        omitted = self.count - len(self.findings)

        details = ""

        if omitted > 0:

            details = (
                f"{omitted} additional failure(s) counted "
                "but not individually displayed."
            )

        collector.add_check(
            code=self.code,
            description=description,
            failure_count=self.count,
            details=details,
        )

        collector.findings.extend(
            self.findings
        )


# ==========================================================
# 5. INPUT MODEL VALIDATION
# ==========================================================

def validate_integrity_inputs(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
) -> None:

    expected_inputs = (
        (source, SourceData),
        (template, TemplateData),
        (mapping, MappingData),
        (config, GeneralMigrationConfig),
        (result, GeneralMigrationResult),
    )

    for value, expected_type in expected_inputs:

        if not isinstance(value, expected_type):

            raise MigrationIntegrityError(
                "Invalid General Migration validation input."
            )


# ==========================================================
# 6. STRICT VALUE COMPARISON
# ==========================================================

def strict_values_equal(
    expected,
    actual,
) -> bool:
    """
    Compare values without implicit type conversion.

    Examples:
        "001001" != 1001
        "100" != 100
        False != 0
        True != 1
        None != ""
        100 != 100.0
    """

    if type(expected) is not type(actual):

        return False

    if isinstance(expected, float):

        if not (
            math.isfinite(expected)
            and math.isfinite(actual)
        ):

            return False

        if expected == 0 and actual == 0:

            return (
                math.copysign(1, expected)
                == math.copysign(1, actual)
            )

    if isinstance(expected, Decimal):

        if not (
            expected.is_finite()
            and actual.is_finite()
        ):

            return False

        return (
            expected.as_tuple()
            == actual.as_tuple()
        )

    if isinstance(expected, datetime):

        return (
            expected == actual
            and expected.tzinfo == actual.tzinfo
            and expected.fold == actual.fold
        )

    if isinstance(expected, time):

        return (
            expected == actual
            and expected.tzinfo == actual.tzinfo
            and expected.fold == actual.fold
        )

    return expected == actual


# ==========================================================
# 7. STRICT CELL COMPARISON
# ==========================================================

def strict_cells_equal(
    expected: CellData,
    actual: CellData,
) -> bool:

    return (
        expected.kind == actual.kind
        and expected.number_format == actual.number_format
        and strict_values_equal(
            expected.value,
            actual.value,
        )
    )


# ==========================================================
# 8. EXCEL TEXT VALIDATION
# ==========================================================

def get_excel_text_error(
    value: str,
) -> str | None:
    """
    Return a safety issue without exposing the value.
    """

    if value == "":

        return (
            "An explicit empty string cannot be "
            "reliably distinguished from a blank "
            "cell after an Excel round trip."
        )

    try:

        utf16_length = (
            len(value.encode("utf-16-le")) // 2
        )

    except UnicodeEncodeError:

        return "Text contains invalid Unicode."

    if (
        len(value) > EXCEL_MAX_TEXT_LENGTH
        or utf16_length > EXCEL_MAX_TEXT_LENGTH
    ):

        return "Text exceeds Excel's cell length limit."

    if ILLEGAL_CHARACTERS_RE.search(value):

        return "Text contains unsupported Excel characters."

    if "\ufffe" in value or "\uffff" in value:

        return "Text contains unsupported XML characters."

    return None


# ==========================================================
# 9. EXCEL NUMBER VALIDATION
# ==========================================================

def get_excel_number_error(
    value: int | float | Decimal,
) -> str | None:
    """
    Apply a conservative Excel numeric safety policy.

    Identifiers exceeding Excel's numeric precision
    should be supplied as text in the original workbook.
    """

    try:

        decimal_value = Decimal(str(value))

    except (
        InvalidOperation,
        ValueError,
        OverflowError,
    ):

        return "Invalid numeric value."

    if not decimal_value.is_finite():

        return "Numeric value is not finite."

    if decimal_value == 0:

        if decimal_value.is_signed():

            return (
                "Negative zero cannot be reliably "
                "preserved in Excel."
            )

        return None

    if abs(decimal_value) > MAX_EXCEL_NUMBER:

        return "Numeric value exceeds the Excel range."

    if abs(decimal_value) < MIN_EXCEL_NUMBER:

        return "Numeric value is below the safe Excel range."

    # Count significant digits without rounding through
    # Decimal's active arithmetic context.

    digits = list(
        decimal_value.as_tuple().digits
    )

    while digits and digits[-1] == 0:

        digits.pop()

    if len(digits) > MAX_EXCEL_SIGNIFICANT_DIGITS:

        return (
            "Numeric value exceeds the conservative "
            "15-digit Excel precision policy."
        )

    try:

        numeric_value = float(decimal_value)

    except (
        OverflowError,
        ValueError,
    ):

        return "Numeric conversion would overflow."

    if not math.isfinite(numeric_value):

        return "Numeric conversion is not finite."

    if (
        numeric_value == 0
        and decimal_value != 0
    ):

        return "Numeric conversion would underflow."

    if Decimal(str(numeric_value)) != decimal_value:

        return "Numeric conversion could change the value."

    return None


# ==========================================================
# 10. EXCEL DATE AND TIME VALIDATION
# ==========================================================

def get_excel_datetime_error(
    value,
) -> str | None:

    if isinstance(value, datetime):

        if value.tzinfo is not None:

            return "Timezone-aware datetime is unsupported."

        if value.date() < date(1900, 1, 1):

            return "Date is outside the supported date range."

        if value.microsecond % 1000:

            return "Datetime exceeds millisecond precision."

    elif isinstance(value, date):

        if value < date(1900, 1, 1):

            return "Date is outside the supported date range."

    elif isinstance(value, time):

        if value.tzinfo is not None:

            return "Timezone-aware time is unsupported."

        if value.microsecond % 1000:

            return "Time exceeds millisecond precision."

    elif isinstance(value, timedelta):

        if value.microseconds % 1000:

            return "Duration exceeds millisecond precision."

        if value < timedelta(0):

            return (
                "Negative durations require explicit "
                "Excel format compatibility verification."
            )

        if value.days > 2_958_465:

            return "Duration exceeds the supported range."

    return None


# ==========================================================
# 11. COMPLETE EXCEL CELL SAFETY CHECK
# ==========================================================

def get_excel_cell_error(
    cell: CellData,
) -> str | None:

    if cell.kind == CellKind.FORMULA:

        return "Formula cannot be transferred safely."

    if cell.kind == CellKind.ERROR:

        return "Excel error cannot be transferred safely."

    if cell.is_blank:

        if cell.value is not None:

            return "Blank cell contains an unexpected value."

        return None

    value = cell.value

    if isinstance(value, str):

        return get_excel_text_error(value)

    if isinstance(value, bool):

        return None

    if isinstance(
        value,
        (int, float, Decimal),
    ):

        return get_excel_number_error(value)

    if isinstance(
        value,
        (datetime, date, time, timedelta),
    ):

        return get_excel_datetime_error(value)

    return "Unsupported Excel cell value type."


# ==========================================================
# 12. WORKBOOK REFERENCE VERIFICATION
# ==========================================================

def verify_workbook_references(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    comparisons = (
        (
            source.reference,
            result.source_reference,
        ),
        (
            template.reference,
            result.template_reference,
        ),
        (
            mapping.reference,
            result.mapping_reference,
        ),
    )

    failure_count = sum(
        expected != actual
        for expected, actual in comparisons
    )

    collector.add_check(
        code="WORKBOOK_REFERENCES",
        description=(
            "Result references the supplied input models."
        ),
        failure_count=failure_count,
    )


# ==========================================================
# 13. FRESH MAPPING PLAN VERIFICATION
# ==========================================================

def verify_mapping_authorization(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
):

    # Reconstruct mapping relationships from the
    # original input models.

    fresh_plan = build_column_mapping_plan(
        source,
        template,
        mapping,
        config,
    )

    failures = 0

    if not fresh_plan.can_process:

        failures += 1

    if result.mapping_plan != fresh_plan:

        failures += 1

    collector.add_check(
        code="MAPPING_AUTHORIZATION",
        description=(
            "Migration mapping matches a freshly "
            "reconstructed authorized plan."
        ),
        failure_count=failures,
    )

    return fresh_plan


# ==========================================================
# 14. TEMPLATE STRUCTURE VERIFICATION
# ==========================================================

def verify_template_structure(
    template: TemplateData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    actual_columns = tuple(
        relationship.destination_column
        for relationship in result.mapping_plan.columns
    )

    failures = 0

    if actual_columns != template.columns:

        failures += 1

    if result.total_columns != template.column_count:

        failures += 1

    collector.add_check(
        code="TEMPLATE_STRUCTURE",
        description=(
            "Template headers, column positions "
            "and column order are unchanged."
        ),
        failure_count=failures,
    )


# ==========================================================
# 15. TEMPLATE DATA PROTECTION
# ==========================================================

def verify_template_data_protection(
    template: TemplateData,
    config: GeneralMigrationConfig,
    collector: ValidationCollector,
) -> None:

    failures = int(
        template.has_existing_data
    )

    failures += int(
        config.overwrite_existing_template_data
    )

    collector.add_check(
        code="TEMPLATE_DATA_PROTECTION",
        description=(
            "Existing template data is not "
            "authorized for overwrite."
        ),
        failure_count=failures,
    )


# ==========================================================
# 16. OUTPUT SIZE VERIFICATION
# ==========================================================

def verify_output_size(
    source: SourceData,
    template: TemplateData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    physical_width = (
        template.columns[-1].excel_column
    )

    final_row = (
        template.reference.data_start_row
        + result.total_records
        - 1
    )

    conditions = (
        source.row_count > 0,
        result.total_records > 0,
        source.row_count <= MAX_MIGRATION_RECORDS,
        result.total_records <= MAX_MIGRATION_RECORDS,
        final_row <= EXCEL_MAX_ROWS,
        physical_width <= EXCEL_MAX_COLUMNS,
        (
            result.total_records * physical_width
            <= MAX_MIGRATION_CELLS
        ),
    )

    collector.add_check(
        code="OUTPUT_SIZE",
        description=(
            "Migration remains within configured "
            "Excel and processing limits."
        ),
        failure_count=sum(
            not condition
            for condition in conditions
        ),
    )


# ==========================================================
# 17. RECORD ARRANGEMENT VERIFICATION
# ==========================================================

def verify_record_arrangement(
    source: SourceData,
    template: TemplateData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    collector.add_check(
        code="RECORD_COUNT",
        description=(
            "All original source records are retained."
        ),
        failure_count=abs(
            source.row_count
            - result.total_records
        ),
    )

    sequence_tracker = FailureTracker(
        "SOURCE_ROW_SEQUENCE"
    )

    destination_tracker = FailureTracker(
        "DESTINATION_ROW_SEQUENCE"
    )

    width_tracker = FailureTracker(
        "RECORD_WIDTH"
    )

    for index, actual_record in enumerate(
        result.records
    ):

        expected_row = (
            template.reference.data_start_row
            + index
        )

        if index >= source.row_count:

            sequence_tracker.record(
                "Unexpected additional migrated record.",
                source_excel_row=(
                    actual_record.source_excel_row
                ),
                destination_excel_row=(
                    actual_record.destination_excel_row
                ),
            )

        else:

            original_record = source.records[index]

            if (
                actual_record.source_excel_row
                != original_record.excel_row
            ):

                sequence_tracker.record(
                    "Source record sequence changed.",
                    source_excel_row=(
                        original_record.excel_row
                    ),
                    destination_excel_row=(
                        actual_record.destination_excel_row
                    ),
                )

        if (
            actual_record.destination_excel_row
            != expected_row
        ):

            destination_tracker.record(
                "Incorrect destination row position.",
                source_excel_row=(
                    actual_record.source_excel_row
                ),
                destination_excel_row=(
                    actual_record.destination_excel_row
                ),
            )

        if (
            actual_record.column_count
            != template.column_count
        ):

            width_tracker.record(
                "Incorrect migrated record width.",
                source_excel_row=(
                    actual_record.source_excel_row
                ),
                destination_excel_row=(
                    actual_record.destination_excel_row
                ),
            )

    sequence_tracker.publish(
        collector,
        "Source row sequence is preserved.",
    )

    destination_tracker.publish(
        collector,
        "Destination row positions are correct.",
    )

    width_tracker.publish(
        collector,
        "Every record has the required template width.",
    )


# ==========================================================
# 18. INDEPENDENT CELL-BY-CELL VERIFICATION
# ==========================================================

def verify_migrated_cells(
    source: SourceData,
    template: TemplateData,
    fresh_plan,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:
    """
    Calculate expected values directly from the
    original source records and fresh mapping plan.

    The migration engine's transfer functions
    are deliberately not called here.
    """

    trackers = {
        code: FailureTracker(code)
        for code in (
            "MAPPED_CELL_VALUES",
            "UNMAPPED_CELL_VALUES",
            "BLANK_CELL_POSITIONS",
            "CELL_DATA_TYPES",
            "CELL_NUMBER_FORMATS",
            "EXCEL_VALUE_SAFETY",
        )
    }

    descriptions = {
        "MAPPED_CELL_VALUES":
            "All mapped cell values match their source.",

        "UNMAPPED_CELL_VALUES":
            "Unresolved template columns remain blank.",

        "BLANK_CELL_POSITIONS":
            "Original blank cell positions are preserved.",

        "CELL_DATA_TYPES":
            "Original cell data types are preserved.",

        "CELL_NUMBER_FORMATS":
            "Mapped source number-format metadata is retained.",

        "EXCEL_VALUE_SAFETY":
            "Output values satisfy Excel safety requirements.",
    }

    source_positions = {
        column.excel_column: index
        for index, column in enumerate(source.columns)
    }

    actual_destination_positions = {
        relationship.destination_column.excel_column: index
        for index, relationship in enumerate(
            result.mapping_plan.columns
        )
    }

    # Build expected source positions independently.

    expected_positions = []

    for relationship in fresh_plan.columns:

        if relationship.is_mapped:

            source_column = relationship.source_column

            source_position = source_positions.get(
                source_column.excel_column
            )

        else:

            source_column = None

            source_position = None

        expected_positions.append(
            (
                relationship.destination_column,
                source_column,
                source_position,
            )
        )

    # Every expected cell is verified, including
    # unmapped columns and entirely blank rows.

    for index, original_record in enumerate(
        source.records
    ):

        expected_destination_row = (
            template.reference.data_start_row
            + index
        )

        if index >= result.total_records:

            # Record-count verification also detects this.
            # Do not silently skip missing output cells.

            for tracker in trackers.values():

                tracker.record(
                    "Expected migrated record is missing.",
                    source_excel_row=original_record.excel_row,
                    destination_excel_row=(
                        expected_destination_row
                        if expected_destination_row <= EXCEL_MAX_ROWS
                        else None
                    ),
                )

            continue

        actual_record = result.records[index]

        for (
            destination_column,
            source_column,
            source_position,
        ) in expected_positions:

            destination_position = (
                actual_destination_positions.get(
                    destination_column.excel_column
                )
            )

            coordinates = {
                "source_excel_row":
                    original_record.excel_row,

                "source_excel_column": (
                    source_column.excel_column
                    if source_column is not None
                    else None
                ),

                "destination_excel_row":
                    actual_record.destination_excel_row,

                "destination_excel_column":
                    destination_column.excel_column,
            }

            if (
                destination_position is None
                or destination_position
                >= actual_record.column_count
            ):

                for tracker in trackers.values():

                    tracker.record(
                        "Expected destination cell is missing.",
                        **coordinates,
                    )

                continue

            actual_cell = actual_record.cells[
                destination_position
            ]

            # Unmapped columns must contain no data.

            if source_position is None:

                if (
                    not actual_cell.is_blank
                    or actual_cell.value is not None
                ):

                    trackers[
                        "UNMAPPED_CELL_VALUES"
                    ].record(
                        "Unmapped column contains data.",
                        **coordinates,
                    )

                    trackers[
                        "BLANK_CELL_POSITIONS"
                    ].record(
                        "Expected blank cell contains data.",
                        **coordinates,
                    )

            else:

                expected_cell = original_record.cells[
                    source_position
                ]

                if not strict_values_equal(
                    expected_cell.value,
                    actual_cell.value,
                ):

                    trackers[
                        "MAPPED_CELL_VALUES"
                    ].record(
                        "Migrated value differs from source.",
                        **coordinates,
                    )

                if (
                    expected_cell.is_blank
                    != actual_cell.is_blank
                ):

                    trackers[
                        "BLANK_CELL_POSITIONS"
                    ].record(
                        "Original blank position changed.",
                        **coordinates,
                    )

                if (
                    type(expected_cell.value)
                    is not type(actual_cell.value)
                    or expected_cell.kind
                    != actual_cell.kind
                ):

                    trackers[
                        "CELL_DATA_TYPES"
                    ].record(
                        "Original cell data type changed.",
                        **coordinates,
                    )

                if (
                    expected_cell.number_format
                    != actual_cell.number_format
                ):

                    trackers[
                        "CELL_NUMBER_FORMATS"
                    ].record(
                        "Source number-format metadata changed.",
                        **coordinates,
                    )

            safety_error = get_excel_cell_error(
                actual_cell
            )

            if safety_error is not None:

                trackers[
                    "EXCEL_VALUE_SAFETY"
                ].record(
                    safety_error,
                    **coordinates,
                )

    # Extra rows or columns are independently blocked
    # by record-count and template-structure checks.

    for code, tracker in trackers.items():

        tracker.publish(
            collector,
            descriptions[code],
        )


# ==========================================================
# 19. REBUILD PROCESSING FINDINGS
# ==========================================================

def rebuild_processing_findings(
    source: SourceData,
    result: GeneralMigrationResult,
) -> tuple[ValidationFinding, ...]:
    """
    Reconstruct processing warnings instead of
    trusting potentially stale result findings.
    """

    findings = []

    blank_source_rows = sum(
        all(
            cell.is_blank
            for cell in record.cells
        )
        for record in source.records
    )

    if blank_source_rows:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,
                code="BLANK_SOURCE_ROWS_RETAINED",
                message=(
                    f"{blank_source_rows} completely "
                    "blank source row(s) were retained."
                ),
                recommendation=(
                    "Review blank rows before importing "
                    "the final file into ERPNext."
                ),
            )
        )

    empty_migrated_records = sum(
        (
            not all(
                cell.is_blank
                for cell in original.cells
            )
            and all(
                cell.is_blank
                for cell in migrated.cells
            )
        )
        for original, migrated in zip(
            source.records,
            result.records,
        )
    )

    if empty_migrated_records:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,
                code="EMPTY_MIGRATED_RECORDS",
                message=(
                    f"{empty_migrated_records} nonblank "
                    "source record(s) produced completely "
                    "blank output rows."
                ),
                recommendation=(
                    "Review source values and column mappings."
                ),
            )
        )

    return tuple(findings)


# ==========================================================
# 20. MAIN INDEPENDENT VALIDATION FUNCTION
# ==========================================================

def validate_general_migration(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
) -> IntegrityReport:
    """
    Independently verify the migrated result.

    Existing integrity approvals are ignored.
    A fresh report is generated every time.
    """

    validate_integrity_inputs(
        source,
        template,
        mapping,
        config,
        result,
    )

    collector = ValidationCollector()

    verify_workbook_references(
        source,
        template,
        mapping,
        result,
        collector,
    )

    fresh_plan = verify_mapping_authorization(
        source,
        template,
        mapping,
        config,
        result,
        collector,
    )

    verify_template_structure(
        template,
        result,
        collector,
    )

    verify_template_data_protection(
        template,
        config,
        collector,
    )

    verify_output_size(
        source,
        template,
        result,
        collector,
    )

    verify_record_arrangement(
        source,
        template,
        result,
        collector,
    )

    verify_migrated_cells(
        source,
        template,
        fresh_plan,
        result,
        collector,
    )

    collector.findings.extend(
        rebuild_processing_findings(
            source,
            result,
        )
    )

    report = collector.build_report()

    actual_check_codes = tuple(
        check.code
        for check in report.checks
    )

    if actual_check_codes != REQUIRED_INTEGRITY_CHECKS:

        raise MigrationIntegrityError(
            "Required integrity checks were not completed."
        )

    return report


# ==========================================================
# 21. ATTACH FRESH INTEGRITY REPORT
# ==========================================================

def verify_general_migration_result(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
) -> GeneralMigrationResult:
    """
    Return a new immutable result with a fresh
    integrity report.

    Never modify the original migration result.
    """

    report = validate_general_migration(
        source,
        template,
        mapping,
        config,
        result,
    )

    # Preserve original non-reconstructed findings,
    # including any unexpected blocking findings.

    reconstructed_codes = {
        "BLANK_SOURCE_ROWS_RETAINED",
        "EMPTY_MIGRATED_RECORDS",
    }

    retained_findings = tuple(
        finding
        for finding in result.findings
        if (
            finding.code not in reconstructed_codes
            or finding.severity == ValidationSeverity.ERROR
        )
    )

    verified_result = replace(
        result,
        integrity_report=report,
        findings=retained_findings,
    )

    return verified_result


# ==========================================================
# 22. EXPORT AUTHORIZATION
# ==========================================================

def authorize_general_migration_export(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
    warnings_acknowledged: bool = False,
) -> GeneralMigrationResult:
    """
    Revalidate immediately before export.

    Never authorize export using only a previously
    attached integrity report.

    The future exporter must also reread the original
    workbook bytes and verify the serialized output.
    """

    if type(warnings_acknowledged) is not bool:

        raise MigrationIntegrityError(
            "Warning acknowledgement must be boolean."
        )

    verified_result = verify_general_migration_result(
        source,
        template,
        mapping,
        config,
        result,
    )

    if not verified_result.can_export:

        raise MigrationIntegrityError(
            "Migration failed critical integrity "
            "verification. Export is blocked."
        )

    if (
        verified_result.warning_count > 0
        and not warnings_acknowledged
    ):

        raise MigrationIntegrityError(
            "Review and acknowledge validation "
            "warnings before export."
        )

    return verified_result


# ==========================================================
# 23. INTEGRITY SUMMARY
# ==========================================================

def get_integrity_summary(
    report: IntegrityReport,
) -> dict[str, object]:

    if not isinstance(report, IntegrityReport):

        raise MigrationIntegrityError(
            "Invalid integrity report."
        )

    errors = sum(
        finding.severity == ValidationSeverity.ERROR
        for finding in report.findings
    )

    warnings = sum(
        finding.severity == ValidationSeverity.WARNING
        for finding in report.findings
    )

    information = sum(
        finding.severity == ValidationSeverity.INFO
        for finding in report.findings
    )

    return {
        "validator_version": VALIDATOR_VERSION,

        "verification_completed":
            report.verification_completed,

        "total_checks":
            report.total_checks,

        "passed_checks":
            report.passed_checks,

        "failed_checks":
            report.failed_checks,

        "error_findings":
            errors,

        "warning_findings":
            warnings,

        "information_findings":
            information,

        "integrity_verified":
            report.integrity_verified,
    }


# ==========================================================
# 24. INTEGRITY CHECK PREVIEW
# ==========================================================

def get_integrity_check_preview(
    report: IntegrityReport,
) -> tuple[dict[str, object], ...]:

    if not isinstance(report, IntegrityReport):

        raise MigrationIntegrityError(
            "Invalid integrity report."
        )

    return tuple(
        {
            "Check Code": check.code,
            "Description": check.description,
            "Status": (
                "Passed"
                if check.passed
                else "Failed"
            ),
            "Critical": check.critical,
            "Details": check.details,
        }
        for check in report.checks
    )


# ==========================================================
# 25. INTEGRITY FINDINGS PREVIEW
# ==========================================================

def get_integrity_findings_preview(
    report: IntegrityReport,
) -> tuple[dict[str, object], ...]:

    if not isinstance(report, IntegrityReport):

        raise MigrationIntegrityError(
            "Invalid integrity report."
        )

    return tuple(
        {
            "Severity": finding.severity.value,
            "Code": finding.code,
            "Message": finding.message,

            "Source Excel Row":
                finding.source_excel_row,

            "Source Excel Column":
                finding.source_excel_column,

            "Destination Excel Row":
                finding.destination_excel_row,

            "Destination Excel Column":
                finding.destination_excel_column,

            "Recommendation":
                finding.recommendation,
        }
        for finding in report.findings
    )
