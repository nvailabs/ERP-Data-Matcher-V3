"""
ERP Matcher - Data Validation Engine.

Provides:
- Pre-migration configuration validation
- Source and mapping data quality checks
- Duplicate and conflicting relationship detection
- Post-migration result verification
- Destination data integrity protection
- Approved Excel cell update verification
- Migration statistics reconciliation
- Configurable ERPNext import-readiness checks

This module does not modify any input worksheet,
migration result or Excel workbook.
"""

from __future__ import annotations

import logging

from collections import Counter, defaultdict
from collections.abc import Mapping
from dataclasses import dataclass, fields
from enum import Enum
from numbers import Integral
from typing import Any

import pandas as pd

from config.settings import (
    METHOD_EXACT,
    METHOD_MAPPING,
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_EXISTING,
)

from core.excel_reader import SheetData

from core.name_matcher import (
    MatchingError,
    build_source_index,
    get_source_index_summary,
    is_missing_value,
    is_protected_cell,
    normalize_value,
    value_signature,
)

from core.mapping_engine import (
    MigrationConfig,
    MigrationResult,
    MigrationRowResult,
    CellUpdate,
    MIGRATION_STATUSES,
    validate_migration_config,
    build_mapping_index,
    get_mapping_index_summary,
    build_destination_duplicate_index,
    generate_migration_summary,
    run_migration,
)


logger = logging.getLogger("erp_matcher.validator")


# ==========================================================
# 1. VALIDATION EXCEPTION
# ==========================================================

class ValidationError(ValueError):
    """Invalid validation configuration or blocked export."""


# ==========================================================
# 2. VALIDATION SEVERITY
# ==========================================================

class ValidationSeverity(str, Enum):

    ERROR = "ERROR"
    WARNING = "WARNING"
    INFO = "INFO"


class ValidationStage(str, Enum):

    PRE_MIGRATION = "Pre-Migration"
    POST_MIGRATION = "Post-Migration"
    IMPORT_READINESS = "Import Readiness"


# ==========================================================
# 3. VALIDATION ISSUE MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class ValidationIssue:
    """Represent an individual or grouped validation finding."""

    code: str
    severity: ValidationSeverity
    stage: ValidationStage
    message: str

    workbook_role: str = ""
    filename: str = ""
    sheet_name: str = ""
    column_name: str = ""

    excel_rows: tuple[int, ...] = ()

    recommendation: str = ""

    @property
    def affected_row_count(self) -> int:

        return len(set(self.excel_rows))


# ==========================================================
# 4. VALIDATION OPTIONS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ValidationOptions:
    """Optional business-specific import requirements."""

    required_destination_columns: tuple[str, ...] = ()

    unique_destination_columns: tuple[str, ...] = ()

    block_unresolved_records: bool = False

    block_duplicate_destination_keys: bool = False


DEFAULT_VALIDATION_OPTIONS = ValidationOptions()


# ==========================================================
# 5. VALIDATION REPORT
# ==========================================================

@dataclass(frozen=True, slots=True)
class ValidationReport:
    """Structured result of one validation stage."""

    stage: ValidationStage

    issues: tuple[ValidationIssue, ...] = ()

    @property
    def errors(self) -> tuple[ValidationIssue, ...]:

        return self.issues_by_severity(
            ValidationSeverity.ERROR
        )

    @property
    def warnings(self) -> tuple[ValidationIssue, ...]:

        return self.issues_by_severity(
            ValidationSeverity.WARNING
        )

    @property
    def information(self) -> tuple[ValidationIssue, ...]:

        return self.issues_by_severity(
            ValidationSeverity.INFO
        )

    @property
    def error_count(self) -> int:

        return len(self.errors)

    @property
    def warning_count(self) -> int:

        return len(self.warnings)

    @property
    def info_count(self) -> int:

        return len(self.information)

    @property
    def is_valid(self) -> bool:

        return self.error_count == 0

    @property
    def can_proceed(self) -> bool:

        return self.is_valid

    @property
    def requires_review(self) -> bool:

        return self.warning_count > 0

    def issues_by_severity(
        self,
        severity: ValidationSeverity,
    ) -> tuple[ValidationIssue, ...]:

        return tuple(
            issue
            for issue in self.issues
            if issue.severity == severity
        )

    def to_dataframe(self) -> pd.DataFrame:
        """Convert validation issues into a report table."""

        columns = [
            "Severity",
            "Stage",
            "Issue Code",
            "Workbook Role",
            "Filename",
            "Worksheet",
            "Column",
            "Excel Rows",
            "Affected Row Count",
            "Message",
            "Recommendation",
        ]

        records = []

        for issue in self.issues:

            records.append({
                "Severity": issue.severity.value,
                "Stage": issue.stage.value,
                "Issue Code": issue.code,
                "Workbook Role": issue.workbook_role,
                "Filename": issue.filename,
                "Worksheet": issue.sheet_name,
                "Column": issue.column_name,
                "Excel Rows": ", ".join(
                    str(row)
                    for row in issue.excel_rows
                ),
                "Affected Row Count": (
                    issue.affected_row_count
                ),
                "Message": issue.message,
                "Recommendation": issue.recommendation,
            })

        return pd.DataFrame(
            records,
            columns=columns,
        )

    def summary(self) -> dict[str, Any]:

        return {
            "stage": self.stage.value,
            "total_issues": len(self.issues),
            "errors": self.error_count,
            "warnings": self.warning_count,
            "information": self.info_count,
            "is_valid": self.is_valid,
            "can_proceed": self.can_proceed,
            "requires_review": self.requires_review,
        }


# ==========================================================
# 6. COMBINED VALIDATION RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class MigrationValidationResult:
    """Combine all required validation stages."""

    pre_migration: ValidationReport

    post_migration: ValidationReport

    import_readiness: ValidationReport

    @property
    def reports(self) -> tuple[ValidationReport, ...]:

        return (
            self.pre_migration,
            self.post_migration,
            self.import_readiness,
        )

    @property
    def issues(self) -> tuple[ValidationIssue, ...]:

        return tuple(
            issue
            for report in self.reports
            for issue in report.issues
        )

    @property
    def error_count(self) -> int:

        return sum(
            report.error_count
            for report in self.reports
        )

    @property
    def warning_count(self) -> int:

        return sum(
            report.warning_count
            for report in self.reports
        )

    @property
    def info_count(self) -> int:

        return sum(
            report.info_count
            for report in self.reports
        )

    @property
    def can_export(self) -> bool:

        return all(
            report.is_valid
            for report in self.reports
        )

    @property
    def requires_review(self) -> bool:

        return self.warning_count > 0

    def authorize_export(
        self,
        warnings_acknowledged: bool = False,
    ) -> None:
        """
        Enforce validation results before export.

        The future exporter must call this function,
        or perform equivalent validation itself.
        """

        if type(warnings_acknowledged) is not bool:

            raise ValidationError(
                "Warning acknowledgement must be boolean."
            )

        if not self.can_export:

            raise ValidationError(
                "Export blocked because critical "
                "validation errors remain."
            )

        if (
            self.requires_review
            and not warnings_acknowledged
        ):

            raise ValidationError(
                "Review and acknowledge validation "
                "warnings before exporting."
            )

    def summary(self) -> dict[str, Any]:

        return {
            "total_issues": len(self.issues),
            "errors": self.error_count,
            "warnings": self.warning_count,
            "information": self.info_count,
            "can_export": self.can_export,
            "requires_review": self.requires_review,
        }

    def to_dataframe(self) -> pd.DataFrame:

        return pd.concat(
            [
                report.to_dataframe()
                for report in self.reports
            ],
            ignore_index=True,
        )


# ==========================================================
# 7. CREATE VALIDATION ISSUES
# ==========================================================

def create_issue(
    code: str,
    severity: ValidationSeverity,
    stage: ValidationStage,
    message: str,
    sheet: SheetData | None = None,
    workbook_role: str = "",
    column_name: str = "",
    excel_rows=(),
    recommendation: str = "",
) -> ValidationIssue:

    return ValidationIssue(
        code=code,
        severity=severity,
        stage=stage,
        message=message,
        workbook_role=workbook_role,
        filename=(
            sheet.filename
            if sheet is not None
            else ""
        ),
        sheet_name=(
            sheet.sheet_name
            if sheet is not None
            else ""
        ),
        column_name=column_name,
        excel_rows=tuple(
            sorted({
                int(row)
                for row in excel_rows
            })
        ),
        recommendation=recommendation,
    )


# ==========================================================
# 8. SAFE VALUE COMPARISON
# ==========================================================

def values_equal(
    first: Any,
    second: Any,
) -> bool:
    """
    Compare values without normalizing valid text.

    Missing values are treated as equivalent, including
    whitespace-only cells represented as None by the reader.

    Text identifiers, leading zeros and boolean values
    are kept separate from numeric values.
    """

    first_missing = is_missing_value(first)
    second_missing = is_missing_value(second)

    if first_missing or second_missing:

        return first_missing and second_missing

    first_signature = value_signature(first)
    second_signature = value_signature(second)

    if (
        first_signature is None
        or second_signature is None
    ):

        return False

    return bool(
        first_signature == second_signature
    )


def unchanged_values_equal(
    first: Any,
    second: Any,
) -> bool:
    """
    Strict comparison for cells that must remain unchanged.

    Unlike values_equal(), this does not consider different
    blank representations interchangeable.
    """

    if first is second:

        return True

    if type(first) is not type(second):

        return False

    if isinstance(first, str):

        return first == second

    if is_missing_value(first):

        return is_missing_value(second)

    return values_equal(first, second)


def model_values_equal(
    first: Any,
    second: Any,
) -> bool:
    """Compare structured result fields and row references."""

    if (
        isinstance(first, tuple)
        or isinstance(second, tuple)
    ):

        if not (
            isinstance(first, tuple)
            and isinstance(second, tuple)
        ):

            return False

        if len(first) != len(second):

            return False

        return all(
            model_values_equal(a, b)
            for a, b in zip(first, second)
        )

    return unchanged_values_equal(first, second)


def models_equal(
    actual: Any,
    expected: Any,
) -> bool:
    """Compare two matching result dataclass instances."""

    if type(actual) is not type(expected):

        return False

    return all(
        model_values_equal(
            getattr(actual, field.name),
            getattr(expected, field.name),
        )
        for field in fields(expected)
    )


# ==========================================================
# 9. VALIDATE BUSINESS RULE CONFIGURATION
# ==========================================================

def validate_options(
    destination: SheetData,
    options: ValidationOptions,
) -> None:

    if not isinstance(options, ValidationOptions):

        raise ValidationError(
            "Invalid validation options."
        )

    for option_name in (
        "block_unresolved_records",
        "block_duplicate_destination_keys",
    ):

        if type(
            getattr(options, option_name)
        ) is not bool:

            raise ValidationError(
                f"{option_name} must be boolean."
            )

    for columns in (
        options.required_destination_columns,
        options.unique_destination_columns,
    ):

        if not isinstance(columns, tuple):

            raise ValidationError(
                "Configured validation columns "
                "must be provided as tuples."
            )

        if not all(
            isinstance(column, str)
            and bool(column.strip())
            for column in columns
        ):

            raise ValidationError(
                "Validation columns must contain "
                "valid column names."
            )

        if len(set(columns)) != len(columns):

            raise ValidationError(
                "Duplicate validation columns "
                "have been configured."
            )

        for column in columns:

            if (
                column not in destination.column_numbers
                or column not in destination.dataframe.columns
            ):

                raise ValidationError(
                    f"Validation column '{column}' "
                    "does not exist in the destination."
                )


# ==========================================================
# 10. PRE-MIGRATION VALIDATION
# ==========================================================

def validate_pre_migration(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    options: ValidationOptions = DEFAULT_VALIDATION_OPTIONS,
) -> ValidationReport:
    """Validate configuration and input worksheet quality."""

    stage = ValidationStage.PRE_MIGRATION

    issues: list[ValidationIssue] = []

    try:

        validate_migration_config(
            source,
            destination,
            mapping,
            config,
        )

        validate_options(
            destination,
            options,
        )

    except (MatchingError, ValidationError) as exc:

        issues.append(
            create_issue(
                code="INVALID_CONFIGURATION",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=str(exc),
                recommendation=(
                    "Correct the worksheet and "
                    "column selections."
                ),
            )
        )

        return ValidationReport(
            stage,
            tuple(issues),
        )

    # ------------------------------------------------------
    # Source data quality
    # ------------------------------------------------------

    source_index = build_source_index(
        source,
        config.source_compare_column,
        config.source_retrieve_column,
        config=config.normalization,
    )

    source_checks = (
        (
            "SOURCE_MISSING_COMPARISON",
            source_index.missing_comparison_rows,
            config.source_compare_column,
            "Source rows contain missing comparison values.",
        ),
        (
            "SOURCE_INVALID_COMPARISON",
            source_index.invalid_comparison_rows,
            config.source_compare_column,
            "Source rows contain invalid or protected comparison values.",
        ),
        (
            "SOURCE_MISSING_RETRIEVAL",
            source_index.missing_value_rows,
            config.source_retrieve_column,
            "Source rows contain missing retrieval values.",
        ),
        (
            "SOURCE_INVALID_RETRIEVAL",
            source_index.invalid_value_rows,
            config.source_retrieve_column,
            "Source rows contain invalid or protected retrieval values.",
        ),
    )

    for code, rows, column, message in source_checks:

        if rows:

            issues.append(
                create_issue(
                    code=code,
                    severity=ValidationSeverity.WARNING,
                    stage=stage,
                    message=message,
                    sheet=source,
                    workbook_role="Source",
                    column_name=column,
                    excel_rows=rows,
                    recommendation=(
                        "Review the affected source records "
                        "before migration."
                    ),
                )
            )

    if source_index.indexed_source_rows == 0:

        issues.append(
            create_issue(
                code="NO_USABLE_SOURCE_KEYS",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "No valid comparison keys exist "
                    "in the source worksheet."
                ),
                sheet=source,
                workbook_role="Source",
                column_name=config.source_compare_column,
                recommendation=(
                    "Select the correct source column "
                    "or correct the source data."
                ),
            )
        )

    # ------------------------------------------------------
    # Duplicate and conflicting source keys
    # ------------------------------------------------------

    identical_duplicate_rows = []
    conflicting_duplicate_rows = []

    for records in source_index.records.values():

        if len(records) <= 1:

            continue

        signatures = {
            value_signature(record.retrieved_value)
            for record in records
            if (
                not record.value_is_missing
                and not record.value_is_invalid
            )
        }

        has_unsafe_values = any(
            record.value_is_missing
            or record.value_is_invalid
            for record in records
        )

        rows = [
            record.excel_row
            for record in records
        ]

        if (
            len(signatures) == 1
            and not has_unsafe_values
            and None not in signatures
        ):

            identical_duplicate_rows.extend(rows)

        else:

            conflicting_duplicate_rows.extend(rows)

    if identical_duplicate_rows:

        issues.append(
            create_issue(
                code="SOURCE_IDENTICAL_DUPLICATES",
                severity=ValidationSeverity.INFO,
                stage=stage,
                message=(
                    "Repeated source keys contain "
                    "equivalent retrieval values."
                ),
                sheet=source,
                workbook_role="Source",
                column_name=config.source_compare_column,
                excel_rows=identical_duplicate_rows,
            )
        )

    if conflicting_duplicate_rows:

        issues.append(
            create_issue(
                code="SOURCE_CONFLICTING_DUPLICATES",
                severity=ValidationSeverity.WARNING,
                stage=stage,
                message=(
                    "Repeated source keys contain "
                    "conflicting or incomplete values."
                ),
                sheet=source,
                workbook_role="Source",
                column_name=config.source_compare_column,
                excel_rows=conflicting_duplicate_rows,
                recommendation=(
                    "Resolve conflicting source records. "
                    "Unsafe matches will not be transferred."
                ),
            )
        )

    # ------------------------------------------------------
    # Mapping workbook quality
    # ------------------------------------------------------

    mapping_index = build_mapping_index(
        mapping,
        config.mapping_old_column,
        config.mapping_new_column,
        config=config.normalization,
    )

    grouped_mapping_issues = defaultdict(set)

    for issue in mapping_index.issues:

        grouped_mapping_issues[
            issue.issue_type
        ].update(issue.excel_rows)

    for issue_type, rows in grouped_mapping_issues.items():

        is_duplicate = (
            issue_type == "Duplicate Mapping Relationship"
        )

        issues.append(
            create_issue(
                code=(
                    "MAPPING_"
                    + issue_type.upper().replace(" ", "_")
                ),
                severity=(
                    ValidationSeverity.INFO
                    if is_duplicate
                    else ValidationSeverity.WARNING
                ),
                stage=stage,
                message=issue_type + " detected.",
                sheet=mapping,
                workbook_role="Mapping",
                excel_rows=rows,
                recommendation=(
                    "Review the mapping relationships "
                    "before exporting affected records."
                ),
            )
        )

    if mapping_index.valid_mapping_rows == 0:

        issues.append(
            create_issue(
                code="NO_VALID_MAPPING_RELATIONSHIPS",
                severity=ValidationSeverity.WARNING,
                stage=stage,
                message=(
                    "No valid mapping relationships exist. "
                    "Only direct matching may succeed."
                ),
                sheet=mapping,
                workbook_role="Mapping",
                recommendation=(
                    "Verify the selected old and new "
                    "mapping columns."
                ),
            )
        )

    # Mapping old values that do not exist in source.

    missing_mapping_source_rows = []

    for old_key, records in (
        mapping_index.records_by_old.items()
    ):

        if old_key not in source_index.records:

            missing_mapping_source_rows.extend(
                record.excel_row
                for record in records
            )

    if missing_mapping_source_rows:

        issues.append(
            create_issue(
                code="MAPPING_SOURCE_NOT_FOUND",
                severity=ValidationSeverity.WARNING,
                stage=stage,
                message=(
                    "Some mapping relationships point "
                    "to keys absent from the source."
                ),
                sheet=mapping,
                workbook_role="Mapping",
                column_name=config.mapping_old_column,
                excel_rows=missing_mapping_source_rows,
                recommendation=(
                    "Check the old mapping values "
                    "against the source workbook."
                ),
            )
        )

    # ------------------------------------------------------
    # Destination worksheet quality
    # ------------------------------------------------------

    missing_destination_rows = []
    invalid_destination_rows = []
    protected_target_rows = []
    existing_target_rows = []
    invalid_target_rows = []

    frame = destination.dataframe

    for row, comparison, target in zip(
        frame.index,
        frame[config.destination_compare_column],
        frame[config.destination_target_column],
    ):

        excel_row = int(row)

        comparison_protected = is_protected_cell(
            destination,
            excel_row,
            config.destination_compare_column,
        )

        target_protected = is_protected_cell(
            destination,
            excel_row,
            config.destination_target_column,
        )

        if comparison_protected:

            invalid_destination_rows.append(
                excel_row
            )

        elif is_missing_value(comparison):

            missing_destination_rows.append(
                excel_row
            )

        elif normalize_value(
            comparison,
            config.normalization,
        ) is None:

            invalid_destination_rows.append(
                excel_row
            )

        if target_protected:

            protected_target_rows.append(
                excel_row
            )

        elif not is_missing_value(target):

            existing_target_rows.append(
                excel_row
            )

            if value_signature(target) is None:

                invalid_target_rows.append(
                    excel_row
                )

    destination_checks = (
        (
            "DESTINATION_MISSING_COMPARISON",
            missing_destination_rows,
            config.destination_compare_column,
            ValidationSeverity.WARNING,
            "Destination rows contain missing comparison values.",
        ),
        (
            "DESTINATION_INVALID_COMPARISON",
            invalid_destination_rows,
            config.destination_compare_column,
            ValidationSeverity.WARNING,
            "Destination rows contain invalid comparison values.",
        ),
        (
            "DESTINATION_PROTECTED_TARGETS",
            protected_target_rows,
            config.destination_target_column,
            ValidationSeverity.WARNING,
            "Target cells contain formulas or Excel errors and are protected.",
        ),
        (
            "DESTINATION_INVALID_TARGETS",
            invalid_target_rows,
            config.destination_target_column,
            ValidationSeverity.WARNING,
            "Existing target cells contain unsupported values.",
        ),
        (
            "DESTINATION_EXISTING_VALUES",
            existing_target_rows,
            config.destination_target_column,
            ValidationSeverity.INFO,
            (
                "Existing target values were detected. "
                + (
                    "Overwrite is enabled."
                    if config.overwrite_existing
                    else "Existing values will be preserved."
                )
            ),
        ),
    )

    for (
        code,
        rows,
        column,
        severity,
        message,
    ) in destination_checks:

        if rows:

            issues.append(
                create_issue(
                    code=code,
                    severity=severity,
                    stage=stage,
                    message=message,
                    sheet=destination,
                    workbook_role="Destination",
                    column_name=column,
                    excel_rows=rows,
                )
            )

    # ------------------------------------------------------
    # Duplicate destination comparison values
    # ------------------------------------------------------

    duplicate_index = build_destination_duplicate_index(
        destination,
        config.destination_compare_column,
        config=config.normalization,
    )

    if duplicate_index:

        duplicate_rows = [
            row
            for rows in duplicate_index.values()
            for row in rows
        ]

        issues.append(
            create_issue(
                code="DESTINATION_DUPLICATE_KEYS",
                severity=(
                    ValidationSeverity.ERROR
                    if options.block_duplicate_destination_keys
                    else ValidationSeverity.WARNING
                ),
                stage=stage,
                message=(
                    f"{len(duplicate_index)} duplicate "
                    "destination comparison groups were found."
                ),
                sheet=destination,
                workbook_role="Destination",
                column_name=config.destination_compare_column,
                excel_rows=duplicate_rows,
                recommendation=(
                    "Confirm whether repeated comparison "
                    "values are valid for this ERPNext DocType."
                ),
            )
        )

    if not issues:

        issues.append(
            create_issue(
                code="PRE_VALIDATION_PASSED",
                severity=ValidationSeverity.INFO,
                stage=stage,
                message=(
                    "No input configuration or "
                    "data quality issues were detected."
                ),
            )
        )

    report = ValidationReport(
        stage,
        tuple(issues),
    )

    logger.info(
        "Pre-migration validation completed. "
        "Errors=%d, warnings=%d",
        report.error_count,
        report.warning_count,
    )

    return report


# ==========================================================
# 11. DESTINATION STRUCTURE VALIDATION
# ==========================================================

def validate_destination_structure(
    destination: SheetData,
    result: MigrationResult,
) -> tuple[ValidationIssue, ...]:
    """Verify destination DataFrame structure preservation."""

    stage = ValidationStage.POST_MIGRATION

    issues: list[ValidationIssue] = []

    original = destination.dataframe
    updated = result.updated_dataframe

    if not isinstance(updated, pd.DataFrame):

        return (
            create_issue(
                code="INVALID_UPDATED_DATAFRAME",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message="The updated destination is not a DataFrame.",
                sheet=destination,
                workbook_role="Destination",
            ),
        )

    checks = (
        (
            original.shape == updated.shape,
            "DESTINATION_SHAPE_CHANGED",
            "Destination row or column count changed.",
        ),
        (
            original.columns.equals(updated.columns),
            "DESTINATION_COLUMNS_CHANGED",
            "Destination column names or order changed.",
        ),
        (
            original.index.equals(updated.index),
            "DESTINATION_ROWS_CHANGED",
            "Destination row order or Excel row references changed.",
        ),
        (
            updated.columns.is_unique,
            "DUPLICATE_UPDATED_COLUMNS",
            "The updated destination contains duplicate columns.",
        ),
        (
            updated.index.is_unique,
            "DUPLICATE_UPDATED_ROWS",
            "The updated destination contains duplicate row references.",
        ),
        (
            result.destination_filename == destination.filename,
            "DESTINATION_FILENAME_MISMATCH",
            "The result references a different destination filename.",
        ),
        (
            result.destination_sheet_name == destination.sheet_name,
            "DESTINATION_SHEET_MISMATCH",
            "The result references a different destination worksheet.",
        ),
    )

    for passed, code, message in checks:

        if not passed:

            issues.append(
                create_issue(
                    code=code,
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=message,
                    sheet=destination,
                    workbook_role="Destination",
                    recommendation=(
                        "Discard the result and rerun "
                        "the migration."
                    ),
                )
            )

    return tuple(issues)


# ==========================================================
# 12. VERIFY APPROVED CELL UPDATES
# ==========================================================

def validate_cell_updates(
    destination: SheetData,
    result: MigrationResult,
    config: MigrationConfig,
) -> tuple[ValidationIssue, ...]:
    """Validate every approved destination cell modification."""

    stage = ValidationStage.POST_MIGRATION

    issues: list[ValidationIssue] = []

    original = destination.dataframe
    updated = result.updated_dataframe

    target = config.destination_target_column

    target_column = int(
        destination.column_numbers[target]
    )

    approved_rows = set()

    valid_row_numbers = set(original.index)

    row_results = {
        row.destination_excel_row: row
        for row in result.row_results
        if isinstance(row, MigrationRowResult)
    }

    def add_error(code, message, rows=()):

        issues.append(
            create_issue(
                code=code,
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=message,
                sheet=destination,
                workbook_role="Destination",
                column_name=target,
                excel_rows=rows,
                recommendation=(
                    "Do not export this migration result."
                ),
            )
        )

    if not isinstance(result.cell_updates, tuple):

        add_error(
            "INVALID_CELL_UPDATE_COLLECTION",
            "Approved updates must be stored as a tuple.",
        )

        return tuple(issues)

    for update in result.cell_updates:

        if not isinstance(update, CellUpdate):

            add_error(
                "INVALID_CELL_UPDATE",
                "An invalid cell update object was detected.",
            )

            continue

        row = update.excel_row

        if (
            not isinstance(row, Integral)
            or isinstance(row, bool)
            or row not in valid_row_numbers
        ):

            add_error(
                "INVALID_UPDATE_ROW",
                "An approved update references an invalid Excel row.",
            )

            continue

        row = int(row)

        if row in approved_rows:

            add_error(
                "DUPLICATE_CELL_UPDATE",
                "The same destination cell was approved more than once.",
                (row,),
            )

            continue

        if (
            update.sheet_name != destination.sheet_name
            or update.column_name != target
            or not isinstance(update.excel_column, Integral)
            or isinstance(update.excel_column, bool)
            or update.excel_column != target_column
        ):

            add_error(
                "UNAUTHORIZED_UPDATE_COORDINATE",
                "An update references an unauthorized worksheet or column.",
                (row,),
            )

            continue

        approved_rows.add(row)

        coordinate = (
            row,
            target_column,
        )

        if (
            coordinate in destination.formula_cells
            or coordinate in destination.error_cells
        ):

            add_error(
                "PROTECTED_CELL_UPDATE",
                "An approved update attempts to overwrite a protected cell.",
                (row,),
            )

        original_value = original.at[
            row,
            target,
        ]

        if (
            not config.overwrite_existing
            and not is_missing_value(original_value)
        ):

            add_error(
                "UNAUTHORIZED_OVERWRITE",
                "An existing destination value would be overwritten.",
                (row,),
            )

        if not values_equal(
            original_value,
            update.original_value,
        ):

            add_error(
                "ORIGINAL_VALUE_MISMATCH",
                "The recorded original value does not match the input.",
                (row,),
            )

        if (
            is_missing_value(update.new_value)
            or value_signature(update.new_value) is None
        ):

            add_error(
                "INVALID_NEW_VALUE",
                "An approved update contains a missing or invalid value.",
                (row,),
            )

        if values_equal(
            original_value,
            update.new_value,
        ):

            add_error(
                "UNNECESSARY_CELL_UPDATE",
                "An approved update would not change the destination value.",
                (row,),
            )

        if not unchanged_values_equal(
            updated.at[row, target],
            update.new_value,
        ):

            add_error(
                "UPDATED_VALUE_MISMATCH",
                "The updated DataFrame differs from the approved new value.",
                (row,),
            )

        row_result = row_results.get(row)

        if row_result is None:

            add_error(
                "MISSING_UPDATE_ROW_RESULT",
                "An approved update has no matching row-level result.",
                (row,),
            )

            continue

        if (
            not row_result.is_matched
            or not row_result.write_required
        ):

            add_error(
                "UNAPPROVED_MATCHING_RESULT",
                "An update was generated for an unsuccessful match.",
                (row,),
            )

        if (
            update.matching_method
            not in (METHOD_EXACT, METHOD_MAPPING)
            or update.matching_method != row_result.method
        ):

            add_error(
                "UPDATE_METHOD_MISMATCH",
                "The approved update has an invalid matching method.",
                (row,),
            )

        if (
            not unchanged_values_equal(
                update.new_value,
                row_result.retrieved_value,
            )
            or not unchanged_values_equal(
                update.new_value,
                row_result.final_destination_value,
            )
        ):

            add_error(
                "RETRIEVED_VALUE_MISMATCH",
                "The approved value differs from the row-level match.",
                (row,),
            )

        if (
            update.source_rows != row_result.source_rows
            or update.mapping_rows != row_result.mapping_rows
            or not update.source_rows
        ):

            add_error(
                "UPDATE_PROVENANCE_MISMATCH",
                "Source or mapping row references are inconsistent.",
                (row,),
            )

    # ------------------------------------------------------
    # Verify all approved and unapproved target cells
    # ------------------------------------------------------

    unauthorized_rows = []

    for row, before, after in zip(
        original.index,
        original[target],
        updated[target],
    ):

        if (
            int(row) not in approved_rows
            and not unchanged_values_equal(before, after)
        ):

            unauthorized_rows.append(
                int(row)
            )

    if unauthorized_rows:

        add_error(
            "UNAPPROVED_TARGET_CHANGES",
            "Destination target cells changed without approval.",
            unauthorized_rows,
        )

    expected_update_rows = {
        row.destination_excel_row
        for row in result.row_results
        if (
            isinstance(row, MigrationRowResult)
            and row.write_required
        )
    }

    if approved_rows != expected_update_rows:

        add_error(
            "UPDATE_ROW_RECONCILIATION_FAILED",
            "Approved updates do not reconcile with row-level results.",
            approved_rows.symmetric_difference(
                expected_update_rows
            ),
        )

    return tuple(issues)


# ==========================================================
# 13. PROTECT ALL UNRELATED DESTINATION COLUMNS
# ==========================================================

def validate_unrelated_columns(
    destination: SheetData,
    result: MigrationResult,
    config: MigrationConfig,
) -> tuple[ValidationIssue, ...]:
    """Detect changes outside the selected destination target."""

    stage = ValidationStage.POST_MIGRATION

    issues = []

    original = destination.dataframe
    updated = result.updated_dataframe

    for column in original.columns:

        if column == config.destination_target_column:

            continue

        changed_rows = []

        for row, before, after in zip(
            original.index,
            original[column],
            updated[column],
        ):

            if not unchanged_values_equal(
                before,
                after,
            ):

                changed_rows.append(
                    int(row)
                )

        if changed_rows:

            issues.append(
                create_issue(
                    code="UNAUTHORIZED_COLUMN_CHANGE",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        "Data changed outside the "
                        "selected destination target column."
                    ),
                    sheet=destination,
                    workbook_role="Destination",
                    column_name=column,
                    excel_rows=changed_rows,
                    recommendation=(
                        "Discard this result. "
                        "Unrelated ERPNext fields must "
                        "remain unchanged."
                    ),
                )
            )

    return tuple(issues)


# ==========================================================
# 14. VALIDATE ROW-LEVEL RESULTS
# ==========================================================

def validate_row_results(
    destination: SheetData,
    result: MigrationResult,
    config: MigrationConfig,
) -> tuple[ValidationIssue, ...]:

    stage = ValidationStage.POST_MIGRATION

    issues = []

    if not isinstance(result.row_results, tuple):

        return (
            create_issue(
                code="INVALID_ROW_RESULT_COLLECTION",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message="Row results must be stored as a tuple.",
            ),
        )

    if not all(
        isinstance(row, MigrationRowResult)
        for row in result.row_results
    ):

        return (
            create_issue(
                code="INVALID_ROW_RESULT",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message="An invalid row-level result was detected.",
            ),
        )

    if not all(
        isinstance(row.destination_excel_row, Integral)
        and not isinstance(row.destination_excel_row, bool)
        and type(row.write_required) is bool
        for row in result.row_results
    ):

        return (
            create_issue(
                code="INVALID_ROW_RESULT_FIELDS",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message="A row result contains invalid row or update fields.",
            ),
        )

    expected_rows = tuple(
        int(row)
        for row in destination.dataframe.index
    )

    actual_rows = tuple(
        row.destination_excel_row
        for row in result.row_results
    )

    if actual_rows != expected_rows:

        return (
            create_issue(
                code="ROW_RESULT_ORDER_MISMATCH",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "Row results do not correspond exactly "
                    "to the destination worksheet rows."
                ),
                sheet=destination,
                workbook_role="Destination",
            ),
        )

    original = destination.dataframe
    updated = result.updated_dataframe

    invalid_status_rows = []
    inconsistent_rows = []

    for row_result in result.row_results:

        row = row_result.destination_excel_row

        if row_result.status not in MIGRATION_STATUSES:

            invalid_status_rows.append(row)

        valid = (
            unchanged_values_equal(
                original.at[
                    row,
                    config.destination_compare_column,
                ],
                row_result.destination_comparison_value,
            )
            and unchanged_values_equal(
                original.at[
                    row,
                    config.destination_target_column,
                ],
                row_result.original_destination_value,
            )
            and unchanged_values_equal(
                updated.at[
                    row,
                    config.destination_target_column,
                ],
                row_result.final_destination_value,
            )
        )

        if row_result.write_required:

            valid = (
                valid
                and row_result.is_matched
            )

        elif not row_result.is_matched:

            valid = (
                valid
                and unchanged_values_equal(
                    row_result.original_destination_value,
                    row_result.final_destination_value,
                )
            )

        if not valid:

            inconsistent_rows.append(row)

    if invalid_status_rows:

        issues.append(
            create_issue(
                code="UNKNOWN_MIGRATION_STATUS",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message="Unrecognized migration statuses were found.",
                sheet=destination,
                workbook_role="Destination",
                excel_rows=invalid_status_rows,
            )
        )

    if inconsistent_rows:

        issues.append(
            create_issue(
                code="INCONSISTENT_ROW_RESULTS",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "Row results do not match the original "
                    "or updated destination values."
                ),
                sheet=destination,
                workbook_role="Destination",
                excel_rows=inconsistent_rows,
            )
        )

    return tuple(issues)


# ==========================================================
# 15. RECONCILE MIGRATION STATISTICS
# ==========================================================

def validate_migration_summary(
    destination: SheetData,
    result: MigrationResult,
    config: MigrationConfig,
) -> tuple[ValidationIssue, ...]:

    stage = ValidationStage.POST_MIGRATION

    duplicate_index = build_destination_duplicate_index(
        destination,
        config.destination_compare_column,
        config=config.normalization,
    )

    expected_summary = generate_migration_summary(
        row_results=result.row_results,
        cell_updates=result.cell_updates,
        duplicate_index=duplicate_index,
    )

    if not isinstance(result.summary, Mapping):

        return (
            create_issue(
                code="INVALID_MIGRATION_SUMMARY",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message="Migration summary is not a valid mapping.",
            ),
        )

    actual_summary = dict(result.summary)

    incorrect_keys = sorted(
         [
            key
            for key in (
                set(expected_summary)
                | set(actual_summary)
            )
            if (
                key not in actual_summary
                or key not in expected_summary
                or type(actual_summary[key]) is not int
                or actual_summary[key] != expected_summary[key]
            )
        ],
        key=str,
    )

    if incorrect_keys:

        return (
            create_issue(
                code="SUMMARY_RECONCILIATION_FAILED",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "Migration statistics do not reconcile: "
                    + ", ".join(
                        str(key)
                        for key in incorrect_keys
                    )
                ),
                recommendation=(
                    "Rerun migration before exporting."
                ),
            ),
        )

    return ()


# ==========================================================
# 16. VERIFY MATCHING AGAINST ORIGINAL INPUTS
# ==========================================================

def verify_migration_provenance(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    result: MigrationResult,
    config: MigrationConfig,
) -> tuple[ValidationIssue, ...]:
    """
    Recalculate expected matching results from original inputs.

    This verifies that recorded matches, retrieved values,
    source rows, mapping rows and approved updates agree
    with a fresh execution of the existing matching engine.

    It is a consistency verification, not a separate
    independently implemented matching algorithm.
    """

    stage = ValidationStage.POST_MIGRATION

    issues = []

    expected = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    mismatched_rows = []

    for actual_row, expected_row in zip(
        result.row_results,
        expected.row_results,
    ):

        if not models_equal(
            actual_row,
            expected_row,
        ):

            mismatched_rows.append(
                expected_row.destination_excel_row
            )

    if mismatched_rows:

        issues.append(
            create_issue(
                code="MATCH_PROVENANCE_MISMATCH",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "Stored migration results do not "
                    "agree with the original source and "
                    "mapping workbooks."
                ),
                sheet=destination,
                workbook_role="Destination",
                excel_rows=mismatched_rows,
                recommendation=(
                    "Rerun the migration using the "
                    "original input files."
                ),
            )
        )

    updates_match = (
        len(result.cell_updates)
        == len(expected.cell_updates)
        and all(
            models_equal(actual, reference)
            for actual, reference in zip(
                result.cell_updates,
                expected.cell_updates,
            )
        )
    )

    if not updates_match:

        issues.append(
            create_issue(
                code="APPROVED_UPDATES_MISMATCH",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "Approved Excel updates differ "
                    "from recalculated matching results."
                ),
                sheet=destination,
                workbook_role="Destination",
            )
        )

    for attribute in (
        "source_index_summary",
        "mapping_index_summary",
    ):

        actual = getattr(result, attribute)
        reference = getattr(expected, attribute)

        valid = isinstance(actual, Mapping)

        if valid:

            valid = (
                set(actual) == set(reference)
                and all(
                    type(actual[key]) is int
                    and actual[key] == reference[key]
                    for key in reference
                )
            )

        if not valid:

            issues.append(
                create_issue(
                    code="INDEX_SUMMARY_MISMATCH",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        f"The {attribute} does not "
                        "match the original input data."
                    ),
                )
            )

    mapping_issues_match = (
        isinstance(result.mapping_issues, tuple)
        and len(result.mapping_issues)
        == len(expected.mapping_issues)
        and all(
            models_equal(actual, reference)
            for actual, reference in zip(
                result.mapping_issues,
                expected.mapping_issues,
            )
        )
    )

    if not mapping_issues_match:

        issues.append(
            create_issue(
                code="MAPPING_ISSUES_MISMATCH",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "Stored mapping issues do not agree "
                    "with the original mapping worksheet."
                ),
            )
        )

    return tuple(issues)


# ==========================================================
# 17. POST-MIGRATION VALIDATION
# ==========================================================

def validate_post_migration(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
) -> ValidationReport:
    """Verify migration integrity before workbook export."""

    stage = ValidationStage.POST_MIGRATION

    issues: list[ValidationIssue] = []

    try:

        validate_migration_config(
            source,
            destination,
            mapping,
            config,
        )

        if not isinstance(result, MigrationResult):

            raise ValidationError(
                "Invalid migration result object."
            )

        if result.config != config:

            raise ValidationError(
                "The migration result was generated "
                "using a different configuration."
            )

        expected_metadata = (
            source.filename,
            source.sheet_name,
            mapping.filename,
            mapping.sheet_name,
        )

        actual_metadata = (
            result.source_filename,
            result.source_sheet_name,
            result.mapping_filename,
            result.mapping_sheet_name,
        )

        if actual_metadata != expected_metadata:

            raise ValidationError(
                "Migration source or mapping "
                "workbook metadata does not match."
            )

        # Structure must be verified before accessing cells.

        issues.extend(
            validate_destination_structure(
                destination,
                result,
            )
        )

        if issues:

            return ValidationReport(
                stage,
                tuple(issues),
            )

        # Verify row results before processing update records.

        issues.extend(
            validate_row_results(
                destination,
                result,
                config,
            )
        )

        if issues:

            return ValidationReport(
                stage,
                tuple(issues),
            )

        # Verify all approved updates.

        issues.extend(
            validate_cell_updates(
                destination,
                result,
                config,
            )
        )

        # Verify all unrelated destination fields.

        issues.extend(
            validate_unrelated_columns(
                destination,
                result,
                config,
            )
        )

        # Only reconcile and recalculate structurally
        # valid migration results.

        if not issues:

            issues.extend(
                validate_migration_summary(
                    destination,
                    result,
                    config,
                )
            )

            issues.extend(
                verify_migration_provenance(
                    source,
                    destination,
                    mapping,
                    result,
                    config,
                )
            )

    except (
        MatchingError,
        ValidationError,
        TypeError,
        ValueError,
        KeyError,
        AttributeError,
    ):

        issues.append(
            create_issue(
                code="POST_VALIDATION_FAILED",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=(
                    "The migration result could not "
                    "be safely validated."
                ),
                recommendation=(
                    "Check the original input files "
                    "and rerun migration."
                ),
            )
        )

    if not issues:

        issues.append(
            create_issue(
                code="POST_VALIDATION_PASSED",
                severity=ValidationSeverity.INFO,
                stage=stage,
                message=(
                    "Destination structure, approved updates, "
                    "matching provenance and migration "
                    "statistics have been verified."
                ),
            )
        )

    report = ValidationReport(
        stage,
        tuple(issues),
    )

    logger.info(
        "Post-migration validation completed. "
        "Errors=%d, warnings=%d",
        report.error_count,
        report.warning_count,
    )

    return report


# ==========================================================
# 18. ERPNext IMPORT-READINESS VALIDATION
# ==========================================================

def validate_import_readiness(
    destination: SheetData,
    result: MigrationResult,
    options: ValidationOptions = DEFAULT_VALIDATION_OPTIONS,
) -> ValidationReport:
    """
    Check configurable ERPNext import requirements.

    This does not connect to an ERPNext server or verify
    server-side DocType, Link or permission requirements.
    """

    stage = ValidationStage.IMPORT_READINESS

    issues: list[ValidationIssue] = []

    try:

        validate_options(
            destination,
            options,
        )

        if not isinstance(result, MigrationResult):

            raise ValidationError(
                "Invalid migration result."
            )

        structure_issues = validate_destination_structure(
            destination,
            result,
        )

        if structure_issues:

            raise ValidationError(
                "Destination structure is invalid."
            )

        if not all(
            isinstance(row, MigrationRowResult)
            for row in result.row_results
        ):

            raise ValidationError(
                "Invalid migration row results."
            )

    except (ValidationError, TypeError, AttributeError):

        return ValidationReport(
            stage,
            (
                create_issue(
                    code="INVALID_READINESS_CONFIGURATION",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        "Import-readiness validation "
                        "could not be performed safely."
                    ),
                ),
            ),
        )

    frame = result.updated_dataframe

    config = result.config

    target = config.destination_target_column

    # ------------------------------------------------------
    # Identify unresolved destination records
    # ------------------------------------------------------

    successful_statuses = {
        STATUS_EXACT_MATCH,
        STATUS_MAPPING_MATCH,
        STATUS_EXISTING,
    }

    unresolved_groups = defaultdict(list)

    for row in result.row_results:

        if row.status not in successful_statuses:

            unresolved_groups[row.status].append(
                row.destination_excel_row
            )

    for status, rows in unresolved_groups.items():

        issues.append(
            create_issue(
                code=(
                    "UNRESOLVED_"
                    + status.upper().replace(" ", "_")
                ),
                severity=(
                    ValidationSeverity.ERROR
                    if options.block_unresolved_records
                    else ValidationSeverity.WARNING
                ),
                stage=stage,
                message=(
                    f"{len(rows)} destination records "
                    f"have the status '{status}'."
                ),
                sheet=destination,
                workbook_role="Destination",
                column_name=target,
                excel_rows=rows,
                recommendation=(
                    "Review these records before "
                    "importing into ERPNext."
                ),
            )
        )

    # ------------------------------------------------------
    # Validate configured mandatory fields
    # ------------------------------------------------------

    for column in options.required_destination_columns:

        missing_rows = []
        invalid_rows = []

        for row, value in zip(
            frame.index,
            frame[column],
        ):

            if is_protected_cell(
                destination,
                int(row),
                column,
            ):

                invalid_rows.append(int(row))

            elif is_missing_value(value):

                missing_rows.append(int(row))

            elif value_signature(value) is None:

                invalid_rows.append(int(row))

        if missing_rows:

            issues.append(
                create_issue(
                    code="REQUIRED_FIELD_MISSING",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        "A configured mandatory field "
                        "contains missing values."
                    ),
                    sheet=destination,
                    workbook_role="Destination",
                    column_name=column,
                    excel_rows=missing_rows,
                    recommendation=(
                        "Populate the required ERPNext "
                        "field before importing."
                    ),
                )
            )

        if invalid_rows:

            issues.append(
                create_issue(
                    code="REQUIRED_FIELD_INVALID",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        "A configured mandatory field "
                        "contains formulas, Excel errors "
                        "or unsupported values."
                    ),
                    sheet=destination,
                    workbook_role="Destination",
                    column_name=column,
                    excel_rows=invalid_rows,
                )
            )

    # ------------------------------------------------------
    # Validate configured unique fields
    # ------------------------------------------------------

    for column in options.unique_destination_columns:

        groups = defaultdict(list)

        invalid_rows = []

        for row, value in zip(
            frame.index,
            frame[column],
        ):

            excel_row = int(row)

            if is_protected_cell(
                destination,
                excel_row,
                column,
            ):

                invalid_rows.append(excel_row)

                continue

            if is_missing_value(value):

                continue

            key = normalize_value(
                value,
                config.normalization,
            )

            if key is None:

                invalid_rows.append(excel_row)

                continue

            groups[key].append(excel_row)

        duplicate_rows = [
            row
            for rows in groups.values()
            if len(rows) > 1
            for row in rows
        ]

        if duplicate_rows:

            issues.append(
                create_issue(
                    code="UNIQUE_FIELD_DUPLICATE",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        "A configured unique field "
                        "contains duplicate values."
                    ),
                    sheet=destination,
                    workbook_role="Destination",
                    column_name=column,
                    excel_rows=duplicate_rows,
                    recommendation=(
                        "Resolve duplicate identifiers "
                        "before importing."
                    ),
                )
            )

        if invalid_rows:

            issues.append(
                create_issue(
                    code="UNIQUE_FIELD_INVALID",
                    severity=ValidationSeverity.ERROR,
                    stage=stage,
                    message=(
                        "A configured unique field "
                        "contains invalid comparison values."
                    ),
                    sheet=destination,
                    workbook_role="Destination",
                    column_name=column,
                    excel_rows=invalid_rows,
                )
            )

    # ------------------------------------------------------
    # Document limitations of local validation
    # ------------------------------------------------------

    issues.append(
        create_issue(
            code="ERPNext_SERVER_VALIDATION_REQUIRED",
            severity=ValidationSeverity.INFO,
            stage=stage,
            message=(
                "Local validation does not guarantee "
                "ERPNext server import acceptance."
            ),
            recommendation=(
                "Confirm DocType mandatory fields, "
                "linked records, permissions and "
                "insert/update import mode in ERPNext."
            ),
        )
    )

    if not options.required_destination_columns:

        issues.append(
            create_issue(
                code="REQUIRED_FIELDS_NOT_CONFIGURED",
                severity=ValidationSeverity.INFO,
                stage=stage,
                message=(
                    "No DocType-specific mandatory "
                    "field checks were configured."
                ),
            )
        )

    report = ValidationReport(
        stage,
        tuple(issues),
    )

    logger.info(
        "Import-readiness validation completed. "
        "Errors=%d, warnings=%d",
        report.error_count,
        report.warning_count,
    )

    return report


# ==========================================================
# 19. SKIPPED VALIDATION REPORT
# ==========================================================

def skipped_report(
    stage: ValidationStage,
    reason: str,
) -> ValidationReport:
    """Represent a validation stage that could not proceed."""

    return ValidationReport(
        stage,
        (
            create_issue(
                code="VALIDATION_STAGE_SKIPPED",
                severity=ValidationSeverity.ERROR,
                stage=stage,
                message=reason,
            ),
        ),
    )


# ==========================================================
# 20. COMPLETE VALIDATION WORKFLOW
# ==========================================================

def validate_migration(
    source: SheetData,
    destination: SheetData,
    mapping: SheetData,
    config: MigrationConfig,
    result: MigrationResult,
    options: ValidationOptions = DEFAULT_VALIDATION_OPTIONS,
) -> MigrationValidationResult:
    """Run all required validations and return export eligibility."""

    pre = validate_pre_migration(
        source,
        destination,
        mapping,
        config,
        options,
    )

    if not pre.is_valid:

        post = skipped_report(
            ValidationStage.POST_MIGRATION,
            "Post-validation blocked by input validation errors.",
        )

        readiness = skipped_report(
            ValidationStage.IMPORT_READINESS,
            "Import-readiness validation was not performed.",
        )

        return MigrationValidationResult(
            pre,
            post,
            readiness,
        )

    post = validate_post_migration(
        source,
        destination,
        mapping,
        config,
        result,
    )

    if not post.is_valid:

        readiness = skipped_report(
            ValidationStage.IMPORT_READINESS,
            "Import-readiness blocked by migration integrity errors.",
        )

    else:

        readiness = validate_import_readiness(
            destination,
            result,
            options,
        )

    validation = MigrationValidationResult(
        pre,
        post,
        readiness,
    )

    logger.info(
        "Complete migration validation finished. "
        "Errors=%d, warnings=%d, export_eligible=%s",
        validation.error_count,
        validation.warning_count,
        validation.can_export,
    )

    return validation