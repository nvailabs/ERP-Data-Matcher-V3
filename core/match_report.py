"""
ERP Matcher - Matching Report Generator.

Provides:
- Structured migration summaries
- Detailed destination row-level reports
- Exact and mapping match classifications
- Unmatched and ambiguous record reports
- Source and mapping provenance
- Duplicate record tracking
- Approved cell update tracking
- Validation and mapping issue reports
- Dynamic report filtering
- Preparation of separate Excel report worksheets

This module does not modify source workbooks,
destination workbooks or migration results.

Actual Excel formatting and file generation
will be handled by the exporter module.
"""

from __future__ import annotations

import logging

from dataclasses import dataclass
from numbers import Integral
from typing import Any

import pandas as pd

from config.settings import (
    PREVIEW_ROW_COUNT,
    METHOD_EXACT,
    METHOD_MAPPING,
    METHOD_NONE,
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_EXISTING,
    REPORT_SHEET_NAME,
    SUMMARY_SHEET_NAME,
)

from core.name_matcher import (
    is_missing_value,
)

from core.mapping_engine import (
    MigrationResult,
    MigrationRowResult,
    MIGRATION_STATUSES,
)

from core.validator import (
    MigrationValidationResult,
)


logger = logging.getLogger("erp_matcher.match_report")


# ==========================================================
# 1. REPORT CONSTANTS
# ==========================================================

REPORT_VERSION = "1.0.0"

EXACT_MATCHES_SHEET = "Exact Matches"

MAPPING_MATCHES_SHEET = "Mapping Matches"

UNMATCHED_RECORDS_SHEET = "Unmatched Records"

AMBIGUOUS_RECORDS_SHEET = "Ambiguous Records"

REVIEW_REQUIRED_SHEET = "Review Required"

VALIDATION_ISSUES_SHEET = "Validation Issues"

MAPPING_ISSUES_SHEET = "Mapping Issues"


REPORT_SHEET_ORDER = (
    SUMMARY_SHEET_NAME,
    REPORT_SHEET_NAME,
    EXACT_MATCHES_SHEET,
    MAPPING_MATCHES_SHEET,
    UNMATCHED_RECORDS_SHEET,
    AMBIGUOUS_RECORDS_SHEET,
    REVIEW_REQUIRED_SHEET,
    VALIDATION_ISSUES_SHEET,
    MAPPING_ISSUES_SHEET,
)


SUCCESSFUL_STATUSES = frozenset({
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_EXISTING,
})


SUPPORTED_METHODS = (
    METHOD_EXACT,
    METHOD_MAPPING,
    METHOD_NONE,
)


# ==========================================================
# 2. REPORT COLUMN DEFINITIONS
# ==========================================================

DETAIL_COLUMNS = (
    "Record No",
    "Destination Workbook",
    "Destination Worksheet",
    "Destination Excel Row",
    "Destination Comparison Column",
    "Destination Comparison Value",
    "Destination Target Column",
    "Original Destination Value",
    "Final Destination Value",
    "Retrieved Source Value",
    "Matching Status",
    "Matching Method",
    "Write Required",
    "Update Action",
    "Target Excel Column",
    "Source Workbook",
    "Source Worksheet",
    "Source Comparison Column",
    "Source Comparison Value",
    "Source Retrieval Column",
    "Source Excel Rows",
    "Mapping Workbook",
    "Mapping Worksheet",
    "Mapping Old Column",
    "Mapping Old Value",
    "Mapping New Column",
    "Mapping New Value",
    "Mapping Excel Rows",
    "Source Duplicate Count",
    "Mapping Duplicate Count",
    "Destination Duplicate Count",
    "Destination Duplicate Rows",
    "Has Duplicates",
    "Requires Review",
    "Details",
)


SUMMARY_COLUMNS = (
    "Section",
    "Metric",
    "Value",
    "Description",
)


MAPPING_ISSUE_COLUMNS = (
    "Issue Type",
    "Mapping Workbook",
    "Mapping Worksheet",
    "Mapping Excel Rows",
    "Affected Row Count",
    "Old Value",
    "New Value",
    "Details",
)


VALIDATION_ISSUE_COLUMNS = (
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
)


SEARCH_COLUMNS = (
    "Destination Comparison Value",
    "Original Destination Value",
    "Final Destination Value",
    "Retrieved Source Value",
    "Source Comparison Value",
    "Mapping Old Value",
    "Mapping New Value",
    "Matching Status",
    "Matching Method",
    "Details",
)


# ==========================================================
# 3. REPORT EXCEPTION
# ==========================================================

class MatchReportError(ValueError):
    """Raised when a report cannot be generated safely."""


# ==========================================================
# 4. REPORT FILTER OPTIONS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ReportFilter:
    """Define filters for the detailed migration report."""

    statuses: tuple[str, ...] = ()

    methods: tuple[str, ...] = ()

    updated_only: bool = False

    unchanged_only: bool = False

    duplicates_only: bool = False

    review_only: bool = False

    search_text: str = ""


DEFAULT_REPORT_FILTER = ReportFilter()


# ==========================================================
# 5. COMPLETE REPORT MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class MatchReport:
    """Container for all migration report tables."""

    report_version: str

    summary: dict[str, Any]

    summary_dataframe: pd.DataFrame

    detailed_dataframe: pd.DataFrame

    validation_dataframe: pd.DataFrame

    mapping_issues_dataframe: pd.DataFrame

    @property
    def total_records(self) -> int:

        return len(self.detailed_dataframe)

    @property
    def total_updated(self) -> int:

        return int(
            self.summary["updated_cells"]
        )

    @property
    def total_matched(self) -> int:

        return int(
            self.summary["total_matched"]
        )

    @property
    def total_unmatched(self) -> int:

        return int(
            self.summary["unmatched_records"]
        )

    @property
    def total_ambiguous(self) -> int:

        return int(
            self.summary["ambiguous_records"]
        )

    @property
    def success_rate(self) -> float:

        return float(
            self.summary["success_rate"]
        )

    @property
    def requires_review(self) -> bool:

        return bool(
            self.summary["review_required"]
        )

    @property
    def validation_available(self) -> bool:

        return bool(
            self.summary["validation_available"]
        )

    @property
    def validation_can_export(self) -> bool | None:

        return self.summary[
            "validation_can_export"
        ]

    def get_summary(self) -> dict[str, Any]:
        """Return a copy of the migration summary."""

        return dict(self.summary)

    def get_detailed_report(
        self,
        filters: ReportFilter = DEFAULT_REPORT_FILTER,
    ) -> pd.DataFrame:
        """Return filtered detailed report records."""

        return filter_report_dataframe(
            self.detailed_dataframe,
            filters,
        )

    def preview(
        self,
        limit: int = PREVIEW_ROW_COUNT,
        filters: ReportFilter = DEFAULT_REPORT_FILTER,
    ) -> pd.DataFrame:
        """Return a limited preview of the report."""

        if (
            not isinstance(limit, Integral)
            or isinstance(limit, bool)
            or limit < 0
        ):

            raise MatchReportError(
                "Preview limit must be a non-negative integer."
            )

        return self.get_detailed_report(
            filters
        ).head(int(limit)).copy(deep=True)

    def get_exact_matches(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                statuses=(STATUS_EXACT_MATCH,),
            )
        )

    def get_mapping_matches(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                statuses=(STATUS_MAPPING_MATCH,),
            )
        )

    def get_unmatched_records(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                statuses=(STATUS_UNMATCHED,),
            )
        )

    def get_ambiguous_records(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                statuses=(STATUS_AMBIGUOUS,),
            )
        )

    def get_review_required(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                review_only=True,
            )
        )

    def get_updated_records(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                updated_only=True,
            )
        )

    def get_preserved_records(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                statuses=(STATUS_EXISTING,),
            )
        )

    def get_duplicate_records(self) -> pd.DataFrame:

        return self.get_detailed_report(
            ReportFilter(
                duplicates_only=True,
            )
        )

    def get_report_tables(
        self,
    ) -> dict[str, pd.DataFrame]:
        """
        Prepare separate tables for Excel report worksheets.

        Every returned DataFrame is a copy.
        Worksheet order is preserved.
        """

        return {
            SUMMARY_SHEET_NAME:
                self.summary_dataframe.copy(deep=True),

            REPORT_SHEET_NAME:
                self.detailed_dataframe.copy(deep=True),

            EXACT_MATCHES_SHEET:
                self.get_exact_matches(),

            MAPPING_MATCHES_SHEET:
                self.get_mapping_matches(),

            UNMATCHED_RECORDS_SHEET:
                self.get_unmatched_records(),

            AMBIGUOUS_RECORDS_SHEET:
                self.get_ambiguous_records(),

            REVIEW_REQUIRED_SHEET:
                self.get_review_required(),

            VALIDATION_ISSUES_SHEET:
                self.validation_dataframe.copy(deep=True),

            MAPPING_ISSUES_SHEET:
                self.mapping_issues_dataframe.copy(deep=True),
        }


# ==========================================================
# 6. REPORT VALUE HELPERS
# ==========================================================

def format_excel_rows(
    rows: tuple[int, ...],
) -> str:
    """Convert physical Excel row references to text."""

    return ", ".join(
        str(row)
        for row in rows
    )


def row_requires_review(
    row: MigrationRowResult,
) -> bool:
    """
    Identify unresolved migration records.

    Successfully matched and preserved existing
    records are excluded from unresolved records.

    Duplicate information is tracked separately.
    """

    return row.status not in SUCCESSFUL_STATUSES


def row_has_duplicates(
    row: MigrationRowResult,
) -> bool:
    """Check whether a destination result has duplicates."""

    return any((
        row.source_duplicate_count > 0,
        row.mapping_duplicate_count > 0,
        row.destination_duplicate_count > 0,
    ))


def determine_update_action(
    row: MigrationRowResult,
) -> str:
    """Classify the actual destination cell action."""

    if row.write_required:

        if is_missing_value(
            row.original_destination_value
        ):

            return "Fill Blank"

        return "Overwrite Existing"

    if row.status == STATUS_EXISTING:

        return "Preserve Existing"

    if row.is_matched:

        return "Matched - No Change"

    return "No Update"


# ==========================================================
# 7. VALIDATE REPORT INPUT
# ==========================================================

def validate_report_input(
    result: MigrationResult,
    validation: MigrationValidationResult | None = None,
) -> None:
    """
    Verify the basic integrity of report input objects.

    This is a reporting consistency check.

    It does not replace the dedicated validator
    or authorize ERPNext workbook export.
    """

    if not isinstance(result, MigrationResult):

        raise MatchReportError(
            "A valid MigrationResult is required."
        )

    if (
        validation is not None
        and not isinstance(
            validation,
            MigrationValidationResult,
        )
    ):

        raise MatchReportError(
            "Invalid migration validation result."
        )

    if not isinstance(
        result.updated_dataframe,
        pd.DataFrame,
    ):

        raise MatchReportError(
            "Invalid updated destination DataFrame."
        )

    if not isinstance(result.row_results, tuple):

        raise MatchReportError(
            "Invalid row result collection."
        )

    if not isinstance(result.cell_updates, tuple):

        raise MatchReportError(
            "Invalid approved cell update collection."
        )

    if not all(
        isinstance(row, MigrationRowResult)
        for row in result.row_results
    ):

        raise MatchReportError(
            "Invalid migration row result."
        )

    if len(result.row_results) != len(
        result.updated_dataframe
    ):

        raise MatchReportError(
            "Migration row count does not match "
            "the updated destination."
        )

    expected_rows = tuple(
        result.updated_dataframe.index
    )

    actual_rows = tuple(
        row.destination_excel_row
        for row in result.row_results
    )

    if (
        actual_rows != expected_rows
        or len(set(actual_rows)) != len(actual_rows)
    ):

        raise MatchReportError(
            "Migration row references are inconsistent."
        )

    for row in result.row_results:

        if row.status not in MIGRATION_STATUSES:

            raise MatchReportError(
                "Unknown migration status detected."
            )

        if row.method not in SUPPORTED_METHODS:

            raise MatchReportError(
                "Unknown matching method detected."
            )

    approved_rows = tuple(
        update.excel_row
        for update in result.cell_updates
    )

    required_rows = tuple(
        row.destination_excel_row
        for row in result.row_results
        if row.write_required
    )

    if approved_rows != required_rows:

        raise MatchReportError(
            "Approved update references do not match "
            "row-level write requirements."
        )

    required_summary_keys = (
        "total_records",
        "exact_matches",
        "mapping_matches",
        "total_matched",
        "unmatched_records",
        "ambiguous_records",
        "existing_preserved",
        "updated_cells",
        "overwritten_cells",
        "filled_blank_cells",
        "matched_without_change",
        "unchanged_records",
        "requires_review",
        "duplicate_destination_keys",
        "duplicate_destination_rows",
        "matches_with_source_duplicates",
        "matches_with_mapping_duplicates",
    )

    for key in required_summary_keys:

        if key not in result.summary:

            raise MatchReportError(
                f"Migration summary is missing '{key}'."
            )

        value = result.summary[key]

        if (
            not isinstance(value, Integral)
            or isinstance(value, bool)
            or value < 0
        ):

            raise MatchReportError(
                f"Invalid migration summary value: {key}."
            )

    counts = {
        "total_records": len(result.row_results),

        "exact_matches": sum(
            row.status == STATUS_EXACT_MATCH
            for row in result.row_results
        ),

        "mapping_matches": sum(
            row.status == STATUS_MAPPING_MATCH
            for row in result.row_results
        ),

        "unmatched_records": sum(
            row.status == STATUS_UNMATCHED
            for row in result.row_results
        ),

        "ambiguous_records": sum(
            row.status == STATUS_AMBIGUOUS
            for row in result.row_results
        ),

        "existing_preserved": sum(
            row.status == STATUS_EXISTING
            for row in result.row_results
        ),

        "updated_cells": len(result.cell_updates),

        "requires_review": sum(
            row_requires_review(row)
            for row in result.row_results
        ),

        "filled_blank_cells": sum(
            row.write_required
            and is_missing_value(
                row.original_destination_value
            )
            for row in result.row_results
        ),

        "overwritten_cells": sum(
            row.write_required
            and not is_missing_value(
                row.original_destination_value
            )
            for row in result.row_results
        ),

        "matched_without_change": sum(
            row.is_matched
            and not row.write_required
            for row in result.row_results
        ),

        "unchanged_records": sum(
            not row.write_required
            for row in result.row_results
        ),
    }

    counts["total_matched"] = (
        counts["exact_matches"]
        + counts["mapping_matches"]
    )

    for key, expected in counts.items():

        if result.summary[key] != expected:

            raise MatchReportError(
                f"Migration summary does not reconcile: {key}."
            )


# ==========================================================
# 8. GENERATE DETAILED ROW-LEVEL REPORT
# ==========================================================

def build_detailed_report(
    result: MigrationResult,
) -> pd.DataFrame:
    """
    Create a complete report of every destination row.

    Physical Excel row references are preserved.

    Original and retrieved values remain in
    their native Python representations.
    """

    config = result.config

    update_columns = {
        update.excel_row: update.excel_column
        for update in result.cell_updates
    }

    records = []

    for record_number, row in enumerate(
        result.row_results,
        start=1,
    ):

        records.append({

            "Record No":
                record_number,

            "Destination Workbook":
                result.destination_filename,

            "Destination Worksheet":
                result.destination_sheet_name,

            "Destination Excel Row":
                row.destination_excel_row,

            "Destination Comparison Column":
                config.destination_compare_column,

            "Destination Comparison Value":
                row.destination_comparison_value,

            "Destination Target Column":
                config.destination_target_column,

            "Original Destination Value":
                row.original_destination_value,

            "Final Destination Value":
                row.final_destination_value,

            "Retrieved Source Value":
                row.retrieved_value,

            "Matching Status":
                row.status,

            "Matching Method":
                row.method,

            "Write Required":
                row.write_required,

            "Update Action":
                determine_update_action(row),

            "Target Excel Column":
                update_columns.get(
                    row.destination_excel_row
                ),

            "Source Workbook":
                result.source_filename,

            "Source Worksheet":
                result.source_sheet_name,

            "Source Comparison Column":
                config.source_compare_column,

            "Source Comparison Value":
                row.source_comparison_value,

            "Source Retrieval Column":
                config.source_retrieve_column,

            "Source Excel Rows":
                format_excel_rows(
                    row.source_rows
                ),

            "Mapping Workbook":
                result.mapping_filename,

            "Mapping Worksheet":
                result.mapping_sheet_name,

            "Mapping Old Column":
                config.mapping_old_column,

            "Mapping Old Value":
                row.mapping_old_value,

            "Mapping New Column":
                config.mapping_new_column,

            "Mapping New Value":
                row.mapping_new_value,

            "Mapping Excel Rows":
                format_excel_rows(
                    row.mapping_rows
                ),

            "Source Duplicate Count":
                row.source_duplicate_count,

            "Mapping Duplicate Count":
                row.mapping_duplicate_count,

            "Destination Duplicate Count":
                row.destination_duplicate_count,

            "Destination Duplicate Rows":
                format_excel_rows(
                    row.destination_duplicate_rows
                ),

            "Has Duplicates":
                row_has_duplicates(row),

            "Requires Review":
                row_requires_review(row),

            "Details":
                row.details,
        })

    return pd.DataFrame(
        records,
        columns=DETAIL_COLUMNS,
        dtype=object,
    )


# ==========================================================
# 9. BUILD STRUCTURED SUMMARY
# ==========================================================

def build_report_summary(
    result: MigrationResult,
    validation: MigrationValidationResult | None = None,
) -> dict[str, Any]:
    """Build summary statistics for the dashboard and report."""

    summary = dict(result.summary)

    total = result.total_records

    summary["report_version"] = REPORT_VERSION

    summary["success_rate"] = (
        round(
            summary["total_matched"] / total * 100,
            2,
        )
        if total
        else 0.0
    )

    summary["update_rate"] = (
        round(
            summary["updated_cells"] / total * 100,
            2,
        )
        if total
        else 0.0
    )

    summary["preserved_rate"] = (
        round(
            summary["existing_preserved"] / total * 100,
            2,
        )
        if total
        else 0.0
    )

    summary["resolved_records"] = (
        summary["total_matched"]
        + summary["existing_preserved"]
    )

    summary["resolved_rate"] = (
        round(
            summary["resolved_records"] / total * 100,
            2,
        )
        if total
        else 0.0
    )

    summary["records_with_duplicates"] = sum(
        row_has_duplicates(row)
        for row in result.row_results
    )

    summary["source_filename"] = (
        result.source_filename
    )

    summary["source_sheet_name"] = (
        result.source_sheet_name
    )

    summary["destination_filename"] = (
        result.destination_filename
    )

    summary["destination_sheet_name"] = (
        result.destination_sheet_name
    )

    summary["mapping_filename"] = (
        result.mapping_filename
    )

    summary["mapping_sheet_name"] = (
        result.mapping_sheet_name
    )

    summary["overwrite_existing"] = (
        result.config.overwrite_existing
    )

    summary["validation_available"] = (
        validation is not None
    )

    if validation is None:

        summary["validation_errors"] = None
        summary["validation_warnings"] = None
        summary["validation_information"] = None

        summary["validation_can_export"] = None

        summary["validation_status"] = (
            "Not Validated"
        )

        summary["validation_requires_review"] = None

    else:

        summary["validation_errors"] = (
            validation.error_count
        )

        summary["validation_warnings"] = (
            validation.warning_count
        )

        summary["validation_information"] = (
            validation.info_count
        )

        summary["validation_can_export"] = (
            validation.can_export
        )

        summary["validation_requires_review"] = (
            validation.requires_review
        )

        if not validation.can_export:

            summary["validation_status"] = (
                "Blocked"
            )

        elif validation.requires_review:

            summary["validation_status"] = (
                "Review Required"
            )

        else:

            summary["validation_status"] = (
                "Passed"
            )

    summary["review_required"] = bool(
        summary["requires_review"] > 0
        or validation is None
        or (
            validation is not None
            and (
                validation.requires_review
                or not validation.can_export
            )
        )
    )

    return summary


# ==========================================================
# 10. GENERATE SUMMARY DATAFRAME
# ==========================================================

def build_summary_dataframe(
    result: MigrationResult,
    summary: dict[str, Any],
) -> pd.DataFrame:
    """Create a readable summary table for Excel export."""

    records = []

    def add(section, metric, value, description=""):

        records.append({
            "Section": section,
            "Metric": metric,
            "Value": value,
            "Description": description,
        })

    config = result.config

    # ------------------------------------------------------
    # Report metadata
    # ------------------------------------------------------

    add(
        "Report Information",
        "Report Version",
        REPORT_VERSION,
    )

    add(
        "Report Information",
        "Report Type",
        "ERP Migration Matching Report",
    )

    # ------------------------------------------------------
    # Workbook information
    # ------------------------------------------------------

    workbook_information = (
        (
            "Source Workbook",
            result.source_filename,
        ),
        (
            "Source Worksheet",
            result.source_sheet_name,
        ),
        (
            "Destination Workbook",
            result.destination_filename,
        ),
        (
            "Destination Worksheet",
            result.destination_sheet_name,
        ),
        (
            "Mapping Workbook",
            result.mapping_filename,
        ),
        (
            "Mapping Worksheet",
            result.mapping_sheet_name,
        ),
    )

    for metric, value in workbook_information:

        add(
            "Workbook Information",
            metric,
            value,
        )

    # ------------------------------------------------------
    # Migration configuration
    # ------------------------------------------------------

    configuration = (
        (
            "Source Comparison Column",
            config.source_compare_column,
        ),
        (
            "Source Retrieval Column",
            config.source_retrieve_column,
        ),
        (
            "Destination Comparison Column",
            config.destination_compare_column,
        ),
        (
            "Destination Target Column",
            config.destination_target_column,
        ),
        (
            "Mapping Old Column",
            config.mapping_old_column,
        ),
        (
            "Mapping New Column",
            config.mapping_new_column,
        ),
        (
            "Overwrite Existing Values",
            config.overwrite_existing,
        ),
        (
            "Normalize Case",
            config.normalization.normalize_case,
        ),
        (
            "Trim Whitespace",
            config.normalization.trim_whitespace,
        ),
        (
            "Normalize Internal Spaces",
            config.normalization.normalize_internal_spaces,
        ),
        (
            "Normalize Unicode",
            config.normalization.normalize_unicode,
        ),
    )

    for metric, value in configuration:

        add(
            "Migration Configuration",
            metric,
            value,
        )

    # ------------------------------------------------------
    # Key migration statistics
    # ------------------------------------------------------

    statistics = (
        (
            "total_records",
            "Total Destination Records",
            "All processed destination rows.",
        ),
        (
            "exact_matches",
            "Exact Matches",
            "Successfully matched directly with source.",
        ),
        (
            "mapping_matches",
            "Mapping Matches",
            "Successfully matched through mapping.",
        ),
        (
            "total_matched",
            "Total Matched Records",
            "Exact matches plus mapping matches.",
        ),
        (
            "existing_preserved",
            "Existing Values Preserved",
            "Existing target values intentionally retained.",
        ),
        (
            "unmatched_records",
            "Unmatched Records",
            "No successful direct or mapping match.",
        ),
        (
            "ambiguous_records",
            "Ambiguous Records",
            "Conflicting matching possibilities.",
        ),
        (
            "requires_review",
            "Unresolved Records",
            "Records requiring matching review.",
        ),
        (
            "resolved_records",
            "Resolved Records",
            "Matched records plus preserved existing values.",
        ),
        (
            "success_rate",
            "Matching Rate (%)",
            "Matched records divided by all destination records.",
        ),
        (
            "resolved_rate",
            "Resolved Rate (%)",
            "Resolved records divided by all destination records.",
        ),
    )

    for key, metric, description in statistics:

        add(
            "Migration Statistics",
            metric,
            summary[key],
            description,
        )

    # ------------------------------------------------------
    # Destination update statistics
    # ------------------------------------------------------

    update_statistics = (
        (
            "updated_cells",
            "Approved Cell Updates",
        ),
        (
            "filled_blank_cells",
            "Blank Cells Filled",
        ),
        (
            "overwritten_cells",
            "Existing Cells Overwritten",
        ),
        (
            "matched_without_change",
            "Matched Without Change",
        ),
        (
            "unchanged_records",
            "Unchanged Destination Records",
        ),
        (
            "update_rate",
            "Update Rate (%)",
        ),
    )

    for key, metric in update_statistics:

        add(
            "Destination Updates",
            metric,
            summary[key],
        )

    # ------------------------------------------------------
    # Additional matching statuses
    # ------------------------------------------------------

    for status in MIGRATION_STATUSES:

        count = sum(
            row.status == status
            for row in result.row_results
        )

        add(
            "Status Breakdown",
            status,
            count,
        )

    # ------------------------------------------------------
    # Duplicate tracking
    # ------------------------------------------------------

    duplicate_statistics = (
        (
            "duplicate_destination_keys",
            "Duplicate Destination Key Groups",
        ),
        (
            "duplicate_destination_rows",
            "Rows In Duplicate Destination Groups",
        ),
        (
            "matches_with_source_duplicates",
            "Matches With Source Duplicates",
        ),
        (
            "matches_with_mapping_duplicates",
            "Matches With Mapping Duplicates",
        ),
        (
            "records_with_duplicates",
            "Records With Any Duplicate Indicators",
        ),
    )

    for key, metric in duplicate_statistics:

        add(
            "Duplicate Statistics",
            metric,
            summary[key],
        )

    # ------------------------------------------------------
    # Source index diagnostics
    # ------------------------------------------------------

    for key, value in result.source_index_summary.items():

        add(
            "Source Data Quality",
            key.replace("_", " ").title(),
            value,
        )

    # ------------------------------------------------------
    # Mapping index diagnostics
    # ------------------------------------------------------

    for key, value in result.mapping_index_summary.items():

        add(
            "Mapping Data Quality",
            key.replace("_", " ").title(),
            value,
        )

    # ------------------------------------------------------
    # Validation information
    # ------------------------------------------------------

    validation_statistics = (
        (
            "validation_available",
            "Validation Available",
        ),
        (
            "validation_status",
            "Validation Status",
        ),
        (
            "validation_errors",
            "Validation Errors",
        ),
        (
            "validation_warnings",
            "Validation Warnings",
        ),
        (
            "validation_information",
            "Informational Findings",
        ),
        (
            "validation_can_export",
            "Validation Export Eligibility",
        ),
        (
            "validation_requires_review",
            "Validation Warnings Require Review",
        ),
        (
            "review_required",
            "Overall Review Required",
        ),
    )

    for key, metric in validation_statistics:

        value = summary[key]

        if value is None:

            value = "Not Available"

        add(
            "Validation",
            metric,
            value,
        )

    add(
        "Important Notes",
        "Export Authorization",
        "Separate verification required",
        (
            "The report does not authorize workbook export. "
            "Validation must be enforced before export."
        ),
    )

    add(
        "Important Notes",
        "ERPNext Import Acceptance",
        "Server validation required",
        (
            "Local validation does not guarantee "
            "ERPNext import acceptance."
        ),
    )

    return pd.DataFrame(
        records,
        columns=SUMMARY_COLUMNS,
        dtype=object,
    )


# ==========================================================
# 11. GENERATE VALIDATION ISSUE REPORT
# ==========================================================

def build_validation_report(
    validation: MigrationValidationResult | None,
) -> pd.DataFrame:
    """Create the separate validation findings table."""

    if validation is None:

        return pd.DataFrame(
            columns=VALIDATION_ISSUE_COLUMNS,
            dtype=object,
        )

    frame = validation.to_dataframe()

    return frame.reindex(
        columns=VALIDATION_ISSUE_COLUMNS
    ).copy(deep=True)


# ==========================================================
# 12. GENERATE MAPPING ISSUE REPORT
# ==========================================================

def build_mapping_issues_report(
    result: MigrationResult,
) -> pd.DataFrame:
    """Prepare invalid, duplicate and conflicting mappings."""

    records = []

    for issue in result.mapping_issues:

        records.append({

            "Issue Type":
                issue.issue_type,

            "Mapping Workbook":
                result.mapping_filename,

            "Mapping Worksheet":
                result.mapping_sheet_name,

            "Mapping Excel Rows":
                format_excel_rows(
                    issue.excel_rows
                ),

            "Affected Row Count":
                len(set(issue.excel_rows)),

            "Old Value":
                issue.old_value,

            "New Value":
                issue.new_value,

            "Details":
                issue.details,
        })

    return pd.DataFrame(
        records,
        columns=MAPPING_ISSUE_COLUMNS,
        dtype=object,
    )


# ==========================================================
# 13. VALIDATE REPORT FILTER OPTIONS
# ==========================================================

def validate_report_filter(
    filters: ReportFilter,
) -> None:
    """Reject unsupported or conflicting report filters."""

    if not isinstance(filters, ReportFilter):

        raise MatchReportError(
            "Invalid report filter."
        )

    if not isinstance(filters.statuses, tuple):

        raise MatchReportError(
            "Report statuses must be supplied as a tuple."
        )

    if not isinstance(filters.methods, tuple):

        raise MatchReportError(
            "Report methods must be supplied as a tuple."
        )

    for status in filters.statuses:

        if status not in MIGRATION_STATUSES:

            raise MatchReportError(
                f"Unknown matching status: {status}."
            )

    for method in filters.methods:

        if method not in SUPPORTED_METHODS:

            raise MatchReportError(
                f"Unknown matching method: {method}."
            )

    boolean_fields = (
        "updated_only",
        "unchanged_only",
        "duplicates_only",
        "review_only",
    )

    for field in boolean_fields:

        if type(getattr(filters, field)) is not bool:

            raise MatchReportError(
                f"{field} must be boolean."
            )

    if (
        filters.updated_only
        and filters.unchanged_only
    ):

        raise MatchReportError(
            "Updated-only and unchanged-only filters "
            "cannot be enabled simultaneously."
        )

    if not isinstance(filters.search_text, str):

        raise MatchReportError(
            "Report search text must be a string."
        )


# ==========================================================
# 14. FILTER DETAILED REPORT
# ==========================================================

def filter_report_dataframe(
    dataframe: pd.DataFrame,
    filters: ReportFilter = DEFAULT_REPORT_FILTER,
) -> pd.DataFrame:
    """
    Apply multiple report filters.

    Filter groups use AND logic.

    Multiple selected statuses or methods
    within the same group use OR logic.

    Search is case-insensitive and literal,
    not a regular expression.
    """

    validate_report_filter(filters)

    if not isinstance(dataframe, pd.DataFrame):

        raise MatchReportError(
            "A valid report DataFrame is required."
        )

    if not set(DETAIL_COLUMNS).issubset(
        dataframe.columns
    ):

        raise MatchReportError(
            "The supplied DataFrame is not a detailed report."
        )

    if not dataframe.columns.is_unique:

        raise MatchReportError(
            "Report contains duplicate column names."
        )

    mask = pd.Series(
        True,
        index=dataframe.index,
        dtype=bool,
    )

    if filters.statuses:

        mask &= dataframe[
            "Matching Status"
        ].isin(filters.statuses)

    if filters.methods:

        mask &= dataframe[
            "Matching Method"
        ].isin(filters.methods)

    if filters.updated_only:

        mask &= dataframe[
            "Write Required"
        ].eq(True)

    if filters.unchanged_only:

        mask &= dataframe[
            "Write Required"
        ].eq(False)

    if filters.duplicates_only:

        mask &= dataframe[
            "Has Duplicates"
        ].eq(True)

    if filters.review_only:

        mask &= dataframe[
            "Requires Review"
        ].eq(True)

    search_text = (
        filters.search_text.strip().casefold()
    )

    if search_text:

        search_mask = pd.Series(
            False,
            index=dataframe.index,
            dtype=bool,
        )

        def searchable_value(value):

            if is_missing_value(value):

                return ""

            return str(value).casefold()

        for column in SEARCH_COLUMNS:

            text_values = dataframe[column].map(
                searchable_value
            )

            search_mask |= text_values.str.contains(
                search_text,
                regex=False,
                na=False,
            )

        mask &= search_mask

    return dataframe.loc[
        mask
    ].copy(deep=True).reset_index(drop=True)


# ==========================================================
# 15. COMPLETE MATCHING REPORT GENERATION
# ==========================================================

def generate_match_report(
    result: MigrationResult,
    validation: MigrationValidationResult | None = None,
) -> MatchReport:
    """
    Generate the complete migration matching report.

    Reports may also be generated for blocked
    migrations so that users can review the issues.

    Generating a report does not authorize
    creation of the ERPNext import workbook.
    """

    validate_report_input(
        result,
        validation,
    )

    summary = build_report_summary(
        result,
        validation,
    )

    detailed_dataframe = build_detailed_report(
        result,
    )

    summary_dataframe = build_summary_dataframe(
        result,
        summary,
    )

    validation_dataframe = build_validation_report(
        validation,
    )

    mapping_issues_dataframe = build_mapping_issues_report(
        result,
    )

    report = MatchReport(
        report_version=REPORT_VERSION,
        summary=summary,
        summary_dataframe=summary_dataframe,
        detailed_dataframe=detailed_dataframe,
        validation_dataframe=validation_dataframe,
        mapping_issues_dataframe=mapping_issues_dataframe,
    )

    logger.info(
        "Matching report generated. "
        "Records=%d, matched=%d, updated=%d, "
        "unmatched=%d, ambiguous=%d",
        report.total_records,
        report.total_matched,
        report.total_updated,
        report.total_unmatched,
        report.total_ambiguous,
    )

    return report


# ==========================================================
# 16. DASHBOARD KPI PREPARATION
# ==========================================================

def get_report_kpis(
    report: MatchReport,
) -> dict[str, Any]:
    """Return the primary metrics for the Streamlit dashboard."""

    if not isinstance(report, MatchReport):

        raise MatchReportError(
            "A valid MatchReport is required."
        )

    summary = report.summary

    return {
        "total_records":
            summary["total_records"],

        "exact_matches":
            summary["exact_matches"],

        "mapping_matches":
            summary["mapping_matches"],

        "total_matched":
            summary["total_matched"],

        "updated_cells":
            summary["updated_cells"],

        "existing_preserved":
            summary["existing_preserved"],

        "unmatched_records":
            summary["unmatched_records"],

        "ambiguous_records":
            summary["ambiguous_records"],

        "unresolved_records":
            summary["requires_review"],

        "records_with_duplicates":
            summary["records_with_duplicates"],

        "success_rate":
            summary["success_rate"],

        "resolved_rate":
            summary["resolved_rate"],

        "update_rate":
            summary["update_rate"],

        "validation_errors":
            summary["validation_errors"],

        "validation_warnings":
            summary["validation_warnings"],

        "validation_status":
            summary["validation_status"],

        "review_required":
            summary["review_required"],
    }


# ==========================================================
# 17. MATCHING STATUS DISTRIBUTION
# ==========================================================

def get_status_distribution(
    report: MatchReport,
    include_zero_counts: bool = False,
) -> pd.DataFrame:
    """Prepare matching status counts for dashboard charts."""

    if not isinstance(report, MatchReport):

        raise MatchReportError(
            "A valid MatchReport is required."
        )

    if type(include_zero_counts) is not bool:

        raise MatchReportError(
            "include_zero_counts must be boolean."
        )

    counts = report.detailed_dataframe[
        "Matching Status"
    ].value_counts().to_dict()

    total = report.total_records

    records = []

    for status in MIGRATION_STATUSES:

        count = int(
            counts.get(status, 0)
        )

        if count == 0 and not include_zero_counts:

            continue

        records.append({
            "Matching Status": status,

            "Records": count,

            "Percentage": (
                round(count / total * 100, 2)
                if total
                else 0.0
            ),
        })

    return pd.DataFrame(
        records,
        columns=(
            "Matching Status",
            "Records",
            "Percentage",
        ),
    )