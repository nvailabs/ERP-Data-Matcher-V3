"""
ERP Matcher - Detailed Matching Results Dashboard.

Step 5.4.1 - Detailed Matching Results and Report Interface.

Responsibilities:
- Generate reports using the existing match_report backend.
- Display migration KPIs and matching status distribution.
- Display detailed record-level matching results.
- Provide search, filtering and pagination.
- Identify exact, mapping, unmatched and ambiguous records.
- Identify duplicate records.
- Display original and updated destination values.
- Display source and mapping provenance.
- Display validation findings and mapping issues.
- Preview the updated destination worksheet.
- Manage the current matching report in session state.
- Prevent outdated report retrieval.
- Assess export readiness.

This module does not execute another migration,
modify Excel files or authorize Excel export.
"""

from __future__ import annotations

import hashlib
import logging
import math
import sys

from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st


# ==========================================================
# 1. PROJECT IMPORT PATH
# ==========================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


# ==========================================================
# 2. PROJECT IMPORTS
# ==========================================================

from config.settings import (
    APP_NAME,
    APP_VERSION,
)

from core.excel_reader import (
    ExcelReaderError,
)

from core.name_matcher import (
    is_missing_value,
)

from core.mapping_engine import (
    MigrationConfig,
    MigrationResult,
)

from core.validator import (
    MigrationValidationResult,
)

from core.match_report import (
    MatchReport,
    MatchReportError,
    ReportFilter,
    DEFAULT_REPORT_FILTER,
    generate_match_report,
    get_report_kpis,
    get_status_distribution,
)

from core.matching_configuration import (
    load_sample_inputs,
    render_matching_configuration,
    get_confirmed_configuration,
)

from core.migration_execution import (
    MigrationExecutionResult,
    MATCH_REPORT_KEY,
    EXPORT_RESULT_KEY,
    MIGRATION_RESULT_KEY,
    VALIDATION_RESULT_KEY,
    WARNINGS_ACKNOWLEDGED_KEY,
    COMPLETED_EXECUTION_STATUSES,
    render_migration_execution,
    get_current_execution,
)


logger = logging.getLogger(
    "erp_matcher.results_dashboard"
)


# ==========================================================
# 3. MODULE CONSTANTS
# ==========================================================

SESSION_PREFIX = "excel_matching_"

REPORT_CONTEXT_KEY = (
    SESSION_PREFIX + "report_context"
)

REPORT_WIDGET_PREFIX = (
    SESSION_PREFIX + "report_widget_"
)

DEFAULT_PAGE_SIZE = 50

PAGE_SIZE_OPTIONS = (
    25,
    50,
    100,
    250,
    500,
)

REPORT_VIEW_ALL = "All records"

REPORT_VIEW_EXACT = "Exact matches"

REPORT_VIEW_MAPPING = "Mapping matches"

REPORT_VIEW_UNMATCHED = "Unmatched records"

REPORT_VIEW_AMBIGUOUS = "Ambiguous records"

REPORT_VIEW_REVIEW = "Review required"

REPORT_VIEW_UPDATED = "Updated records"

REPORT_VIEW_PRESERVED = "Existing values preserved"

REPORT_VIEW_DUPLICATES = "Duplicate records"

REPORT_VIEWS = (
    REPORT_VIEW_ALL,
    REPORT_VIEW_EXACT,
    REPORT_VIEW_MAPPING,
    REPORT_VIEW_UNMATCHED,
    REPORT_VIEW_AMBIGUOUS,
    REPORT_VIEW_REVIEW,
    REPORT_VIEW_UPDATED,
    REPORT_VIEW_PRESERVED,
    REPORT_VIEW_DUPLICATES,
)

COMPACT_REPORT_COLUMNS = (
    "Destination Excel Row",
    "Destination Comparison Value",
    "Original Destination Value",
    "Final Destination Value",
    "Retrieved Source Value",
    "Matching Status",
    "Matching Method",
    "Write Required",
    "Requires Review",
    "Has Duplicates",
)

PROVENANCE_REPORT_COLUMNS = (
    "Destination Workbook",
    "Destination Worksheet",
    "Destination Excel Row",
    "Destination Comparison Column",
    "Destination Comparison Value",
    "Destination Target Column",
    "Target Excel Column",
    "Original Destination Value",
    "Final Destination Value",
    "Retrieved Source Value",
    "Matching Status",
    "Matching Method",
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
    "Details",
)

DUPLICATE_REPORT_COLUMNS = (
    "Destination Excel Row",
    "Destination Comparison Value",
    "Matching Status",
    "Matching Method",
    "Source Duplicate Count",
    "Source Excel Rows",
    "Mapping Duplicate Count",
    "Mapping Excel Rows",
    "Destination Duplicate Count",
    "Destination Duplicate Rows",
    "Details",
)

REPORT_COLUMN_LAYOUTS = (
    "Compact",
    "Full report",
    "Provenance",
    "Duplicate analysis",
)


# ==========================================================
# 4. CUSTOM DASHBOARD EXCEPTION
# ==========================================================

class ResultsDashboardError(ValueError):
    """Raised when the current matching report is invalid."""


# ==========================================================
# 5. EXECUTION VALIDATION
# ==========================================================

def validate_report_execution(
    execution: MigrationExecutionResult,
) -> None:
    """
    Validate an execution before generating its report.

    The execution wrapper is checked structurally to avoid
    standalone Streamlit class identity problems.
    """

    required_attributes = (
        "execution_id",
        "input_signature",
        "config",
        "validation_options",
        "result",
        "validation",
        "status",
    )

    if execution is None:

        raise ResultsDashboardError(
            "A completed migration execution is required."
        )

    if not all(
        hasattr(execution, attribute)
        for attribute in required_attributes
    ):

        raise ResultsDashboardError(
            "Invalid migration execution structure."
        )

    if not execution.execution_id:

        raise ResultsDashboardError(
            "Migration execution ID is missing."
        )

    if execution.status not in COMPLETED_EXECUTION_STATUSES:

        raise ResultsDashboardError(
            "Migration processing has not completed."
        )

    if not isinstance(
        execution.result,
        MigrationResult,
    ):

        raise ResultsDashboardError(
            "The migration result is invalid."
        )

    if not isinstance(
        execution.validation,
        MigrationValidationResult,
    ):

        raise ResultsDashboardError(
            "Migration validation results are unavailable."
        )

    if execution.result.config != execution.config:

        raise ResultsDashboardError(
            "Migration result configuration is inconsistent."
        )

    if execution.result.total_records != len(
        execution.result.row_results
    ):

        raise ResultsDashboardError(
            "Migration result record count is inconsistent."
        )


# ==========================================================
# 6. REPORT CONTEXT SIGNATURE
# ==========================================================

def build_report_context(
    execution: MigrationExecutionResult,
) -> tuple:
    """
    Identify the execution associated with a report.

    Include the execution ID, workbook signature,
    configuration and validation options.
    """

    validate_report_execution(execution)

    return (
        execution.execution_id,
        execution.input_signature,
        execution.config,
        execution.validation_options,
    )


# ==========================================================
# 7. GENERATE MATCHING REPORT
# ==========================================================

def build_results_report(
    execution: MigrationExecutionResult,
) -> MatchReport:
    """
    Generate the matching report using the tested backend.

    This function does not depend on Streamlit session state.
    """

    validate_report_execution(execution)

    report = generate_match_report(
        result=execution.result,
        validation=execution.validation,
    )

    if not isinstance(
        report,
        MatchReport,
    ):

        raise ResultsDashboardError(
            "The matching report generator returned "
            "an invalid report."
        )

    if report.total_records != execution.total_records:

        raise ResultsDashboardError(
            "Matching report and migration record counts "
            "do not agree."
        )

    if report.total_updated != execution.total_updates:

        raise ResultsDashboardError(
            "Matching report and migration update counts "
            "do not agree."
        )

    if (
        report.validation_can_export
        != execution.validation.can_export
    ):

        raise ResultsDashboardError(
            "Matching report validation status "
            "does not agree with the migration result."
        )

    logger.info(
        "Matching report generated. "
        "ExecutionID=%s, records=%d, updates=%d",
        execution.execution_id,
        report.total_records,
        report.total_updated,
    )

    return report


# ==========================================================
# 8. CURRENT EXECUTION VERIFICATION
# ==========================================================

def resolve_report_execution(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> MigrationExecutionResult:
    """
    Retrieve the current execution from the execution module.

    Do not accept an old execution merely because its
    workbook names or column configuration match.
    """

    execution = get_current_execution(
        inputs,
        config,
    )

    validate_report_execution(
        execution
    )

    if (
        st.session_state.get(MIGRATION_RESULT_KEY)
        is not execution.result
    ):

        raise ResultsDashboardError(
            "The migration result has been invalidated."
        )

    if (
        st.session_state.get(VALIDATION_RESULT_KEY)
        is not execution.validation
    ):

        raise ResultsDashboardError(
            "The migration validation has been invalidated."
        )

    return execution


# ==========================================================
# 9. REPORT STATE INVALIDATION
# ==========================================================

def clear_report_state() -> None:
    """
    Clear the current report and dependent export state.

    Migration results and historical statistics are retained.
    """

    st.session_state[
        MATCH_REPORT_KEY
    ] = None

    st.session_state.pop(
        REPORT_CONTEXT_KEY,
        None,
    )

    st.session_state[
        EXPORT_RESULT_KEY
    ] = None

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = False


def synchronize_report_state() -> None:
    """
    Remove report context when the upstream report,
    migration result or validation result is cleared.
    """

    report = st.session_state.get(
        MATCH_REPORT_KEY
    )

    migration = st.session_state.get(
        MIGRATION_RESULT_KEY
    )

    validation = st.session_state.get(
        VALIDATION_RESULT_KEY
    )

    if (
        report is None
        or migration is None
        or validation is None
    ):

        st.session_state.pop(
            REPORT_CONTEXT_KEY,
            None,
        )

        if report is not None:
            clear_report_state()


# ==========================================================
# 10. INITIALIZE CURRENT MATCHING REPORT
# ==========================================================

def get_or_create_report(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> MatchReport:
    """
    Generate a report once for the current execution.

    Ordinary Streamlit reruns reuse the stored report.
    """

    synchronize_report_state()

    execution = resolve_report_execution(
        inputs,
        config,
    )

    context = build_report_context(
        execution
    )

    stored_report = st.session_state.get(
        MATCH_REPORT_KEY
    )

    stored_context = st.session_state.get(
        REPORT_CONTEXT_KEY
    )

    expected_context = (
        context,
        id(execution.result),
        id(execution.validation),
    )

    if (
        isinstance(stored_report, MatchReport)
        and stored_context == expected_context
    ):

        return stored_report

    clear_report_state()

    report = build_results_report(
        execution
    )

    # Recheck the execution before publishing the report.

    current_execution = resolve_report_execution(
        inputs,
        config,
    )

    if (
        build_report_context(current_execution) != context
        or current_execution.result is not execution.result
        or current_execution.validation is not execution.validation
    ):

        raise ResultsDashboardError(
            "Migration execution changed during "
            "matching report generation."
        )

    st.session_state[
        MATCH_REPORT_KEY
    ] = report

    st.session_state[
        REPORT_CONTEXT_KEY
    ] = expected_context

    return report


# ==========================================================
# 11. RETRIEVE CURRENT REPORT
# ==========================================================

def get_current_report(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> MatchReport:
    """
    Return an existing report for the current execution.

    Do not generate a new report in this retrieval function.
    """

    execution = resolve_report_execution(
        inputs,
        config,
    )

    report = st.session_state.get(
        MATCH_REPORT_KEY
    )

    context = st.session_state.get(
        REPORT_CONTEXT_KEY
    )

    expected_context = (
        build_report_context(execution),
        id(execution.result),
        id(execution.validation),
    )

    if not isinstance(
        report,
        MatchReport,
    ):

        raise ResultsDashboardError(
            "A matching report has not been generated."
        )

    if context != expected_context:

        raise ResultsDashboardError(
            "The matching report belongs to "
            "an outdated migration execution."
        )

    if report.total_records != execution.total_records:

        raise ResultsDashboardError(
            "Matching report record count is inconsistent."
        )

    if report.total_updated != execution.total_updates:

        raise ResultsDashboardError(
            "Matching report update count is inconsistent."
        )

    return report


# ==========================================================
# 12. WIDGET KEYS
# ==========================================================

def get_report_widget_key(
    execution: MigrationExecutionResult,
    name: str,
) -> str:
    """Create a widget key scoped to one execution."""

    return (
        REPORT_WIDGET_PREFIX
        + execution.execution_id
        + "_"
        + name
    )


def clear_old_report_widgets(
    execution: MigrationExecutionResult,
) -> None:
    """Remove widget keys associated with earlier jobs."""

    current_prefix = (
        REPORT_WIDGET_PREFIX
        + execution.execution_id
        + "_"
    )

    for key in list(st.session_state.keys()):

        if (
            key.startswith(REPORT_WIDGET_PREFIX)
            and not key.startswith(current_prefix)
        ):

            del st.session_state[key]


# ==========================================================
# 13. REPORT VIEW PRESETS
# ==========================================================

def get_view_filter_values(
    view: str,
) -> dict[str, Any]:
    """Convert a report view into backend filter values."""

    values = {
        "statuses": (),
        "methods": (),
        "updated_only": False,
        "unchanged_only": False,
        "duplicates_only": False,
        "review_only": False,
    }

    if view == REPORT_VIEW_EXACT:

        values["statuses"] = ("Exact Match",)

    elif view == REPORT_VIEW_MAPPING:

        values["statuses"] = ("Mapping Match",)

    elif view == REPORT_VIEW_UNMATCHED:

        values["statuses"] = ("Unmatched",)

    elif view == REPORT_VIEW_AMBIGUOUS:

        values["statuses"] = ("Ambiguous",)

    elif view == REPORT_VIEW_REVIEW:

        values["review_only"] = True

    elif view == REPORT_VIEW_UPDATED:

        values["updated_only"] = True

    elif view == REPORT_VIEW_PRESERVED:

        values["statuses"] = (
            "Existing Value Preserved",
        )

    elif view == REPORT_VIEW_DUPLICATES:

        values["duplicates_only"] = True

    elif view != REPORT_VIEW_ALL:

        raise ResultsDashboardError(
            f"Unknown matching report view: {view}"
        )

    return values


# ==========================================================
# 14. BUILD REPORT FILTER
# ==========================================================

def build_dashboard_filter(
    view: str = REPORT_VIEW_ALL,
    statuses: tuple[str, ...] = (),
    methods: tuple[str, ...] = (),
    updated_only: bool = False,
    unchanged_only: bool = False,
    duplicates_only: bool = False,
    review_only: bool = False,
    search_text: str = "",
) -> ReportFilter:
    """
    Combine report presets and advanced filters.

    Explicit advanced status selections must be
    compatible with the selected preset.
    """

    if updated_only and unchanged_only:

        raise ResultsDashboardError(
            "Updated-only and unchanged-only filters "
            "cannot be enabled together."
        )

    preset = get_view_filter_values(
        view
    )

    preset_statuses = preset["statuses"]

    if preset_statuses and statuses:

        combined_statuses = tuple(
            status
            for status in statuses
            if status in preset_statuses
        )

        if not combined_statuses:

            raise ResultsDashboardError(
                "Selected statuses conflict with "
                "the current report view."
            )

    else:

        combined_statuses = (
            preset_statuses or statuses
        )

    combined_updated = (
        preset["updated_only"]
        or updated_only
    )

    combined_unchanged = (
        preset["unchanged_only"]
        or unchanged_only
    )

    if combined_updated and combined_unchanged:

        raise ResultsDashboardError(
            "The selected report view conflicts "
            "with the update filter."
        )

    return ReportFilter(
        statuses=combined_statuses,
        methods=methods,
        updated_only=combined_updated,
        unchanged_only=combined_unchanged,
        duplicates_only=(
            preset["duplicates_only"]
            or duplicates_only
        ),
        review_only=(
            preset["review_only"]
            or review_only
        ),
        search_text=search_text.strip(),
    )


# ==========================================================
# 15. FILTER MATCHING REPORT
# ==========================================================

def get_filtered_report(
    report: MatchReport,
    filters: ReportFilter = DEFAULT_REPORT_FILTER,
) -> pd.DataFrame:
    """Use the existing matching report filtering engine."""

    if not isinstance(
        report,
        MatchReport,
    ):

        raise ResultsDashboardError(
            "A valid matching report is required."
        )

    return report.get_detailed_report(
        filters
    )


# ==========================================================
# 16. REPORT COLUMN LAYOUT
# ==========================================================

def get_display_columns(
    dataframe: pd.DataFrame,
    layout: str,
) -> tuple[str, ...]:
    """Return columns for the selected display layout."""

    if layout == "Full report":

        return tuple(
            dataframe.columns
        )

    layouts = {
        "Compact":
            COMPACT_REPORT_COLUMNS,

        "Provenance":
            PROVENANCE_REPORT_COLUMNS,

        "Duplicate analysis":
            DUPLICATE_REPORT_COLUMNS,
    }

    if layout not in layouts:

        raise ResultsDashboardError(
            f"Unknown report layout: {layout}"
        )

    return tuple(
        column
        for column in layouts[layout]
        if column in dataframe.columns
    )


# ==========================================================
# 17. PAGINATION
# ==========================================================

def calculate_total_pages(
    total_records: int,
    page_size: int,
) -> int:
    """Calculate the number of available result pages."""

    if total_records < 0:

        raise ResultsDashboardError(
            "Record count cannot be negative."
        )

    if type(page_size) is not int or page_size <= 0:

        raise ResultsDashboardError(
            "Page size must be a positive integer."
        )

    return max(
        1,
        math.ceil(total_records / page_size),
    )


def paginate_dataframe(
    dataframe: pd.DataFrame,
    page_number: int,
    page_size: int,
) -> pd.DataFrame:
    """Return a copy of one page of report records."""

    if type(page_number) is not int:

        raise ResultsDashboardError(
            "Page number must be an integer."
        )

    total_pages = calculate_total_pages(
        len(dataframe),
        page_size,
    )

    if not 1 <= page_number <= total_pages:

        raise ResultsDashboardError(
            "Page number is outside the available range."
        )

    start = (
        page_number - 1
    ) * page_size

    end = start + page_size

    return dataframe.iloc[
        start:end
    ].copy()


# ==========================================================
# 18. DISPLAY-SAFE VALUES
# ==========================================================

def prepare_display_dataframe(
    dataframe: pd.DataFrame,
    preserve_index: bool = False,
) -> pd.DataFrame:
    """
    Prepare a display-only DataFrame.

    Mixed Excel values are converted to strings only
    in the UI copy. Original migration data is unchanged.
    """

    display = dataframe.copy(
        deep=True
    )

    def display_value(value):

        if isinstance(value, str):
            return value

        if is_missing_value(value):
            return ""

        return str(value)

    for column in display.columns:

        display[column] = display[column].map(
            display_value
        )

    if preserve_index:

        display.index.name = "Excel Row"

    return display


# ==========================================================
# 19. PAGE HEADER
# ==========================================================

def render_results_header() -> None:
    """Render the detailed results dashboard header."""

    html = (
        '<div style="'
        'background:linear-gradient(120deg,'
        '#102b20,#111827);'
        'border:1px solid #244438;'
        'border-radius:14px;'
        'padding:22px;'
        'margin-bottom:20px;">'

        '<div style="'
        'color:#86efac;'
        'font-size:11px;'
        'font-weight:700;'
        'letter-spacing:1.5px;">'
        'STEP 04 - REVIEW'
        '</div>'

        '<h2 style="'
        'color:#f0fdf4;'
        'margin:8px 0;">'
        'Matching results dashboard'
        '</h2>'

        '<p style="'
        'color:#a7b8b0;'
        'font-size:14px;'
        'margin:0;">'
        'Review matching outcomes, proposed updates, '
        'record provenance and validation findings '
        'before generating Excel output files.'
        '</p>'

        '</div>'
    )

    st.markdown(
        html,
        unsafe_allow_html=True,
    )


# ==========================================================
# 20. KPI METRIC HELPER
# ==========================================================

def render_metric_grid(
    metrics: tuple,
    column_count: int = 4,
) -> None:
    """Render metrics in a consistent grid."""

    columns = st.columns(
        column_count
    )

    for index, (label, value) in enumerate(metrics):

        with columns[index % column_count]:

            with st.container(border=True):

                st.metric(
                    label,
                    value,
                )


# ==========================================================
# 21. MATCHING KPIs
# ==========================================================

def render_matching_kpis(
    report: MatchReport,
) -> None:
    """Display primary and secondary matching KPIs."""

    kpis = get_report_kpis(
        report
    )

    st.markdown(
        "### 1. Matching performance"
    )

    primary_metrics = (
        (
            "Total records",
            f'{kpis["total_records"]:,}',
        ),
        (
            "Matched records",
            f'{kpis["total_matched"]:,}',
        ),
        (
            "Proposed cell updates",
            f'{kpis["updated_cells"]:,}',
        ),
        (
            "Matching success rate",
            f'{kpis["success_rate"]:.2f}%',
        ),
    )

    render_metric_grid(
        primary_metrics,
        column_count=4,
    )

    secondary_metrics = (
        (
            "Exact matches",
            f'{kpis["exact_matches"]:,}',
        ),
        (
            "Mapping matches",
            f'{kpis["mapping_matches"]:,}',
        ),
        (
            "Existing values preserved",
            f'{kpis["existing_preserved"]:,}',
        ),
        (
            "Unmatched records",
            f'{kpis["unmatched_records"]:,}',
        ),
        (
            "Ambiguous records",
            f'{kpis["ambiguous_records"]:,}',
        ),
        (
            "Records requiring review",
            f'{kpis["unresolved_records"]:,}',
        ),
        (
            "Records with duplicates",
            f'{kpis["records_with_duplicates"]:,}',
        ),
        (
            "Resolved rate",
            f'{kpis["resolved_rate"]:.2f}%',
        ),
    )

    render_metric_grid(
        secondary_metrics,
        column_count=4,
    )

    with st.expander(
        "Understand matching performance indicators"
    ):

        st.markdown(
            """
**Matching success rate**

Exact and mapping matched records divided by
the total destination record count.

**Resolved rate**

Matched records and intentionally preserved
existing records divided by total records.

**Proposed cell updates**

The number of destination cells scheduled
for modification.

**Records with duplicates**

Records associated with repeated source,
mapping or destination comparison values.

Duplicate destination comparison values may
be normal in transactional ERP workbooks.
"""
        )

    st.caption(
        "Duplicate indicators can overlap with matching "
        "statuses and should not be added to the total "
        "record count."
    )


# ==========================================================
# 22. MATCHING STATUS DISTRIBUTION
# ==========================================================

def render_status_distribution(
    report: MatchReport,
) -> None:
    """Display matching outcomes using the backend report."""

    st.markdown(
        "### 2. Matching outcome distribution"
    )

    distribution = get_status_distribution(
        report,
        include_zero_counts=False,
    )

    if distribution.empty:

        st.info(
            "No matching status distribution is available."
        )

        return

    chart_data = distribution[
        ["Matching Status", "Records"]
    ].set_index(
        "Matching Status"
    )

    st.bar_chart(
        chart_data,
        color="#22c55e",
    )

    st.dataframe(
        distribution,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Records": st.column_config.NumberColumn(
                format="%d"
            ),
            "Percentage": st.column_config.NumberColumn(
                format="%.2f%%"
            ),
        },
    )

    st.caption(
        f'Total classified records: '
        f'{int(distribution["Records"].sum()):,}'
    )


# ==========================================================
# 23. REPORT VIEW COUNTS
# ==========================================================

def get_report_view_counts(
    report: MatchReport,
) -> dict[str, int]:
    """
    Return report view counts without creating separate
    full-sized report copies for every preset.
    """

    summary = report.get_summary()

    return {
        REPORT_VIEW_ALL:
            report.total_records,

        REPORT_VIEW_EXACT:
            int(summary["exact_matches"]),

        REPORT_VIEW_MAPPING:
            int(summary["mapping_matches"]),

        REPORT_VIEW_UNMATCHED:
            int(summary["unmatched_records"]),

        REPORT_VIEW_AMBIGUOUS:
            int(summary["ambiguous_records"]),

        REPORT_VIEW_REVIEW:
            int(summary["requires_review"]),

        REPORT_VIEW_UPDATED:
            report.total_updated,

        REPORT_VIEW_PRESERVED:
            int(summary["existing_preserved"]),

        REPORT_VIEW_DUPLICATES:
            int(summary["records_with_duplicates"]),
    }


# ==========================================================
# 24. FILTER CONTROLS
# ==========================================================

def render_report_filter_controls(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> tuple[ReportFilter, str]:
    """Render report views, search and advanced filters."""

    counts = get_report_view_counts(
        report
    )

    left, right = st.columns([1, 2])

    with left:

        view = st.selectbox(
            "Report view",
            options=REPORT_VIEWS,
            format_func=lambda value: (
                f"{value} ({counts[value]:,})"
            ),
            key=get_report_widget_key(
                execution,
                "view",
            ),
        )

    with right:

        search_text = st.text_input(
            "Search matching records",
            placeholder=(
                "Supplier name, code, status "
                "or Excel row reference"
            ),
            key=get_report_widget_key(
                execution,
                "search",
            ),
            help=(
                "Search is case-insensitive and uses "
                "literal text matching across report fields."
            ),
        )

    preset = get_view_filter_values(
        view
    )

    with st.expander(
        "Advanced report filters",
        expanded=False,
    ):

        dataframe = report.detailed_dataframe

        available_statuses = tuple(
            sorted(
                str(value)
                for value in dataframe[
                    "Matching Status"
                ].dropna().unique()
            )
        )

        available_methods = tuple(
            sorted(
                str(value)
                for value in dataframe[
                    "Matching Method"
                ].dropna().unique()
            )
        )

        first, second = st.columns(2)

        with first:

            if preset["statuses"]:

                statuses = ()

                st.caption(
                    "Matching status is controlled "
                    "by the selected report view."
                )

            else:

                statuses = tuple(
                    st.multiselect(
                        "Matching statuses",
                        options=available_statuses,
                        key=get_report_widget_key(
                            execution,
                            "statuses",
                        ),
                    )
                )

        with second:

            methods = tuple(
                st.multiselect(
                    "Matching methods",
                    options=available_methods,
                    key=get_report_widget_key(
                        execution,
                        "methods",
                    ),
                )
            )

        if preset["updated_only"]:

            update_filter = "Updated records only"

            st.caption(
                "The current report view includes "
                "updated records only."
            )

        else:

            update_filter = st.radio(
                "Cell update filter",
                options=(
                    "All records",
                    "Updated records only",
                    "Unchanged records only",
                ),
                horizontal=True,
                key=get_report_widget_key(
                    execution,
                    "update_filter",
                ),
            )

        first, second = st.columns(2)

        with first:

            if preset["duplicates_only"]:

                duplicates_only = True

                st.caption(
                    "Duplicate filtering is active "
                    "through the selected report view."
                )

            else:

                duplicates_only = st.checkbox(
                    "Records with duplicates only",
                    key=get_report_widget_key(
                        execution,
                        "duplicates_only",
                    ),
                )

        with second:

            if preset["review_only"]:

                review_only = True

                st.caption(
                    "Review-required filtering is active "
                    "through the selected report view."
                )

            else:

                review_only = st.checkbox(
                    "Records requiring review only",
                    key=get_report_widget_key(
                        execution,
                        "review_only",
                    ),
                )

    layout = st.radio(
        "Report column layout",
        options=REPORT_COLUMN_LAYOUTS,
        horizontal=True,
        key=get_report_widget_key(
            execution,
            "layout",
        ),
    )

    filters = build_dashboard_filter(
        view=view,
        statuses=statuses,
        methods=methods,
        updated_only=(
            update_filter == "Updated records only"
        ),
        unchanged_only=(
            update_filter == "Unchanged records only"
        ),
        duplicates_only=duplicates_only,
        review_only=review_only,
        search_text=search_text,
    )

    return filters, layout


# ==========================================================
# 25. PAGINATED TABLE RENDERER
# ==========================================================

def render_paginated_table(
    dataframe: pd.DataFrame,
    execution: MigrationExecutionResult,
    table_name: str,
    filter_token: str = "",
    preserve_index: bool = False,
) -> None:
    """Render only the selected page of a report table."""

    total_records = len(
        dataframe
    )

    if total_records == 0:

        st.info(
            "No records match the current selection."
        )

        return

    first, second, third = st.columns(
        [1, 1, 2]
    )

    with first:

        page_size = st.selectbox(
            "Records per page",
            options=PAGE_SIZE_OPTIONS,
            index=PAGE_SIZE_OPTIONS.index(
                DEFAULT_PAGE_SIZE
            ),
            key=get_report_widget_key(
                execution,
                f"{table_name}_page_size",
            ),
        )

    total_pages = calculate_total_pages(
        total_records,
        page_size,
    )

    pagination_token = hashlib.sha256(
        repr((
            filter_token,
            page_size,
            total_records,
        )).encode("utf-8")
    ).hexdigest()[:16]

    page_key = get_report_widget_key(
        execution,
        f"{table_name}_page_{pagination_token}",
    )

    with second:

        page_number = int(
            st.number_input(
                "Page number",
                min_value=1,
                max_value=total_pages,
                value=1,
                step=1,
                key=page_key,
            )
        )

    start = (
        page_number - 1
    ) * page_size + 1

    end = min(
        page_number * page_size,
        total_records,
    )

    with third:

        st.caption(
            f"Page {page_number:,} of "
            f"{total_pages:,}"
        )

        st.markdown(
            f"**Showing {start:,}–{end:,} "
            f"of {total_records:,} records**"
        )

    page_data = paginate_dataframe(
        dataframe,
        page_number,
        page_size,
    )

    display_data = prepare_display_dataframe(
        page_data,
        preserve_index=preserve_index,
    )

    st.dataframe(
        display_data,
        use_container_width=True,
        hide_index=not preserve_index,
        height=420,
    )


# ==========================================================
# 26. DETAILED MATCHING REPORT
# ==========================================================

def render_detailed_report(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> None:
    """Display searchable and filterable matching results."""

    st.markdown(
        "### 3. Detailed matching report"
    )

    st.caption(
        "Select a report view, apply filters and inspect "
        "individual destination record outcomes."
    )

    try:

        filters, layout = render_report_filter_controls(
            report,
            execution,
        )

        filtered = get_filtered_report(
            report,
            filters,
        )

    except (
        ResultsDashboardError,
        MatchReportError,
    ) as exc:

        st.warning(
            str(exc)
        )

        return

    matched_count = len(
        filtered
    )

    first, second, third = st.columns(3)

    with first:

        st.metric(
            "Total report records",
            f"{report.total_records:,}",
        )

    with second:

        st.metric(
            "Filtered records",
            f"{matched_count:,}",
        )

    with third:

        st.metric(
            "Excluded by filters",
            f"{report.total_records - matched_count:,}",
        )

    if filtered.empty:

        st.info(
            "No records match the selected filters."
        )

        return

    columns = get_display_columns(
        filtered,
        layout,
    )

    display = filtered.loc[
        :,
        list(columns),
    ]

    render_paginated_table(
        dataframe=display,
        execution=execution,
        table_name="detailed_report",
        filter_token=repr((
            filters,
            layout,
        )),
    )

    st.caption(
        "Report filters affect only the on-screen view. "
        "They do not change migration results or "
        "remove records from the final audit report."
    )


# ==========================================================
# 27. INDIVIDUAL RECORD INSPECTOR
# ==========================================================

def render_record_inspector(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> None:
    """
    Inspect one destination record using its physical
    Excel row number.
    """

    st.markdown(
        "### 4. Individual record inspector"
    )

    dataframe = report.detailed_dataframe

    if dataframe.empty:

        st.info(
            "No records are available for inspection."
        )

        return

    row_values = dataframe[
        "Destination Excel Row"
    ]

    first_row = int(
        row_values.min()
    )

    last_row = int(
        row_values.max()
    )

    with st.expander(
        "Inspect original values, updated values "
        "and matching provenance",
        expanded=False,
    ):

        selected_row = int(
            st.number_input(
                "Destination Excel row number",
                min_value=first_row,
                max_value=last_row,
                value=first_row,
                step=1,
                key=get_report_widget_key(
                    execution,
                    "inspect_row",
                ),
                help=(
                    "Enter the physical row number "
                    "from the original destination "
                    "Excel worksheet."
                ),
            )
        )

        matches = dataframe.loc[
            row_values == selected_row
        ]

        if matches.empty:

            st.info(
                "No destination record exists at this "
                "Excel row. It may be a blank row."
            )

            return

        if len(matches) != 1:

            st.error(
                "Multiple report records exist for "
                "the same destination Excel row."
            )

            return

        record = matches.iloc[0]

        def value_text(value):

            if is_missing_value(value):
                return "(Empty)"

            return str(value)

        st.markdown(
            "**Destination comparison value**"
        )

        st.text(
            value_text(
                record["Destination Comparison Value"]
            )
        )

        first, second, third = st.columns(3)

        with first:

            st.caption(
                "Original destination value"
            )

            st.code(
                value_text(
                    record["Original Destination Value"]
                ),
                language=None,
            )

        with second:

            st.caption(
                "Proposed final value"
            )

            st.code(
                value_text(
                    record["Final Destination Value"]
                ),
                language=None,
            )

        with third:

            st.caption(
                "Retrieved source value"
            )

            st.code(
                value_text(
                    record["Retrieved Source Value"]
                ),
                language=None,
            )

        st.markdown(
            "**Matching outcome**"
        )

        outcome = str(
            record["Matching Status"]
        )

        if outcome in (
            "Exact Match",
            "Mapping Match",
        ):

            st.success(outcome)

        elif outcome == "Existing Value Preserved":

            st.info(outcome)

        else:

            st.warning(outcome)

        st.caption(
            "Matching method: "
            + str(record["Matching Method"])
        )

        st.markdown(
            "**Record provenance**"
        )

        fields = [
            {
                "Field": column,
                "Value": value_text(record[column]),
            }

            for column in PROVENANCE_REPORT_COLUMNS

            if column in record.index
        ]

        st.dataframe(
            pd.DataFrame(fields),
            use_container_width=True,
            hide_index=True,
            height=450,
        )


# ==========================================================
# 28. DUPLICATE ANALYSIS
# ==========================================================

def render_duplicate_analysis(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> None:
    """Display source, destination and mapping duplicates."""

    st.markdown(
        "### 5. Duplicate analysis"
    )

    summary = report.get_summary()

    metrics = (
        (
            "Records with duplicates",
            f'{summary["records_with_duplicates"]:,}',
        ),
        (
            "Duplicate destination groups",
            f'{summary["duplicate_destination_keys"]:,}',
        ),
        (
            "Destination rows in duplicate groups",
            f'{summary["duplicate_destination_rows"]:,}',
        ),
        (
            "Matches with source duplicates",
            f'{summary["matches_with_source_duplicates"]:,}',
        ),
        (
            "Matches with mapping duplicates",
            f'{summary["matches_with_mapping_duplicates"]:,}',
        ),
        (
            "Additional destination duplicates",
            f'{summary["additional_duplicate_destination_rows"]:,}',
        ),
    )

    render_metric_grid(
        metrics,
        column_count=3,
    )

    st.caption(
        "Duplicate destination comparison values are "
        "not automatically treated as invalid records. "
        "Repeated suppliers in GRN transactions "
        "are a normal ERP scenario."
    )

    with st.expander(
        "Inspect duplicate records",
        expanded=False,
    ):

        duplicate_records = (
            report.get_duplicate_records()
        )

        if duplicate_records.empty:

            st.success(
                "No duplicate-related records were found."
            )

            return

        columns = get_display_columns(
            duplicate_records,
            "Duplicate analysis",
        )

        render_paginated_table(
            dataframe=duplicate_records.loc[
                :,
                list(columns),
            ],
            execution=execution,
            table_name="duplicates",
        )


# ==========================================================
# 29. MAPPING ISSUES
# ==========================================================

def render_mapping_issues(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> None:
    """Display invalid and conflicting mapping relationships."""

    st.markdown(
        "### 6. Mapping relationship issues"
    )

    issues = report.mapping_issues_dataframe

    if issues.empty:

        st.success(
            "No mapping relationship issues were reported."
        )

        return

    st.warning(
        f"{len(issues):,} mapping issue entries "
        "were identified."
    )

    if "Issue Type" in issues.columns:

        counts = (
            issues["Issue Type"]
            .value_counts()
            .rename_axis("Issue Type")
            .reset_index(name="Occurrences")
        )

        st.dataframe(
            counts,
            use_container_width=True,
            hide_index=True,
        )

    with st.expander(
        "Inspect mapping issue details",
        expanded=False,
    ):

        render_paginated_table(
            dataframe=issues,
            execution=execution,
            table_name="mapping_issues",
        )

    st.caption(
        "Conflicting mapping relationships are not "
        "resolved by guessing. The migration engine "
        "records affected outcomes for review."
    )


# ==========================================================
# 30. VALIDATION FINDINGS
# ==========================================================

def render_validation_findings(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> None:
    """Display validation stages and detailed findings."""

    st.markdown(
        "### 7. Migration validation findings"
    )

    validation = execution.validation

    render_metric_grid(
        (
            (
                "Errors",
                validation.error_count,
            ),
            (
                "Warnings",
                validation.warning_count,
            ),
            (
                "Information",
                validation.info_count,
            ),
        ),
        column_count=3,
    )

    stage_rows = []

    for stage_report in validation.reports:

        stage_rows.append({
            "Validation Stage":
                stage_report.stage.value,

            "Errors":
                stage_report.error_count,

            "Warnings":
                stage_report.warning_count,

            "Information":
                stage_report.info_count,

            "Status":
                (
                    "Blocked"

                    if not stage_report.is_valid

                    else "Review Required"

                    if stage_report.requires_review

                    else "Passed"
                ),
        })

    st.dataframe(
        pd.DataFrame(stage_rows),
        use_container_width=True,
        hide_index=True,
    )

    findings = report.validation_dataframe

    if findings.empty:

        st.success(
            "No validation findings were reported."
        )

        return

    severity_options = tuple(
        sorted(
            str(value)
            for value in findings[
                "Severity"
            ].dropna().unique()
        )
    )

    stage_options = tuple(
        sorted(
            str(value)
            for value in findings[
                "Stage"
            ].dropna().unique()
        )
    )

    first, second = st.columns(2)

    with first:

        severities = st.multiselect(
            "Validation severity",
            options=severity_options,
            key=get_report_widget_key(
                execution,
                "validation_severity",
            ),
        )

    with second:

        stages = st.multiselect(
            "Validation stage",
            options=stage_options,
            key=get_report_widget_key(
                execution,
                "validation_stage",
            ),
        )

    filtered = findings

    if severities:

        filtered = filtered.loc[
            filtered["Severity"].isin(severities)
        ]

    if stages:

        filtered = filtered.loc[
            filtered["Stage"].isin(stages)
        ]

    render_paginated_table(
        dataframe=filtered,
        execution=execution,
        table_name="validation_findings",
        filter_token=repr((
            severities,
            stages,
        )),
    )


# ==========================================================
# 31. UPDATED DESTINATION PREVIEW
# ==========================================================

def render_updated_destination_preview(
    inputs: dict[str, Any],
    execution: MigrationExecutionResult,
) -> None:
    """
    Preview the destination data produced by migration.

    This is an in-memory preview, not an exported workbook.
    """

    st.markdown(
        "### 8. Updated destination preview"
    )

    destination = inputs[
        "destination"
    ]

    updated = execution.result.updated_dataframe

    if not isinstance(
        updated,
        pd.DataFrame,
    ):

        st.error(
            "Updated destination data is unavailable."
        )

        return

    if (
        not updated.index.equals(
            destination.dataframe.index
        )

        or list(updated.columns)
        != list(destination.dataframe.columns)
    ):

        st.error(
            "Updated destination structure does not "
            "match the original worksheet."
        )

        return

    render_metric_grid(
        (
            (
                "Original records",
                f"{destination.row_count:,}",
            ),
            (
                "Updated records retained",
                f"{len(updated):,}",
            ),
            (
                "Destination columns",
                f"{len(updated.columns):,}",
            ),
            (
                "Proposed cell updates",
                f"{execution.total_updates:,}",
            ),
        ),
        column_count=4,
    )

    st.caption(
        f"Target column: "
        f"{execution.config.destination_target_column}"
    )

    if not execution.validation.can_export:

        st.warning(
            "This preview is for diagnostic review only. "
            "Validation errors prevent export."
        )

    preview_mode = st.radio(
        "Destination data view",
        options=(
            "Updated destination",
            "Original destination",
        ),
        horizontal=True,
        key=get_report_widget_key(
            execution,
            "destination_preview_mode",
        ),
    )

    preview = (
        updated
        if preview_mode == "Updated destination"
        else destination.dataframe
    )

    render_paginated_table(
        dataframe=preview,
        execution=execution,
        table_name="destination_preview",
        filter_token=preview_mode,
        preserve_index=True,
    )

    st.caption(
        "The row index represents the physical Excel row. "
        "The original uploaded destination workbook "
        "has not been overwritten."
    )


# ==========================================================
# 32. EXPORT READINESS ASSESSMENT
# ==========================================================

def get_export_readiness(
    execution: MigrationExecutionResult,
    report: MatchReport,
) -> dict[str, Any]:
    """
    Assess export readiness without authorizing export.

    Warning acknowledgement and workbook integrity
    checks belong to the upcoming export interface.
    """

    validate_report_execution(
        execution
    )

    if not isinstance(
        report,
        MatchReport,
    ):

        raise ResultsDashboardError(
            "A matching report is required."
        )

    validation = execution.validation

    report_consistent = (
        report.total_records == execution.total_records

        and report.total_updated == execution.total_updates

        and report.validation_available

        and report.validation_can_export
        == validation.can_export
    )

    validation_eligible = bool(
        validation.can_export
        and report_consistent
    )

    warnings_require_review = bool(
        validation.warning_count > 0
    )

    if not report_consistent:

        status = "Report inconsistent"

    elif not validation_eligible:

        status = "Blocked by validation"

    elif warnings_require_review:

        status = "Warning review required"

    else:

        status = "Eligible for export checks"

    return {
        "status":
            status,

        "report_consistent":
            report_consistent,

        "validation_eligible":
            validation_eligible,

        "warnings_require_review":
            warnings_require_review,

        "validation_errors":
            validation.error_count,

        "validation_warnings":
            validation.warning_count,

        "proposed_updates":
            execution.total_updates,

        # This module never authorizes export.
        "export_authorized":
            False,
    }


# ==========================================================
# 33. RENDER EXPORT READINESS
# ==========================================================

def render_export_readiness(
    execution: MigrationExecutionResult,
    report: MatchReport,
) -> None:
    """Display the current export-readiness assessment."""

    st.markdown(
        "### 9. Export readiness"
    )

    readiness = get_export_readiness(
        execution,
        report,
    )

    with st.container(border=True):

        if not readiness["report_consistent"]:

            st.error(
                "Matching report consistency checks failed."
            )

        elif not readiness["validation_eligible"]:

            st.error(
                "Excel export is blocked by "
                "migration validation errors."
            )

        elif readiness["warnings_require_review"]:

            st.warning(
                "Migration results are eligible for "
                "further export checks. Validation "
                "warnings must be reviewed and "
                "acknowledged during export."
            )

        else:

            st.success(
                "Migration validation and report "
                "consistency checks have passed."
            )

        checks = pd.DataFrame([
            {
                "Check":
                    "Migration completed",

                "Status":
                    "Passed",
            },
            {
                "Check":
                    "Matching report consistency",

                "Status":
                    (
                        "Passed"
                        if readiness["report_consistent"]
                        else "Failed"
                    ),
            },
            {
                "Check":
                    "Blocking validation errors",

                "Status":
                    (
                        "None"
                        if readiness["validation_errors"] == 0
                        else "Blocked"
                    ),
            },
            {
                "Check":
                    "Warning acknowledgement",

                "Status":
                    (
                        "Required during export"
                        if readiness["warnings_require_review"]
                        else "Not required"
                    ),
            },
            {
                "Check":
                    "Excel workbook integrity verification",

                "Status":
                    "Pending export",
            },
            {
                "Check":
                    "ERPNext server-side import validation",

                "Status":
                    "Pending actual import",
            },
        ])

        st.dataframe(
            checks,
            use_container_width=True,
            hide_index=True,
        )

        st.caption(
            "Export readiness is not export authorization. "
            "Final validation, warning acknowledgement "
            "and workbook integrity verification will "
            "be enforced by the export module."
        )

        st.info(
            "The Excel export interface will be "
            "connected in Step 5.5."
        )


# ==========================================================
# 34. REPORT SUMMARY AND METADATA
# ==========================================================

def render_report_metadata(
    report: MatchReport,
    execution: MigrationExecutionResult,
) -> None:
    """Display report and execution metadata."""

    with st.expander(
        "Report summary and execution metadata",
        expanded=False,
    ):

        st.caption(
            f"Execution ID: {execution.execution_id}"
        )

        st.caption(
            f"Report version: {report.report_version}"
        )

        st.caption(
            f"Execution status: {execution.status}"
        )

        render_paginated_table(
            dataframe=report.summary_dataframe,
            execution=execution,
            table_name="report_summary",
        )

        st.caption(
            "The report includes all destination records, "
            "not only successfully matched records."
        )


# ==========================================================
# 35. DEVELOPER DIAGNOSTICS
# ==========================================================

def render_report_diagnostics(
    inputs: dict[str, Any],
    config: MigrationConfig,
    execution: MigrationExecutionResult,
    report: MatchReport,
) -> None:
    """Display limited report integrity diagnostics."""

    with st.expander(
        "Developer verification - Matching report state",
        expanded=False,
    ):

        try:

            current_report = get_current_report(
                inputs,
                config,
            )

        except ValueError:

            current_report = None

        diagnostics = {
            "execution_id":
                execution.execution_id,

            "report_available":
                current_report is not None,

            "report_reference_matches":
                current_report is report,

            "report_records":
                report.total_records,

            "migration_records":
                execution.total_records,

            "record_count_matches":
                report.total_records
                == execution.total_records,

            "report_updated_cells":
                report.total_updated,

            "migration_updated_cells":
                execution.total_updates,

            "update_count_matches":
                report.total_updated
                == execution.total_updates,

            "validation_available":
                report.validation_available,

            "validation_status_matches":
                report.validation_can_export
                == execution.validation.can_export,

            "export_available":
                st.session_state.get(
                    EXPORT_RESULT_KEY
                ) is not None,

            "historical_jobs":
                len(
                    st.session_state.get(
                        "migration_history",
                        [],
                    )
                ),
        }

        st.json(
            diagnostics
        )


# ==========================================================
# 36. MAIN RESULTS DASHBOARD
# ==========================================================

def render_results_dashboard(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> None:
    """
    Render the complete detailed results dashboard.

    Only a current, completed migration execution
    may be used to generate or retrieve a report.
    """

    try:

        execution = resolve_report_execution(
            inputs,
            config,
        )

    except ValueError as exc:

        synchronize_report_state()

        st.warning(
            f"Matching results are unavailable: {exc}"
        )

        return

    render_results_header()

    clear_old_report_widgets(
        execution
    )

    try:

        if st.session_state.get(MATCH_REPORT_KEY) is None:

            with st.spinner(
                "Generating detailed matching report..."
            ):

                report = get_or_create_report(
                    inputs,
                    config,
                )

        else:

            report = get_or_create_report(
                inputs,
                config,
            )

    except (
        ValueError,
        MatchReportError,
    ) as exc:

        st.error(
            f"Matching report generation failed: {exc}"
        )

        logger.warning(
            "Matching report generation failed. "
            "ExecutionID=%s",
            execution.execution_id,
        )

        return

    except Exception:

        logger.exception(
            "Unexpected matching report generation failure. "
            "ExecutionID=%s",
            execution.execution_id,
        )

        st.error(
            "The matching report could not be generated. "
            "Check the application log for technical details."
        )

        return

    try:

        render_matching_kpis(
            report
        )

        st.divider()

        render_status_distribution(
            report
        )

        st.divider()

        render_detailed_report(
            report,
            execution,
        )

        st.divider()

        render_record_inspector(
            report,
            execution,
        )

        st.divider()

        render_duplicate_analysis(
            report,
            execution,
        )

        st.divider()

        render_mapping_issues(
            report,
            execution,
        )

        st.divider()

        render_validation_findings(
            report,
            execution,
        )

        st.divider()

        render_updated_destination_preview(
            inputs,
            execution,
        )

        st.divider()

        render_export_readiness(
            execution,
            report,
        )

        st.divider()

        render_report_metadata(
            report,
            execution,
        )

        render_report_diagnostics(
            inputs,
            config,
            execution,
            report,
        )

    except Exception:

        logger.exception(
            "Matching dashboard rendering failed. "
            "ExecutionID=%s",
            execution.execution_id,
        )

        st.error(
            "The matching report was generated, but "
            "a dashboard section could not be displayed. "
            "Check the terminal or application log."
        )


# ==========================================================
# 37. STANDALONE TEST APPLICATION
# ==========================================================

def render_standalone_test() -> None:
    """Test the results dashboard using synthetic workbooks."""

    st.set_page_config(
        page_title=(
            f"{APP_NAME} | Matching Results Test"
        ),
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="collapsed",
    )

    st.info(
        "Standalone development test. "
        "Using synthetic workbooks from sample_data."
    )

    sample_inputs_key = (
        "results_dashboard_test_inputs"
    )

    if sample_inputs_key not in st.session_state:

        try:

            with st.spinner(
                "Loading sample workbooks..."
            ):

                st.session_state[
                    sample_inputs_key
                ] = load_sample_inputs()

        except (
            FileNotFoundError,
            ExcelReaderError,
            OSError,
        ) as exc:

            st.error(
                str(exc)
            )

            st.caption(
                "Place the three sample Excel workbooks "
                "inside the sample_data folder."
            )

            return

    inputs = st.session_state[
        sample_inputs_key
    ]

    # ------------------------------------------------------
    # STAGE 1 - MATCHING CONFIGURATION
    # ------------------------------------------------------

    render_matching_configuration(
        inputs
    )

    synchronize_report_state()

    try:

        config = get_confirmed_configuration(
            inputs
        )

    except ValueError:

        st.info(
            "Validate and confirm the matching "
            "configuration to enable migration execution."
        )

        return

    st.divider()

    # ------------------------------------------------------
    # STAGE 2 - MIGRATION EXECUTION
    # ------------------------------------------------------

    render_migration_execution(
        inputs,
        config,
    )

    synchronize_report_state()

    try:

        get_current_execution(
            inputs,
            config,
        )

    except ValueError:

        st.info(
            "Execute the migration to generate "
            "the detailed matching report."
        )

        return

    st.divider()

    # ------------------------------------------------------
    # STAGE 3 - MATCHING RESULTS
    # ------------------------------------------------------

    render_results_dashboard(
        inputs,
        config,
    )

    st.caption(
        f"{APP_NAME} · Version {APP_VERSION}"
    )


# ==========================================================
# 38. STANDALONE ENTRY POINT
# ==========================================================

if __name__ == "__main__":

    render_standalone_test()