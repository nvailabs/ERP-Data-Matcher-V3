"""
ERP Matcher - Migration Execution Interface.

Step 5.3.1 - Migration Execution.

Responsibilities:
- Verify confirmed workbook inputs.
- Verify confirmed matching configuration.
- Revalidate inputs before execution.
- Execute the existing migration engine.
- Track migration progress and execution time.
- Perform post-migration validation.
- Perform import-readiness validation.
- Manage migration results in session state.
- Prevent duplicate migration execution.
- Record migration history and statistics.
- Handle execution failures safely.
- Display migration results after Streamlit reruns.

This module does not overwrite or export Excel files.
"""

from __future__ import annotations

import logging
import sys
import time

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable
from uuid import uuid4

import pandas as pd
import streamlit as st


# ==========================================================
# 1. PROJECT IMPORT PATH
# ==========================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]

if str(PROJECT_ROOT) not in sys.path:

    sys.path.insert(
        0,
        str(PROJECT_ROOT),
    )


# ==========================================================
# 2. PROJECT IMPORTS
# ==========================================================

from config.settings import (
    APP_NAME,
    APP_VERSION,
)

from core.mapping_engine import (
    MigrationConfig,
    MigrationResult,
    validate_migration_config,
    run_migration,
)

from core.validator import (
    ValidationOptions,
    ValidationReport,
    MigrationValidationResult,
    DEFAULT_VALIDATION_OPTIONS,
    validate_pre_migration,
    validate_migration,
)

from core.matching_configuration import (
    VALIDATION_OPTIONS_KEY,
    validate_confirmed_inputs,
    get_confirmed_configuration,
    render_matching_configuration,
    load_sample_inputs,
)

from core.excel_reader import (
    ExcelReaderError,
)


logger = logging.getLogger(
    "erp_matcher.migration_execution"
)


# ==========================================================
# 3. MODULE CONSTANTS
# ==========================================================

SESSION_PREFIX = "excel_matching_"

EXECUTION_STATE_KEY = (
    SESSION_PREFIX + "execution_state"
)

MIGRATION_RESULT_KEY = (
    SESSION_PREFIX + "migration_result"
)

VALIDATION_RESULT_KEY = (
    SESSION_PREFIX + "validation_result"
)

MATCH_REPORT_KEY = (
    SESSION_PREFIX + "match_report"
)

EXPORT_RESULT_KEY = (
    SESSION_PREFIX + "export_result"
)

WARNINGS_ACKNOWLEDGED_KEY = (
    SESSION_PREFIX + "warnings_acknowledged"
)

STATUS_IDLE = "Idle"

STATUS_RUNNING = "Running"

STATUS_COMPLETED = "Completed"

STATUS_REVIEW_REQUIRED = "Review Required"

STATUS_VALIDATION_BLOCKED = "Validation Blocked"

STATUS_FAILED = "Failed"

STATUS_PRE_VALIDATION_BLOCKED = (
    "Pre-validation Blocked"
)

COMPLETED_EXECUTION_STATUSES = (
    STATUS_COMPLETED,
    STATUS_REVIEW_REQUIRED,
    STATUS_VALIDATION_BLOCKED,
)

PROGRESS_REFRESH_INTERVAL = 0.15

DEFAULT_MIGRATION_STATS = {
    "total_jobs": 0,
    "total_records": 0,
    "exact_matches": 0,
    "mapping_matches": 0,
    "unmatched_records": 0,
    "ambiguous_records": 0,
    "existing_preserved": 0,
    "missing_source_values": 0,
}

ProgressCallback = Callable[[int, int], None]

StageCallback = Callable[[str], None]


# ==========================================================
# 4. CUSTOM EXECUTION EXCEPTIONS
# ==========================================================

class MigrationExecutionError(ValueError):
    """Raised when migration execution cannot proceed."""


class PreMigrationBlockedError(MigrationExecutionError):
    """Raised when pre-migration validation blocks execution."""

    def __init__(
        self,
        report: ValidationReport,
    ):

        self.report = report

        super().__init__(
            "Pre-migration validation contains errors. "
            "Migration execution has been blocked."
        )


# ==========================================================
# 5. EXECUTION RESULT MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class MigrationExecutionResult:
    """Complete result of one migration execution."""

    execution_id: str

    input_signature: tuple

    config: MigrationConfig

    validation_options: ValidationOptions

    result: MigrationResult

    validation: MigrationValidationResult

    started_at: str

    completed_at: str

    elapsed_seconds: float

    @property
    def status(self) -> str:
        """Return the execution outcome."""

        if not self.validation.can_export:

            return STATUS_VALIDATION_BLOCKED

        if self.validation.requires_review:

            return STATUS_REVIEW_REQUIRED

        return STATUS_COMPLETED

    @property
    def total_records(self) -> int:

        return self.result.total_records

    @property
    def total_updates(self) -> int:

        return self.result.total_updates

    @property
    def success_rate(self) -> float:

        return self.result.success_rate

    @property
    def can_export(self) -> bool:
        """
        Return validation eligibility for export.

        Warning acknowledgement and exporter integrity
        checks are still required where applicable.
        """

        return self.validation.can_export

    def summary(self) -> dict[str, Any]:
        """Return an execution summary."""

        data = dict(
            self.result.summary
        )

        data.update({
            "execution_id":
                self.execution_id,

            "execution_status":
                self.status,

            "started_at":
                self.started_at,

            "completed_at":
                self.completed_at,

            "elapsed_seconds":
                self.elapsed_seconds,

            "success_rate":
                self.success_rate,

            "validation_errors":
                self.validation.error_count,

            "validation_warnings":
                self.validation.warning_count,

            "validation_information":
                self.validation.info_count,

            "can_export":
                self.can_export,

            "validation_requires_review":
                self.validation.requires_review,
        })

        return data


# ==========================================================
# 6. TIME AND DISPLAY HELPERS
# ==========================================================

def get_current_timestamp() -> str:
    """Return a timezone-aware local timestamp."""

    return (
        datetime.now()
        .astimezone()
        .isoformat(timespec="seconds")
    )


def format_elapsed_time(
    seconds: float,
) -> str:
    """Format execution time for display."""

    seconds = max(
        0.0,
        float(seconds),
    )

    if seconds < 60:

        return f"{seconds:.2f} sec"

    minutes, remaining_seconds = divmod(
        seconds,
        60,
    )

    if minutes < 60:

        return (
            f"{int(minutes)} min "
            f"{remaining_seconds:.1f} sec"
        )

    hours, remaining_minutes = divmod(
        minutes,
        60,
    )

    return (
        f"{int(hours)} hr "
        f"{int(remaining_minutes)} min "
        f"{remaining_seconds:.0f} sec"
    )


# ==========================================================
# 7. EXECUTION INPUT VALIDATION
# ==========================================================

def validate_execution_inputs(
    inputs: dict[str, Any],
    config: MigrationConfig,
    validation_options: ValidationOptions,
) -> None:
    """Validate all execution prerequisites."""

    validate_confirmed_inputs(
        inputs
    )

    if not isinstance(
        inputs.get("input_signature"),
        tuple,
    ):

        raise MigrationExecutionError(
            "The workbook input signature is invalid."
        )

    if not isinstance(
        config,
        MigrationConfig,
    ):

        raise MigrationExecutionError(
            "A valid MigrationConfig is required."
        )

    if not isinstance(
        validation_options,
        ValidationOptions,
    ):

        raise MigrationExecutionError(
            "Invalid migration validation options."
        )

    validate_migration_config(
        source=inputs["source"],
        destination=inputs["destination"],
        mapping=inputs["mapping"],
        config=config,
    )


# ==========================================================
# 8. EXECUTION CONTEXT SIGNATURE
# ==========================================================

def build_execution_signature(
    inputs: dict[str, Any],
    config: MigrationConfig,
    validation_options: ValidationOptions,
) -> tuple:
    """Identify a particular migration execution context."""

    validate_execution_inputs(
        inputs,
        config,
        validation_options,
    )

    return (
        inputs["input_signature"],
        config,
        validation_options,
    )


# ==========================================================
# 9. ACTUAL MIGRATION EXECUTION
# ==========================================================

def execute_migration(
    inputs: dict[str, Any],
    config: MigrationConfig,
    validation_options: ValidationOptions = (
        DEFAULT_VALIDATION_OPTIONS
    ),
    progress_callback: ProgressCallback | None = None,
    stage_callback: StageCallback | None = None,
) -> MigrationExecutionResult:
    """
    Execute migration using the completed backend.

    This function is independent of Streamlit session state
    and can be used by automated tests.
    """

    validate_execution_inputs(
        inputs,
        config,
        validation_options,
    )

    execution_id = uuid4().hex

    started_at = get_current_timestamp()

    start_time = time.perf_counter()

    source = inputs["source"]

    destination = inputs["destination"]

    mapping = inputs["mapping"]

    logger.info(
        "Migration execution started. "
        "ExecutionID=%s, source_rows=%d, "
        "destination_rows=%d, mapping_rows=%d",
        execution_id,
        source.row_count,
        destination.row_count,
        mapping.row_count,
    )

    # ------------------------------------------------------
    # Stage 1 - Pre-migration revalidation
    # ------------------------------------------------------

    if stage_callback is not None:

        stage_callback(
            "Revalidating workbook inputs and configuration..."
        )

    pre_validation = validate_pre_migration(
        source=source,
        destination=destination,
        mapping=mapping,
        config=config,
        options=validation_options,
    )

    if not pre_validation.can_proceed:

        logger.warning(
            "Migration blocked by pre-validation. "
            "ExecutionID=%s, errors=%d",
            execution_id,
            pre_validation.error_count,
        )

        raise PreMigrationBlockedError(
            pre_validation
        )

    # ------------------------------------------------------
    # Stage 2 - Execute matching and mapping
    # ------------------------------------------------------

    if stage_callback is not None:

        stage_callback(
            "Processing destination records..."
        )

    if progress_callback is not None:

        progress_callback(
            0,
            destination.row_count,
        )

    result = run_migration(
        source=source,
        destination=destination,
        mapping=mapping,
        config=config,
        progress_callback=progress_callback,
    )

    if not isinstance(
        result,
        MigrationResult,
    ):

        raise MigrationExecutionError(
            "Migration engine returned an invalid result."
        )

    if result.total_records != destination.row_count:

        raise MigrationExecutionError(
            "Migration result record count does not "
            "match the destination worksheet."
        )

    # ------------------------------------------------------
    # Stage 3 - Complete migration validation
    # ------------------------------------------------------

    if stage_callback is not None:

        stage_callback(
            "Validating migration results and import readiness..."
        )

    validation = validate_migration(
        source=source,
        destination=destination,
        mapping=mapping,
        config=config,
        result=result,
        options=validation_options,
    )

    if not isinstance(
        validation,
        MigrationValidationResult,
    ):

        raise MigrationExecutionError(
            "Migration validator returned an invalid result."
        )

    # ------------------------------------------------------
    # Stage 4 - Prepare execution result
    # ------------------------------------------------------

    completed_at = get_current_timestamp()

    elapsed_seconds = round(
        time.perf_counter() - start_time,
        3,
    )

    execution = MigrationExecutionResult(
        execution_id=execution_id,

        input_signature=inputs["input_signature"],

        config=config,

        validation_options=validation_options,

        result=result,

        validation=validation,

        started_at=started_at,

        completed_at=completed_at,

        elapsed_seconds=elapsed_seconds,
    )

    logger.info(
        "Migration processing finished. "
        "ExecutionID=%s, status=%s, "
        "records=%d, updates=%d, elapsed=%.3fs",
        execution.execution_id,
        execution.status,
        execution.total_records,
        execution.total_updates,
        execution.elapsed_seconds,
    )

    return execution


# ==========================================================
# 10. EXECUTION SESSION STATE
# ==========================================================

def create_execution_state(
    signature: tuple,
) -> dict[str, Any]:
    """Create initial execution state."""

    return {
        "signature": signature,

        "status": STATUS_IDLE,

        "execution": None,

        "pre_validation": None,

        "error_message": None,
    }


def clear_execution_outputs() -> None:
    """
    Clear current migration and export outputs.

    Historical records and cumulative statistics
    are intentionally retained.
    """

    keys = (
        "matching_result",
        MIGRATION_RESULT_KEY,
        VALIDATION_RESULT_KEY,
        MATCH_REPORT_KEY,
        EXPORT_RESULT_KEY,
        WARNINGS_ACKNOWLEDGED_KEY,
    )

    for key in keys:

        st.session_state[key] = None


def initialize_execution_state(
    inputs: dict[str, Any],
    config: MigrationConfig,
    validation_options: ValidationOptions,
) -> dict[str, Any]:
    """Initialize execution state for the current inputs."""

    signature = build_execution_signature(
        inputs,
        config,
        validation_options,
    )

    state = st.session_state.get(
        EXECUTION_STATE_KEY
    )

    requires_reset = (
        not isinstance(state, dict)
        or state.get("signature") != signature
    )

    if not requires_reset:

        execution = state.get(
            "execution"
        )

        if execution is not None:

            stored_result = st.session_state.get(
                MIGRATION_RESULT_KEY
            )

            stored_validation = st.session_state.get(
                VALIDATION_RESULT_KEY
            )

            if (
                stored_result is None

                or stored_validation is None

                or stored_result is not getattr(
                    execution,
                    "result",
                    None,
                )

                or stored_validation is not getattr(
                    execution,
                    "validation",
                    None,
                )
            ):

                requires_reset = True

        elif state.get("status") in COMPLETED_EXECUTION_STATUSES:

            requires_reset = True

    if requires_reset:

        clear_execution_outputs()

        state = create_execution_state(
            signature
        )

        st.session_state[
            EXECUTION_STATE_KEY
        ] = state

    elif state.get("status") == STATUS_RUNNING:

        clear_execution_outputs()

        state["execution"] = None

        state["status"] = STATUS_FAILED

        state["error_message"] = (
            "The previous migration execution "
            "was interrupted. You may retry."
        )

    return state


# ==========================================================
# 11. CONFIRMED EXECUTION CONTEXT
# ==========================================================

def get_execution_context(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> ValidationOptions:
    """Verify that the supplied configuration is confirmed."""

    confirmed_config = get_confirmed_configuration(
        inputs
    )

    if config != confirmed_config:

        raise MigrationExecutionError(
            "The supplied configuration does not match "
            "the confirmed matching configuration."
        )

    validation_options = st.session_state.get(
        VALIDATION_OPTIONS_KEY
    )

    if not isinstance(
        validation_options,
        ValidationOptions,
    ):

        raise MigrationExecutionError(
            "Confirmed validation options are unavailable. "
            "Reconfirm the matching configuration."
        )

    validate_execution_inputs(
        inputs,
        config,
        validation_options,
    )

    return validation_options


# ==========================================================
# 12. EXECUTION STATE RESET
# ==========================================================

def reset_execution_state(
    signature: tuple,
) -> None:
    """Reset only the current migration execution."""

    clear_execution_outputs()

    st.session_state[
        EXECUTION_STATE_KEY
    ] = create_execution_state(
        signature
    )

    logger.info(
        "Current migration execution reset."
    )


# ==========================================================
# 13. MIGRATION HISTORY RECORD
# ==========================================================

def build_history_record(
    execution: MigrationExecutionResult,
) -> dict[str, Any]:
    """Build a compact migration history entry."""

    result = execution.result

    summary = execution.summary()

    return {
        "Execution ID":
            execution.execution_id,

        "Completed At":
            execution.completed_at,

        "Status":
            execution.status,

        "Source Workbook":
            result.source_filename,

        "Destination Workbook":
            result.destination_filename,

        "Mapping Workbook":
            result.mapping_filename,

        "Total Records":
            execution.total_records,

        "Exact Matches":
            summary["exact_matches"],

        "Mapping Matches":
            summary["mapping_matches"],

        "Unmatched":
            summary["unmatched_records"],

        "Ambiguous":
            summary["ambiguous_records"],

        "Existing Preserved":
            summary["existing_preserved"],

        "Updated Cells":
            execution.total_updates,

        "Success Rate (%)":
            execution.success_rate,

        "Validation Errors":
            execution.validation.error_count,

        "Validation Warnings":
            execution.validation.warning_count,

        "Elapsed Seconds":
            execution.elapsed_seconds,

        "Export Status":
            "Not Exported",
    }


# ==========================================================
# 14. RECORD MIGRATION HISTORY AND STATISTICS
# ==========================================================

def record_migration_execution(
    execution: MigrationExecutionResult,
) -> bool:
    """Record a completed processing attempt only once."""

    existing_history = st.session_state.get(
        "migration_history",
        [],
    )

    history = list(
        existing_history
    )

    if any(
        isinstance(record, dict)
        and record.get("Execution ID")
        == execution.execution_id
        for record in history
    ):

        return False

    statistics = (
        DEFAULT_MIGRATION_STATS.copy()
    )

    statistics.update(
        st.session_state.get(
            "migration_stats",
            {},
        )
    )

    summary = execution.result.summary

    statistics["total_jobs"] += 1

    statistics["total_records"] += (
        execution.total_records
    )

    statistic_keys = (
        "exact_matches",
        "mapping_matches",
        "unmatched_records",
        "ambiguous_records",
        "existing_preserved",
        "missing_source_values",
    )

    for key in statistic_keys:

        statistics[key] += int(
            summary[key]
        )

    history.append(
        build_history_record(execution)
    )

    st.session_state[
        "migration_history"
    ] = history

    st.session_state[
        "migration_stats"
    ] = statistics

    logger.info(
        "Migration history recorded. ExecutionID=%s",
        execution.execution_id,
    )

    return True


# ==========================================================
# 15. STORE MIGRATION RESULTS
# ==========================================================

def store_execution_result(
    state: dict[str, Any],
    execution: MigrationExecutionResult,
) -> None:
    """Store migration and validation results in session."""

    expected_signature = (
        execution.input_signature,
        execution.config,
        execution.validation_options,
    )

    if state["signature"] != expected_signature:

        raise MigrationExecutionError(
            "Cannot store a migration result belonging "
            "to outdated inputs."
        )

    if (
        st.session_state.get(EXECUTION_STATE_KEY)
        is not state
    ):

        raise MigrationExecutionError(
            "The migration execution state has changed."
        )

    st.session_state[
        MIGRATION_RESULT_KEY
    ] = execution.result

    st.session_state[
        VALIDATION_RESULT_KEY
    ] = execution.validation

    st.session_state[
        "matching_result"
    ] = execution.result

    st.session_state[
        MATCH_REPORT_KEY
    ] = None

    st.session_state[
        EXPORT_RESULT_KEY
    ] = None

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = False

    record_migration_execution(
        execution
    )

    state["execution"] = execution

    state["status"] = execution.status

    state["pre_validation"] = (
        execution.validation.pre_migration
    )

    state["error_message"] = None

    st.session_state[
        EXECUTION_STATE_KEY
    ] = state


# ==========================================================
# 16. RETRIEVE CURRENT EXECUTION RESULT
# ==========================================================

def get_current_execution(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> MigrationExecutionResult:
    """
    Retrieve the current completed migration execution.

    Validate the stored execution structure without relying
    on local dataclass identity across Streamlit reruns.
    """

    validation_options = get_execution_context(
        inputs,
        config,
    )

    signature = build_execution_signature(
        inputs,
        config,
        validation_options,
    )

    state = st.session_state.get(
        EXECUTION_STATE_KEY
    )

    if not isinstance(
        state,
        dict,
    ):

        raise MigrationExecutionError(
            "Migration has not been executed."
        )

    if state.get("signature") != signature:

        raise MigrationExecutionError(
            "Migration results belong to outdated inputs."
        )

    if (
        state.get("status")
        not in COMPLETED_EXECUTION_STATUSES
    ):

        raise MigrationExecutionError(
            "No completed migration result is available."
        )

    execution = state.get(
        "execution"
    )

    # ------------------------------------------------------
    # CORRECTION:
    #
    # Streamlit can recreate locally defined classes
    # when running a standalone script.
    #
    # A previously stored object may therefore fail
    # isinstance(execution, MigrationExecutionResult).
    #
    # Validate its structure and backend result objects
    # instead of relying on local class identity.
    # ------------------------------------------------------

    if execution is None:

        raise MigrationExecutionError(
            "Migration execution result is unavailable."
        )

    required_attributes = (
        "execution_id",
        "input_signature",
        "config",
        "validation_options",
        "result",
        "validation",
        "started_at",
        "completed_at",
        "elapsed_seconds",
        "status",
        "total_records",
        "total_updates",
        "success_rate",
        "can_export",
        "summary",
    )

    if not all(
        hasattr(execution, attribute)
        for attribute in required_attributes
    ):

        raise MigrationExecutionError(
            "Stored migration execution structure is invalid."
        )

    if not callable(execution.summary):

        raise MigrationExecutionError(
            "Stored execution summary is invalid."
        )

    execution_signature = (
        execution.input_signature,
        execution.config,
        execution.validation_options,
    )

    if execution_signature != signature:

        raise MigrationExecutionError(
            "Stored execution context is invalid."
        )

    stored_result = st.session_state.get(
        MIGRATION_RESULT_KEY
    )

    stored_validation = st.session_state.get(
        VALIDATION_RESULT_KEY
    )

    if not isinstance(
        stored_result,
        MigrationResult,
    ):

        raise MigrationExecutionError(
            "Stored migration result is unavailable "
            "or invalid."
        )

    if not isinstance(
        stored_validation,
        MigrationValidationResult,
    ):

        raise MigrationExecutionError(
            "Stored migration validation is unavailable "
            "or invalid."
        )

    if stored_result is not execution.result:

        raise MigrationExecutionError(
            "Migration result has been changed "
            "or invalidated."
        )

    if stored_validation is not execution.validation:

        raise MigrationExecutionError(
            "Migration validation has been changed "
            "or invalidated."
        )

    if stored_result.config != config:

        raise MigrationExecutionError(
            "Stored migration configuration does not "
            "match the confirmed configuration."
        )

    if (
        stored_result.total_records
        != inputs["destination"].row_count
    ):

        raise MigrationExecutionError(
            "Stored migration record count does not "
            "match the destination worksheet."
        )

    if execution.status != state.get("status"):

        raise MigrationExecutionError(
            "Stored migration execution status is inconsistent."
        )

    # Reconstruct using the current class definition.
    # This is safe because the original backend result
    # and validation references have already been verified.

    current_execution = MigrationExecutionResult(
        execution_id=execution.execution_id,

        input_signature=execution.input_signature,

        config=execution.config,

        validation_options=execution.validation_options,

        result=stored_result,

        validation=stored_validation,

        started_at=execution.started_at,

        completed_at=execution.completed_at,

        elapsed_seconds=execution.elapsed_seconds,
    )

    state["execution"] = current_execution

    st.session_state[
        EXECUTION_STATE_KEY
    ] = state

    return current_execution


# ==========================================================
# 17. EXECUTION HEADER
# ==========================================================

def render_execution_header() -> None:
    """Render the migration execution section."""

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
        'STEP 03 - MIGRATION'
        '</div>'

        '<h2 style="'
        'color:#f0fdf4;'
        'margin:8px 0;">'
        'Execute migration'
        '</h2>'

        '<p style="'
        'color:#a7b8b0;'
        'font-size:14px;'
        'margin:0;">'
        'Process confirmed workbook inputs using '
        'the validated matching configuration.'
        '</p>'

        '</div>'
    )

    st.markdown(
        html,
        unsafe_allow_html=True,
    )


# ==========================================================
# 18. EXECUTION READINESS SUMMARY
# ==========================================================

def render_execution_readiness(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> None:
    """Display execution prerequisites and configuration."""

    st.markdown(
        "### 1. Migration readiness"
    )

    first, second, third = st.columns(3)

    workbook_metrics = (
        (
            first,
            "Source records",
            inputs["source"].row_count,
        ),
        (
            second,
            "Destination records",
            inputs["destination"].row_count,
        ),
        (
            third,
            "Mapping records",
            inputs["mapping"].row_count,
        ),
    )

    for column, label, count in workbook_metrics:

        with column:

            with st.container(border=True):

                st.metric(
                    label,
                    f"{count:,}",
                )

    st.success(
        "Workbook inputs and matching "
        "configuration are confirmed."
    )

    if config.overwrite_existing:

        st.warning(
            "Overwrite is enabled. Existing destination "
            "values may be replaced by valid matched "
            "source values."
        )

    else:

        st.info(
            "Existing destination values "
            "will be preserved."
        )

    with st.expander(
        "Review execution configuration"
    ):

        rows = [
            {
                "Configuration": "Source comparison",
                "Column": config.source_compare_column,
            },
            {
                "Configuration": "Source retrieval",
                "Column": config.source_retrieve_column,
            },
            {
                "Configuration": "Destination comparison",
                "Column": config.destination_compare_column,
            },
            {
                "Configuration": "Destination target",
                "Column": config.destination_target_column,
            },
            {
                "Configuration": "Mapping old value",
                "Column": config.mapping_old_column,
            },
            {
                "Configuration": "Mapping new value",
                "Column": config.mapping_new_column,
            },
        ]

        st.dataframe(
            pd.DataFrame(rows),
            use_container_width=True,
            hide_index=True,
        )

    st.caption(
        "The migration will prepare proposed cell "
        "updates in memory. Original Excel files "
        "will not be overwritten."
    )


# ==========================================================
# 19. EXECUTE WITH STREAMLIT PROGRESS
# ==========================================================

def execute_with_progress(
    inputs: dict[str, Any],
    config: MigrationConfig,
    validation_options: ValidationOptions,
    state: dict[str, Any],
) -> None:
    """Execute the migration and update the interface."""

    if state["status"] == STATUS_RUNNING:

        return

    if state["status"] in COMPLETED_EXECUTION_STATUSES:

        return

    clear_execution_outputs()

    state["status"] = STATUS_RUNNING

    state["execution"] = None

    state["error_message"] = None

    state["pre_validation"] = None

    progress = st.progress(
        0.0,
        text="Preparing migration...",
    )

    stage_placeholder = st.empty()

    records_placeholder = st.empty()

    time_placeholder = st.empty()

    start_time = time.perf_counter()

    last_refresh = 0.0

    processed_records = 0

    total_records = inputs[
        "destination"
    ].row_count

    def update_stage(
        message: str,
    ) -> None:

        stage_placeholder.info(
            message
        )

        if message.startswith(
            "Validating migration results"
        ):

            progress.progress(
                1.0,
                text=(
                    "Matching complete. "
                    "Validating results..."
                ),
            )

    def update_progress(
        processed: int,
        total: int,
    ) -> None:

        nonlocal last_refresh

        nonlocal processed_records

        processed_records = processed

        now = time.perf_counter()

        should_refresh = (
            processed == 0

            or processed >= total

            or (
                now - last_refresh
                >= PROGRESS_REFRESH_INTERVAL
            )
        )

        if not should_refresh:

            return

        last_refresh = now

        fraction = (
            processed / total
            if total > 0
            else 0.0
        )

        fraction = max(
            0.0,
            min(1.0, fraction),
        )

        progress.progress(
            fraction,
            text=(
                f"Matching progress: "
                f"{fraction * 100:.1f}%"
            ),
        )

        records_placeholder.caption(
            f"Processed {processed:,} "
            f"of {total:,} destination records."
        )

        elapsed = now - start_time

        time_placeholder.caption(
            "Elapsed time: "
            + format_elapsed_time(elapsed)
        )

    try:

        current_options = get_execution_context(
            inputs,
            config,
        )

        if current_options != validation_options:

            raise MigrationExecutionError(
                "Validation options have changed."
            )

        execution = execute_migration(
            inputs=inputs,
            config=config,
            validation_options=validation_options,
            progress_callback=update_progress,
            stage_callback=update_stage,
        )

        # Verify configuration and validation options
        # again before publishing the migration result.

        current_options = get_execution_context(
            inputs,
            config,
        )

        if current_options != validation_options:

            raise MigrationExecutionError(
                "Validation options changed during execution."
            )

        store_execution_result(
            state,
            execution,
        )

        progress.progress(
            1.0,
            text="Migration processing completed.",
        )

        records_placeholder.caption(
            f"Processed {execution.total_records:,} "
            f"of {total_records:,} destination records."
        )

        time_placeholder.caption(
            "Total execution time: "
            + format_elapsed_time(
                execution.elapsed_seconds
            )
        )

        if execution.status == STATUS_VALIDATION_BLOCKED:

            stage_placeholder.error(
                "Processing completed, but validation "
                "errors prevent export."
            )

        elif execution.status == STATUS_REVIEW_REQUIRED:

            stage_placeholder.warning(
                "Processing completed. Validation "
                "warnings require review."
            )

        else:

            stage_placeholder.success(
                "Migration completed successfully."
            )

    except PreMigrationBlockedError as exc:

        clear_execution_outputs()

        state["status"] = (
            STATUS_PRE_VALIDATION_BLOCKED
        )

        state["execution"] = None

        state["pre_validation"] = exc.report

        state["error_message"] = str(exc)

        stage_placeholder.error(
            str(exc)
        )

        progress.progress(
            0.0,
            text="Migration blocked before execution.",
        )

    except Exception:

        clear_execution_outputs()

        state["status"] = STATUS_FAILED

        state["execution"] = None

        state["error_message"] = (
            "Migration execution failed. "
            "Check the application log for technical "
            "details before retrying."
        )

        logger.exception(
            "Migration execution failed. "
            "Processed records=%d",
            processed_records,
        )

        stage_placeholder.error(
            state["error_message"]
        )

        progress.progress(
            0.0,
            text="Migration execution failed.",
        )


# ==========================================================
# 20. EXECUTION FAILURE DETAILS
# ==========================================================

def render_execution_failure(
    state: dict[str, Any],
) -> None:
    """Display execution failure or pre-validation findings."""

    error_message = state.get(
        "error_message"
    )

    if error_message:

        st.error(
            error_message
        )

    validation = state.get(
        "pre_validation"
    )

    if (
        isinstance(
            validation,
            ValidationReport,
        )

        and not validation.is_valid
    ):

        st.markdown(
            "#### Pre-migration validation findings"
        )

        st.dataframe(
            validation.to_dataframe(),
            use_container_width=True,
            hide_index=True,
        )

        st.caption(
            "Resolve validation errors before retrying."
        )


# ==========================================================
# 21. MIGRATION RESULT METRICS
# ==========================================================

def render_result_metrics(
    execution: MigrationExecutionResult,
) -> None:
    """Display the primary migration result metrics."""

    summary = execution.summary()

    st.markdown(
        "### 3. Migration execution summary"
    )

    primary_columns = st.columns(4)

    primary_metrics = (
        (
            "Processed records",
            f"{execution.total_records:,}",
        ),
        (
            "Matched records",
            f'{summary["total_matched"]:,}',
        ),
        (
            "Proposed cell updates",
            f"{execution.total_updates:,}",
        ),
        (
            "Matching success rate",
            f"{execution.success_rate:.2f}%",
        ),
    )

    for index, (label, value) in enumerate(
        primary_metrics
    ):

        with primary_columns[index]:

            with st.container(border=True):

                st.metric(
                    label,
                    value,
                )

    secondary_columns = st.columns(3)

    secondary_metrics = (
        (
            "Exact matches",
            summary["exact_matches"],
        ),
        (
            "Mapping matches",
            summary["mapping_matches"],
        ),
        (
            "Unmatched records",
            summary["unmatched_records"],
        ),
        (
            "Ambiguous records",
            summary["ambiguous_records"],
        ),
        (
            "Existing values preserved",
            summary["existing_preserved"],
        ),
        (
            "Missing source values",
            summary["missing_source_values"],
        ),
    )

    for index, (label, value) in enumerate(
        secondary_metrics
    ):

        with secondary_columns[index % 3]:

            with st.container(border=True):

                st.metric(
                    label,
                    f"{value:,}",
                )

    with st.container(border=True):

        first, second = st.columns(2)

        with first:

            st.metric(
                "Execution time",
                format_elapsed_time(
                    execution.elapsed_seconds
                ),
            )

        with second:

            st.metric(
                "Records requiring review",
                f'{summary["requires_review"]:,}',
            )

    st.caption(
        "Execution ID: "
        + execution.execution_id
    )

    st.caption(
        "Completed at: "
        + execution.completed_at
    )


# ==========================================================
# 22. MATCHING OUTCOME DISTRIBUTION
# ==========================================================

def render_execution_distribution(
    execution: MigrationExecutionResult,
) -> None:
    """Display matching status distribution."""

    counts: dict[str, int] = {}

    for row in execution.result.row_results:

        counts[row.status] = (
            counts.get(row.status, 0) + 1
        )

    dataframe = pd.DataFrame([
        {
            "Matching Status": status,

            "Records": count,

            "Percentage": (
                round(
                    count
                    / execution.total_records
                    * 100,
                    2,
                )
                if execution.total_records > 0
                else 0.0
            ),
        }
        for status, count in counts.items()
    ])

    if dataframe.empty:

        return

    dataframe = dataframe.sort_values(
        by="Records",
        ascending=False,
    )

    st.markdown(
        "### 4. Matching outcome distribution"
    )

    st.bar_chart(
        dataframe.set_index(
            "Matching Status"
        )[["Records"]],
        color="#22c55e",
    )

    st.dataframe(
        dataframe,
        use_container_width=True,
        hide_index=True,
    )


# ==========================================================
# 23. MIGRATION VALIDATION SUMMARY
# ==========================================================

def render_execution_validation(
    execution: MigrationExecutionResult,
) -> None:
    """Display all migration validation stages."""

    validation = execution.validation

    st.markdown(
        "### 5. Migration validation"
    )

    first, second, third = st.columns(3)

    with first:

        st.metric(
            "Validation errors",
            validation.error_count,
        )

    with second:

        st.metric(
            "Validation warnings",
            validation.warning_count,
        )

    with third:

        st.metric(
            "Information findings",
            validation.info_count,
        )

    if not validation.can_export:

        st.error(
            "Migration results are blocked from export "
            "because validation errors exist."
        )

    elif validation.requires_review:

        st.warning(
            "Validation completed without blocking errors. "
            "Warnings must be reviewed and acknowledged "
            "during the export stage."
        )

    else:

        st.success(
            "All migration validation stages passed."
        )

    stage_rows = []

    for report in validation.reports:

        stage_rows.append({
            "Validation Stage":
                report.stage.value,

            "Errors":
                report.error_count,

            "Warnings":
                report.warning_count,

            "Information":
                report.info_count,

            "Status":
                (
                    "Blocked"
                    if not report.is_valid
                    else "Review Required"
                    if report.requires_review
                    else "Passed"
                ),
        })

    st.dataframe(
        pd.DataFrame(stage_rows),
        use_container_width=True,
        hide_index=True,
    )

    if validation.issues:

        with st.expander(
            "View complete validation findings",
            expanded=False,
        ):

            st.dataframe(
                validation.to_dataframe(),
                use_container_width=True,
                hide_index=True,
            )

    st.caption(
        "ERPNext will still perform server-side "
        "validation during the actual data import."
    )


# ==========================================================
# 24. PROPOSED UPDATE PREVIEW
# ==========================================================

def render_approved_updates_preview(
    execution: MigrationExecutionResult,
) -> None:
    """Display a small preview of proposed cell updates."""

    st.markdown(
        "### 6. Proposed cell updates"
    )

    updates = execution.result.cell_updates

    if not updates:

        st.info(
            "No destination cell updates were proposed."
        )

        return

    preview_rows = []

    def display_value(value):

        if value is None:

            return ""

        return str(value)

    for update in updates[:20]:

        preview_rows.append({
            "Worksheet":
                update.sheet_name,

            "Excel Row":
                update.excel_row,

            "Target Column":
                update.column_name,

            "Original Value":
                display_value(
                    update.original_value
                ),

            "New Value":
                display_value(
                    update.new_value
                ),

            "Method":
                update.matching_method,

            "Source Rows":
                ", ".join(
                    str(row)
                    for row in update.source_rows
                ),

            "Mapping Rows":
                ", ".join(
                    str(row)
                    for row in update.mapping_rows
                ),
        })

    st.dataframe(
        pd.DataFrame(preview_rows),
        use_container_width=True,
        hide_index=True,
    )

    st.caption(
        f"Showing {len(preview_rows):,} of "
        f"{len(updates):,} proposed cell updates."
    )

    if not execution.can_export:

        st.warning(
            "These updates are for diagnostic review only. "
            "They cannot be exported while validation "
            "errors remain."
        )

    st.caption(
        "Preview conversion does not modify "
        "the original migration values."
    )


# ==========================================================
# 25. EXECUTION COMPLETION SUMMARY
# ==========================================================

def render_execution_completion(
    execution: MigrationExecutionResult,
) -> None:
    """Display the complete execution summary."""

    st.divider()

    if execution.status == STATUS_VALIDATION_BLOCKED:

        st.error(
            "Migration processed, but export is blocked."
        )

    elif execution.status == STATUS_REVIEW_REQUIRED:

        st.warning(
            "Migration completed with validation "
            "warnings requiring review."
        )

    else:

        st.success(
            "Migration completed successfully."
        )

    st.progress(
        1.0,
        text=(
            f"Processing complete: "
            f"{execution.total_records:,} records."
        ),
    )

    render_result_metrics(
        execution
    )

    st.divider()

    render_execution_distribution(
        execution
    )

    st.divider()

    render_execution_validation(
        execution
    )

    st.divider()

    render_approved_updates_preview(
        execution
    )

    st.divider()

    st.info(
        "Detailed matching reports and Excel export "
        "controls will be connected in the upcoming "
        "development stages."
    )

    st.caption(
        "No original uploaded workbook has been "
        "modified or overwritten."
    )


# ==========================================================
# 26. EXECUTION CONTROL BUTTONS
# ==========================================================

def render_execution_controls(
    inputs: dict[str, Any],
    config: MigrationConfig,
    validation_options: ValidationOptions,
    state: dict[str, Any],
) -> None:
    """Render migration execution and reset controls."""

    st.markdown(
        "### 2. Execute matching process"
    )

    completed = (
        state["status"]
        in COMPLETED_EXECUTION_STATUSES
    )

    running = (
        state["status"]
        == STATUS_RUNNING
    )

    failed = (
        state["status"]
        in (
            STATUS_FAILED,
            STATUS_PRE_VALIDATION_BLOCKED,
        )
    )

    first, second = st.columns([1, 2])

    with first:

        st.button(
            "Reset migration execution",

            key=(
                SESSION_PREFIX
                + "execution_reset"
            ),

            disabled=running,

            on_click=reset_execution_state,

            args=(
                state["signature"],
            ),

            use_container_width=True,

            help=(
                "Clear the current migration results "
                "while retaining confirmed workbook "
                "inputs and matching configuration. "
                "Historical job statistics are retained."
            ),
        )

    with second:

        label = (
            "Migration processed"
            if completed

            else "Migration running..."
            if running

            else "Retry migration"
            if failed

            else "Start migration"
        )

        execute_clicked = st.button(
            label,

            key=(
                SESSION_PREFIX
                + "execution_start"
            ),

            type="primary",

            disabled=(
                completed
                or running
            ),

            use_container_width=True,
        )

    if execute_clicked:

        execute_with_progress(
            inputs=inputs,
            config=config,
            validation_options=validation_options,
            state=state,
        )

        st.rerun()

    if completed:

        st.caption(
            "This configuration has already been processed. "
            "Reset migration execution if you intentionally "
            "want to create a new execution job."
        )

    elif failed:

        render_execution_failure(
            state
        )


# ==========================================================
# 27. MAIN MIGRATION EXECUTION INTERFACE
# ==========================================================

def render_migration_execution(
    inputs: dict[str, Any],
    config: MigrationConfig,
) -> None:
    """Render the complete migration execution interface."""

    try:

        validation_options = get_execution_context(
            inputs,
            config,
        )

        state = initialize_execution_state(
            inputs,
            config,
            validation_options,
        )

    except ValueError as exc:

        st.error(
            str(exc)
        )

        logger.warning(
            "Migration execution initialization failed: %s",
            exc,
        )

        return

    render_execution_header()

    render_execution_readiness(
        inputs,
        config,
    )

    st.divider()

    render_execution_controls(
        inputs,
        config,
        validation_options,
        state,
    )

    # ------------------------------------------------------
    # CORRECTION:
    #
    # Retrieve results only after processing has completed.
    # Never silently hide result retrieval errors.
    # ------------------------------------------------------

    if (
        state.get("status")
        not in COMPLETED_EXECUTION_STATUSES
    ):

        return

    try:

        execution = get_current_execution(
            inputs,
            config,
        )

    except ValueError as exc:

        st.error(
            f"Migration result retrieval failed: {exc}"
        )

        logger.error(
            "Migration result retrieval failed: %s",
            exc,
        )

        st.caption(
            "Reset migration execution and retry "
            "if the stored result is unavailable."
        )

        return

    try:

        render_execution_completion(
            execution
        )

    except Exception:

        logger.exception(
            "Migration summary rendering failed. "
            "ExecutionID=%s",
            execution.execution_id,
        )

        st.error(
            "Migration was processed, but the result "
            "summary could not be displayed. "
            "Check the terminal or application log "
            "for technical details."
        )


# ==========================================================
# 28. STANDALONE TEST APPLICATION
# ==========================================================

def render_standalone_test() -> None:
    """Test migration execution with synthetic workbooks."""

    st.set_page_config(
        page_title=(
            f"{APP_NAME} | Migration Execution Test"
        ),

        page_icon="▶️",

        layout="wide",

        initial_sidebar_state="collapsed",
    )

    st.info(
        "Standalone development test. "
        "Using synthetic workbooks from "
        "the sample_data folder."
    )

    sample_inputs_key = (
        "migration_execution_test_inputs"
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
                "in the sample_data folder."
            )

            return

    inputs = st.session_state[
        sample_inputs_key
    ]

    render_matching_configuration(
        inputs
    )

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

    render_migration_execution(
        inputs,
        config,
    )

    with st.expander(
        "Developer verification - Session history"
    ):

        history = st.session_state.get(
            "migration_history",
            [],
        )

        statistics = st.session_state.get(
            "migration_stats",
            DEFAULT_MIGRATION_STATS,
        )

        st.write(
            "Recorded jobs:",
            len(history),
        )

        st.json(
            statistics
        )

        if history:

            st.dataframe(
                pd.DataFrame(history),
                use_container_width=True,
                hide_index=True,
            )

    with st.expander(
        "Developer verification - Execution state"
    ):

        state = st.session_state.get(
            EXECUTION_STATE_KEY,
            {},
        )

        if not isinstance(state, dict):

            state = {}

        execution = state.get(
            "execution"
        )

        stored_result = st.session_state.get(
            MIGRATION_RESULT_KEY
        )

        stored_validation = st.session_state.get(
            VALIDATION_RESULT_KEY
        )

        diagnostics = {
            "execution_status":
                state.get("status", STATUS_IDLE),

            "execution_available":
                execution is not None,

            "execution_id":
                getattr(
                    execution,
                    "execution_id",
                    None,
                ),

            "migration_result_available":
                stored_result is not None,

            "validation_result_available":
                stored_validation is not None,

            "result_reference_matches":
                (
                    execution is not None
                    and stored_result is not None
                    and stored_result is getattr(
                        execution,
                        "result",
                        None,
                    )
                ),

            "validation_reference_matches":
                (
                    execution is not None
                    and stored_validation is not None
                    and stored_validation is getattr(
                        execution,
                        "validation",
                        None,
                    )
                ),
        }

        st.json(
            diagnostics
        )

    st.caption(
        f"{APP_NAME} · Version {APP_VERSION}"
    )


# ==========================================================
# 29. STANDALONE ENTRY POINT
# ==========================================================

if __name__ == "__main__":

    render_standalone_test()