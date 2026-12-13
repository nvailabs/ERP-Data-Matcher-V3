"""
ERP Matcher - Simplified Excel Export Interface.

Features:
- Compact output filename controls.
- No warning acknowledgement checkbox.
- Generate button serves as warning acknowledgement.
- Collapsible validation warnings.
- Blocking error protection.
- Output filename validation.
- Final migration revalidation.
- Workbook integrity verification.
- Duplicate generation prevention.
- Session-based export retention.
- Direct Excel download buttons.

Privacy:
- No permanent workbook storage.
- No permanent migration database.
- No automatic file writes.
- All generated files remain in session memory.
"""

from __future__ import annotations

import hashlib
import logging
import sys
import time

from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

import streamlit as st


# ==========================================================
# 1. PROJECT IMPORTS
# ==========================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


from core.exporter import (
    ExportError,
    ExportOptions,
    ExportResult,
    ExportedFile,
    build_destination_filename,
    build_report_filename,
    validate_export_options,
    validate_output_filename,
    export_migration,
)

from core.match_report import MatchReport

from core.migration_execution import (
    MIGRATION_RESULT_KEY,
    VALIDATION_RESULT_KEY,
    MATCH_REPORT_KEY,
    EXPORT_RESULT_KEY,
    WARNINGS_ACKNOWLEDGED_KEY,
    get_current_execution,
)

from core.results_dashboard import (
    REPORT_CONTEXT_KEY,
    validate_report_execution,
    build_report_context,
    build_results_report,
    get_current_report,
    get_export_readiness,
    synchronize_report_state,
)


logger = logging.getLogger(
    "erp_matcher.export_interface"
)


# ==========================================================
# 2. CONSTANTS
# ==========================================================

SESSION_PREFIX = "excel_matching_"

EXPORT_STATE_KEY = (
    SESSION_PREFIX + "export_state"
)

EXPORT_CONTEXT_KEY = (
    SESSION_PREFIX + "export_context"
)

EXPORT_WIDGET_PREFIX = (
    SESSION_PREFIX + "export_widget_"
)

STATUS_IDLE = "Idle"

STATUS_GENERATING = "Generating"

STATUS_COMPLETED = "Completed"

STATUS_BLOCKED = "Blocked"

STATUS_FAILED = "Failed"

HISTORY_EXPORT_STATUS = (
    "Generated - Verified"
)


# ==========================================================
# 3. CUSTOM EXCEPTION
# ==========================================================

class ExportInterfaceError(ValueError):
    """Excel export interface validation error."""


# ==========================================================
# 4. GENERAL HELPERS
# ==========================================================

def get_current_timestamp() -> str:

    return datetime.now(
        timezone.utc
    ).isoformat(timespec="seconds")


def format_file_size(size_bytes: int) -> str:

    if size_bytes < 1024:
        return f"{size_bytes:,} B"

    if size_bytes < 1024 ** 2:
        return f"{size_bytes / 1024:,.1f} KB"

    return (
        f"{size_bytes / 1024 ** 2:,.2f} MB"
    )


def calculate_file_checksum(
    content: bytes,
) -> str:

    if not isinstance(content, bytes):

        raise ExportInterfaceError(
            "Exported file content must be bytes."
        )

    return hashlib.sha256(
        content
    ).hexdigest()


# ==========================================================
# 5. DEFAULT OUTPUT FILENAMES
# ==========================================================

def get_default_output_filenames(
    execution,
) -> tuple[str, str]:

    validate_report_execution(execution)

    original_filename = (
        execution.result.destination_filename
    )

    destination_filename = (
        build_destination_filename(
            original_filename
        )
    )

    report_filename = build_report_filename(
        original_filename
    )

    return (
        destination_filename,
        report_filename,
    )


# ==========================================================
# 6. BUILD AND VALIDATE EXPORT OPTIONS
# ==========================================================

def build_interface_export_options(
    execution,
    destination_filename: str,
    report_filename: str,
    warnings_acknowledged: bool = False,
) -> ExportOptions:

    validate_report_execution(execution)

    if type(warnings_acknowledged) is not bool:

        raise ExportInterfaceError(
            "Warning acknowledgement must be Boolean."
        )

    if not isinstance(destination_filename, str):

        raise ExportInterfaceError(
            "Enter a valid destination filename."
        )

    if not isinstance(report_filename, str):

        raise ExportInterfaceError(
            "Enter a valid matching report filename."
        )

    destination_filename = (
        destination_filename.strip()
    )

    report_filename = (
        report_filename.strip()
    )

    if not destination_filename:

        raise ExportInterfaceError(
            "Destination filename is required."
        )

    if not report_filename:

        raise ExportInterfaceError(
            "Matching report filename is required."
        )

    validate_output_filename(
        destination_filename
    )

    validate_output_filename(
        report_filename
    )

    original_filename = (
        execution.result.destination_filename
    )

    expected_extension = Path(
        original_filename
    ).suffix.lower()

    if (
        Path(destination_filename).suffix.lower()
        != expected_extension
    ):

        raise ExportInterfaceError(
            "Destination output must retain the "
            f"{expected_extension} extension."
        )

    if Path(report_filename).suffix.lower() != ".xlsx":

        raise ExportInterfaceError(
            "The matching report must use "
            "the .xlsx extension."
        )

    destination_filename = (
        build_destination_filename(
            original_filename,
            destination_filename,
        )
    )

    report_filename = build_report_filename(
        original_filename,
        report_filename,
    )

    if (
        destination_filename.casefold()
        == report_filename.casefold()
    ):

        raise ExportInterfaceError(
            "Destination and report filenames "
            "must be different."
        )

    original_names = {
        Path(
            execution.result.source_filename
        ).name.casefold(),

        Path(
            execution.result.destination_filename
        ).name.casefold(),

        Path(
            execution.result.mapping_filename
        ).name.casefold(),
    }

    for filename in (
        destination_filename,
        report_filename,
    ):

        if filename.casefold() in original_names:

            raise ExportInterfaceError(
                "Output filenames must not match "
                "an original uploaded workbook."
            )

    options = ExportOptions(
        warnings_acknowledged=warnings_acknowledged,

        destination_output_filename=(
            destination_filename
        ),

        report_output_filename=(
            report_filename
        ),
    )

    validate_export_options(options)

    return options


# ==========================================================
# 7. VALIDATE EXPORT PREREQUISITES
# ==========================================================

def validate_export_prerequisites(
    inputs,
    execution,
    report: MatchReport,
    options: ExportOptions,
) -> dict[str, Any]:

    validate_report_execution(execution)

    validate_export_options(options)

    if not isinstance(report, MatchReport):

        raise ExportInterfaceError(
            "A valid matching report is required."
        )

    if not isinstance(inputs, dict):

        raise ExportInterfaceError(
            "Confirmed workbook inputs are required."
        )

    if (
        inputs.get("input_signature")
        != execution.input_signature
    ):

        raise ExportInterfaceError(
            "Workbook inputs have changed."
        )

    for role in (
        "source",
        "destination",
        "mapping",
    ):

        if inputs.get(role) is None:

            raise ExportInterfaceError(
                f"The {role} workbook is unavailable."
            )

    destination_content = inputs.get(
        "destination_content"
    )

    if (
        not isinstance(destination_content, bytes)

        or not destination_content
    ):

        raise ExportInterfaceError(
            "Original destination workbook "
            "content is unavailable."
        )

    if (
        inputs["destination"].row_count
        != execution.total_records
    ):

        raise ExportInterfaceError(
            "Destination record count has changed."
        )

    readiness = get_export_readiness(
        execution,
        report,
    )

    if not readiness["report_consistent"]:

        raise ExportInterfaceError(
            "Matching report consistency "
            "verification failed."
        )

    if not readiness["validation_eligible"]:

        raise ExportInterfaceError(
            "Blocking validation errors prevent export."
        )

    # Existing backend authorization remains active.
    #
    # The Generate button supplies acknowledgement.
    # No warning protection is removed from the backend.

    execution.validation.authorize_export(
        warnings_acknowledged=(
            options.warnings_acknowledged
        )
    )

    return readiness


# ==========================================================
# 8. VERIFY GENERATED OUTPUT
# ==========================================================

def verify_interface_export_result(
    export_result: ExportResult,
    execution,
    report: MatchReport,
    options: ExportOptions,
) -> None:

    if not isinstance(
        export_result,
        ExportResult,
    ):

        raise ExportInterfaceError(
            "Invalid export result."
        )

    if export_result.integrity_verified is not True:

        raise ExportInterfaceError(
            "Workbook integrity verification failed."
        )

    if not export_result.validation.can_export:

        raise ExportInterfaceError(
            "Final export validation failed."
        )

    export_result.validation.authorize_export(
        warnings_acknowledged=(
            options.warnings_acknowledged
        )
    )

    if (
        export_result.updated_cells
        != execution.total_updates
    ):

        raise ExportInterfaceError(
            "Exported update count does not match "
            "the migration result."
        )

    generated_report = export_result.report

    if not isinstance(
        generated_report,
        MatchReport,
    ):

        raise ExportInterfaceError(
            "Generated matching report is invalid."
        )

    if (
        generated_report.total_records
        != report.total_records

        or generated_report.total_updated
        != report.total_updated

        or generated_report.total_matched
        != report.total_matched
    ):

        raise ExportInterfaceError(
            "Generated report totals have changed."
        )

    if not generated_report.validation_available:

        raise ExportInterfaceError(
            "Generated report validation is unavailable."
        )

    if (
        generated_report.validation_can_export
        != report.validation_can_export
    ):

        raise ExportInterfaceError(
            "Generated report validation has changed."
        )

    if not generated_report.detailed_dataframe.equals(
        report.detailed_dataframe
    ):

        raise ExportInterfaceError(
            "Generated matching details differ "
            "from the current report."
        )

    if not generated_report.mapping_issues_dataframe.equals(
        report.mapping_issues_dataframe
    ):

        raise ExportInterfaceError(
            "Generated mapping findings have changed."
        )

    if not generated_report.validation_dataframe.equals(
        report.validation_dataframe
    ):

        raise ExportInterfaceError(
            "Generated report validation findings "
            "have changed."
        )

    if not export_result.validation.to_dataframe().equals(
        execution.validation.to_dataframe()
    ):

        raise ExportInterfaceError(
            "Final validation findings have changed. "
            "Review the current migration again."
        )

    files = (
        (
            export_result.destination_file,
            options.destination_output_filename,
        ),
        (
            export_result.report_file,
            options.report_output_filename,
        ),
    )

    for exported_file, expected_name in files:

        if not isinstance(
            exported_file,
            ExportedFile,
        ):

            raise ExportInterfaceError(
                "Invalid generated Excel file."
            )

        if (
            not isinstance(
                exported_file.content,
                bytes,
            )

            or not exported_file.content
        ):

            raise ExportInterfaceError(
                "Generated Excel file is empty."
            )

        if exported_file.filename != expected_name:

            raise ExportInterfaceError(
                "Generated output filename is incorrect."
            )


# ==========================================================
# 9. EXECUTE VERIFIED EXCEL EXPORT
# ==========================================================

def execute_excel_export(
    inputs,
    execution,
    report: MatchReport,
    options: ExportOptions,
    stage_callback: Callable[[str], None] | None = None,
) -> ExportResult:

    def update(message: str):

        if stage_callback is not None:

            stage_callback(message)

    defaults = get_default_output_filenames(
        execution
    )

    validate_export_options(options)

    options = build_interface_export_options(
        execution=execution,

        destination_filename=(
            options.destination_output_filename
            if options.destination_output_filename is not None
            else defaults[0]
        ),

        report_filename=(
            options.report_output_filename
            if options.report_output_filename is not None
            else defaults[1]
        ),

        warnings_acknowledged=(
            options.warnings_acknowledged
        ),
    )

    update(
        "Checking export prerequisites..."
    )

    validate_export_prerequisites(
        inputs,
        execution,
        report,
        options,
    )

    # Rebuild the report to detect changed results.

    rebuilt_report = build_results_report(
        execution
    )

    comparisons = (
        (
            rebuilt_report.detailed_dataframe,
            report.detailed_dataframe,
        ),

        (
            rebuilt_report.validation_dataframe,
            report.validation_dataframe,
        ),

        (
            rebuilt_report.mapping_issues_dataframe,
            report.mapping_issues_dataframe,
        ),
    )

    for current, previous in comparisons:

        if not current.equals(previous):

            raise ExportInterfaceError(
                "Matching report content has changed."
            )

    update(
        "Generating Excel workbooks and "
        "verifying workbook integrity..."
    )

    result = export_migration(
        destination_content=(
            inputs["destination_content"]
        ),

        source=inputs["source"],

        destination=inputs["destination"],

        mapping=inputs["mapping"],

        config=execution.config,

        result=execution.result,

        validation_options=(
            execution.validation_options
        ),

        export_options=options,
    )

    update(
        "Verifying generated output files..."
    )

    verify_interface_export_result(
        result,
        execution,
        report,
        options,
    )

    return result


# ==========================================================
# 10. RESOLVE CURRENT EXPORT CONTEXT
# ==========================================================

def resolve_export_context(
    inputs,
    config,
):

    execution = get_current_execution(
        inputs,
        config,
    )

    report = get_current_report(
        inputs,
        config,
    )

    if (
        st.session_state.get(
            MIGRATION_RESULT_KEY
        )
        is not execution.result
    ):

        raise ExportInterfaceError(
            "Migration result is no longer current."
        )

    if (
        st.session_state.get(
            VALIDATION_RESULT_KEY
        )
        is not execution.validation
    ):

        raise ExportInterfaceError(
            "Validation result is no longer current."
        )

    if (
        st.session_state.get(
            MATCH_REPORT_KEY
        )
        is not report
    ):

        raise ExportInterfaceError(
            "Matching report is no longer current."
        )

    return execution, report


# ==========================================================
# 11. CONTEXT AND SIGNATURE
# ==========================================================

def build_export_context(
    execution,
    report,
) -> tuple:

    return (
        build_report_context(execution),
        id(execution.result),
        id(execution.validation),
        id(report),
    )


def build_export_signature(
    execution,
    report,
    options,
) -> tuple:

    return (
        build_export_context(
            execution,
            report,
        ),

        options,
    )


# ==========================================================
# 12. CREATE EXPORT SESSION STATE
# ==========================================================

def create_export_state() -> dict[str, Any]:

    return {
        "status": STATUS_IDLE,
        "context": None,
        "signature": None,
        "result": None,
        "completed_at": None,
        "elapsed_seconds": None,
        "destination_checksum": None,
        "report_checksum": None,
        "error_message": None,
    }


# ==========================================================
# 13. EXPORT WIDGET KEYS
# ==========================================================

def get_export_widget_prefix(
    execution,
    report,
) -> str:

    return (
        EXPORT_WIDGET_PREFIX
        + execution.execution_id
        + "_"
        + str(id(report))
        + "_"
    )


def get_export_widget_key(
    execution,
    report,
    name: str,
) -> str:

    return (
        get_export_widget_prefix(
            execution,
            report,
        )

        + name
    )


def clear_export_widget_state(
    keep_prefix: str | None = None,
) -> None:

    for key in list(
        st.session_state.keys()
    ):

        if not isinstance(key, str):
            continue

        if not key.startswith(
            EXPORT_WIDGET_PREFIX
        ):
            continue

        if (
            keep_prefix is not None
            and key.startswith(keep_prefix)
        ):

            continue

        del st.session_state[key]


# ==========================================================
# 14. COMPLETE EXPORT RESET
# ==========================================================

def clear_export_state(
    clear_widgets: bool = True,
) -> None:

    st.session_state[
        EXPORT_RESULT_KEY
    ] = None

    st.session_state.pop(
        EXPORT_CONTEXT_KEY,
        None,
    )

    st.session_state.pop(
        EXPORT_STATE_KEY,
        None,
    )

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = False

    if clear_widgets:

        clear_export_widget_state()


# ==========================================================
# 15. CLEAR GENERATED OUTPUT ONLY
# ==========================================================

def clear_generated_export() -> None:
    """
    Clear generated files without clearing the
    current filename input widgets.
    """

    previous = st.session_state.get(
        EXPORT_STATE_KEY
    )

    context = (
        previous.get("context")

        if isinstance(previous, dict)

        else None
    )

    st.session_state[
        EXPORT_RESULT_KEY
    ] = None

    st.session_state.pop(
        EXPORT_CONTEXT_KEY,
        None,
    )

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = False

    state = create_export_state()

    state["context"] = context

    st.session_state[
        EXPORT_STATE_KEY
    ] = state


# ==========================================================
# 16. SYNCHRONIZE EXPORT STATE
# ==========================================================

def synchronize_export_state() -> None:

    synchronize_report_state()

    migration = st.session_state.get(
        MIGRATION_RESULT_KEY
    )

    validation = st.session_state.get(
        VALIDATION_RESULT_KEY
    )

    report = st.session_state.get(
        MATCH_REPORT_KEY
    )

    report_context = st.session_state.get(
        REPORT_CONTEXT_KEY
    )

    if (
        migration is None

        or validation is None

        or report is None

        or not isinstance(
            report_context,
            tuple,
        )

        or len(report_context) != 3
    ):

        clear_export_state()

        return

    state = st.session_state.get(
        EXPORT_STATE_KEY
    )

    if not isinstance(state, dict):

        if (
            st.session_state.get(
                EXPORT_RESULT_KEY
            ) is not None

            or st.session_state.get(
                EXPORT_CONTEXT_KEY
            ) is not None
        ):

            clear_export_state()

        return

    expected_context = (
        report_context[0],
        id(migration),
        id(validation),
        id(report),
    )

    if state.get("context") != expected_context:

        clear_export_state()

        return

    if state.get("status") == STATUS_COMPLETED:

        result = state.get("result")

        if (
            not isinstance(result, ExportResult)

            or result is not st.session_state.get(
                EXPORT_RESULT_KEY
            )

            or state.get("signature")
            != st.session_state.get(
                EXPORT_CONTEXT_KEY
            )

            or result.integrity_verified is not True
        ):

            clear_export_state()


# ==========================================================
# 17. INITIALIZE EXPORT STATE
# ==========================================================

def initialize_export_state(
    execution,
    report,
) -> dict[str, Any]:

    synchronize_export_state()

    context = build_export_context(
        execution,
        report,
    )

    state = st.session_state.get(
        EXPORT_STATE_KEY
    )

    if (
        not isinstance(state, dict)

        or state.get("context") != context
    ):

        clear_export_state()

        state = create_export_state()

        state["context"] = context

        st.session_state[
            EXPORT_STATE_KEY
        ] = state

    elif state.get("status") == STATUS_GENERATING:

        signature = state.get(
            "signature"
        )

        clear_generated_export()

        state = st.session_state[
            EXPORT_STATE_KEY
        ]

        state.update({
            "status": STATUS_FAILED,

            "signature": signature,

            "error_message": (
                "The previous export was interrupted. "
                "Click Generate to retry."
            ),
        })

    clear_export_widget_state(
        keep_prefix=get_export_widget_prefix(
            execution,
            report,
        )
    )

    return state


# ==========================================================
# 18. SYNCHRONIZE EXPORT OPTIONS
# ==========================================================

def synchronize_export_options(
    execution,
    report,
    options: ExportOptions,
) -> dict[str, Any]:

    context = build_export_context(
        execution,
        report,
    )

    signature = build_export_signature(
        execution,
        report,
        options,
    )

    state = st.session_state.get(
        EXPORT_STATE_KEY
    )

    if (
        not isinstance(state, dict)

        or state.get("context") != context

        or state.get("signature") != signature
    ):

        clear_generated_export()

        state = st.session_state[
            EXPORT_STATE_KEY
        ]

        state["context"] = context

        state["signature"] = signature

    st.session_state[
        EXPORT_STATE_KEY
    ] = state

    # IMPORTANT:
    #
    # Do not acknowledge warnings merely because
    # output filenames have been displayed.
    #
    # Acknowledgement is recorded when generation
    # is explicitly requested.

    return state


# ==========================================================
# 19. UPDATE TEMPORARY MIGRATION HISTORY
# ==========================================================

def record_export_history(
    execution,
    result,
    completed_at: str,
    elapsed_seconds: float,
) -> bool:

    history = st.session_state.get(
        "migration_history"
    )

    if not isinstance(history, list):

        return False

    found = False

    updated_history = []

    for record in history:

        if (
            isinstance(record, dict)

            and record.get("Execution ID")
            == execution.execution_id
        ):

            record = {
                **record,

                "Export Status":
                    HISTORY_EXPORT_STATUS,

                "Exported At":
                    completed_at,

                "Destination Output":
                    result.destination_file.filename,

                "Matching Report Output":
                    result.report_file.filename,

                "Export Updated Cells":
                    result.updated_cells,

                "Export Integrity Verified":
                    result.integrity_verified,

                "Export Duration Seconds":
                    elapsed_seconds,
            }

            found = True

        updated_history.append(record)

    if found:

        st.session_state[
            "migration_history"
        ] = updated_history

    return found


# ==========================================================
# 20. STORE VERIFIED EXPORT RESULT
# ==========================================================

def store_export_result(
    execution,
    report,
    options: ExportOptions,
    result: ExportResult,
    elapsed_seconds: float,
) -> None:

    verify_interface_export_result(
        result,
        execution,
        report,
        options,
    )

    state = st.session_state.get(
        EXPORT_STATE_KEY
    )

    signature = build_export_signature(
        execution,
        report,
        options,
    )

    if (
        not isinstance(state, dict)

        or state.get("status") != STATUS_GENERATING

        or state.get("signature") != signature
    ):

        raise ExportInterfaceError(
            "Export generation context has changed."
        )

    if (
        st.session_state.get(
            MIGRATION_RESULT_KEY
        )
        is not execution.result

        or st.session_state.get(
            VALIDATION_RESULT_KEY
        )
        is not execution.validation

        or st.session_state.get(
            MATCH_REPORT_KEY
        )
        is not report
    ):

        raise ExportInterfaceError(
            "Migration data changed during export."
        )

    completed_at = get_current_timestamp()

    state.update({
        "status":
            STATUS_COMPLETED,

        "result":
            result,

        "completed_at":
            completed_at,

        "elapsed_seconds":
            elapsed_seconds,

        "destination_checksum":
            calculate_file_checksum(
                result.destination_file.content
            ),

        "report_checksum":
            calculate_file_checksum(
                result.report_file.content
            ),

        "error_message":
            None,
    })

    st.session_state[
        EXPORT_STATE_KEY
    ] = state

    st.session_state[
        EXPORT_RESULT_KEY
    ] = result

    st.session_state[
        EXPORT_CONTEXT_KEY
    ] = signature

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = options.warnings_acknowledged

    record_export_history(
        execution,
        result,
        completed_at,
        elapsed_seconds,
    )


# ==========================================================
# 21. RETRIEVE CURRENT VERIFIED EXPORT
# ==========================================================

def get_current_export(
    inputs,
    config,
    options: ExportOptions | None = None,
) -> ExportResult:

    execution, report = resolve_export_context(
        inputs,
        config,
    )

    state = st.session_state.get(
        EXPORT_STATE_KEY
    )

    if not isinstance(state, dict):

        raise ExportInterfaceError(
            "Excel files have not been generated."
        )

    if state.get("status") != STATUS_COMPLETED:

        raise ExportInterfaceError(
            "Verified Excel generation is incomplete."
        )

    result = state.get("result")

    if not isinstance(result, ExportResult):

        raise ExportInterfaceError(
            "Stored Excel output is invalid."
        )

    if (
        st.session_state.get(
            EXPORT_RESULT_KEY
        )
        is not result
    ):

        raise ExportInterfaceError(
            "Generated Excel output was invalidated."
        )

    signature = state.get("signature")

    if (
        not isinstance(signature, tuple)

        or len(signature) != 2

        or not isinstance(
            signature[1],
            ExportOptions,
        )
    ):

        raise ExportInterfaceError(
            "Stored export signature is invalid."
        )

    stored_options = signature[1]

    if (
        options is not None

        and options != stored_options
    ):

        raise ExportInterfaceError(
            "Export options have changed."
        )

    expected_signature = build_export_signature(
        execution,
        report,
        stored_options,
    )

    if (
        signature != expected_signature

        or st.session_state.get(
            EXPORT_CONTEXT_KEY
        ) != expected_signature

        or state.get("context")
        != expected_signature[0]
    ):

        raise ExportInterfaceError(
            "Generated output is no longer current."
        )

    if (
        st.session_state.get(
            WARNINGS_ACKNOWLEDGED_KEY,
            False,
        )
        is not stored_options.warnings_acknowledged
    ):

        raise ExportInterfaceError(
            "Export authorization has changed."
        )

    validate_export_prerequisites(
        inputs,
        execution,
        report,
        stored_options,
    )

    if result.integrity_verified is not True:

        raise ExportInterfaceError(
            "Excel output integrity is not verified."
        )

    if result.updated_cells != execution.total_updates:

        raise ExportInterfaceError(
            "Generated output count has changed."
        )

    return result


# ==========================================================
# 22. GENERATE CURRENT EXPORT
# ==========================================================

def generate_current_export(
    inputs,
    config,
    options: ExportOptions,
    stage_callback=None,
) -> ExportResult:

    execution, report = resolve_export_context(
        inputs,
        config,
    )

    defaults = get_default_output_filenames(
        execution
    )

    validate_export_options(options)

    options = build_interface_export_options(
        execution=execution,

        destination_filename=(
            options.destination_output_filename
            if options.destination_output_filename is not None
            else defaults[0]
        ),

        report_filename=(
            options.report_output_filename
            if options.report_output_filename is not None
            else defaults[1]
        ),

        warnings_acknowledged=(
            options.warnings_acknowledged
        ),
    )

    validate_export_prerequisites(
        inputs,
        execution,
        report,
        options,
    )

    signature = build_export_signature(
        execution,
        report,
        options,
    )

    existing = st.session_state.get(
        EXPORT_STATE_KEY
    )

    if isinstance(existing, dict):

        if existing.get("status") == STATUS_GENERATING:

            raise ExportInterfaceError(
                "Excel generation is already in progress."
            )

        if (
            existing.get("status") == STATUS_COMPLETED

            and existing.get("signature") == signature
        ):

            # Reuse the existing verified output.
            # Do not generate the same files again.

            return get_current_export(
                inputs,
                config,
                options,
            )

    state = synchronize_export_options(
        execution,
        report,
        options,
    )

    state["status"] = STATUS_GENERATING

    state["error_message"] = None

    st.session_state[
        EXPORT_STATE_KEY
    ] = state

    # Record acknowledgement only for this explicitly
    # requested generation operation.

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = options.warnings_acknowledged

    started = time.perf_counter()

    try:

        result = execute_excel_export(
            inputs,
            execution,
            report,
            options,
            stage_callback=stage_callback,
        )

        current_execution, current_report = (
            resolve_export_context(
                inputs,
                config,
            )
        )

        current_signature = build_export_signature(
            current_execution,
            current_report,
            options,
        )

        if current_signature != signature:

            raise ExportInterfaceError(
                "Export context changed during generation."
            )

        elapsed = round(
            time.perf_counter() - started,
            3,
        )

        store_export_result(
            execution,
            report,
            options,
            result,
            elapsed,
        )

        return result

    except Exception as exc:

        clear_generated_export()

        failed_state = st.session_state[
            EXPORT_STATE_KEY
        ]

        failed_state.update({
            "status":
                STATUS_FAILED,

            "context":
                signature[0],

            "signature":
                signature,

            "error_message":
                (
                    str(exc)

                    if isinstance(
                        exc,
                        (
                            ExportError,
                            ExportInterfaceError,
                        ),
                    )

                    else (
                        "Excel generation failed. "
                        "Review the inputs and retry."
                    )
                ),
        })

        # Do not log workbook names or confidential
        # exception details.

        logger.warning(
            "Verified Excel generation failed."
        )

        raise


# ==========================================================
# 23. RESET CURRENT EXPORT
# ==========================================================

def reset_current_export() -> None:

    clear_export_state(
        clear_widgets=True
    )


# ==========================================================
# 24. COMPACT EXPORT HEADER
# ==========================================================

def render_export_header() -> None:

    st.markdown(
        "#### Output files"
    )

    st.caption(
        "Accept the suggested filenames or enter "
        "your preferred names."
    )


# ==========================================================
# 25. EXPORT PREREQUISITES
# ==========================================================

def render_export_prerequisites(
    execution,
    report,
) -> dict[str, Any]:

    readiness = get_export_readiness(
        execution,
        report,
    )

    if not readiness["report_consistent"]:

        st.error(
            "Matching report consistency checks failed."
        )

    elif not readiness["validation_eligible"]:

        st.error(
            "Blocking validation errors prevent "
            "Excel generation."
        )

    return readiness


# ==========================================================
# 26. COLLAPSIBLE VALIDATION WARNINGS
# ==========================================================

def render_warning_acknowledgement(
    execution,
    report,
) -> bool:
    """
    Display validation warnings without a checkbox.

    This function does not acknowledge anything.
    Its return value indicates whether acknowledgement
    has already been recorded for the current export.

    Clicking Generate performs acknowledgement.
    """

    validation = execution.validation

    if not validation.can_export:

        st.error(
            "Blocking validation errors prevent export."
        )

        return False

    warning_count = validation.warning_count

    if warning_count == 0:

        return False

    with st.expander(
        f"Validation warnings ({warning_count:,})",
        expanded=False,
    ):

        findings = validation.to_dataframe()

        if "Severity" in findings.columns:

            findings = findings.loc[
                findings["Severity"]
                .astype(str)
                .str.upper()
                == "WARNING"
            ]

        st.dataframe(
            findings,

            use_container_width=True,

            hide_index=True,
        )

    # No st.checkbox() is rendered here.

    return bool(
        st.session_state.get(
            WARNINGS_ACKNOWLEDGED_KEY,
            False,
        )
    )


# ==========================================================
# 27. COMPACT OUTPUT FILENAME CONTROLS
# ==========================================================

def render_output_filename_controls(
    execution,
    report,
) -> tuple[str, str]:

    default_destination, default_report = (
        get_default_output_filenames(
            execution
        )
    )

    first, second = st.columns(2)

    with first:

        destination_filename = st.text_input(
            "Updated destination workbook",

            value=default_destination,

            key=get_export_widget_key(
                execution,
                report,
                "destination_filename",
            ),
        )

    with second:

        report_filename = st.text_input(
            "Matching audit report",

            value=default_report,

            key=get_export_widget_key(
                execution,
                report,
                "report_filename",
            ),
        )

    return (
        destination_filename,
        report_filename,
    )


# ==========================================================
# 28. GENERATE WITH COMPACT STATUS
# ==========================================================

def generate_with_status(
    inputs,
    config,
    options,
) -> bool:

    with st.status(
        "Generating verified Excel files...",

        expanded=False,
    ) as status:

        def update(message: str):

            status.write(message)

        try:

            generate_current_export(
                inputs,
                config,
                options,
                stage_callback=update,
            )

        except Exception:

            status.update(
                label="Excel generation failed",

                state="error",

                expanded=False,
            )

            return False

        status.update(
            label="Excel files generated and verified",

            state="complete",

            expanded=False,
        )

    return True


# ==========================================================
# 29. DIRECT GENERATE BUTTON
# ==========================================================

def render_export_controls(
    inputs,
    config,
    execution,
    report,
    options,
    readiness,
) -> None:

    state = st.session_state.get(
        EXPORT_STATE_KEY,
        {},
    )

    completed = (
        state.get("status")
        == STATUS_COMPLETED
    )

    generating = (
        state.get("status")
        == STATUS_GENERATING
    )

    if completed:

        return

    disabled = (
        not readiness["report_consistent"]

        or not readiness["validation_eligible"]

        or generating
    )

    if execution.validation.warning_count > 0:

        st.caption(
            "By clicking Generate, you acknowledge "
            "the validation warnings. Unresolved "
            "records will remain unchanged."
        )

    clicked = st.button(
        "Generate Verified Excel Files",

        key=get_export_widget_key(
            execution,
            report,
            "generate",
        ),

        type="primary",

        disabled=disabled,

        use_container_width=True,
    )

    if clicked:

        # The user has explicitly requested export.
        #
        # No separate warning checkbox is required.
        # The options already represent acknowledgement
        # for this generation operation.

        success = generate_with_status(
            inputs,
            config,
            options,
        )

        if success:

            st.rerun()

    current_state = st.session_state.get(
        EXPORT_STATE_KEY,
        {},
    )

    if (
        current_state.get("status") == STATUS_FAILED

        and current_state.get("error_message")
    ):

        st.error(
            current_state["error_message"]
        )


# ==========================================================
# 30. COMPACT EXPORT SUCCESS SUMMARY
# ==========================================================

def render_export_summary(
    result: ExportResult,
) -> None:

    st.success(
        "Both Excel files generated successfully "
        "and passed workbook integrity verification."
    )

    st.caption(
        f"{result.updated_cells:,} verified cell updates"
        f" · {format_file_size(result.total_size_bytes)}"
        " total output size"
    )


# ==========================================================
# 31. DOWNLOAD BUTTON
# ==========================================================

def render_download_card(
    title: str,
    exported_file: ExportedFile,
    widget_key: str,
    primary: bool = False,
) -> None:

    with st.container(border=True):

        st.markdown(
            f"**{title}**"
        )

        st.text(
            exported_file.filename
        )

        st.caption(
            format_file_size(
                exported_file.size_bytes
            )
        )

        st.download_button(
            label=f"Download {title}",

            data=exported_file.content,

            file_name=exported_file.filename,

            mime=exported_file.mime_type,

            key=widget_key,

            type=(
                "primary"
                if primary
                else "secondary"
            ),

            use_container_width=True,

            on_click="ignore",
        )


# ==========================================================
# 32. BOTH EXCEL DOWNLOADS
# ==========================================================

def render_export_downloads(
    execution,
    report,
    result: ExportResult,
) -> None:

    first, second = st.columns(2)

    with first:

        render_download_card(
            title="Updated Excel",

            exported_file=(
                result.destination_file
            ),

            widget_key=get_export_widget_key(
                execution,
                report,
                "destination_download",
            ),

            primary=True,
        )

    with second:

        render_download_card(
            title="Matching Report",

            exported_file=(
                result.report_file
            ),

            widget_key=get_export_widget_key(
                execution,
                report,
                "report_download",
            ),
        )


# ==========================================================
# 33. OPTIONAL EXPORT METADATA
# ==========================================================

def render_export_metadata(
    result: ExportResult,
) -> None:

    with st.expander(
        "Export verification details",
        expanded=False,
    ):

        state = st.session_state.get(
            EXPORT_STATE_KEY,
            {},
        )

        st.json({
            "integrity_verified":
                result.integrity_verified,

            "updated_cells":
                result.updated_cells,

            "completed_at":
                state.get("completed_at"),

            "elapsed_seconds":
                state.get("elapsed_seconds"),

            "destination_sha256":
                state.get(
                    "destination_checksum"
                ),

            "report_sha256":
                state.get(
                    "report_checksum"
                ),

            "warnings_acknowledged":
                st.session_state.get(
                    WARNINGS_ACKNOWLEDGED_KEY,
                    False,
                ),

            "persistent_storage":
                False,
        })


# ==========================================================
# 34. OPTIONAL EXPORT DIAGNOSTICS
# ==========================================================

def render_export_diagnostics(
    inputs=None,
    config=None,
) -> None:

    state = st.session_state.get(
        EXPORT_STATE_KEY,
        {},
    )

    if not isinstance(state, dict):

        state = {}

    available = False

    if inputs is not None and config is not None:

        try:

            get_current_export(
                inputs,
                config,
            )

            available = True

        except ValueError:

            pass

    st.json({
        "status":
            state.get(
                "status",
                STATUS_IDLE,
            ),

        "export_available":
            available,

        "export_context_available":
            st.session_state.get(
                EXPORT_CONTEXT_KEY
            ) is not None,

        "warnings_acknowledged":
            st.session_state.get(
                WARNINGS_ACKNOWLEDGED_KEY,
                False,
            ),

        "persistent_storage":
            False,
    })


# ==========================================================
# 35. MAIN SIMPLIFIED EXPORT INTERFACE
# ==========================================================

def render_export_interface(
    inputs,
    config,
) -> None:

    synchronize_export_state()

    try:

        execution, report = resolve_export_context(
            inputs,
            config,
        )

        initialize_export_state(
            execution,
            report,
        )

    except ValueError:

        clear_export_state()

        st.warning(
            "Complete a valid migration before "
            "generating Excel files."
        )

        return

    readiness = render_export_prerequisites(
        execution,
        report,
    )

    if (
        not readiness["report_consistent"]

        or not readiness["validation_eligible"]
    ):

        clear_generated_export()

        return

    # ------------------------------------------------------
    # COMPACT FILENAME INPUTS
    # ------------------------------------------------------

    render_export_header()

    destination_filename, report_filename = (
        render_output_filename_controls(
            execution,
            report,
        )
    )

    # Prepare the proposed export options.
    #
    # True here represents the acknowledgement that
    # will accompany a Generate button click.
    #
    # The actual session acknowledgement is not set
    # until generate_current_export() is executed.

    acknowledgement_on_generate = (
        execution.validation.warning_count > 0
    )

    try:

        options = build_interface_export_options(
            execution=execution,

            destination_filename=(
                destination_filename
            ),

            report_filename=(
                report_filename
            ),

            warnings_acknowledged=(
                acknowledgement_on_generate
            ),
        )

    except ValueError as exc:

        clear_generated_export()

        st.error(str(exc))

        st.button(
            "Generate Verified Excel Files",

            key=get_export_widget_key(
                execution,
                report,
                "invalid_generate",
            ),

            disabled=True,

            use_container_width=True,

            type="primary",
        )

        return

    # Filename changes invalidate previous files.

    state = synchronize_export_options(
        execution,
        report,
        options,
    )

    # ------------------------------------------------------
    # COLLAPSIBLE WARNINGS - NO CHECKBOX
    # ------------------------------------------------------

    render_warning_acknowledgement(
        execution,
        report,
    )

    # ------------------------------------------------------
    # GENERATION OR VERIFIED DOWNLOADS
    # ------------------------------------------------------

    if state.get("status") == STATUS_COMPLETED:

        try:

            result = get_current_export(
                inputs,
                config,
                options,
            )

        except ValueError:

            clear_generated_export()

            st.warning(
                "Previous output is no longer current. "
                "Generate the Excel files again."
            )

        else:

            render_export_summary(
                result
            )

            render_export_downloads(
                execution,
                report,
                result,
            )

            render_export_metadata(
                result
            )

            return

    # Only one processing button is required.

    render_export_controls(
        inputs,
        config,
        execution,
        report,
        options,
        readiness,
    )