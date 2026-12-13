"""
ERP Matcher - Simplified Excel Matching Interface.

Screen 1:
    Upload workbooks and select matching columns.

Screen 2:
    Review validation, generate and download Excel files.

All workbook processing remains session-based.
No permanent database or workbook storage is introduced.
"""

from __future__ import annotations

import hashlib
import sys

from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st


# ==========================================================
# 1. PROJECT IMPORTS
# ==========================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


from config.settings import (
    APP_NAME,
    APP_VERSION,
    MAX_UPLOAD_SIZE_MB,
    MAX_UPLOAD_SIZE_BYTES,
    DEFAULT_HEADER_ROW,
    DEFAULT_OVERWRITE,
    PREVIEW_ROW_COUNT,
)

from core.excel_reader import (
    ExcelReaderError,
    WorkbookInfo,
    SheetData,
    MAX_ROWS,
    inspect_workbook,
    read_sheet,
)

from core.name_matcher import is_missing_value

from core.matching_configuration import (
    CONFIGURATION_STATE_KEY,
    MIGRATION_CONFIG_KEY,
    CONFIGURATION_CONFIRMED_KEY,
    VALIDATION_OPTIONS_KEY,
    create_configuration_state,
    build_migration_config,
    get_confirmed_configuration,
)

from core.validator import (
    DEFAULT_VALIDATION_OPTIONS,
    validate_pre_migration,
)

from core.migration_execution import (
    EXECUTION_STATE_KEY,
    MIGRATION_RESULT_KEY,
    VALIDATION_RESULT_KEY,
    MATCH_REPORT_KEY,
    EXPORT_RESULT_KEY,
    WARNINGS_ACKNOWLEDGED_KEY,
    DEFAULT_MIGRATION_STATS,
    execute_migration,
    build_execution_signature,
    build_history_record,
    get_current_execution,
)

from core.results_dashboard import (
    REPORT_CONTEXT_KEY,
    REPORT_WIDGET_PREFIX,
    get_or_create_report,
    get_current_report,
    get_export_readiness,
    render_results_dashboard,
    clear_report_state,
)

from core.export_interface import (
    EXPORT_STATE_KEY,
    EXPORT_CONTEXT_KEY,
    EXPORT_WIDGET_PREFIX,
    render_export_interface,
    get_current_export,
    synchronize_export_state,
    clear_export_state,
)


# ==========================================================
# 2. CONSTANTS
# ==========================================================

SESSION_PREFIX = "excel_matching_"

STATE_KEY = SESSION_PREFIX + "state"

CONFIRMED_INPUTS_KEY = (
    SESSION_PREFIX + "confirmed_inputs"
)

SCREEN_KEY = (
    SESSION_PREFIX + "simple_screen"
)

DRAFT_KEY = (
    SESSION_PREFIX + "simple_draft"
)

PROCESSING_KEY = (
    SESSION_PREFIX + "simple_processing"
)

ERROR_KEY = (
    SESSION_PREFIX + "simple_error"
)

PRE_VALIDATION_KEY = (
    SESSION_PREFIX + "simple_pre_validation"
)

EXPORT_WIDGET_STORE_KEY = (
    SESSION_PREFIX + "simple_export_widgets"
)

SCREEN_UPLOAD = "upload"

SCREEN_EXPORT = "export"

REQUIRED_ROLES = (
    "source",
    "destination",
    "mapping",
)

COLUMN_FIELDS = (
    "source_compare_column",
    "source_retrieve_column",
    "destination_compare_column",
    "destination_target_column",
    "mapping_old_column",
    "mapping_new_column",
)

ROLE_LABELS = {
    "source": "Source Workbook",
    "destination": "Destination Workbook",
    "mapping": "Mapping Workbook",
}

COLUMN_DEFINITIONS = (
    (
        "source_compare_column",
        "Source comparison",
        "source",
        "Column containing supplier or matching names.",
    ),
    (
        "source_retrieve_column",
        "Source retrieval",
        "source",
        "Column containing the value to transfer.",
    ),
    (
        "destination_compare_column",
        "Destination comparison",
        "destination",
        "Column used to identify destination records.",
    ),
    (
        "destination_target_column",
        "Destination target",
        "destination",
        "Column that will receive matching values.",
    ),
    (
        "mapping_old_column",
        "Mapping old value",
        "mapping",
        "Column containing the old names or values.",
    ),
    (
        "mapping_new_column",
        "Mapping new value",
        "mapping",
        "Column containing the corresponding new values.",
    ),
)


# ==========================================================
# 3. INITIAL STATE
# ==========================================================

def create_empty_role_state() -> dict[str, Any]:

    return {
        "filename": None,
        "content": None,
        "size_bytes": 0,
        "fingerprint": None,
        "workbook_info": None,
        "selected_sheet": None,
        "header_row": DEFAULT_HEADER_ROW,
        "sheet_data": None,
        "loaded_selection": None,
        "inspection_error": None,
        "read_error": None,
        "uploader_nonce": 0,
        "replacing": False,
    }


def create_initial_state() -> dict[str, Any]:

    return {
        "roles": {
            role: create_empty_role_state()
            for role in REQUIRED_ROLES
        },

        "stage": SCREEN_UPLOAD,

        "input_signature": None,

        "confirmed_signature": None,

        "upload_generation": 0,
    }


def create_empty_draft() -> dict[str, Any]:

    draft = {
        field: None
        for field in COLUMN_FIELDS
    }

    draft["overwrite_existing"] = (
        DEFAULT_OVERWRITE
    )

    return draft


def initialize_matching_state() -> dict[str, Any]:

    if STATE_KEY not in st.session_state:

        st.session_state[STATE_KEY] = (
            create_initial_state()
        )

    defaults = {
        SCREEN_KEY: SCREEN_UPLOAD,
        CONFIRMED_INPUTS_KEY: None,
        PROCESSING_KEY: False,
        ERROR_KEY: None,
        PRE_VALIDATION_KEY: None,
    }

    for key, value in defaults.items():

        if key not in st.session_state:

            st.session_state[key] = value

    if DRAFT_KEY not in st.session_state:

        st.session_state[DRAFT_KEY] = (
            create_empty_draft()
        )

    if EXPORT_WIDGET_STORE_KEY not in st.session_state:

        st.session_state[
            EXPORT_WIDGET_STORE_KEY
        ] = {}

    state = st.session_state[STATE_KEY]

    for role in REQUIRED_ROLES:

        state["roles"][role].setdefault(
            "uploader_nonce", 0
        )

        state["roles"][role].setdefault(
            "replacing", False
        )

    return state


# ==========================================================
# 4. INVALIDATION AND RESET
# ==========================================================

def delete_widget_keys(
    prefixes: tuple[str, ...],
) -> None:

    for key in list(st.session_state.keys()):

        if (
            isinstance(key, str)
            and key.startswith(prefixes)
        ):

            del st.session_state[key]


def invalidate_results() -> None:
    """
    Clear all results derived from previous inputs.

    Retain uploaded workbook data and the current
    selection draft.
    """

    clear_export_state(
        clear_widgets=True
    )

    clear_report_state()

    delete_widget_keys((
        REPORT_WIDGET_PREFIX,
    ))

    keys = (
        EXECUTION_STATE_KEY,
        MIGRATION_RESULT_KEY,
        VALIDATION_RESULT_KEY,
        MATCH_REPORT_KEY,
        REPORT_CONTEXT_KEY,
        EXPORT_RESULT_KEY,
        EXPORT_STATE_KEY,
        EXPORT_CONTEXT_KEY,
        MIGRATION_CONFIG_KEY,
        VALIDATION_OPTIONS_KEY,
        CONFIGURATION_STATE_KEY,
        CONFIRMED_INPUTS_KEY,
        "matching_result",
    )

    for key in keys:

        st.session_state[key] = None

    st.session_state[
        CONFIGURATION_CONFIRMED_KEY
    ] = False

    st.session_state[
        WARNINGS_ACKNOWLEDGED_KEY
    ] = False

    st.session_state[
        EXPORT_WIDGET_STORE_KEY
    ] = {}

    st.session_state[
        PRE_VALIDATION_KEY
    ] = None

    st.session_state[ERROR_KEY] = None

    state = initialize_matching_state()

    state["confirmed_signature"] = None

    state["stage"] = SCREEN_UPLOAD

    st.session_state[SCREEN_KEY] = (
        SCREEN_UPLOAD
    )

    # Previous multi-stage automation is no longer
    # needed by this simplified interface.

    st.session_state.pop(
        SESSION_PREFIX + "automation_state",
        None,
    )


def invalidate_workbook_inputs() -> None:

    invalidate_results()

    st.session_state[DRAFT_KEY] = (
        create_empty_draft()
    )

    delete_widget_keys((
        SESSION_PREFIX + "simple_column_",
        SESSION_PREFIX + "simple_overwrite_",
    ))

    state = initialize_matching_state()

    state["input_signature"] = None


def reset_matching_session() -> None:
    """
    Reset the current migration.

    Session statistics and history remain compatible
    with the existing Dashboard.

    Clear All Session Data in app.py also removes
    those temporary statistics and history.
    """

    state = initialize_matching_state()

    generation = (
        state["upload_generation"] + 1
    )

    invalidate_workbook_inputs()

    delete_widget_keys((
        SESSION_PREFIX + "upload_",
        SESSION_PREFIX + "sheet_",
        SESSION_PREFIX + "header_",
        SESSION_PREFIX + "config_",
        SESSION_PREFIX + "simple_",
        REPORT_WIDGET_PREFIX,
        EXPORT_WIDGET_PREFIX,
    ))

    new_state = create_initial_state()

    new_state["upload_generation"] = (
        generation
    )

    st.session_state[STATE_KEY] = (
        new_state
    )

    initialize_matching_state()


# ==========================================================
# 5. WORKBOOK HELPERS
# ==========================================================

def calculate_file_fingerprint(
    content: bytes,
) -> str:

    return hashlib.sha256(
        content
    ).hexdigest()


def format_file_size(size: int) -> str:

    if size < 1024:

        return f"{size:,} B"

    if size < 1024 ** 2:

        return f"{size / 1024:,.1f} KB"

    return f"{size / 1024 ** 2:,.1f} MB"


def validate_uploaded_file(
    filename: str,
    content: bytes,
) -> None:

    if Path(filename).suffix.lower() not in (
        ".xlsx",
        ".xlsm",
    ):

        raise ExcelReaderError(
            "Only XLSX and XLSM workbooks are supported."
        )

    if not content:

        raise ExcelReaderError(
            "The uploaded workbook is empty."
        )

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        raise ExcelReaderError(
            f"Maximum upload size is "
            f"{MAX_UPLOAD_SIZE_MB} MB per workbook."
        )


def clear_role_widget_state(role: str) -> None:

    for key in (
        SESSION_PREFIX + f"sheet_{role}",
        SESSION_PREFIX + f"header_{role}",
    ):

        st.session_state.pop(
            key,
            None,
        )


# ==========================================================
# 6. WORKBOOK UPLOAD AND RETENTION
# ==========================================================

def process_uploaded_file(
    role: str,
    uploaded_file,
) -> dict[str, Any]:

    if role not in REQUIRED_ROLES:

        raise ValueError(
            "Invalid workbook role."
        )

    state = initialize_matching_state()

    current = state["roles"][role]

    # An empty Streamlit uploader does not mean
    # that a retained workbook should be removed.

    if uploaded_file is None:

        return current

    filename = uploaded_file.name

    content = uploaded_file.getvalue()

    fingerprint = calculate_file_fingerprint(
        content
    )

    if (
        current["filename"] == filename
        and current["fingerprint"] == fingerprint
    ):

        current["replacing"] = False

        return current

    nonce = current["uploader_nonce"] + 1

    invalidate_workbook_inputs()

    clear_role_widget_state(role)

    role_state = create_empty_role_state()

    role_state.update({
        "filename": filename,
        "content": content,
        "size_bytes": len(content),
        "fingerprint": fingerprint,
        "uploader_nonce": nonce,
    })

    state["roles"][role] = role_state

    try:

        validate_uploaded_file(
            filename,
            content,
        )

        info = inspect_workbook(
            content=content,
            filename=filename,
        )

        if not info.sheet_names:

            raise ExcelReaderError(
                "No worksheets were found."
            )

        role_state["workbook_info"] = info

        role_state["selected_sheet"] = (
            info.sheet_names[0]
        )

    except ExcelReaderError as exc:

        role_state["inspection_error"] = str(exc)

    return role_state


def remove_retained_workbook(
    role: str,
) -> None:

    state = initialize_matching_state()

    nonce = (
        state["roles"][role]["uploader_nonce"]
        + 1
    )

    invalidate_workbook_inputs()

    clear_role_widget_state(role)

    role_state = create_empty_role_state()

    role_state["uploader_nonce"] = nonce

    state["roles"][role] = role_state


def begin_workbook_replacement(
    role: str,
) -> None:

    state = initialize_matching_state()

    role_state = state["roles"][role]

    role_state["replacing"] = True

    role_state["uploader_nonce"] += 1


def cancel_workbook_replacement(
    role: str,
) -> None:

    state = initialize_matching_state()

    state["roles"][role]["replacing"] = False


def workbook_replacement_pending() -> bool:

    state = initialize_matching_state()

    return any(
        state["roles"][role]["replacing"]
        for role in REQUIRED_ROLES
    )


# ==========================================================
# 7. WORKSHEET LOADING
# ==========================================================

def load_selected_worksheet(
    role: str,
    selected_sheet: str,
    header_row: int,
) -> dict[str, Any]:

    state = initialize_matching_state()

    current = state["roles"][role]

    selection = (
        current["fingerprint"],
        selected_sheet,
        header_row,
    )

    if current["loaded_selection"] == selection:

        return current

    invalidate_workbook_inputs()

    current["selected_sheet"] = selected_sheet

    current["header_row"] = header_row

    current["loaded_selection"] = selection

    current["sheet_data"] = None

    current["read_error"] = None

    try:

        current["sheet_data"] = read_sheet(
            content=current["content"],
            filename=current["filename"],
            sheet_name=selected_sheet,
            header_row=header_row,
        )

    except ExcelReaderError as exc:

        current["read_error"] = str(exc)

    return current


# ==========================================================
# 8. WORKBOOK READINESS
# ==========================================================

def role_is_ready(
    role_state: dict[str, Any],
) -> bool:

    sheet = role_state.get("sheet_data")

    return bool(
        isinstance(role_state.get("content"), bytes)

        and role_state["content"]

        and isinstance(sheet, SheetData)

        and role_state["inspection_error"] is None

        and role_state["read_error"] is None

        and sheet.row_count > 0

        and sheet.column_count > 0
    )


def get_ready_roles() -> tuple[str, ...]:

    state = initialize_matching_state()

    return tuple(
        role
        for role in REQUIRED_ROLES
        if role_is_ready(state["roles"][role])
    )


def all_inputs_ready() -> bool:

    return len(get_ready_roles()) == 3


def get_input_signature() -> tuple | None:

    if not all_inputs_ready():

        return None

    state = initialize_matching_state()

    return tuple(
        (
            role,
            state["roles"][role]["filename"],
            state["roles"][role]["fingerprint"],
            state["roles"][role]["selected_sheet"],
            state["roles"][role]["header_row"],
        )

        for role in REQUIRED_ROLES
    )


# ==========================================================
# 9. CONFIRM WORKBOOK INPUTS
# ==========================================================

def confirm_matching_inputs() -> bool:

    if not all_inputs_ready():

        return False

    if workbook_replacement_pending():

        return False

    state = initialize_matching_state()

    signature = get_input_signature()

    if signature is None:

        return False

    confirmed = {
        "input_signature": signature
    }

    for role in REQUIRED_ROLES:

        current = state["roles"][role]

        confirmed[role] = (
            current["sheet_data"]
        )

        confirmed[f"{role}_content"] = (
            current["content"]
        )

    st.session_state[
        CONFIRMED_INPUTS_KEY
    ] = confirmed

    state["input_signature"] = signature

    state["confirmed_signature"] = signature

    return True


def workbook_inputs_are_confirmed() -> bool:

    state = initialize_matching_state()

    confirmed = st.session_state.get(
        CONFIRMED_INPUTS_KEY
    )

    signature = get_input_signature()

    return bool(
        signature is not None

        and isinstance(confirmed, dict)

        and confirmed.get("input_signature")
        == signature

        and state["confirmed_signature"]
        == signature
    )


def get_matching_inputs() -> dict[str, Any]:

    if not workbook_inputs_are_confirmed():

        raise ValueError(
            "Workbook inputs are not confirmed."
        )

    confirmed = st.session_state[
        CONFIRMED_INPUTS_KEY
    ]

    state = initialize_matching_state()

    for role in REQUIRED_ROLES:

        current = state["roles"][role]

        if (
            confirmed.get(role)
            is not current["sheet_data"]

            or confirmed.get(f"{role}_content")
            is not current["content"]
        ):

            raise ValueError(
                "Workbook inputs have changed."
            )

    return dict(confirmed)


# ==========================================================
# 10. COLUMN SELECTION VALIDATION
# ==========================================================

def configuration_is_complete(
    draft: dict[str, Any],
) -> bool:

    if not all_inputs_ready():

        return False

    state = initialize_matching_state()

    for field, _, role, _ in COLUMN_DEFINITIONS:

        value = draft.get(field)

        sheet = state["roles"][role]["sheet_data"]

        if not isinstance(value, str):

            return False

        if value not in sheet.dataframe.columns:

            return False

    return type(
        draft.get("overwrite_existing")
    ) is bool


# ==========================================================
# 11. CONFIRMED CONFIGURATION STORAGE
# ==========================================================

def store_confirmed_configuration(
    inputs,
    draft,
    config,
    pre_validation,
) -> None:

    if not pre_validation.is_valid:

        raise ValueError(
            "Configuration validation failed."
        )

    configuration_state = (
        create_configuration_state(
            inputs["input_signature"]
        )
    )

    configuration_state.update({
        "draft": dict(draft),

        "validated_config": config,

        "confirmed_config": config,

        "pre_validation": pre_validation,

        "validation_error": None,
    })

    st.session_state[
        CONFIGURATION_STATE_KEY
    ] = configuration_state

    st.session_state[
        MIGRATION_CONFIG_KEY
    ] = config

    st.session_state[
        CONFIGURATION_CONFIRMED_KEY
    ] = True

    st.session_state[
        VALIDATION_OPTIONS_KEY
    ] = DEFAULT_VALIDATION_OPTIONS

    # Reuse the established confirmed configuration
    # verification instead of bypassing it.

    verified = get_confirmed_configuration(
        inputs
    )

    if verified != config:

        raise ValueError(
            "Confirmed configuration has changed."
        )


# ==========================================================
# 12. TEMPORARY MIGRATION STATISTICS
# ==========================================================

def record_session_migration(
    execution,
) -> None:
    """
    Maintain compatibility with the existing Dashboard.

    Records exist only in the current session.
    An execution ID is recorded once.
    """

    history = st.session_state.get(
        "migration_history"
    )

    if not isinstance(history, list):

        history = []

    if any(
        item.get("Execution ID")
        == execution.execution_id

        for item in history

        if isinstance(item, dict)
    ):

        return

    stats = {
        **DEFAULT_MIGRATION_STATS,

        **st.session_state.get(
            "migration_stats",
            {},
        ),
    }

    summary = execution.result.summary

    stats["total_jobs"] += 1

    for field in DEFAULT_MIGRATION_STATS:

        if field == "total_jobs":

            continue

        stats[field] += int(
            summary.get(field, 0)
        )

    history = [
        *history,
        build_history_record(execution),
    ]

    st.session_state[
        "migration_history"
    ] = history

    st.session_state[
        "migration_stats"
    ] = stats


# ==========================================================
# 13. STORE MIGRATION RESULTS
# ==========================================================

def store_migration_execution(
    inputs,
    config,
    execution,
) -> None:

    signature = build_execution_signature(
        inputs,
        config,
        DEFAULT_VALIDATION_OPTIONS,
    )

    st.session_state[
        EXECUTION_STATE_KEY
    ] = {
        "signature": signature,

        "status": execution.status,

        "execution": execution,

        "pre_validation":
            execution.validation.pre_migration,

        "error_message": None,
    }

    st.session_state[
        MIGRATION_RESULT_KEY
    ] = execution.result

    st.session_state[
        VALIDATION_RESULT_KEY
    ] = execution.validation

    st.session_state[
        "matching_result"
    ] = execution.result

    # Check compatibility with the existing
    # execution retrieval interface.

    current = get_current_execution(
        inputs,
        config,
    )

    if (
        current.execution_id
        != execution.execution_id
    ):

        raise ValueError(
            "Migration execution context changed."
        )

    record_session_migration(execution)


# ==========================================================
# 14. CURRENT EXECUTION AND REPORT
# ==========================================================

def get_matching_configuration():

    return get_confirmed_configuration(
        get_matching_inputs()
    )


def get_matching_execution():

    inputs = get_matching_inputs()

    config = get_confirmed_configuration(
        inputs
    )

    return get_current_execution(
        inputs,
        config,
    )


def migration_execution_is_available() -> bool:

    try:

        get_matching_execution()

        return True

    except ValueError:

        return False


def get_matching_report():

    inputs = get_matching_inputs()

    config = get_confirmed_configuration(
        inputs
    )

    return get_current_report(
        inputs,
        config,
    )


def matching_report_is_available() -> bool:

    try:

        get_matching_report()

        return True

    except ValueError:

        return False


def get_matching_export():

    inputs = get_matching_inputs()

    config = get_confirmed_configuration(
        inputs
    )

    result = get_current_export(
        inputs,
        config,
    )

    if not result.integrity_verified:

        raise ValueError(
            "Excel integrity verification failed."
        )

    return result


def matching_export_is_available() -> bool:

    try:

        get_matching_export()

        return True

    except ValueError:

        return False


# ==========================================================
# 15. SINGLE MIGRATION PROCESSING OPERATION
# ==========================================================

def process_migration(
    draft: dict[str, Any],
    stage_callback=None,
) -> bool:
    """
    Complete the whole migration in one operation.

    1. Confirm workbooks.
    2. Build configuration.
    3. Validate configuration.
    4. Confirm configuration.
    5. Execute migration.
    6. Store verified results.
    7. Generate matching report.
    8. Open Export & Download.

    Export authorization is not bypassed.
    """

    initialize_matching_state()

    if st.session_state[PROCESSING_KEY]:

        return False

    if workbook_replacement_pending():

        return False

    if not configuration_is_complete(draft):

        return False

    def update(message):

        if stage_callback is not None:

            stage_callback(message)

    # Prevent repeated processing when the same
    # configuration already has a valid execution.

    if migration_execution_is_available():

        current_config = (
            get_matching_configuration()
        )

        current_inputs = get_matching_inputs()

        requested_config = build_migration_config(
            current_inputs,
            draft,
        )

        if requested_config == current_config:

            st.session_state[SCREEN_KEY] = (
                SCREEN_EXPORT
            )

            initialize_matching_state()["stage"] = (
                SCREEN_EXPORT
            )

            return True

    invalidate_results()

    st.session_state[PROCESSING_KEY] = True

    st.session_state[ERROR_KEY] = None

    st.session_state[DRAFT_KEY] = dict(draft)

    try:

        update("Confirming workbook inputs...")

        if not confirm_matching_inputs():

            raise ValueError(
                "Workbook confirmation failed."
            )

        inputs = get_matching_inputs()

        update("Validating matching configuration...")

        config = build_migration_config(
            inputs,
            draft,
        )

        pre_validation = validate_pre_migration(
            source=inputs["source"],

            destination=inputs["destination"],

            mapping=inputs["mapping"],

            config=config,

            options=DEFAULT_VALIDATION_OPTIONS,
        )

        st.session_state[
            PRE_VALIDATION_KEY
        ] = pre_validation

        if not pre_validation.is_valid:

            st.session_state[ERROR_KEY] = (
                "Configuration validation failed. "
                "Correct the findings and try again."
            )

            return False

        update("Confirming matching configuration...")

        store_confirmed_configuration(
            inputs,
            draft,
            config,
            pre_validation,
        )

        update("Processing destination records...")

        execution = execute_migration(
            inputs=inputs,

            config=config,

            validation_options=(
                DEFAULT_VALIDATION_OPTIONS
            ),

            stage_callback=stage_callback,
        )

        update("Storing validated migration results...")

        store_migration_execution(
            inputs,
            config,
            execution,
        )

        # Once the migration is stored, a report failure
        # should not require migration to run again.

        st.session_state[SCREEN_KEY] = (
            SCREEN_EXPORT
        )

        initialize_matching_state()["stage"] = (
            SCREEN_EXPORT
        )

        update("Generating detailed matching report...")

        get_or_create_report(
            inputs,
            config,
        )

        update("Migration processing completed.")

        return True

    except Exception:

        if migration_execution_is_available():

            st.session_state[SCREEN_KEY] = (
                SCREEN_EXPORT
            )

            initialize_matching_state()["stage"] = (
                SCREEN_EXPORT
            )

            st.session_state[ERROR_KEY] = (
                "Migration completed, but report "
                "preparation requires attention."
            )

            return True

        st.session_state[ERROR_KEY] = (
            "Migration could not be completed. "
            "Review the workbook and column selections."
        )

        return False

    finally:

        st.session_state[PROCESSING_KEY] = False


# ==========================================================
# 16. SCREEN NAVIGATION
# ==========================================================

def return_to_workbook_editing() -> None:
    """
    Return to editing without discarding current results.

    Actual workbook or configuration changes trigger
    invalidation.
    """

    st.session_state[SCREEN_KEY] = SCREEN_UPLOAD

    initialize_matching_state()["stage"] = (
        SCREEN_UPLOAD
    )


def resume_export_screen() -> None:

    if migration_execution_is_available():

        st.session_state[SCREEN_KEY] = (
            SCREEN_EXPORT
        )

        initialize_matching_state()["stage"] = (
            SCREEN_EXPORT
        )


# ==========================================================
# 17. GLOBAL PAGE STYLING
# ==========================================================

def apply_page_styles() -> None:

    st.markdown(
        """
<style>
.erp-simple-header {
    background: linear-gradient(
        120deg, #102b20 0%, #111827 100%
    );
    border: 1px solid #244438;
    border-radius: 14px;
    padding: 18px 24px;
    margin-bottom: 12px;
}

.erp-simple-header h1 {
    color: #f0fdf4 !important;
    font-size: 26px;
    margin: 0 0 6px 0;
    padding: 0;
}

.erp-simple-header p {
    color: #a7b8b0;
    font-size: 13px;
    margin: 0;
}

.erp-simple-eyebrow {
    font-size: 10px;
    font-weight: 700;
    letter-spacing: 1.3px;
    color: #86efac;
    margin-bottom: 8px;
}

.erp-simple-step {
    border-top: 4px solid #374151;
    color: #94a3b8;
    padding-top: 8px;
    font-size: 13px;
    font-weight: 600;
}

.erp-simple-step.active {
    border-top-color: #22c55e;
    color: #86efac;
}

.erp-simple-step.complete {
    border-top-color: #15803d;
    color: #4ade80;
}
</style>
""",
        unsafe_allow_html=True,
    )


def render_page_header() -> None:

    markup = (
        '<div class="erp-simple-header">'
        '<div class="erp-simple-eyebrow">'
        'ERP DATA MIGRATION ASSISTANT'
        '</div>'
        '<h1>Excel Data Matching</h1>'
        '<p>Upload, configure, process and download '
        'verified Excel workbooks.</p>'
        '</div>'
    )

    st.markdown(
        markup,
        unsafe_allow_html=True,
    )


def render_workflow_progress() -> None:

    screen = st.session_state[
        SCREEN_KEY
    ]

    first, second = st.columns(2)

    upload_css = (
        "active"
        if screen == SCREEN_UPLOAD
        else "complete"
    )

    export_css = (
        "active"
        if screen == SCREEN_EXPORT
        else ""
    )

    with first:

        st.markdown(
            f'<div class="erp-simple-step {upload_css}">'
            '01. Upload & Configure'
            '</div>',

            unsafe_allow_html=True,
        )

    with second:

        st.markdown(
            f'<div class="erp-simple-step {export_css}">'
            '02. Export & Download'
            '</div>',

            unsafe_allow_html=True,
        )


# ==========================================================
# 18. COMPACT WORKBOOK UPLOAD CARD
# ==========================================================

def render_workbook_upload(
    role: str,
) -> None:

    state = initialize_matching_state()

    current = state["roles"][role]

    st.markdown(
        f"**{ROLE_LABELS[role]}**"
    )

    has_file = (
        current["content"] is not None
    )

    replacing = current["replacing"]

    if has_file:

        st.write(
            current["filename"]
        )

        st.caption(
            format_file_size(
                current["size_bytes"]
            )
        )

        first, second = st.columns(2)

        with first:

            st.button(
                (
                    "Cancel"
                    if replacing
                    else "Replace"
                ),

                key=(
                    SESSION_PREFIX
                    + f"simple_replace_{role}"
                ),

                on_click=(
                    cancel_workbook_replacement
                    if replacing
                    else begin_workbook_replacement
                ),

                args=(role,),

                use_container_width=True,
            )

        with second:

            st.button(
                "Remove",

                key=(
                    SESSION_PREFIX
                    + f"simple_remove_{role}"
                ),

                on_click=remove_retained_workbook,

                args=(role,),

                use_container_width=True,
            )

    if not has_file or replacing:

        uploaded = st.file_uploader(
            ROLE_LABELS[role],

            type=["xlsx", "xlsm"],

            accept_multiple_files=False,

            key=(
                SESSION_PREFIX

                + f"upload_{role}_"

                + f'{state["upload_generation"]}_'

                + f'{current["uploader_nonce"]}'
            ),

            label_visibility="collapsed",
        )

        if uploaded is not None:

            process_uploaded_file(
                role,
                uploaded,
            )

            st.rerun()

        if not has_file:

            st.caption(
                "Waiting for workbook."
            )

            return

    if current["inspection_error"]:

        st.error(
            current["inspection_error"]
        )

        return

    info = current["workbook_info"]

    if not isinstance(info, WorkbookInfo):

        return

    sheet_names = list(info.sheet_names)

    if not sheet_names:

        st.error("No worksheets available.")

        return

    default_sheet = (
        current["selected_sheet"]
    )

    index = (
        sheet_names.index(default_sheet)

        if default_sheet in sheet_names

        else 0
    )

    with st.expander(
        "Worksheet & header",
        expanded=False,
    ):

        selected_sheet = st.selectbox(
            "Worksheet",

            options=sheet_names,

            index=index,

            key=SESSION_PREFIX + f"sheet_{role}",
        )

        header_row = int(
            st.number_input(
                "Header row",

                min_value=1,

                max_value=MAX_ROWS - 1,

                value=current["header_row"],

                step=1,

                key=SESSION_PREFIX + f"header_{role}",
            )
        )

    selection = (
        current["fingerprint"],
        selected_sheet,
        header_row,
    )

    if current["loaded_selection"] != selection:

        with st.spinner(
            "Reading workbook..."
        ):

            current = load_selected_worksheet(
                role,
                selected_sheet,
                header_row,
            )

    if current["read_error"]:

        st.error(
            current["read_error"]
        )

        return

    if role_is_ready(current):

        sheet = current["sheet_data"]

        st.success(
            f"Ready · {sheet.row_count:,} records"
        )

        st.caption(
            f"{sheet.column_count:,} columns · "
            f"{sheet.sheet_name} · "
            f"Header {sheet.header_row}"
        )


# ==========================================================
# 19. UPLOAD SECTION
# ==========================================================

def render_upload_section() -> None:

    st.markdown(
        "### Upload workbooks"
    )

    st.caption(
        f"XLSX / XLSM · "
        f"Maximum {MAX_UPLOAD_SIZE_MB} MB per file"
    )

    columns = st.columns(3)

    for role, column in zip(
        REQUIRED_ROLES,
        columns,
    ):

        with column:

            with st.container(border=True):

                render_workbook_upload(role)

    ready = len(get_ready_roles())

    st.progress(
        ready / 3
    )

    st.caption(
        f"{ready} of 3 workbooks ready"
    )


# ==========================================================
# 20. COMPACT COLUMN SELECTORS
# ==========================================================

def render_column_selector(
    field: str,
    label: str,
    role: str,
    help_text: str,
    draft: dict[str, Any],
):

    state = initialize_matching_state()

    sheet = state["roles"][role]["sheet_data"]

    options = [
        None,
        *list(sheet.dataframe.columns),
    ]

    previous = draft.get(field)

    index = (
        options.index(previous)

        if previous in options

        else 0
    )

    return st.selectbox(
        label,

        options=options,

        index=index,

        format_func=lambda value: (
            "Select column"
            if value is None
            else str(value)
        ),

        key=(
            SESSION_PREFIX
            + "simple_column_"
            + field
        ),

        help=help_text,
    )


def render_matching_column_selections() -> dict:

    previous_draft = dict(
        st.session_state[DRAFT_KEY]
    )

    draft = {}

    st.markdown(
        "### Matching column selections"
    )

    for index in range(
        0,
        len(COLUMN_DEFINITIONS),
        2,
    ):

        first, second = st.columns(2)

        for column, definition in zip(
            (first, second),

            COLUMN_DEFINITIONS[index:index + 2],
        ):

            field, label, role, help_text = (
                definition
            )

            with column:

                draft[field] = (
                    render_column_selector(
                        field,
                        label,
                        role,
                        help_text,
                        previous_draft,
                    )
                )

    draft["overwrite_existing"] = st.checkbox(
        "Overwrite existing destination values",

        value=previous_draft.get(
            "overwrite_existing",
            DEFAULT_OVERWRITE,
        ),

        key=(
            SESSION_PREFIX
            + "simple_overwrite_values"
        ),

        help=(
            "Leave unchecked to preserve existing "
            "destination values."
        ),
    )

    if draft != previous_draft:

        # Editing matching columns invalidates previous
        # results, but does not delete active widgets.

        invalidate_results()

    st.session_state[DRAFT_KEY] = dict(draft)

    return draft


# ==========================================================
# 21. OPTIONAL WORKBOOK PREVIEWS
# ==========================================================

def prepare_display_preview(
    sheet: SheetData,
) -> pd.DataFrame:

    preview = sheet.preview(
        limit=PREVIEW_ROW_COUNT
    ).copy(deep=True)

    def display_value(value):

        if isinstance(value, str):

            return value

        if is_missing_value(value):

            return ""

        return str(value)

    for column in preview.columns:

        preview[column] = preview[column].map(
            display_value
        )

    preview.index.name = "Excel Row"

    return preview


def render_workbook_previews() -> None:

    with st.expander(
        "Workbook previews",
        expanded=False,
    ):

        # Streamlit normally evaluates expander
        # contents even while collapsed.
        #
        # This checkbox avoids unnecessary preview
        # rendering until the user requests it.

        show = st.checkbox(
            "Load workbook previews",

            key=(
                SESSION_PREFIX
                + "simple_show_previews"
            ),
        )

        if not show:

            return

        state = initialize_matching_state()

        tabs = st.tabs([
            "Source",
            "Destination",
            "Mapping",
        ])

        for role, tab in zip(
            REQUIRED_ROLES,
            tabs,
        ):

            with tab:

                current = state["roles"][role]

                if not role_is_ready(current):

                    st.info(
                        "Workbook is not ready."
                    )

                    continue

                sheet = current["sheet_data"]

                st.dataframe(
                    prepare_display_preview(sheet),

                    use_container_width=True,

                    height=300,
                )

                st.caption(
                    f"Showing up to "
                    f"{PREVIEW_ROW_COUNT} records "
                    f"from {sheet.row_count:,} rows."
                )


# ==========================================================
# 22. PROCESSING ERRORS
# ==========================================================

def render_processing_error() -> None:

    error = st.session_state.get(
        ERROR_KEY
    )

    if error:

        st.error(error)

    pre_validation = st.session_state.get(
        PRE_VALIDATION_KEY
    )

    if (
        pre_validation is not None
        and not pre_validation.is_valid
    ):

        with st.expander(
            "Configuration validation findings",

            expanded=True,
        ):

            st.dataframe(
                pre_validation.to_dataframe(),

                use_container_width=True,

                hide_index=True,
            )


# ==========================================================
# 23. SCREEN 1 - UPLOAD AND CONFIGURE
# ==========================================================

def render_upload_screen() -> None:

    render_upload_section()

    if not all_inputs_ready():

        st.info(
            "Upload all three workbooks to "
            "display the matching column selections."
        )

        render_workbook_previews()

        return

    st.divider()

    draft = render_matching_column_selections()

    complete = configuration_is_complete(
        draft
    )

    replacing = workbook_replacement_pending()

    processing = st.session_state[
        PROCESSING_KEY
    ]

    if complete:

        st.caption(
            "All required matching columns selected."
        )

    else:

        st.caption(
            "Select all six matching columns."
        )

    existing_execution = (
        migration_execution_is_available()
    )

    if existing_execution:

        st.success(
            "A completed migration is already "
            "available for these selections."
        )

        st.button(
            "Return to Export & Download",

            key=(
                SESSION_PREFIX
                + "simple_resume_export"
            ),

            type="primary",

            on_click=resume_export_screen,

            use_container_width=True,
        )

    else:

        clicked = st.button(
            "Confirm & Process Migration",

            key=(
                SESSION_PREFIX
                + "simple_process_migration"
            ),

            type="primary",

            disabled=(
                not complete
                or replacing
                or processing
            ),

            use_container_width=True,
        )

        if clicked:

            with st.status(
                "Processing migration...",

                expanded=True,
            ) as status:

                def update(message):

                    status.write(message)

                success = process_migration(
                    draft,
                    stage_callback=update,
                )

                if success:

                    status.update(
                        label="Migration processed",

                        state="complete",

                        expanded=False,
                    )

                else:

                    status.update(
                        label="Processing requires attention",

                        state="error",

                        expanded=True,
                    )

            if success:

                st.rerun()

    render_processing_error()

    render_workbook_previews()

    with st.expander(
        "Matching and data protection rules"
    ):

        st.markdown(
            """
- Exact matching is performed first.
- Mapping fallback is used when applicable.
- Repeated destination suppliers can receive the same ID.
- Conflicting source values are not guessed.
- Existing values are preserved unless overwrite is enabled.
- Formulas and Excel error cells remain protected.
- Original Excel files are not modified.
- Company data remains in the current session.
"""
        )


# ==========================================================
# 24. EXPORT WIDGET RETENTION
# ==========================================================

def get_export_widget_context() -> tuple:

    execution = get_matching_execution()

    report = get_matching_report()

    return (
        execution.execution_id,
        id(execution.result),
        id(execution.validation),
        id(report),
    )


def capture_export_widgets() -> None:

    if not matching_report_is_available():

        return

    values = {}

    for key in list(st.session_state.keys()):

        if not isinstance(key, str):

            continue

        if not key.startswith(
            EXPORT_WIDGET_PREFIX
        ):

            continue

        value = st.session_state.get(key)

        if isinstance(value, str):

            values[key] = value

        elif (
            key.endswith(
                "_warning_acknowledgement"
            )

            and type(value) is bool
        ):

            values[key] = value

    st.session_state[
        EXPORT_WIDGET_STORE_KEY
    ] = {
        "context":
            get_export_widget_context(),

        "values":
            values,
    }


def restore_export_widgets() -> None:

    stored = st.session_state.get(
        EXPORT_WIDGET_STORE_KEY,
        {},
    )

    if not isinstance(stored, dict):

        return

    if stored.get("context") != (
        get_export_widget_context()
    ):

        st.session_state[
            EXPORT_WIDGET_STORE_KEY
        ] = {}

        return

    for key, value in stored.get(
        "values",
        {},
    ).items():

        if not key.startswith(
            EXPORT_WIDGET_PREFIX
        ):

            continue

        if key not in st.session_state:

            st.session_state[key] = value


# ==========================================================
# 25. COMPACT MIGRATION SUMMARY
# ==========================================================

def render_migration_summary(
    execution,
    report,
) -> None:

    columns = st.columns(4)

    metrics = (
        (
            "Total records",
            report.total_records,
        ),

        (
            "Matched records",
            report.total_matched,
        ),

        (
            "Updated cells",
            report.total_updated,
        ),

        (
            "Validation warnings",
            execution.validation.warning_count,
        ),
    )

    for column, (label, value) in zip(
        columns,
        metrics,
    ):

        with column:

            st.metric(
                label,
                f"{value:,}",
            )


# ==========================================================
# 26. OPTIONAL DETAILED MATCHING REPORT
# ==========================================================

def render_optional_matching_report(
    inputs,
    config,
) -> None:

    with st.expander(
        "Detailed matching results",

        expanded=False,
    ):

        show = st.checkbox(
            "Load detailed report",

            key=(
                SESSION_PREFIX
                + "simple_show_report"
            ),
        )

        if show:

            render_results_dashboard(
                inputs,
                config,
            )


# ==========================================================
# 27. REPORT RECOVERY
# ==========================================================

def render_report_recovery(
    inputs,
    config,
) -> None:

    st.warning(
        "The migration is available, but the matching "
        "report could not be retrieved."
    )

    if st.button(
        "Prepare matching report",

        key=(
            SESSION_PREFIX
            + "simple_retry_report"
        ),

        type="primary",
    ):

        try:

            with st.spinner(
                "Generating matching report..."
            ):

                get_or_create_report(
                    inputs,
                    config,
                )

            st.session_state[ERROR_KEY] = None

            st.rerun()

        except Exception:

            st.error(
                "Report generation failed. "
                "The migration result has been retained."
            )


# ==========================================================
# 28. SCREEN 2 - EXPORT AND DOWNLOAD
# ==========================================================

def render_export_screen() -> None:

    try:

        inputs = get_matching_inputs()

        config = get_confirmed_configuration(
            inputs
        )

        execution = get_matching_execution()

    except ValueError:

        return_to_workbook_editing()

        st.rerun()

        return

    st.markdown(
        "### Export & Download"
    )

    if execution.validation.can_export:

        st.success(
            "Migration processing completed."
        )

    else:

        st.error(
            "Migration processed, but blocking "
            "validation errors prevent export."
        )

    try:

        report = get_matching_report()

    except ValueError:

        render_report_recovery(
            inputs,
            config,
        )

        return

    render_migration_summary(
        execution,
        report,
    )

    readiness = get_export_readiness(
        execution,
        report,
    )

    if not readiness["report_consistent"]:

        st.error(
            "Matching report consistency checks failed."
        )

        render_optional_matching_report(
            inputs,
            config,
        )

        return

    if not readiness["validation_eligible"]:

        st.error(
            "Resolve the blocking validation errors "
            "before generating Excel files."
        )

        st.dataframe(
            execution.validation.to_dataframe(),

            use_container_width=True,

            hide_index=True,
        )

        render_optional_matching_report(
            inputs,
            config,
        )

        return

    synchronize_export_state()

    restore_export_widgets()

    # IMPORTANT:
    #
    # Continue using the verified existing export
    # interface. It remains responsible for:
    #
    # - Warning acknowledgement
    # - Output filename validation
    # - Export authorization
    # - Workbook generation
    # - Integrity verification
    # - Download controls

    try:

        render_export_interface(
            inputs,
            config,
        )

    finally:

        capture_export_widgets()

    render_optional_matching_report(
        inputs,
        config,
    )


# ==========================================================
# 29. TOP NAVIGATION CONTROLS
# ==========================================================

def render_top_controls() -> None:

    screen = st.session_state[
        SCREEN_KEY
    ]

    first, second = st.columns(2)

    with first:

        if screen == SCREEN_EXPORT:

            st.button(
                "← Edit workbooks & configuration",

                key=(
                    SESSION_PREFIX
                    + "simple_back"
                ),

                on_click=return_to_workbook_editing,

                use_container_width=True,
            )

    with second:

        st.button(
            (
                "Start new migration"
                if screen == SCREEN_EXPORT
                else "Reset all uploads"
            ),

            key=(
                SESSION_PREFIX
                + "simple_reset"
            ),

            on_click=reset_matching_session,

            use_container_width=True,
        )


# ==========================================================
# 30. OPTIONAL DEVELOPER DIAGNOSTICS
# ==========================================================

def render_workflow_diagnostics() -> None:

    with st.expander(
        "Developer verification",

        expanded=False,
    ):

        show = st.checkbox(
            "Show workflow diagnostics",

            key=(
                SESSION_PREFIX
                + "simple_show_diagnostics"
            ),
        )

        if not show:

            return

        st.json({
            "screen":
                st.session_state[SCREEN_KEY],

            "ready_workbooks":
                len(get_ready_roles()),

            "workbooks_confirmed":
                workbook_inputs_are_confirmed(),

            "configuration_complete":
                configuration_is_complete(
                    st.session_state[DRAFT_KEY]
                ),

            "migration_available":
                migration_execution_is_available(),

            "report_available":
                matching_report_is_available(),

            "export_available":
                matching_export_is_available(),

            "processing":
                st.session_state[PROCESSING_KEY],

            "persistent_storage":
                False,
        })


# ==========================================================
# 31. MAIN EXCEL MATCHING PAGE
# ==========================================================

def render_excel_matching() -> None:

    initialize_matching_state()

    # A synchronous processing operation should not
    # remain marked as running on a later rerun.

    if st.session_state[PROCESSING_KEY]:

        st.session_state[PROCESSING_KEY] = False

        st.session_state[ERROR_KEY] = (
            "The previous processing operation was "
            "interrupted. Review the inputs before retrying."
        )

    apply_page_styles()

    render_page_header()

    render_workflow_progress()

    render_top_controls()

    st.divider()

    if st.session_state[SCREEN_KEY] == SCREEN_EXPORT:

        render_export_screen()

    else:

        render_upload_screen()

    render_workflow_diagnostics()


# ==========================================================
# 32. STANDALONE ENTRY POINT
# ==========================================================

if __name__ == "__main__":

    st.set_page_config(
        page_title=f"{APP_NAME} | Excel Matching",

        page_icon="📊",

        layout="wide",

        initial_sidebar_state="collapsed",
    )

    render_excel_matching()

    st.caption(
        f"{APP_NAME} · Version {APP_VERSION}"
    )