"""
ERP Data Migration Assistant - General Migration User Interface.

Responsibilities:
    - Provide an independent two-screen Streamlit workflow.
    - Manage three uploaded Excel workbooks.
    - Configure worksheet and header selections.
    - Configure explicit column mapping relationships.
    - Execute General Migration.
    - Perform independent data integrity verification.
    - Generate the verified ERPNext import file.
    - Generate the verified migration audit report.
    - Provide both files for explicit user download.
    - Maintain independent temporary session state.

Privacy:
    - No permanent migration history.
    - No automatic Excel file creation on disk.
    - No database storage.
    - No application-level migration logging.
    - No external data processing services.

This page operates independently of Target Migration.
"""

from __future__ import annotations

import hashlib
import re
import sys

from pathlib import Path


# ==========================================================
# 1. PROJECT PATH
# ==========================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]

if str(PROJECT_ROOT) not in sys.path:

    sys.path.insert(
        0,
        str(PROJECT_ROOT),
    )


# ==========================================================
# 2. IMPORTS
# ==========================================================

import pandas as pd
import streamlit as st

from openpyxl.utils import get_column_letter

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    GeneralMigrationConfig,
    GeneralMigrationError,
    GeneralMigrationResult,
    IntegrityReport,
    ValidationSeverity,
)

from core.general_migration.excel_reader import (
    MAX_UPLOAD_SIZE_BYTES,
    inspect_workbook,
    inspect_worksheet_columns,
    read_source_workbook,
    read_template_workbook,
    read_mapping_workbook,
)

from core.general_migration.column_mapper import (
    build_column_mapping_plan,
    get_mapping_plan_summary,
)

from core.general_migration.migration_engine import (
    execute_general_migration,
    get_migration_headers,
    get_migration_preview,
)

from core.general_migration.validator import (
    verify_general_migration_result,
    get_integrity_check_preview,
)

from core.general_migration.exporter import (
    GeneralExportOptions,
    GeneralExportResult,
    build_import_filename,
    validate_output_filename,
    export_general_migration,
)

from core.general_migration.migration_report import (
    GeneralReportExportResult,
    build_report_filename,
    export_general_migration_report,
)


from core.static_value_mapping.enhanced_migration_engine import (
    EnhancedMigrationResult, execute_enhanced_migration,
)
from core.static_value_mapping.enhanced_integrity_validator import (
    REQUIRED_ENHANCED_INTEGRITY_CHECKS, validate_enhanced_migration,
)
from core.static_value_mapping.enhanced_exporter import (
    EnhancedExportResult, EXPORT_CHECKS, export_enhanced_migration,
)
from core.static_value_mapping.enhanced_migration_report import (
    EnhancedReportExportResult, export_enhanced_migration_report,
)
from core.static_value_mapping.models import EnhancedMappingConfig
from core.static_value_mapping.mapping_reader import read_enhanced_mapping_workbook
from core.static_value_mapping.mapping_engine import (
    EnhancedMappingPlan,
    build_enhanced_mapping_plan,
)


# ==========================================================
# 3. CONSTANTS
# ==========================================================

PAGE_VERSION = "1.0.0"

MAPPING_MODE_STANDARD = "Standard Mapping"
MAPPING_MODE_ENHANCED = "Enhanced Mapping"

SESSION_PREFIX = "general_migration_"

STATE_KEY = SESSION_PREFIX + "state"

RESET_GENERATION_KEY = (
    SESSION_PREFIX + "reset_generation"
)

SCREEN_UPLOAD = "upload"

SCREEN_EXPORT = "export"

PREVIEW_LIMIT = 20

DETAIL_PAGE_SIZE = 100

WORKBOOK_ROLES = (
    "source",
    "template",
    "mapping",
)

ROLE_LABELS = {
    "source": "Old ERP Data",
    "template": "ERPNext Template",
    "mapping": "Column Mapping File",
}

ROLE_DESCRIPTIONS = {
    "source":
        "Upload the original ePROMIS data.",

    "template":
        "Upload the empty ERPNext import template.",

    "mapping":
        "Upload the source-to-template column relationships.",
}


# ==========================================================
# 4. INTERFACE EXCEPTION
# ==========================================================

class GeneralMigrationInterfaceError(
    GeneralMigrationError
):
    """Raised when the interface workflow is invalid."""


# ==========================================================
# 5. SESSION STATE MODELS
# ==========================================================

def create_empty_role_state(
    nonce: int = 0,
) -> dict:

    return {
        "filename": None,

        "content": None,

        "fingerprint": None,

        "inspection": None,

        "sheet_name": None,

        "header_row": 1,

        "data_start_row": 2,

        "columns": (),

        "column_signature": None,

        "inspection_error": None,

        "column_error": None,

        "nonce": nonce,
    }


def create_default_configuration() -> dict:

    return {
        "mapping_mode": MAPPING_MODE_STANDARD,
        "mapping_type_column": None,
        "mapping_source_column": None,

        "mapping_destination_column": None,

        "case_sensitive_headers": True,

        "trim_header_whitespace": False,

        "block_missing_source_columns": False,
    }


def create_initial_state(
    generation: int = 0,
) -> dict:

    return {
        "generation": generation,

        "screen": SCREEN_UPLOAD,

        "roles": {
            role: create_empty_role_state()
            for role in WORKBOOK_ROLES
        },

        "configuration":
            create_default_configuration(),

        "configuration_nonce": 0,

        "input_signature": None,

        "inputs": None,

        "config": None,

        "mapping_plan": None,
        "enhanced_preview_plan": None,
        "enhanced_preview_signature": None,
        "enhanced_preview_error": None,

        "result": None,
        "enhanced_integrity_report": None,

        "import_export": None,

        "report_export": None,

        "export_signature": None,

        "import_filename": "",

        "report_filename": "",

        "processing": False,

        "exporting": False,

        "processing_error": None,

        "export_error": None,
    }


# ==========================================================
# 6. SESSION INITIALIZATION
# ==========================================================

def initialize_session_state() -> dict:

    if RESET_GENERATION_KEY not in st.session_state:

        st.session_state[
            RESET_GENERATION_KEY
        ] = 0

    if STATE_KEY not in st.session_state:

        st.session_state[STATE_KEY] = (
            create_initial_state(
                st.session_state[
                    RESET_GENERATION_KEY
                ]
            )
        )

    state = st.session_state[STATE_KEY]

    if not isinstance(state, dict):

        state = create_initial_state(
            st.session_state[
                RESET_GENERATION_KEY
            ]
        )

        st.session_state[STATE_KEY] = state

    # Upgrade older live sessions conservatively; do not retain stale results.
    configuration = state.get("configuration")
    if isinstance(configuration, dict) and (
        "mapping_mode" not in configuration
        or "mapping_type_column" not in configuration
    ):
        state["configuration"] = {**create_default_configuration(), **configuration}
        invalidate_migration_results(state)

    return state


def get_state() -> dict:

    return initialize_session_state()


# ==========================================================
# 7. WIDGET KEY MANAGEMENT
# ==========================================================

def widget_key(
    state: dict,
    name: str,
) -> str:

    return (
        f"{SESSION_PREFIX}"
        f"{state['generation']}_{name}"
    )


def role_widget_key(
    state: dict,
    role: str,
    field: str,
) -> str:

    nonce = state["roles"][role]["nonce"]

    return widget_key(
        state,
        f"{role}_{nonce}_{field}",
    )


def configuration_widget_key(
    state: dict,
    field: str,
) -> str:

    nonce = state["configuration_nonce"]

    return widget_key(
        state,
        f"configuration_{nonce}_{field}",
    )


# ==========================================================
# 8. INVALIDATE EXPORT RESULTS
# ==========================================================

def invalidate_export_results(
    state: dict,
) -> None:

    state["import_export"] = None

    state["report_export"] = None

    state["export_signature"] = None

    state["export_error"] = None

    state["exporting"] = False


# ==========================================================
# 9. INVALIDATE MIGRATION RESULTS
# ==========================================================

def invalidate_migration_results(
    state: dict,
) -> None:

    invalidate_export_results(state)

    state["input_signature"] = None

    state["inputs"] = None

    state["config"] = None

    state["mapping_plan"] = None
    state["enhanced_preview_plan"] = None
    state["enhanced_preview_signature"] = None
    state["enhanced_preview_error"] = None

    state["result"] = None
    state["enhanced_integrity_report"] = None

    state["processing_error"] = None

    state["import_filename"] = ""

    state["report_filename"] = ""

    state["processing"] = False

    state["screen"] = SCREEN_UPLOAD


# ==========================================================
# 10. RESET MAPPING CONFIGURATION
# ==========================================================

def reset_mapping_configuration(
    state: dict,
) -> None:

    state["configuration"][
        "mapping_source_column"
    ] = None

    state["configuration"][
        "mapping_destination_column"
    ] = None

    state["configuration"]["mapping_type_column"] = None

    state["configuration_nonce"] += 1

    invalidate_migration_results(state)


# ==========================================================
# 11. RESET GENERAL MIGRATION SESSION
# ==========================================================

def reset_general_migration_session() -> None:
    """
    Clear only General Migration data.

    Target Migration session state is not modified.
    """

    state = get_state()

    generation = max(
        state["generation"],
        st.session_state.get(
            RESET_GENERATION_KEY,
            0,
        ),
    ) + 1

    for key in list(st.session_state.keys()):

        if (
            isinstance(key, str)
            and key.startswith(SESSION_PREFIX)
        ):

            del st.session_state[key]

    st.session_state[
        RESET_GENERATION_KEY
    ] = generation

    st.session_state[STATE_KEY] = (
        create_initial_state(generation)
    )


# ==========================================================
# 12. WORKBOOK UPLOAD HANDLING
# ==========================================================

def store_uploaded_workbook(
    state: dict,
    role: str,
    filename: str,
    content: bytes,
) -> None:

    if role not in WORKBOOK_ROLES:

        raise GeneralMigrationInterfaceError(
            "Invalid workbook role."
        )

    invalidate_migration_results(state)

    if role == "mapping":

        reset_mapping_configuration(state)

    old_nonce = state["roles"][role]["nonce"]

    role_state = create_empty_role_state(
        nonce=old_nonce + 1,
    )

    state["roles"][role] = role_state

    if (
        not isinstance(content, bytes)
        or not content
    ):

        role_state["inspection_error"] = (
            "Uploaded workbook is empty."
        )

        return

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        role_state["inspection_error"] = (
            "Workbook exceeds the configured upload limit."
        )

        return

    if (
        role == "template"
        and Path(filename).suffix.lower() != ".xlsx"
    ):

        role_state["inspection_error"] = (
            "ERPNext destination templates must use XLSX."
        )

        return

    try:

        inspection = inspect_workbook(
            content,
            filename,
        )

    except GeneralMigrationError as exc:

        role_state["inspection_error"] = str(exc)

        return

    except Exception:

        role_state["inspection_error"] = (
            "Unable to inspect the uploaded workbook."
        )

        return

    role_state["filename"] = filename

    role_state["content"] = content

    role_state["fingerprint"] = (
        inspection.fingerprint
    )

    role_state["inspection"] = inspection

    role_state["sheet_name"] = (
        inspection.sheet_names[0]
    )


# ==========================================================
# 13. REMOVE OR REPLACE WORKBOOK
# ==========================================================

def remove_uploaded_workbook(
    state: dict,
    role: str,
) -> None:

    if role not in WORKBOOK_ROLES:

        raise GeneralMigrationInterfaceError(
            "Invalid workbook role."
        )

    nonce = state["roles"][role]["nonce"] + 1

    state["roles"][role] = (
        create_empty_role_state(
            nonce=nonce,
        )
    )

    if role == "mapping":

        reset_mapping_configuration(state)

    else:

        invalidate_migration_results(state)


# ==========================================================
# 14. UPDATE WORKSHEET SELECTION
# ==========================================================

def update_worksheet_settings(
    state: dict,
    role: str,
    sheet_name: str,
    header_row: int,
    data_start_row: int,
) -> None:

    role_state = state["roles"][role]

    previous = (
        role_state["sheet_name"],
        role_state["header_row"],
        role_state["data_start_row"],
    )

    current = (
        sheet_name,
        header_row,
        data_start_row,
    )

    if previous == current:

        return

    role_state["sheet_name"] = sheet_name

    role_state["header_row"] = header_row

    role_state["data_start_row"] = data_start_row

    role_state["columns"] = ()

    role_state["column_signature"] = None

    role_state["column_error"] = None

    if role == "mapping":

        reset_mapping_configuration(state)

    else:

        invalidate_migration_results(state)


# ==========================================================
# 15. LOAD WORKSHEET COLUMN DEFINITIONS
# ==========================================================

def load_role_columns(
    state: dict,
    role: str,
) -> tuple:

    role_state = state["roles"][role]

    if role_state["content"] is None:

        return ()

    signature = (
        role_state["fingerprint"],
        role_state["sheet_name"],
        role_state["header_row"],
        role_state["data_start_row"],
    )

    if role_state["column_signature"] == signature:

        return role_state["columns"]

    role_state["column_signature"] = signature

    role_state["columns"] = ()

    role_state["column_error"] = None

    try:

        if (
            role_state["data_start_row"]
            <= role_state["header_row"]
        ):

            raise GeneralMigrationInterfaceError(
                "Data must start after the header row."
            )

        columns = inspect_worksheet_columns(
            content=role_state["content"],
            filename=role_state["filename"],
            sheet_name=role_state["sheet_name"],
            header_row=role_state["header_row"],
        )

        role_state["columns"] = columns

    except GeneralMigrationError as exc:

        role_state["column_error"] = str(exc)

    except Exception:

        role_state["column_error"] = (
            "Unable to read the selected worksheet headers."
        )

    return role_state["columns"]


# ==========================================================
# 16. WORKBOOK READINESS
# ==========================================================

def workbook_is_ready(
    role_state: dict,
) -> bool:

    return (
        isinstance(
            role_state["content"],
            bytes,
        )
        and bool(role_state["content"])
        and role_state["inspection"] is not None
        and role_state["sheet_name"] is not None
        and bool(role_state["columns"])
        and not role_state["inspection_error"]
        and not role_state["column_error"]
        and (
            1 <= role_state["header_row"]
            < role_state["data_start_row"]
            <= EXCEL_MAX_ROWS
        )
    )


def all_workbooks_are_ready(
    state: dict,
) -> bool:

    return all(
        workbook_is_ready(
            state["roles"][role]
        )

        for role in WORKBOOK_ROLES
    )


# ==========================================================
# 17. MAPPING CONFIGURATION
# ==========================================================

def update_configuration(
    state: dict,
    values: dict,
) -> None:

    current = state["configuration"]

    updated = {
        **current,
        **values,
    }

    # Configuration values must match in both type and value.
    if updated.keys() == current.keys() and all(
        type(value) is type(current[key]) and value == current[key]
        for key, value in updated.items()
    ):

        return

    state["configuration"] = updated

    invalidate_migration_results(state)


def configuration_is_complete(
    state: dict,
) -> bool:

    config = state["configuration"]

    source_column = config[
        "mapping_source_column"
    ]

    destination_column = config[
        "mapping_destination_column"
    ]

    valid_positions = {
        column.excel_column

        for column in state["roles"][
            "mapping"
        ]["columns"]

        if column.has_header
    }

    mode = config.get("mapping_mode", MAPPING_MODE_STANDARD)
    positions = (source_column, destination_column)
    if mode == MAPPING_MODE_ENHANCED:
        positions += (config.get("mapping_type_column"),)
    elif mode != MAPPING_MODE_STANDARD:
        return False

    return (
        all(type(position) is int and position in valid_positions
            for position in positions)
        and len(set(positions)) == len(positions)
    )


def build_general_migration_config(
    state: dict,
) -> GeneralMigrationConfig:

    if state["configuration"].get("mapping_mode", MAPPING_MODE_STANDARD) != MAPPING_MODE_STANDARD:
        raise GeneralMigrationInterfaceError(
            "Use the enhanced mapping processing workflow."
        )

    if not configuration_is_complete(state):

        raise GeneralMigrationInterfaceError(
            "Select different source and template "
            "column references."
        )

    values = state["configuration"]

    return GeneralMigrationConfig(
        mapping_source_column=(
            values["mapping_source_column"]
        ),

        mapping_destination_column=(
            values["mapping_destination_column"]
        ),

        case_sensitive_headers=(
            values["case_sensitive_headers"]
        ),

        trim_header_whitespace=(
            values["trim_header_whitespace"]
        ),

        overwrite_existing_template_data=False,

        block_missing_source_columns=(
            values["block_missing_source_columns"]
        ),
    )


def build_enhanced_migration_config(state: dict) -> EnhancedMappingConfig:
    """Use the backend's typed, physical-column configuration."""
    values = state["configuration"]
    if (values.get("mapping_mode") != MAPPING_MODE_ENHANCED
            or not configuration_is_complete(state)):
        raise GeneralMigrationInterfaceError(
            "Select three distinct enhanced mapping columns."
        )
    return EnhancedMappingConfig(
        mapping_source_column=values["mapping_source_column"],
        mapping_destination_column=values["mapping_destination_column"],
        mapping_type_column=values["mapping_type_column"],
        case_sensitive_headers=values["case_sensitive_headers"],
        trim_header_whitespace=values["trim_header_whitespace"],
        block_missing_source_columns=values["block_missing_source_columns"],
    )


# ==========================================================
# 18. INPUT SIGNATURE
# ==========================================================

def build_input_signature(
    state: dict,
) -> tuple:
    """
    Bind completed processing to the exact current
    workbook selections and configuration.
    """

    workbook_signature = tuple(
        (
            role,

            state["roles"][role]["filename"],

            state["roles"][role]["fingerprint"],

            state["roles"][role]["sheet_name"],

            state["roles"][role]["header_row"],

            state["roles"][role]["data_start_row"],
        )

        for role in WORKBOOK_ROLES
    )

    configuration_signature = tuple(
        sorted(
            state["configuration"].items()
        )
    )

    return (
        workbook_signature,
        configuration_signature,
    )


# ==========================================================
# 19. READ COMPLETE MIGRATION INPUTS
# ==========================================================

def load_migration_inputs(
    state: dict,
    config: GeneralMigrationConfig,
) -> dict:

    if not all_workbooks_are_ready(state):

        raise GeneralMigrationInterfaceError(
            "All three workbooks must be ready."
        )

    source_role = state["roles"]["source"]

    template_role = state["roles"]["template"]

    mapping_role = state["roles"]["mapping"]

    source = read_source_workbook(
        content=source_role["content"],
        filename=source_role["filename"],
        sheet_name=source_role["sheet_name"],
        header_row=source_role["header_row"],
        data_start_row=source_role["data_start_row"],
    )

    template = read_template_workbook(
        content=template_role["content"],
        filename=template_role["filename"],
        sheet_name=template_role["sheet_name"],
        header_row=template_role["header_row"],
        data_start_row=template_role["data_start_row"],
    )

    mapping = read_mapping_workbook(
        content=mapping_role["content"],
        filename=mapping_role["filename"],
        sheet_name=mapping_role["sheet_name"],

        mapping_source_column=(
            config.mapping_source_column
        ),

        mapping_destination_column=(
            config.mapping_destination_column
        ),

        header_row=mapping_role["header_row"],

        data_start_row=(
            mapping_role["data_start_row"]
        ),
    )

    return {
        "source": source,
        "template": template,
        "mapping": mapping,
    }


def load_enhanced_migration_inputs(state: dict, config: EnhancedMappingConfig) -> dict:
    """Read original bytes through the existing safe workbook readers."""
    if not all_workbooks_are_ready(state):
        raise GeneralMigrationInterfaceError("All three workbooks must be ready.")
    if config != build_enhanced_migration_config(state):
        raise GeneralMigrationInterfaceError("Enhanced configuration changed.")

    source_role = state["roles"]["source"]

    template_role = state["roles"]["template"]

    mapping_role = state["roles"]["mapping"]

    source = read_source_workbook(
        content=source_role["content"],
        filename=source_role["filename"],
        sheet_name=source_role["sheet_name"],
        header_row=source_role["header_row"],
        data_start_row=source_role["data_start_row"],
    )

    template = read_template_workbook(
        content=template_role["content"],
        filename=template_role["filename"],
        sheet_name=template_role["sheet_name"],
        header_row=template_role["header_row"],
        data_start_row=template_role["data_start_row"],
    )

    mapping = read_enhanced_mapping_workbook(
        content=mapping_role["content"],
        filename=mapping_role["filename"],
        sheet_name=mapping_role["sheet_name"],
        config=config,
        header_row=mapping_role["header_row"],
        data_start_row=mapping_role["data_start_row"],
    )
    return {"source": source, "template": template, "mapping": mapping}


def validate_enhanced_mapping_preview(state: dict) -> bool:
    """Resolve assignments only. Never execute migration or authorize export."""
    if state["processing"] or state["exporting"]:
        return False
    invalidate_migration_results(state)
    state["processing"] = True
    try:
        config = build_enhanced_migration_config(state)
        signature = build_input_signature(state)
        inputs = load_enhanced_migration_inputs(state, config)
        plan = build_enhanced_mapping_plan(
            inputs["source"], inputs["template"], inputs["mapping"], config,
        )
        if signature != build_input_signature(state):
            raise GeneralMigrationInterfaceError("Enhanced inputs changed during validation.")
        if not isinstance(plan, EnhancedMappingPlan):
            raise GeneralMigrationInterfaceError("Invalid enhanced mapping plan.")
        state["enhanced_preview_plan"] = plan
        state["enhanced_preview_signature"] = signature
        return plan.can_process
    except Exception as exc:
        # Never expose exception contents, workbook values or local paths.
        # A backend mapping-row prefix is safe to report as a coordinate only.
        match = re.match(r"Mapping workbook row ([0-9]{1,7}):", str(exc))
        location = ""
        if match and 1 <= int(match.group(1)) <= EXCEL_MAX_ROWS:
            location = f" (mapping workbook row {int(match.group(1))})"
        invalidate_migration_results(state)
        state["enhanced_preview_error"] = (
            "Enhanced mapping validation could not be completed" + location
            + ". Check workbook structure, column selections, Map/Static types and value safety."
        )
        return False
    finally:
        state["processing"] = False


# ==========================================================
# 20. MIGRATION PROCESSING WORKFLOW
# ==========================================================

def enhanced_preview_is_current(state: dict) -> bool:
    plan = state.get("enhanced_preview_plan")
    return (state["configuration"].get("mapping_mode") == MAPPING_MODE_ENHANCED
            and all_workbooks_are_ready(state) and configuration_is_complete(state)
            and isinstance(plan, EnhancedMappingPlan) and plan.can_process
            and state.get("enhanced_preview_signature") == build_input_signature(state))


def enhanced_report_is_verified(report) -> bool:
    return (isinstance(report, IntegrityReport) and report.integrity_verified is True
            and tuple(c.code for c in report.checks) == REQUIRED_ENHANCED_INTEGRITY_CHECKS
            and not any(f.severity is ValidationSeverity.ERROR for f in report.findings))


def process_enhanced_migration(state: dict, stage_callback=None) -> bool:
    """Re-read and resolve original inputs; publish only independently verified results."""
    if state["processing"] or state["exporting"]:
        return False
    if not enhanced_preview_is_current(state):
        invalidate_migration_results(state)
        state["processing_error"] = "Validate the current enhanced mapping before processing."
        return False
    preview = state["enhanced_preview_plan"]
    signature = build_input_signature(state)
    invalidate_migration_results(state)
    state["processing"] = True
    def notify(message):
        if stage_callback is not None:
            stage_callback(message)
    try:
        notify("Reading original Excel data...")
        config = build_enhanced_migration_config(state)
        inputs = load_enhanced_migration_inputs(state, config)
        source, template, mapping = (inputs[k] for k in ("source", "template", "mapping"))
        notify("Revalidating enhanced assignments...")
        plan = build_enhanced_mapping_plan(source, template, mapping, config)
        if not plan.can_process or plan != preview:
            raise GeneralMigrationInterfaceError("Enhanced mapping changed or is blocked.")
        notify("Transferring authorized Map and Static assignments...")
        result = execute_enhanced_migration(source, template, mapping, config)
        if not isinstance(result, EnhancedMigrationResult) or result.mapping_plan != plan:
            raise GeneralMigrationInterfaceError("Invalid enhanced migration result.")
        notify("Performing independent integrity checks...")
        report = validate_enhanced_migration(source, template, mapping, config, result)
        if not enhanced_report_is_verified(report):
            raise GeneralMigrationInterfaceError("Enhanced integrity verification failed.")
        if signature != build_input_signature(state):
            raise GeneralMigrationInterfaceError("Enhanced inputs changed during processing.")
        import_filename = build_import_filename(template.reference.filename)
        report_filename = build_report_filename(import_filename)
        state.update(import_filename=import_filename, report_filename=report_filename,
                     inputs=inputs, config=config, mapping_plan=plan, result=result,
                     enhanced_integrity_report=report, input_signature=signature,
                     screen=SCREEN_EXPORT)
        return True
    except Exception:
        invalidate_migration_results(state)
        state["processing_error"] = (
            "Enhanced migration or independent verification failed. "
            "Review the original workbooks and validate the mapping again.")
        return False
    finally:
        state["processing"] = False


def enhanced_context_is_current(state: dict) -> bool:
    """Results display gate only; legacy export authorization stays separate."""
    try:
        result, inputs, config = state["result"], state["inputs"], state["config"]
        return (isinstance(result, EnhancedMigrationResult)
                and isinstance(inputs, dict) and isinstance(config, EnhancedMappingConfig)
                and all_workbooks_are_ready(state) and configuration_is_complete(state)
                and config == build_enhanced_migration_config(state)
                and state["input_signature"] == build_input_signature(state)
                and result.mapping_plan == state["mapping_plan"] and result.mapping_plan.can_process
                and result.source_reference == inputs["source"].reference
                and result.template_reference == inputs["template"].reference
                and result.mapping_reference == inputs["mapping"].reference
                and enhanced_report_is_verified(state.get("enhanced_integrity_report")))
    except Exception:
        return False


def process_general_migration(
    state: dict,
    stage_callback=None,
) -> bool:

    if state["processing"]:

        return False

    invalidate_migration_results(state)

    state["processing"] = True

    def notify(message: str):

        if stage_callback is not None:

            stage_callback(message)

    try:

        if state["configuration"].get("mapping_mode", MAPPING_MODE_STANDARD) != MAPPING_MODE_STANDARD:
            raise GeneralMigrationInterfaceError("Use the enhanced mapping processing workflow.")

        notify("Validating workbook selections...")

        if not all_workbooks_are_ready(state):

            raise GeneralMigrationInterfaceError(
                "Upload and configure all three workbooks."
            )

        config = build_general_migration_config(
            state
        )

        signature = build_input_signature(state)

        notify("Reading original Excel data...")

        inputs = load_migration_inputs(
            state,
            config,
        )

        source = inputs["source"]

        template = inputs["template"]

        mapping = inputs["mapping"]

        notify("Validating column relationships...")

        plan = build_column_mapping_plan(
            source,
            template,
            mapping,
            config,
        )

        state["mapping_plan"] = plan

        if not plan.can_process:

            raise GeneralMigrationInterfaceError(
                "Column mapping contains blocking issues. "
                "Review the validation findings below."
            )

        notify("Transferring source records...")

        result = execute_general_migration(
            source,
            template,
            mapping,
            config,
        )

        notify("Performing independent integrity checks...")

        verified = verify_general_migration_result(
            source,
            template,
            mapping,
            config,
            result,
        )

        if signature != build_input_signature(state):

            raise GeneralMigrationInterfaceError(
                "Migration inputs changed during processing."
            )

        state["inputs"] = inputs

        state["config"] = config

        state["mapping_plan"] = (
            verified.mapping_plan
        )

        state["result"] = verified

        state["input_signature"] = signature

        state["import_filename"] = (
            build_import_filename(
                template.reference.filename
            )
        )

        state["report_filename"] = (
            build_report_filename(
                state["import_filename"]
            )
        )

        state["screen"] = SCREEN_EXPORT

        return True

    except GeneralMigrationError as exc:

        state["processing_error"] = str(exc)

        return False

    except Exception:

        state["processing_error"] = (
            "Migration could not be completed. "
            "Review the workbook structure and try again."
        )

        return False

    finally:

        state["processing"] = False


# ==========================================================
# 21. CURRENT MIGRATION RESULT VALIDATION
# ==========================================================

def migration_context_is_current(
    state: dict,
) -> bool:

    result = state["result"]

    inputs = state["inputs"]

    config = state["config"]

    if not isinstance(
        result,
        GeneralMigrationResult,
    ):

        return False

    if not isinstance(inputs, dict):

        return False

    if not isinstance(
        config,
        GeneralMigrationConfig,
    ):

        return False

    if not all(
        role in inputs
        for role in WORKBOOK_ROLES
    ):

        return False

    if not all_workbooks_are_ready(state):

        return False

    if state["input_signature"] != (
        build_input_signature(state)
    ):

        return False

    if config != build_general_migration_config(
        state
    ):

        return False

    return (
        result.source_reference
        == inputs["source"].reference

        and result.template_reference
        == inputs["template"].reference

        and result.mapping_reference
        == inputs["mapping"].reference
    )


# ==========================================================
# 22. EXPORT SIGNATURE
# ==========================================================

def build_export_signature(
    state: dict,
) -> tuple:

    return (
        state["input_signature"],

        id(state["result"]),

        state["import_filename"],

        state["report_filename"],
    )


# ==========================================================
# 23. OUTPUT FILENAME VALIDATION
# ==========================================================

def validate_export_filenames(
    state: dict,
) -> tuple[str, str]:

    import_filename = validate_output_filename(
        state["import_filename"]
    )

    report_filename = validate_output_filename(
        state["report_filename"]
    )

    if (
        import_filename.casefold()
        == report_filename.casefold()
    ):

        raise GeneralMigrationInterfaceError(
            "Import and audit report filenames "
            "must be different."
        )

    original_filenames = {
        Path(
            state["roles"][role]["filename"]
        ).name.casefold()

        for role in WORKBOOK_ROLES
    }

    if (
        import_filename.casefold()
        in original_filenames

        or report_filename.casefold()
        in original_filenames
    ):

        raise GeneralMigrationInterfaceError(
            "Output filenames must not match "
            "the original uploaded filenames."
        )

    return import_filename, report_filename


# ==========================================================
# 24. VERIFY COMPLETE EXPORT PAIR
# ==========================================================

def verify_complete_export_pair(
    imported: GeneralExportResult,
    reported: GeneralReportExportResult,
) -> None:

    if not isinstance(
        imported,
        GeneralExportResult,
    ):

        raise GeneralMigrationInterfaceError(
            "Invalid ERPNext import export."
        )

    if not isinstance(
        reported,
        GeneralReportExportResult,
    ):

        raise GeneralMigrationInterfaceError(
            "Invalid migration report export."
        )

    if not (
        imported.integrity_verified
        and reported.integrity_verified
    ):

        raise GeneralMigrationInterfaceError(
            "Both files must pass integrity verification."
        )

    if not imported.verified_result.can_export:

        raise GeneralMigrationInterfaceError(
            "Import integrity authorization is unavailable."
        )

    if (
        imported.written_cells
        != imported.verified_result.populated_cells
    ):

        raise GeneralMigrationInterfaceError(
            "Import written-cell count is inconsistent."
        )

    if (
        imported.verified_cells
        != imported.verified_result.total_cells
    ):

        raise GeneralMigrationInterfaceError(
            "Import verified-cell count is inconsistent."
        )

    if (
        reported.report.import_checksum
        != imported.import_file.checksum
    ):

        raise GeneralMigrationInterfaceError(
            "Audit report does not belong to "
            "the generated import file."
        )

    if not (
        imported.import_file.content
        and reported.report_file.content
    ):

        raise GeneralMigrationInterfaceError(
            "Generated export files are empty."
        )

    if (
        imported.import_file.filename.casefold()
        == reported.report_file.filename.casefold()
    ):

        raise GeneralMigrationInterfaceError(
            "Generated output filenames conflict."
        )

    expected_report_cells = sum(
        (table.row_count + 1)
        * table.column_count

        for table in reported.report.tables
    )

    if (
        reported.verified_cells
        != expected_report_cells
    ):

        raise GeneralMigrationInterfaceError(
            "Audit report verified-cell count "
            "is inconsistent."
        )


# ==========================================================
# 25. GENERATE BOTH VERIFIED FILES
# ==========================================================

def generate_verified_files(
    state: dict,
    warnings_acknowledged: bool = False,
    stage_callback=None,
) -> bool:
    """
    Both files are committed to session state only
    after both export operations succeed.

    If either operation fails, neither download
    becomes available.
    """

    if state["exporting"]:

        return False

    invalidate_export_results(state)

    state["exporting"] = True

    def notify(message: str):

        if stage_callback is not None:

            stage_callback(message)

    try:

        if type(warnings_acknowledged) is not bool:

            raise GeneralMigrationInterfaceError(
                "Invalid warning acknowledgement."
            )

        if not migration_context_is_current(state):

            raise GeneralMigrationInterfaceError(
                "Migration result is no longer current. "
                "Process the migration again."
            )

        result = state["result"]

        if not result.can_export:

            raise GeneralMigrationInterfaceError(
                "Migration contains blocking "
                "integrity issues."
            )

        if (
            result.warning_count > 0
            and not warnings_acknowledged
        ):

            raise GeneralMigrationInterfaceError(
                "Review and acknowledge the "
                "validation warnings."
            )

        (
            import_filename,
            report_filename,
        ) = validate_export_filenames(state)

        signature = build_export_signature(state)

        inputs = state["inputs"]

        config = state["config"]

        notify(
            "Generating and verifying ERPNext import file..."
        )

        imported = export_general_migration(
            source_content=(
                state["roles"]["source"]["content"]
            ),

            template_content=(
                state["roles"]["template"]["content"]
            ),

            mapping_content=(
                state["roles"]["mapping"]["content"]
            ),

            source=inputs["source"],

            template=inputs["template"],

            mapping=inputs["mapping"],

            config=config,

            result=result,

            options=GeneralExportOptions(
                output_filename=import_filename,

                warnings_acknowledged=(
                    warnings_acknowledged
                ),
            ),
        )

        notify(
            "Generating and verifying migration audit report..."
        )

        reported = export_general_migration_report(
            imported,

            inputs["mapping"],

            filename=report_filename,
        )

        notify("Checking both generated files...")

        verify_complete_export_pair(
            imported,
            reported,
        )

        if (
            imported.import_file.filename
            != import_filename

            or reported.report_file.filename
            != report_filename
        ):

            raise GeneralMigrationInterfaceError(
                "Generated filenames do not match "
                "the requested filenames."
            )

        if not migration_context_is_current(state):

            raise GeneralMigrationInterfaceError(
                "Migration context changed during export."
            )

        if signature != build_export_signature(
            state
        ):

            raise GeneralMigrationInterfaceError(
                "Export settings changed during generation."
            )

        state["import_export"] = imported

        state["report_export"] = reported

        state["export_signature"] = signature

        return True

    except GeneralMigrationError as exc:

        invalidate_export_results(state)

        state["export_error"] = str(exc)

        return False

    except Exception:

        invalidate_export_results(state)

        state["export_error"] = (
            "Verified Excel files could not be generated. "
            "No files have been released for download."
        )

        return False

    finally:

        state["exporting"] = False


# ==========================================================
# 26. CURRENT EXPORT AVAILABILITY
# ==========================================================

def verify_enhanced_export_pair(state: dict, imported, reported) -> None:
    """Check the complete pair, bound to the current independently verified result."""
    if not enhanced_context_is_current(state):
        raise GeneralMigrationInterfaceError("Enhanced migration context is stale.")
    result = state["result"]
    if (not isinstance(imported, EnhancedExportResult)
            or not isinstance(reported, EnhancedReportExportResult)
            or imported.integrity_verified is not True
            or reported.integrity_verified is not True
            or imported.verified_result is not result
            or imported.verification_checks != EXPORT_CHECKS
            or not enhanced_report_is_verified(imported.integrity_report)
            or imported.integrity_report != state["enhanced_integrity_report"]):
        raise GeneralMigrationInterfaceError("Enhanced export verification failed.")
    names = validate_export_filenames(state)
    files = (imported.import_file, reported.report_file)
    for file, name in zip(files, names, strict=True):
        if (file.filename != name or type(file.content) is not bytes or not file.content
                or hashlib.sha256(file.content).hexdigest() != file.checksum):
            raise GeneralMigrationInterfaceError("Enhanced export file verification failed.")
    if (reported.report.import_checksum != imported.import_file.checksum
            or type(imported.written_cells) is not int
            or imported.written_cells != result.summary()["populated_cells"]
            or type(imported.verified_cells) is not int
            or imported.verified_cells != result.total_records * result.total_columns
            or type(reported.verified_cells) is not int
            or reported.verified_cells != sum((t.row_count + 1) * t.column_count
                                              for t in reported.report.tables)):
        raise GeneralMigrationInterfaceError("Enhanced export counts or linkage failed.")
    if len(reported.report.tables) != 10:
        raise GeneralMigrationInterfaceError("Enhanced audit report tables are incomplete.")


def generate_verified_enhanced_files(state: dict, warnings_acknowledged: bool = False,
                                     stage_callback=None) -> bool:
    """Publish neither file until fresh backend verification of both succeeds."""
    if state["processing"] or state["exporting"]:
        return False
    invalidate_export_results(state)
    state["exporting"] = True
    def notify(message):
        if stage_callback is not None:
            stage_callback(message)
    try:
        if type(warnings_acknowledged) is not bool or not enhanced_context_is_current(state):
            raise GeneralMigrationInterfaceError("Invalid enhanced export context.")
        if (any(f.severity is ValidationSeverity.WARNING
                for f in state["enhanced_integrity_report"].findings)
                and not warnings_acknowledged):
            raise GeneralMigrationInterfaceError("Warning acknowledgement required.")
        import_name, report_name = validate_export_filenames(state)
        signature = build_export_signature(state)
        result = state["result"]
        inputs = state["inputs"]
        options = GeneralExportOptions(output_filename=import_name,
                                       warnings_acknowledged=warnings_acknowledged)
        kwargs = {**{f"{role}_content": state["roles"][role]["content"]
                    for role in WORKBOOK_ROLES},
                  **{role: inputs[role] for role in WORKBOOK_ROLES},
                  "config": state["config"], "options": options}
        notify("Generating and independently verifying enhanced import workbook...")
        imported = export_enhanced_migration(result=result, **kwargs)
        notify("Generating and verifying enhanced audit report...")
        reported = export_enhanced_migration_report(export_result=imported,
                                                     filename=report_name, **kwargs)
        notify("Verifying both enhanced files...")
        if signature != build_export_signature(state):
            raise GeneralMigrationInterfaceError("Enhanced export context changed.")
        verify_enhanced_export_pair(state, imported, reported)
        state.update(import_export=imported, report_export=reported, export_signature=signature)
        return True
    except Exception:
        invalidate_export_results(state)
        state["export_error"] = ("Enhanced Excel files could not be generated and verified. "
                                 "Review warnings, filenames and workbook safety. "
                                 "Neither file has been released for download.")
        return False
    finally:
        state["exporting"] = False


def enhanced_exports_are_available(state: dict) -> bool:
    try:
        if state["processing"] or state["exporting"]:
            return False
        if state["export_signature"] != build_export_signature(state):
            return False
        verify_enhanced_export_pair(state, state["import_export"], state["report_export"])
        return True
    except Exception:
        return False


def exports_are_available(
    state: dict,
) -> bool:

    if state.get("configuration", {}).get("mapping_mode") == MAPPING_MODE_ENHANCED:
        return enhanced_exports_are_available(state)

    imported = state["import_export"]

    reported = state["report_export"]

    if imported is None or reported is None:

        return False

    if not migration_context_is_current(state):

        return False

    if state["export_signature"] != (
        build_export_signature(state)
    ):

        return False

    try:

        verify_complete_export_pair(
            imported,
            reported,
        )

    except GeneralMigrationError:

        return False

    return (
        imported.import_file.filename
        == state["import_filename"]

        and reported.report_file.filename
        == state["report_filename"]
    )


# ==========================================================
# 27. PAGE HEADER
# ==========================================================

def render_page_header(
    state: dict,
) -> None:

    title_column, reset_column = st.columns(
        [5, 1]
    )

    with title_column:

        st.title("General Migration")

        st.caption(
            "Transfer legacy ERP data into ERPNext "
            "import templates with independent verification."
        )

    with reset_column:

        if st.button(
            "Reset",
            key=widget_key(state, "reset"),
            help=(
                "Clear this General Migration session only."
            ),
        ):

            reset_general_migration_session()

            st.rerun()

    if state["screen"] == SCREEN_UPLOAD:

        st.progress(
            0.5,
            text="Step 1 of 2 — Upload & Process",
        )

    else:

        st.progress(
            1.0,
            text="Step 2 of 2 — Results & Export",
        )


# ==========================================================
# 28. WORKSHEET SETTINGS UI
# ==========================================================

def render_worksheet_settings(
    state: dict,
    role: str,
) -> None:

    role_state = state["roles"][role]

    inspection = role_state["inspection"]

    if inspection is None:

        return

    sheet_names = list(
        inspection.sheet_names
    )

    selected_sheet = role_state["sheet_name"]

    if selected_sheet not in sheet_names:

        selected_sheet = sheet_names[0]

    with st.expander(
        "Worksheet settings",
        expanded=False,
    ):

        sheet_name = st.selectbox(
            "Worksheet",

            options=sheet_names,

            index=sheet_names.index(
                selected_sheet
            ),

            key=role_widget_key(
                state,
                role,
                "sheet",
            ),
        )

        header_row = st.number_input(
            "Header row",

            min_value=1,

            max_value=EXCEL_MAX_ROWS - 1,

            value=role_state["header_row"],

            step=1,

            key=role_widget_key(
                state,
                role,
                "header",
            ),
        )

        data_start_row = st.number_input(
            "Data starts at row",

            min_value=2,

            max_value=EXCEL_MAX_ROWS,

            value=role_state["data_start_row"],

            step=1,

            key=role_widget_key(
                state,
                role,
                "data_start",
            ),

            help=(
                "Usually the first row after the header. "
                "For multi-row templates, select the "
                "actual first data row."
            ),
        )

        if data_start_row <= header_row:

            st.warning(
                "Data must start after the header row."
            )

        st.caption(
            "Header and data row numbers use "
            "the original Excel row positions."
        )

    update_worksheet_settings(
        state,

        role,

        sheet_name,

        int(header_row),

        int(data_start_row),
    )

    load_role_columns(
        state,
        role,
    )


# ==========================================================
# 29. WORKBOOK UPLOAD CARD
# ==========================================================

def render_workbook_card(
    state: dict,
    role: str,
) -> None:

    role_state = state["roles"][role]

    with st.container(border=True):

        st.markdown(
            f"**{ROLE_LABELS[role]}**"
        )

        st.caption(
            ROLE_DESCRIPTIONS[role]
        )

        if role_state["content"] is None:

            extensions = (
                ["xlsx"]
                if role == "template"
                else ["xlsx", "xlsm"]
            )

            uploaded = st.file_uploader(
                ROLE_LABELS[role],

                type=extensions,

                accept_multiple_files=False,

                key=role_widget_key(
                    state,
                    role,
                    "upload",
                ),

                label_visibility="collapsed",
            )

            if role_state["inspection_error"]:

                st.error(
                    role_state["inspection_error"]
                )

            if uploaded is not None:

                store_uploaded_workbook(
                    state,

                    role,

                    uploaded.name,

                    uploaded.getvalue(),
                )

                st.rerun()

            return

        st.text(role_state["filename"])

        size_mb = len(
            role_state["content"]
        ) / (1024 * 1024)

        st.caption(
            f"{size_mb:.2f} MB"
        )

        if st.button(
            "Replace / Remove",

            key=role_widget_key(
                state,
                role,
                "remove",
            ),
        ):

            remove_uploaded_workbook(
                state,
                role,
            )

            st.rerun()

        render_worksheet_settings(
            state,
            role,
        )

        if workbook_is_ready(role_state):

            st.success(
                f"{len(role_state['columns'])} "
                "columns detected",
                icon="✅",
            )

            st.caption(
                f"Worksheet: {role_state['sheet_name']} | "
                f"Header: {role_state['header_row']} | "
                f"Data: {role_state['data_start_row']}"
            )

        elif role_state["column_error"]:

            st.error(
                role_state["column_error"]
            )


# ==========================================================
# 30. THREE-WORKBOOK UPLOAD INTERFACE
# ==========================================================

def render_workbook_uploads(
    state: dict,
) -> None:

    columns = st.columns(3)

    for container, role in zip(
        columns,
        WORKBOOK_ROLES,
        strict=True,
    ):

        with container:

            render_workbook_card(
                state,
                role,
            )


# ==========================================================
# 31. MAPPING COLUMN SELECTORS
# ==========================================================

def render_mapping_configuration(
    state: dict,
) -> None:

    mapping_role = state["roles"]["mapping"]
    enhanced = state["configuration"].get("mapping_mode") == MAPPING_MODE_ENHANCED

    if not workbook_is_ready(mapping_role):

        return

    st.subheader(
        "Column Mapping Configuration"
    )

    st.caption(
        "Select the source reference or static value, template reference, "
        "and mapping type columns." if enhanced else
        "Select the two columns in the mapping workbook "
        "that contain old ERP and ERPNext header names."
    )

    available_columns = {
        column.excel_column: column.name

        for column in mapping_role["columns"]

        if column.has_header
    }

    options = [
        None,
        *available_columns.keys(),
    ]

    current = state["configuration"]

    def format_option(position):

        if position is None:

            return "Select a column"

        return (
            f"{get_column_letter(position)} — "
            f"{available_columns[position]}"
        )

    def option_index(position):

        return (
            options.index(position)
            if position in options
            else 0
        )

    controls = st.columns(3 if enhanced else 2)
    left, right = controls[:2]

    with left:

        source_column = st.selectbox(
            "Source Reference / Static Value" if enhanced else "Source Column Reference",

            options=options,

            index=option_index(
                current[
                    "mapping_source_column"
                ]
            ),

            format_func=format_option,

            key=configuration_widget_key(
                state,
                "source_column",
            ),

            help=(
                "Mapping workbook column containing source headers or typed static values."
                if enhanced else "Mapping workbook column containing "
                "original ePROMIS header names."
            ),
        )

    with right:

        destination_column = st.selectbox(
            "Template Column Reference",

            options=options,

            index=option_index(
                current[
                    "mapping_destination_column"
                ]
            ),

            format_func=format_option,

            key=configuration_widget_key(
                state,
                "destination_column",
            ),

            help=(
                "Mapping workbook column containing "
                "ERPNext template header names."
            ),
        )

    type_column = None
    if enhanced:
        with controls[2]:
            type_column = st.selectbox(
                "Mapping Type Column",
                options=options,
                index=option_index(current.get("mapping_type_column")),
                format_func=format_option,
                key=configuration_widget_key(state, "type_column"),
                help="Map or Static. Blank type cells default to Map.",
            )

    update_configuration(
        state,
        {
            "mapping_type_column": type_column,
            "mapping_source_column":
                source_column,

            "mapping_destination_column":
                destination_column,
        },
    )

    if (
        source_column is not None
        and source_column == destination_column
    ):

        st.error(
            "Source and template references "
            "must use different columns."
        )
    elif enhanced and type_column is not None and type_column in (source_column, destination_column):
        st.error("Source, template and type references must use different columns.")


# ==========================================================
# 32. ADVANCED CONFIGURATION
# ==========================================================

def render_advanced_configuration(
    state: dict,
) -> None:

    current = state["configuration"]

    with st.expander(
        "Advanced settings and workbook headers",
        expanded=False,
    ):

        case_sensitive = st.checkbox(
            "Case-sensitive column matching",

            value=current[
                "case_sensitive_headers"
            ],

            key=configuration_widget_key(
                state,
                "case_sensitive",
            ),
        )

        trim_whitespace = st.checkbox(
            "Ignore surrounding header whitespace",

            value=current[
                "trim_header_whitespace"
            ],

            key=configuration_widget_key(
                state,
                "trim_whitespace",
            ),
        )

        strict_missing = st.checkbox(
            "Block migration when a mapped source "
            "column is missing",

            value=current[
                "block_missing_source_columns"
            ],

            key=configuration_widget_key(
                state,
                "strict_missing",
            ),
        )

        update_configuration(
            state,
            {
                "case_sensitive_headers":
                    case_sensitive,

                "trim_header_whitespace":
                    trim_whitespace,

                "block_missing_source_columns":
                    strict_missing,
            },
        )

        st.caption(
            "Fuzzy matching and existing template "
            "data overwrite are disabled."
        )

        show_headers = st.checkbox(
            "Show detected workbook headers",

            value=False,

            key=widget_key(
                state,
                "show_workbook_headers",
            ),
        )

        if show_headers:

            for role in WORKBOOK_ROLES:

                role_state = state["roles"][role]

                if not role_state["columns"]:

                    continue

                st.markdown(
                    f"**{ROLE_LABELS[role]}**"
                )

                frame = pd.DataFrame(
                    [
                        {
                            "Excel Column":
                                get_column_letter(
                                    column.excel_column
                                ),

                            "Header":
                                column.name,
                        }

                        for column in role_state["columns"]
                    ]
                )

                st.dataframe(
                    frame,
                    hide_index=True,
                    height=180,
                )


# ==========================================================
# 33. VALIDATION FINDINGS DISPLAY
# ==========================================================

def render_validation_findings(
    state: dict,
    findings: tuple,
    name: str,
    errors_and_warnings_only: bool = False,
) -> None:

    if errors_and_warnings_only:

        findings = tuple(
            finding

            for finding in findings

            if finding.severity in (
                ValidationSeverity.ERROR,
                ValidationSeverity.WARNING,
            )
        )

    if not findings:

        st.caption(
            "No validation findings."
        )

        return

    errors = sum(
        finding.severity == ValidationSeverity.ERROR

        for finding in findings
    )

    warnings = sum(
        finding.severity == ValidationSeverity.WARNING

        for finding in findings
    )

    st.caption(
        f"{len(findings):,} findings | "
        f"{errors:,} errors | "
        f"{warnings:,} warnings"
    )

    page_count = (
        len(findings) + DETAIL_PAGE_SIZE - 1
    ) // DETAIL_PAGE_SIZE

    page = 1

    if page_count > 1:

        page = int(
            st.number_input(
                "Findings page",

                min_value=1,

                max_value=page_count,

                value=1,

                step=1,

                key=widget_key(
                    state,
                    f"{name}_findings_page",
                ),
            )
        )

    start = (
        page - 1
    ) * DETAIL_PAGE_SIZE

    selected = findings[
        start:start + DETAIL_PAGE_SIZE
    ]

    frame = pd.DataFrame(
        [
            {
                "Severity":
                    finding.severity.value,

                "Code":
                    finding.code,

                "Message":
                    finding.message,

                "Source Row":
                    finding.source_excel_row,

                "Source Column":
                    finding.source_excel_column,

                "Destination Row":
                    finding.destination_excel_row,

                "Destination Column":
                    finding.destination_excel_column,

                "Recommendation":
                    finding.recommendation,
            }

            for finding in selected
        ]
    )

    st.dataframe(
        frame,
        hide_index=True,
        height=260,
    )


# ==========================================================
# 34. BLOCKED MAPPING PLAN DISPLAY
# ==========================================================

def render_blocked_mapping_plan(
    state: dict,
) -> None:

    plan = state["mapping_plan"]

    if plan is None or plan.can_process:

        return

    summary = get_mapping_plan_summary(
        plan
    )

    first, second, third = st.columns(3)

    first.metric(
        "Mapped columns",
        summary["mapped_columns"],
    )

    second.metric(
        "Unresolved columns",
        summary["unresolved_columns"],
    )

    third.metric(
        "Blocking errors",
        summary["validation_errors"],
    )

    render_validation_findings(
        state,

        plan.findings,

        name="blocked_mapping",

        errors_and_warnings_only=True,
    )


def render_enhanced_mapping_preview(state: dict) -> None:
    """Display assignment metadata only, never the raw static constants."""
    if state.get("enhanced_preview_error"):
        st.error(state["enhanced_preview_error"])
    plan = state.get("enhanced_preview_plan")
    if not isinstance(plan, EnhancedMappingPlan):
        return
    if (state["configuration"].get("mapping_mode") != MAPPING_MODE_ENHANCED
            or not all_workbooks_are_ready(state)
            or not configuration_is_complete(state)
            or state.get("enhanced_preview_signature") != build_input_signature(state)):
        invalidate_migration_results(state)
        return
    st.subheader("Enhanced Mapping Validation")
    if plan.can_process:
        st.success("Mapping resolution passed. You may process the migration. Export remains disabled.")
    else:
        st.error("Mapping resolution contains blocking issues.")
    metrics = st.columns(4)
    for control, label, value in zip(metrics,
        ("Mapped columns", "Static columns", "Unmapped columns", "Blocking errors"),
        (plan.mapped_columns, plan.static_columns, plan.unmapped_columns,
         sum(f.severity is ValidationSeverity.ERROR for f in plan.findings)), strict=True):
        control.metric(label, value)
    st.caption("Assignment metadata only. Static values and original record values are not displayed.")
    page_count = max(1, (len(plan.columns) + DETAIL_PAGE_SIZE - 1) // DETAIL_PAGE_SIZE)
    page = 1
    if page_count > 1:
        page = int(st.number_input("Assignment page", min_value=1, max_value=page_count,
            value=1, step=1, key=widget_key(state, "enhanced_assignment_page")))
    start = (page - 1) * DETAIL_PAGE_SIZE
    st.dataframe(pd.DataFrame([
        {"Destination column": c.destination_column.name,
         "Destination position": c.destination_column.excel_column,
         "Assignment": "Static" if c.is_static else "Map" if c.is_mapped else "Unresolved",
         "Source position": c.source_column.excel_column if c.source_column else None,
         "Status": "Static" if c.is_static else c.status.value,
         "Static type": ("Blank" if c.static_cell.is_blank else type(c.static_cell.value).__name__) if c.is_static else None,
         "Mapping rows": ", ".join(map(str, c.mapping_excel_rows[:20])) + (" …" if len(c.mapping_excel_rows) > 20 else "")}
        for c in plan.columns[start:start + DETAIL_PAGE_SIZE]
    ]), hide_index=True)
    if plan.findings:
        st.caption(f"{len(plan.findings):,} mapping findings. Codes and coordinates only.")
        finding_pages = (len(plan.findings) + DETAIL_PAGE_SIZE - 1) // DETAIL_PAGE_SIZE
        finding_page = 1
        if finding_pages > 1:
            finding_page = int(st.number_input("Mapping findings page", min_value=1,
                max_value=finding_pages, value=1, step=1,
                key=widget_key(state, "enhanced_findings_page")))
        offset = (finding_page - 1) * DETAIL_PAGE_SIZE
        st.dataframe(pd.DataFrame([
            {"Severity": f.severity.value, "Code": f.code,
             "Source row": f.source_excel_row, "Source column": f.source_excel_column,
             "Destination row": f.destination_excel_row,
             "Destination column": f.destination_excel_column}
            for f in plan.findings[offset:offset + DETAIL_PAGE_SIZE]
        ]), hide_index=True)


# ==========================================================
# 35. SCREEN 1 - UPLOAD AND PROCESS
# ==========================================================

def render_upload_screen(
    state: dict,
) -> None:

    current_mode = state["configuration"].get("mapping_mode", MAPPING_MODE_STANDARD)
    modes = (MAPPING_MODE_STANDARD, MAPPING_MODE_ENHANCED)
    mode = st.radio(
        "Mapping Mode", modes,
        index=modes.index(current_mode) if current_mode in modes else 0,
        key=widget_key(state, "mapping_mode"),
        horizontal=True,
    )
    if mode != current_mode:
        update_configuration(state, {"mapping_mode": mode})
        reset_mapping_configuration(state)

    enhanced = mode == MAPPING_MODE_ENHANCED
    if enhanced:
        st.info("Validate Enhanced Mapping before processing. Both Excel files require successful verification before download.")

    render_workbook_uploads(state)

    render_mapping_configuration(state)

    if all_workbooks_are_ready(state):

        render_advanced_configuration(
            state
        )

    if enhanced:
        preview_ready = (all_workbooks_are_ready(state)
                         and configuration_is_complete(state)
                         and not state["processing"] and not state["exporting"])
        if st.button("Validate Enhanced Mapping", type="primary",
                     key=widget_key(state, "validate_enhanced"),
                     disabled=not preview_ready, use_container_width=True):
            with st.spinner("Validating enhanced mapping workbook..."):
                validate_enhanced_mapping_preview(state)
        render_enhanced_mapping_preview(state)

    ready = (
        all_workbooks_are_ready(state)
        and configuration_is_complete(state)
        and not state["processing"]
        and (not enhanced or (not state["exporting"] and enhanced_preview_is_current(state)))
    )

    if not ready:

        st.caption(
            "Select three distinct mapping columns and validate the current enhanced mapping."
            if enhanced else "Upload all three workbooks and select "
            "the source and template column references."
        )

    if st.button(
        "Confirm & Process Migration",

        type="primary",

        key=widget_key(
            state,
            "process",
        ),

        disabled=not ready,

        use_container_width=True,
    ):

        with st.status(
            "Processing General Migration...",
            expanded=True,
        ) as status:

            def update_status(message):

                status.update(
                    label=message,
                    state="running",
                )

            processor = process_enhanced_migration if enhanced else process_general_migration
            completed = processor(
                state,
                stage_callback=update_status,
            )

            if completed:

                status.update(
                    label="Migration processing completed",
                    state="complete",
                    expanded=False,
                )

            else:

                status.update(
                    label="Migration could not be completed",
                    state="error",
                )

        if completed:

            st.rerun()

    if state["processing_error"]:

        st.error(
            state["processing_error"]
        )

        render_blocked_mapping_plan(state)

    st.caption(
        "Original workbook files are never modified. "
        "Data remains in the current application session."
    )


# ==========================================================
# 36. MIGRATION RESULTS METRICS
# ==========================================================

def render_migration_metrics(
    result: GeneralMigrationResult,
) -> None:

    first, second, third, fourth = st.columns(4)

    first.metric(
        "Source records",
        f"{result.total_records:,}",
    )

    second.metric(
        "Mapped columns",
        f"{result.mapped_columns:,} / "
        f"{result.total_columns:,}",
    )

    third.metric(
        "Populated cells",
        f"{result.populated_cells:,}",
    )

    fourth.metric(
        "Integrity checks",

        f"{result.integrity_report.passed_checks} / "
        f"{result.integrity_report.total_checks}",
    )

    st.caption(
        f"{result.unmapped_columns:,} unresolved columns | "
        f"{result.blank_cells:,} blank cells | "
        f"{result.error_count:,} errors | "
        f"{result.warning_count:,} warnings"
    )


# ==========================================================
# 37. COLUMN MAPPING DETAILS
# ==========================================================

def render_mapping_details(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    plan = result.mapping_plan

    mapping_rows = {
        item.mapping_excel_row: item

        for item in state[
            "inputs"
        ]["mapping"].mappings
    }

    with st.expander(
        "Column mapping details",
        expanded=False,
    ):

        page_count = (
            len(plan.columns) + DETAIL_PAGE_SIZE - 1
        ) // DETAIL_PAGE_SIZE

        page = 1

        if page_count > 1:

            page = int(
                st.number_input(
                    "Mapping details page",

                    min_value=1,

                    max_value=page_count,

                    value=1,

                    step=1,

                    key=widget_key(
                        state,
                        "mapping_details_page",
                    ),
                )
            )

        start = (
            page - 1
        ) * DETAIL_PAGE_SIZE

        selected = plan.columns[
            start:start + DETAIL_PAGE_SIZE
        ]

        rows = []

        for relationship in selected:

            source = relationship.source_column

            requested = []

            for row_number in (
                relationship.mapping_excel_rows[:10]
            ):

                raw = mapping_rows.get(
                    row_number
                )

                if raw is not None:

                    if raw.source_column_name not in requested:

                        requested.append(
                            raw.source_column_name
                        )

            reference_count = len(
                relationship.mapping_excel_rows
            )

            references = ", ".join(
                str(row_number)

                for row_number in (
                    relationship.mapping_excel_rows[:10]
                )
            )

            if reference_count > 10:

                references += (
                    f" (+{reference_count - 10:,} more)"
                )

            rows.append(
                {
                    "Position":
                        relationship.destination_column.excel_column,

                    "ERPNext Column":
                        relationship.destination_column.name,

                    "Resolved Source":
                        source.name
                        if source is not None
                        else "",

                    "Requested Source":
                        " | ".join(requested),

                    "Status":
                        relationship.status.value,

                    "Mapping Rows":
                        references,
                }
            )

        st.dataframe(
            pd.DataFrame(rows),

            hide_index=True,

            height=300,
        )

        st.caption(
            "Columns are shown in the original ERPNext "
            "template order. The audit report contains "
            "complete recorded mapping row references."
        )


# ==========================================================
# 38. MIGRATION VALIDATION DETAILS
# ==========================================================

def render_result_validation(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    if result.integrity_verified:

        st.success(
            "In-memory data integrity verification passed."
        )

    else:

        st.error(
            "Critical integrity verification failed. "
            "Export is blocked."
        )

    if result.warning_count:

        st.warning(
            f"{result.warning_count:,} validation "
            "warning(s) require review."
        )

    if result.error_count:

        st.error(
            f"{result.error_count:,} validation "
            "error finding(s) detected."
        )

    with st.expander(
        "Validation warnings and errors",

        expanded=(
            result.warning_count > 0
            or result.error_count > 0
        ),
    ):

        render_validation_findings(
            state,

            result.all_findings,

            name="result_validation",

            errors_and_warnings_only=True,
        )

    with st.expander(
        "Independent integrity verification",
        expanded=False,
    ):

        frame = pd.DataFrame(
            get_integrity_check_preview(
                result.integrity_report
            )
        )

        st.dataframe(
            frame,
            hide_index=True,
            height=300,
        )


# ==========================================================
# 39. OPTIONAL MIGRATED DATA PREVIEW
# ==========================================================

def render_migration_data_preview(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    with st.expander(
        "Migrated data preview",
        expanded=False,
    ):

        show_preview = st.checkbox(
            "Show migrated record values",

            value=False,

            key=widget_key(
                state,
                "show_migrated_values",
            ),
        )

        if not show_preview:

            st.caption(
                "Preview is hidden by default "
                "to protect confidential data."
            )

            return

        headers = get_migration_headers(
            result
        )

        # Unique display headers are used only for
        # the preview. They never alter export headers.

        display_headers = [
            f"{relationship.destination_column.excel_column}. "
            f"{header or '[Blank header]'}"

            for header, relationship in zip(
                headers,
                result.mapping_plan.columns,
                strict=True,
            )
        ]

        rows = get_migration_preview(
            result,
            limit=PREVIEW_LIMIT,
        )

        # Display strings only, avoiding pandas'
        # automatic numeric and date conversions.

        display_rows = [
            tuple(
                "" if value is None else str(value)

                for value in row
            )

            for row in rows
        ]

        frame = pd.DataFrame(
            display_rows,
            columns=display_headers,
            dtype=object,
        )

        frame.insert(
            0,

            "Destination Excel Row",

            [
                record.destination_excel_row

                for record in result.records[
                    :len(display_rows)
                ]
            ],
        )

        frame.insert(
            0,

            "Source Excel Row",

            [
                record.source_excel_row

                for record in result.records[
                    :len(display_rows)
                ]
            ],
        )

        st.dataframe(
            frame,

            hide_index=True,

            height=300,
        )

        st.caption(
            f"Showing {len(rows):,} of "
            f"{result.total_records:,} records. "
            "This is a display-only preview."
        )


# ==========================================================
# 40. OUTPUT FILENAME CONTROLS
# ==========================================================

def render_output_filename_controls(
    state: dict,
) -> bool:

    left, right = st.columns(2)

    # Bind filename widgets to this migration result.
    # Reprocessing creates a different widget context.

    context = hashlib.sha256(
        repr(
            (
                state["input_signature"],
                id(state["result"]),
            )
        ).encode("utf-8")
    ).hexdigest()[:20]

    with left:

        import_filename = st.text_input(
            "ERPNext import filename",

            value=state["import_filename"],

            key=widget_key(
                state,
                f"import_filename_{context}",
            ),

            max_chars=240,
        )

    with right:

        report_filename = st.text_input(
            "Audit report filename",

            value=state["report_filename"],

            key=widget_key(
                state,
                f"report_filename_{context}",
            ),

            max_chars=240,
        )

    if (
        import_filename != state["import_filename"]

        or report_filename != state["report_filename"]
    ):

        invalidate_export_results(state)

        state["import_filename"] = import_filename

        state["report_filename"] = report_filename

    try:

        validate_export_filenames(state)

    except GeneralMigrationError as exc:

        if state["configuration"].get("mapping_mode") == MAPPING_MODE_ENHANCED:
            st.error("Invalid or conflicting output filenames. Use two distinct XLSX filenames that differ from the original uploads.")
        else:
            st.error(str(exc))

        return False

    return True


# ==========================================================
# 41. GENERATED FILE DOWNLOADS
# ==========================================================

def render_download_controls(
    state: dict,
) -> None:

    if not exports_are_available(state):

        invalidate_export_results(state)

        return

    imported = state["import_export"]

    reported = state["report_export"]

    st.success(
        "Both Excel files generated and verified successfully."
    )

    import_column, report_column = st.columns(2)

    with import_column:

        with st.container(border=True):

            st.markdown(
                "**ERPNext Import File**"
            )

            st.text(
                imported.import_file.filename
            )

            st.caption(
                f"{imported.import_file.size_mb:.3f} MB | "
                f"{imported.verified_cells:,} "
                "destination cells verified"
            )

            st.download_button(
                label="Download ERPNext Import",

                data=imported.import_file.content,

                file_name=imported.import_file.filename,

                mime=imported.import_file.mime_type,

                key=widget_key(
                    state,
                    "download_import",
                ),

                type="primary",

                on_click="ignore",

                use_container_width=True,
            )

    with report_column:

        with st.container(border=True):

            st.markdown(
                "**Migration Audit Report**"
            )

            st.text(
                reported.report_file.filename
            )

            st.caption(
                f"{reported.report_file.size_mb:.3f} MB | "
                f"{len(reported.report.tables)} worksheets"
            )

            st.download_button(
                label="Download Audit Report",

                data=reported.report_file.content,

                file_name=reported.report_file.filename,

                mime=reported.report_file.mime_type,

                key=widget_key(
                    state,
                    "download_report",
                ),

                on_click="ignore",

                use_container_width=True,
            )

    with st.expander(
        "File verification details",
        expanded=False,
    ):

        st.markdown(
            "**ERPNext import checksum — SHA-256**"
        )

        st.code(
            imported.import_file.checksum,
            language=None,
        )

        st.markdown(
            "**Audit report checksum — SHA-256**"
        )

        st.code(
            reported.report_file.checksum,
            language=None,
        )

        st.caption(
            f"{len(imported.verification_checks)} "
            "import verification stages completed."
        )

        st.caption(
            f"{reported.verified_cells:,} "
            "audit report cells verified."
        )

        verification_frame = pd.DataFrame(
            [
                {
                    "Verification": check,
                    "Status": "Passed",
                }

                for check in imported.verification_checks
            ]
        )

        st.dataframe(
            verification_frame,

            hide_index=True,

            height=250,
        )

    st.caption(
        "Excel integrity verification is complete. "
        "Actual ERPNext import acceptance must still "
        "be confirmed."
    )


# ==========================================================
# 42. EXPORT INTERFACE
# ==========================================================

def render_export_controls(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    st.subheader(
        "Export Verified Excel Files"
    )

    if not result.can_export:

        st.error(
            "Resolve critical integrity issues "
            "before exporting."
        )

        return

    filenames_valid = (
        render_output_filename_controls(state)
    )

    if exports_are_available(state):

        render_download_controls(state)

        return

    if (
        state["import_export"] is not None
        or state["report_export"] is not None
    ):

        invalidate_export_results(state)

    if result.warning_count:

        st.caption(
            "By clicking Generate Verified Excel Files, "
            "you acknowledge the displayed validation "
            "warnings. Unmapped and missing source "
            "fields will remain blank."
        )

    if st.button(
        "Generate Verified Excel Files",

        type="primary",

        disabled=(
            not filenames_valid
            or state["exporting"]
        ),

        key=widget_key(
            state,
            "generate_files",
        ),

        use_container_width=True,
    ):

        with st.status(
            "Generating verified Excel files...",
            expanded=True,
        ) as status:

            def update_status(message):

                status.update(
                    label=message,
                    state="running",
                )

            completed = generate_verified_files(
                state,

                warnings_acknowledged=(
                    result.warning_count > 0
                ),

                stage_callback=update_status,
            )

            if completed:

                status.update(
                    label="Both files generated and verified",
                    state="complete",
                    expanded=False,
                )

            else:

                status.update(
                    label="Excel generation failed",
                    state="error",
                )

        if completed:

            st.rerun()

    if state["export_error"]:

        st.error(
            state["export_error"]
        )

    st.caption(
        "Both files must pass verification before "
        "either download is released."
    )


# ==========================================================
# 43. RETURN TO INPUT EDITING
# ==========================================================

def return_to_input_editing(
    state: dict,
) -> None:
    """
    Preserve uploaded workbooks and their settings.

    Previously processed data and generated output
    files are invalidated.
    """

    invalidate_migration_results(state)

    state["screen"] = SCREEN_UPLOAD


# ==========================================================
# 44. SCREEN 2 - RESULTS AND EXPORT
# ==========================================================

def render_enhanced_export_controls(state: dict) -> None:
    st.subheader("Export Verified Excel Files")
    if not enhanced_context_is_current(state):
        invalidate_export_results(state)
        st.error("Process and verify the current enhanced migration again.")
        return
    # Do not display backend exceptions or raw values on the enhanced path.
    filenames_valid = render_output_filename_controls(state)
    if enhanced_exports_are_available(state):
        render_download_controls(state)
        return
    if state["import_export"] is not None or state["report_export"] is not None:
        invalidate_export_results(state)
    warnings = any(f.severity is ValidationSeverity.WARNING
                   for f in state["enhanced_integrity_report"].findings)
    if warnings:
        st.warning("Review the integrity findings. By clicking Generate Verified Excel Files, "
                   "you acknowledge the displayed warnings, including any required lossless "
                   "numeric text representation.")
    if st.button("Generate Verified Excel Files", type="primary",
                 disabled=not filenames_valid or state["exporting"] or state["processing"],
                 key=widget_key(state, "enhanced_generate_files"), use_container_width=True):
        with st.status("Generating verified enhanced Excel files...", expanded=True) as status:
            def update_status(message):
                status.update(label=message, state="running")
            completed = generate_verified_enhanced_files(
                state, warnings_acknowledged=warnings, stage_callback=update_status)
            status.update(label="Both files generated and verified" if completed else "Excel generation failed",
                          state="complete" if completed else "error", expanded=not completed)
        if completed:
            st.rerun()
    if state["export_error"]:
        st.error(state["export_error"])
    st.caption("Both files must pass verification before either download is released.")


def render_enhanced_results_screen(state: dict) -> None:
    if not enhanced_context_is_current(state):
        return_to_input_editing(state)
        st.rerun()
        return
    result = state["result"]
    report = state["enhanced_integrity_report"]
    title_column, edit_column = st.columns([4, 1])
    with title_column:
        st.subheader("Enhanced Migration Results")
    with edit_column:
        if st.button("Edit Inputs", key=widget_key(state, "edit_inputs")):
            return_to_input_editing(state)
            st.rerun()
            return
    st.success("Independent in-memory integrity verification passed.")
    metrics = st.columns(4)
    for control, label, value in zip(metrics,
            ("Records", "Mapped columns", "Static columns", "Unmapped columns"),
            (result.total_records, result.mapped_columns, result.static_columns, result.unmapped_columns),
            strict=True):
        control.metric(label, value)
    stats = result.summary()
    cells = st.columns(3)
    for control, label, key in zip(cells,
            ("Populated Map cells", "Populated Static cells", "Blank cells"),
            ("populated_mapped_cells", "populated_static_cells", "blank_cells"), strict=True):
        control.metric(label, stats[key])
    warnings = sum(f.severity is ValidationSeverity.WARNING for f in report.findings)
    if warnings:
        st.warning(f"{warnings:,} integrity warnings require review before export.")
    st.caption("Metadata only. Original record values and static constants are not displayed.")
    with st.expander("Independent integrity verification", expanded=True):
        st.dataframe(pd.DataFrame([{"Check": c.code, "Status": "Passed" if c.passed else "Failed"}
                                  for c in report.checks]), hide_index=True)
    findings = report.findings
    if findings:
        with st.expander("Integrity findings"):
            pages = max(1, (len(findings) + DETAIL_PAGE_SIZE - 1) // DETAIL_PAGE_SIZE)
            page = int(st.number_input("Integrity findings page", min_value=1, max_value=pages,
                       value=1, step=1, key=widget_key(state, "enhanced_integrity_page"))) if pages > 1 else 1
            start = (page - 1) * DETAIL_PAGE_SIZE
            st.dataframe(pd.DataFrame([
                {"Severity": f.severity.value, "Code": f.code, "Source row": f.source_excel_row,
                 "Source column": f.source_excel_column, "Destination row": f.destination_excel_row,
                 "Destination column": f.destination_excel_column}
                for f in findings[start:start + DETAIL_PAGE_SIZE]]), hide_index=True)
    render_enhanced_export_controls(state)


def render_results_screen(
    state: dict,
) -> None:

    if state["configuration"].get("mapping_mode") == MAPPING_MODE_ENHANCED:
        render_enhanced_results_screen(state)
        return

    if not migration_context_is_current(state):

        return_to_input_editing(state)

        st.rerun()

    result = state["result"]

    title_column, edit_column = st.columns(
        [4, 1]
    )

    with title_column:

        st.subheader(
            "Migration Results"
        )

    with edit_column:

        if st.button(
            "Edit Inputs",

            key=widget_key(
                state,
                "edit_inputs",
            ),
        ):

            return_to_input_editing(state)

            st.rerun()

    render_migration_metrics(result)

    render_result_validation(
        state,
        result,
    )

    render_mapping_details(
        state,
        result,
    )

    render_migration_data_preview(
        state,
        result,
    )

    render_export_controls(
        state,
        result,
    )


# ==========================================================
# 45. INTERRUPTED WORKFLOW RECOVERY
# ==========================================================

def recover_interrupted_workflow(
    state: dict,
) -> None:

    if state["processing"]:

        invalidate_migration_results(state)

        state["processing_error"] = (
            "The previous migration was interrupted. "
            "Process the migration again."
        )

    if state["exporting"]:

        invalidate_export_results(state)

        state["export_error"] = (
            "The previous export was interrupted. "
            "Generate the verified Excel files again."
        )


# ==========================================================
# 46. MAIN PAGE RENDERER
# ==========================================================

def render_general_migration() -> None:
    """
    Public page entry point.

    Phase 11 will connect this function to the
    existing application's navigation.
    """

    state = initialize_session_state()

    recover_interrupted_workflow(state)

    if state["screen"] not in (
        SCREEN_UPLOAD,
        SCREEN_EXPORT,
    ):

        invalidate_migration_results(state)

    try:

        render_page_header(state)

        if state["screen"] == SCREEN_UPLOAD:

            render_upload_screen(state)

        else:

            render_results_screen(state)

    except GeneralMigrationError as exc:

        invalidate_export_results(state)

        if state["configuration"].get("mapping_mode") == MAPPING_MODE_ENHANCED:
            st.error("Enhanced Migration interface error. Reset this migration session and try again.")
        else:
            st.error(str(exc))

    except Exception:

        invalidate_export_results(state)

        st.error(
            "An unexpected General Migration "
            "interface error occurred. "
            "Reset this migration session and try again."
        )


# ==========================================================
# 47. STANDALONE DEVELOPMENT ENTRY POINT
# ==========================================================

def main() -> None:
    """
    Allow independent development testing without
    modifying the existing application navigation.
    """

    st.set_page_config(
        page_title="General Migration",
        page_icon="📊",
        layout="wide",
    )

    render_general_migration()


if __name__ == "__main__":

    main()
