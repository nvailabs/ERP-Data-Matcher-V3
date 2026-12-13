"""
ERP Matcher - Matching Configuration Interface.

Step 5.2.1 - Dynamic Matching Column Configuration.

Responsibilities:
- Dynamic column selection
- Source, destination and mapping configuration
- Selected-column data previews
- Existing-value overwrite preference
- Matching configuration validation
- Pre-migration validation
- Configuration confirmation
- Session-state management
- Outdated migration result invalidation

This module does not execute migrations or modify
uploaded Excel workbooks.
"""

from __future__ import annotations

import hashlib
import logging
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
    SAMPLE_DATA_DIR,
    DEFAULT_OVERWRITE,
)

from core.excel_reader import (
    ExcelReaderError,
    SheetData,
    read_sheet,
)

from core.name_matcher import (
    DEFAULT_NORMALIZATION,
    is_missing_value,
)

from core.mapping_engine import (
    MigrationConfig,
    validate_migration_config,
)

from core.validator import (
    DEFAULT_VALIDATION_OPTIONS,
    ValidationReport,
    validate_pre_migration,
)


logger = logging.getLogger(
    "erp_matcher.matching_configuration"
)


# ==========================================================
# 3. MODULE CONSTANTS
# ==========================================================

SESSION_PREFIX = "excel_matching_"

CONFIGURATION_STATE_KEY = (
    SESSION_PREFIX + "configuration_state"
)

MIGRATION_CONFIG_KEY = (
    SESSION_PREFIX + "migration_config"
)

CONFIGURATION_CONFIRMED_KEY = (
    SESSION_PREFIX + "configuration_confirmed"
)

VALIDATION_OPTIONS_KEY = (
    SESSION_PREFIX + "validation_options"
)

CONFIGURATION_PREVIEW_ROWS = 10

REQUIRED_WORKBOOK_ROLES = (
    "source",
    "destination",
    "mapping",
)

CONFIGURATION_FIELDS = (
    "source_compare_column",
    "source_retrieve_column",
    "destination_compare_column",
    "destination_target_column",
    "mapping_old_column",
    "mapping_new_column",
)

DOWNSTREAM_RESULT_KEYS = (
    "matching_result",
    SESSION_PREFIX + "migration_result",
    SESSION_PREFIX + "validation_result",
    SESSION_PREFIX + "match_report",
    SESSION_PREFIX + "export_result",
    SESSION_PREFIX + "warnings_acknowledged",
)


# ==========================================================
# 4. INPUT VALIDATION
# ==========================================================

def validate_confirmed_inputs(
    inputs: dict[str, Any],
) -> None:
    """Verify that the required workbook inputs exist."""

    if not isinstance(inputs, dict):

        raise ValueError(
            "Confirmed workbook inputs are required."
        )

    if inputs.get("input_signature") is None:

        raise ValueError(
            "Workbook input signature is missing."
        )

    for role in REQUIRED_WORKBOOK_ROLES:

        sheet = inputs.get(role)

        if not isinstance(
            sheet,
            SheetData,
        ):

            raise ValueError(
                f"The {role} worksheet is unavailable."
            )

        if sheet.row_count <= 0:

            raise ValueError(
                f"The {role} worksheet contains no records."
            )

        if sheet.column_count <= 0:

            raise ValueError(
                f"The {role} worksheet contains no columns."
            )


# ==========================================================
# 5. CONFIGURATION SESSION STATE
# ==========================================================

def create_configuration_state(
    input_signature,
) -> dict[str, Any]:
    """Create initial configuration state."""

    return {
        "input_signature": input_signature,

        "draft": {
            "source_compare_column": None,
            "source_retrieve_column": None,
            "destination_compare_column": None,
            "destination_target_column": None,
            "mapping_old_column": None,
            "mapping_new_column": None,
            "overwrite_existing": DEFAULT_OVERWRITE,
        },

        "validated_config": None,

        "pre_validation": None,

        "confirmed_config": None,

        "validation_error": None,

        "generation": 0,
    }


def clear_migration_results() -> None:
    """
    Clear outdated migration outputs.

    Migration history and cumulative dashboard
    statistics are intentionally retained.
    """

    for key in DOWNSTREAM_RESULT_KEYS:

        if key in st.session_state:

            st.session_state[key] = None


def clear_configuration_confirmation() -> None:
    """Invalidate previously confirmed configuration."""

    st.session_state[
        MIGRATION_CONFIG_KEY
    ] = None

    st.session_state[
        CONFIGURATION_CONFIRMED_KEY
    ] = False

    st.session_state[
        VALIDATION_OPTIONS_KEY
    ] = None

    clear_migration_results()


def initialize_configuration_state(
    inputs: dict[str, Any],
) -> dict[str, Any]:
    """
    Initialize or refresh configuration state when
    confirmed workbook inputs change.
    """

    validate_confirmed_inputs(inputs)

    signature = inputs["input_signature"]

    existing = st.session_state.get(
        CONFIGURATION_STATE_KEY
    )

    if (
        existing is None
        or existing.get("input_signature") != signature
    ):

        previous_generation = (
            existing.get("generation", 0)
            if isinstance(existing, dict)
            else 0
        )

        clear_configuration_confirmation()

        existing = create_configuration_state(
            signature
        )

        existing["generation"] = (
            previous_generation + 1
        )

        st.session_state[
            CONFIGURATION_STATE_KEY
        ] = existing

    elif not st.session_state.get(
        CONFIGURATION_CONFIRMED_KEY,
        False,
    ):

        # Workbook confirmation may have been
        # invalidated by the upload interface.

        existing["confirmed_config"] = None

    return existing


def invalidate_configuration_validation(
    state: dict[str, Any],
) -> None:
    """Invalidate validation after configuration changes."""

    state["validated_config"] = None

    state["pre_validation"] = None

    state["confirmed_config"] = None

    state["validation_error"] = None

    clear_configuration_confirmation()


def reset_configuration(
    input_signature,
) -> None:
    """Reset only the matching configuration."""

    existing = st.session_state.get(
        CONFIGURATION_STATE_KEY,
        {},
    )

    generation = (
        existing.get("generation", 0) + 1
    )

    state = create_configuration_state(
        input_signature
    )

    state["generation"] = generation

    st.session_state[
        CONFIGURATION_STATE_KEY
    ] = state

    clear_configuration_confirmation()

    logger.info(
        "Matching configuration reset."
    )


# ==========================================================
# 6. DYNAMIC COLUMN SELECTION
# ==========================================================

def get_available_columns(
    sheet: SheetData,
) -> tuple[str, ...]:
    """Return worksheet headings in their original order."""

    return tuple(
        sheet.column_numbers.keys()
    )


def get_widget_key(
    state: dict[str, Any],
    field: str,
) -> str:
    """Create a configuration-specific widget key."""

    signature = repr(
        state["input_signature"]
    ).encode("utf-8")

    token = hashlib.sha256(
        signature
    ).hexdigest()[:16]

    return (
        SESSION_PREFIX
        + "config_"
        + token
        + "_"
        + str(state["generation"])
        + "_"
        + field
    )


def render_column_selector(
    sheet: SheetData,
    state: dict[str, Any],
    field: str,
    label: str,
    help_text: str,
) -> str | None:
    """Render a dynamic worksheet column selector."""

    columns = get_available_columns(
        sheet
    )

    previous = state["draft"].get(
        field
    )

    default_index = (
        columns.index(previous)
        if previous in columns
        else None
    )

    return st.selectbox(
        label=label,

        options=columns,

        index=default_index,

        placeholder="Select column",

        key=get_widget_key(
            state,
            field,
        ),

        help=help_text,
    )


# ==========================================================
# 7. CONFIGURATION PAGE HEADER
# ==========================================================

def render_configuration_header() -> None:
    """Render configuration section styling and heading."""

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
        'STEP 02 - CONFIGURATION'
        '</div>'

        '<h2 style="'
        'color:#f0fdf4;'
        'margin:8px 0;">'
        'Configure matching columns'
        '</h2>'

        '<p style="'
        'color:#a7b8b0;'
        'font-size:14px;'
        'margin:0;">'
        'Select the columns used to compare records, '
        'retrieve source values and update the '
        'destination workbook.'
        '</p>'

        '</div>'
    )

    st.markdown(
        html,
        unsafe_allow_html=True,
    )


# ==========================================================
# 8. WORKSHEET METADATA
# ==========================================================

def render_sheet_metadata(
    sheet: SheetData,
) -> None:
    """Display metadata for a confirmed worksheet."""

    st.caption(
        sheet.filename
    )

    st.caption(
        f"Worksheet: {sheet.sheet_name}"
    )

    first, second = st.columns(2)

    with first:

        st.metric(
            "Records",
            f"{sheet.row_count:,}",
        )

    with second:

        st.metric(
            "Columns",
            f"{sheet.column_count:,}",
        )

    st.caption(
        f"Excel header row: {sheet.header_row}"
    )


# ==========================================================
# 9. SOURCE CONFIGURATION
# ==========================================================

def render_source_configuration(
    source: SheetData,
    state: dict[str, Any],
) -> dict[str, Any]:
    """Configure source comparison and retrieval columns."""

    with st.container(border=True):

        st.subheader(
            "📁 Source configuration"
        )

        render_sheet_metadata(
            source
        )

        st.divider()

        compare_column = render_column_selector(
            sheet=source,

            state=state,

            field="source_compare_column",

            label="Source comparison column",

            help_text=(
                "The original source value used "
                "to identify matching records."
            ),
        )

        retrieve_column = render_column_selector(
            sheet=source,

            state=state,

            field="source_retrieve_column",

            label="Source retrieval column",

            help_text=(
                "The source value that will be "
                "transferred to the destination."
            ),
        )

        st.caption(
            "Values are retrieved only from "
            "the source workbook."
        )

    return {
        "source_compare_column": compare_column,

        "source_retrieve_column": retrieve_column,
    }


# ==========================================================
# 10. DESTINATION CONFIGURATION
# ==========================================================

def render_destination_configuration(
    destination: SheetData,
    state: dict[str, Any],
) -> dict[str, Any]:
    """Configure destination comparison and target columns."""

    with st.container(border=True):

        st.subheader(
            "📋 Destination configuration"
        )

        render_sheet_metadata(
            destination
        )

        st.divider()

        compare_column = render_column_selector(
            sheet=destination,

            state=state,

            field="destination_compare_column",

            label="Destination comparison column",

            help_text=(
                "The existing destination value "
                "that will be compared against "
                "the source and mapping workbooks."
            ),
        )

        target_column = render_column_selector(
            sheet=destination,

            state=state,

            field="destination_target_column",

            label="Destination target column",

            help_text=(
                "The destination column where "
                "approved source values will be written."
            ),
        )

        if (
            compare_column is not None
            and compare_column == target_column
        ):

            st.error(
                "Comparison and target columns "
                "must be different."
            )

        st.caption(
            "Other destination columns "
            "will remain unchanged."
        )

    return {
        "destination_compare_column": compare_column,

        "destination_target_column": target_column,
    }


# ==========================================================
# 11. MAPPING CONFIGURATION
# ==========================================================

def render_mapping_configuration(
    mapping: SheetData,
    state: dict[str, Any],
) -> dict[str, Any]:
    """Configure old and new mapping columns."""

    with st.container(border=True):

        st.subheader(
            "🔗 Mapping configuration"
        )

        render_sheet_metadata(
            mapping
        )

        st.divider()

        old_column = render_column_selector(
            sheet=mapping,

            state=state,

            field="mapping_old_column",

            label="Mapping old-value column",

            help_text=(
                "The previous value corresponding "
                "to the source workbook."
            ),
        )

        new_column = render_column_selector(
            sheet=mapping,

            state=state,

            field="mapping_new_column",

            label="Mapping new-value column",

            help_text=(
                "The new value corresponding "
                "to the destination workbook."
            ),
        )

        if (
            old_column is not None
            and old_column == new_column
        ):

            st.error(
                "Old and new mapping columns "
                "must be different."
            )

        st.caption(
            "Mapping is used only when an exact "
            "source match is unavailable."
        )

    return {
        "mapping_old_column": old_column,

        "mapping_new_column": new_column,
    }


# ==========================================================
# 12. MATCHING PREFERENCES
# ==========================================================

def render_matching_preferences(
    state: dict[str, Any],
) -> bool:
    """Render overwrite preference and matching policies."""

    st.markdown(
        "### 2. Matching preferences"
    )

    with st.container(border=True):

        overwrite_existing = st.checkbox(
            "Overwrite existing destination values",

            value=bool(
                state["draft"].get(
                    "overwrite_existing",
                    DEFAULT_OVERWRITE,
                )
            ),

            key=get_widget_key(
                state,
                "overwrite_existing",
            ),

            help=(
                "Enable this option only if existing "
                "destination values may be replaced "
                "by successfully matched source values."
            ),
        )

        if overwrite_existing:

            st.warning(
                "Overwrite is enabled. Existing values "
                "may be replaced when a valid and "
                "approved source match is found. "
                "Protected formulas and error cells "
                "will remain protected."
            )

        else:

            st.success(
                "Existing destination values "
                "will be preserved."
            )

        st.divider()

        left, right = st.columns(2)

        with left:

            st.markdown(
                """
**Matching rules**

- Exact matching has priority.
- Mapping fallback is enabled.
- Conflicting matches are not guessed.
- Fuzzy matching is disabled.
"""
            )

        with right:

            st.markdown(
                """
**Data protection**

- Leading-zero codes are preserved.
- Destination formulas are protected.
- Excel error cells are protected.
- Original workbooks remain unchanged.
"""
            )

        with st.expander(
            "Normalization settings",
            expanded=False,
        ):

            normalization = DEFAULT_NORMALIZATION

            settings = pd.DataFrame([
                {
                    "Setting": "Case-insensitive matching",

                    "Enabled":
                        normalization.normalize_case,
                },
                {
                    "Setting": "Trim surrounding whitespace",

                    "Enabled":
                        normalization.trim_whitespace,
                },
                {
                    "Setting": "Normalize internal spaces",

                    "Enabled":
                        normalization.normalize_internal_spaces,
                },
                {
                    "Setting": "Unicode normalization",

                    "Enabled":
                        normalization.normalize_unicode,
                },
            ])

            st.dataframe(
                settings,

                use_container_width=True,

                hide_index=True,
            )

            st.caption(
                "Normalization applies to comparison "
                "values. Retrieved source text retains "
                "its original value."
            )

    return bool(
        overwrite_existing
    )


# ==========================================================
# 13. UPDATE DRAFT CONFIGURATION
# ==========================================================

def update_configuration_draft(
    state: dict[str, Any],
    draft: dict[str, Any],
) -> None:
    """
    Store selected configuration values.

    Any change invalidates previous validation,
    confirmation and migration results.
    """

    if draft != state["draft"]:

        invalidate_configuration_validation(
            state
        )

        state["draft"] = dict(
            draft
        )

        logger.debug(
            "Matching configuration draft updated."
        )


# ==========================================================
# 14. CONFIGURATION COMPLETENESS
# ==========================================================

def get_missing_configuration_fields(
    draft: dict[str, Any],
) -> tuple[str, ...]:
    """Return the names of unselected configuration fields."""

    return tuple(
        field
        for field in CONFIGURATION_FIELDS
        if not draft.get(field)
    )


def get_configuration_errors(
    draft: dict[str, Any],
) -> tuple[str, ...]:
    """Perform basic configuration consistency checks."""

    errors = []

    missing_fields = (
        get_missing_configuration_fields(
            draft
        )
    )

    if missing_fields:

        errors.append(
            "Select all six matching columns."
        )

    destination_compare = draft.get(
        "destination_compare_column"
    )

    destination_target = draft.get(
        "destination_target_column"
    )

    if (
        destination_compare is not None
        and destination_compare == destination_target
    ):

        errors.append(
            "Destination comparison and target "
            "columns must be different."
        )

    mapping_old = draft.get(
        "mapping_old_column"
    )

    mapping_new = draft.get(
        "mapping_new_column"
    )

    if (
        mapping_old is not None
        and mapping_old == mapping_new
    ):

        errors.append(
            "Mapping old and new columns "
            "must be different."
        )

    return tuple(
        errors
    )


# ==========================================================
# 15. BUILD MIGRATION CONFIGURATION
# ==========================================================

def build_migration_config(
    inputs: dict[str, Any],
    draft: dict[str, Any],
) -> MigrationConfig:
    """Build and validate the backend MigrationConfig."""

    validate_confirmed_inputs(
        inputs
    )

    errors = get_configuration_errors(
        draft
    )

    if errors:

        raise ValueError(
            " ".join(errors)
        )

    config = MigrationConfig(

        source_compare_column=(
            draft["source_compare_column"]
        ),

        source_retrieve_column=(
            draft["source_retrieve_column"]
        ),

        destination_compare_column=(
            draft["destination_compare_column"]
        ),

        destination_target_column=(
            draft["destination_target_column"]
        ),

        mapping_old_column=(
            draft["mapping_old_column"]
        ),

        mapping_new_column=(
            draft["mapping_new_column"]
        ),

        overwrite_existing=bool(
            draft.get(
                "overwrite_existing",
                DEFAULT_OVERWRITE,
            )
        ),

        normalization=DEFAULT_NORMALIZATION,
    )

    validate_migration_config(
        source=inputs["source"],

        destination=inputs["destination"],

        mapping=inputs["mapping"],

        config=config,
    )

    return config


# ==========================================================
# 16. SELECTED COLUMN PREVIEW
# ==========================================================

def prepare_column_preview(
    sheet: SheetData,
    selected_columns: tuple[str | None, ...],
    limit: int = CONFIGURATION_PREVIEW_ROWS,
) -> pd.DataFrame:
    """Prepare a display-only selected-column preview."""

    valid_columns = []

    for column in selected_columns:

        if (
            column is not None
            and column in sheet.column_numbers
            and column not in valid_columns
        ):

            valid_columns.append(
                column
            )

    if not valid_columns:

        return pd.DataFrame()

    preview = (
        sheet.dataframe
        .loc[:, valid_columns]
        .head(limit)
        .copy(deep=True)
    )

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


# ==========================================================
# 17. CONFIGURATION PREVIEW SECTION
# ==========================================================

def render_configuration_previews(
    inputs: dict[str, Any],
    draft: dict[str, Any],
) -> None:
    """Render previews for all selected column pairs."""

    st.markdown(
        "### 3. Review selected columns"
    )

    st.caption(
        "Verify the selected data before "
        "validating the matching configuration."
    )

    source_tab, destination_tab, mapping_tab = (
        st.tabs([
            "Source columns",
            "Destination columns",
            "Mapping columns",
        ])
    )

    previews = (
        (
            source_tab,

            inputs["source"],

            (
                draft.get(
                    "source_compare_column"
                ),

                draft.get(
                    "source_retrieve_column"
                ),
            ),
        ),
        (
            destination_tab,

            inputs["destination"],

            (
                draft.get(
                    "destination_compare_column"
                ),

                draft.get(
                    "destination_target_column"
                ),
            ),
        ),
        (
            mapping_tab,

            inputs["mapping"],

            (
                draft.get(
                    "mapping_old_column"
                ),

                draft.get(
                    "mapping_new_column"
                ),
            ),
        ),
    )

    for tab, sheet, selected_columns in previews:

        with tab:

            preview = prepare_column_preview(
                sheet,
                selected_columns,
            )

            if preview.empty:

                st.info(
                    "Select the matching columns "
                    "to display their data."
                )

                continue

            st.dataframe(
                preview,

                use_container_width=True,

                hide_index=False,

                height=300,
            )

            st.caption(
                f"Showing {len(preview)} of "
                f"{sheet.row_count:,} records. "
                "Excel row references are retained."
            )


# ==========================================================
# 18. CONFIGURATION SUMMARY
# ==========================================================

def render_configuration_summary(
    draft: dict[str, Any],
) -> None:
    """Display selected configuration and completion status."""

    st.markdown(
        "### 4. Configuration summary"
    )

    missing_fields = (
        get_missing_configuration_fields(
            draft
        )
    )

    selected_count = (
        len(CONFIGURATION_FIELDS)
        - len(missing_fields)
    )

    st.progress(
        selected_count
        / len(CONFIGURATION_FIELDS)
    )

    st.caption(
        f"{selected_count} of "
        f"{len(CONFIGURATION_FIELDS)} "
        "required columns selected."
    )

    rows = [
        {
            "Workbook": "Source",

            "Configuration": "Comparison column",

            "Selected Column":
                draft.get(
                    "source_compare_column"
                ) or "Not selected",
        },
        {
            "Workbook": "Source",

            "Configuration": "Retrieval column",

            "Selected Column":
                draft.get(
                    "source_retrieve_column"
                ) or "Not selected",
        },
        {
            "Workbook": "Destination",

            "Configuration": "Comparison column",

            "Selected Column":
                draft.get(
                    "destination_compare_column"
                ) or "Not selected",
        },
        {
            "Workbook": "Destination",

            "Configuration": "Target column",

            "Selected Column":
                draft.get(
                    "destination_target_column"
                ) or "Not selected",
        },
        {
            "Workbook": "Mapping",

            "Configuration": "Old-value column",

            "Selected Column":
                draft.get(
                    "mapping_old_column"
                ) or "Not selected",
        },
        {
            "Workbook": "Mapping",

            "Configuration": "New-value column",

            "Selected Column":
                draft.get(
                    "mapping_new_column"
                ) or "Not selected",
        },
    ]

    st.dataframe(
        pd.DataFrame(rows),

        use_container_width=True,

        hide_index=True,
    )

    if draft.get("overwrite_existing"):

        st.caption(
            "Existing-value policy: Overwrite "
            "when an approved match is available."
        )

    else:

        st.caption(
            "Existing-value policy: Preserve "
            "existing destination values."
        )


# ==========================================================
# 19. PRE-MIGRATION VALIDATION
# ==========================================================

def validate_current_configuration(
    inputs: dict[str, Any],
    state: dict[str, Any],
) -> ValidationReport | None:
    """Validate the current configuration and workbook data."""

    invalidate_configuration_validation(
        state
    )

    try:

        config = build_migration_config(
            inputs=inputs,

            draft=state["draft"],
        )

        validation = validate_pre_migration(
            source=inputs["source"],

            destination=inputs["destination"],

            mapping=inputs["mapping"],

            config=config,

            options=DEFAULT_VALIDATION_OPTIONS,
        )

        state["validated_config"] = config

        state["pre_validation"] = validation

        logger.info(
            "Configuration validated. "
            "Errors=%d, warnings=%d, information=%d",
            validation.error_count,
            validation.warning_count,
            validation.info_count,
        )

        return validation

    except ValueError as exc:

        state["validation_error"] = str(
            exc
        )

        logger.warning(
            "Matching configuration validation failed."
        )

        return None


# ==========================================================
# 20. RENDER VALIDATION RESULTS
# ==========================================================

def render_pre_validation_results(
    validation: ValidationReport,
) -> None:
    """Display the existing backend validation report."""

    columns = st.columns(3)

    with columns[0]:

        st.metric(
            "Validation errors",
            validation.error_count,
        )

    with columns[1]:

        st.metric(
            "Validation warnings",
            validation.warning_count,
        )

    with columns[2]:

        st.metric(
            "Information",
            validation.info_count,
        )

    if not validation.is_valid:

        st.error(
            "Configuration validation failed. "
            "Resolve the reported errors before "
            "confirming this configuration."
        )

    elif validation.requires_review:

        st.warning(
            "Pre-migration validation passed with warnings. "
            "Review these findings. Unresolved warnings "
            "will require appropriate handling before export."
        )

    else:

        st.success(
            "Pre-migration validation passed."
        )

    if validation.issues:

        issue_dataframe = (
            validation.to_dataframe()
        )

        st.dataframe(
            issue_dataframe,

            use_container_width=True,

            hide_index=True,
        )

    st.caption(
        "This is pre-migration validation only. "
        "Post-migration and import-readiness "
        "validation will be performed later."
    )


# ==========================================================
# 21. CONFIGURATION CONFIRMATION
# ==========================================================

def confirm_configuration(
    inputs: dict[str, Any],
    state: dict[str, Any],
) -> bool:
    """Confirm only the current validated configuration."""

    validate_confirmed_inputs(
        inputs
    )

    if (
        state["input_signature"]
        != inputs["input_signature"]
    ):

        return False

    validation = state.get(
        "pre_validation"
    )

    validated_config = state.get(
        "validated_config"
    )

    if not isinstance(
        validation,
        ValidationReport,
    ):

        return False

    if not validation.is_valid:

        return False

    if not isinstance(
        validated_config,
        MigrationConfig,
    ):

        return False

    try:

        current_config = build_migration_config(
            inputs=inputs,

            draft=state["draft"],
        )

    except ValueError:

        return False

    if current_config != validated_config:

        invalidate_configuration_validation(
            state
        )

        return False

    st.session_state[
        MIGRATION_CONFIG_KEY
    ] = current_config

    st.session_state[
        VALIDATION_OPTIONS_KEY
    ] = DEFAULT_VALIDATION_OPTIONS

    st.session_state[
        CONFIGURATION_CONFIRMED_KEY
    ] = True

    state["confirmed_config"] = current_config

    logger.info(
        "Matching configuration confirmed."
    )

    return True


# ==========================================================
# 22. RETRIEVE CONFIRMED CONFIGURATION
# ==========================================================

def get_confirmed_configuration(
    inputs: dict[str, Any],
) -> MigrationConfig:
    """
    Return the confirmed MigrationConfig for execution.

    Prevent the execution interface from using an
    outdated or unconfirmed configuration.
    """

    validate_confirmed_inputs(
        inputs
    )

    state = st.session_state.get(
        CONFIGURATION_STATE_KEY
    )

    if state is None:

        raise ValueError(
            "Matching configuration has not been created."
        )

    if (
        state["input_signature"]
        != inputs["input_signature"]
    ):

        raise ValueError(
            "Workbook inputs have changed. "
            "Reconfirm the matching configuration."
        )

    if not st.session_state.get(
        CONFIGURATION_CONFIRMED_KEY,
        False,
    ):

        raise ValueError(
            "Matching configuration has not been confirmed."
        )

    config = st.session_state.get(
        MIGRATION_CONFIG_KEY
    )

    validation = state.get(
        "pre_validation"
    )

    if not isinstance(
        config,
        MigrationConfig,
    ):

        raise ValueError(
            "Confirmed migration configuration is invalid."
        )

    if not isinstance(
        validation,
        ValidationReport,
    ):

        raise ValueError(
            "Configuration validation is unavailable."
        )

    if not validation.is_valid:

        raise ValueError(
            "Configuration validation contains errors."
        )

    current_config = build_migration_config(
        inputs=inputs,

        draft=state["draft"],
    )

    if (
        config != current_config

        or config != state.get(
            "validated_config"
        )

        or config != state.get(
            "confirmed_config"
        )
    ):

        raise ValueError(
            "Matching configuration has changed. "
            "Validate and confirm it again."
        )

    return config


# ==========================================================
# 23. CONFIGURATION CONTROLS
# ==========================================================

def render_configuration_controls(
    inputs: dict[str, Any],
    state: dict[str, Any],
) -> None:
    """Render validation and confirmation controls."""

    st.markdown(
        "### 5. Validate matching configuration"
    )

    errors = get_configuration_errors(
        state["draft"]
    )

    if errors:

        for error in errors:

            st.warning(error)

    reset_column, validate_column = (
        st.columns([1, 2])
    )

    with reset_column:

        st.button(
            "Reset configuration",

            key=get_widget_key(
                state,
                "reset",
            ),

            on_click=reset_configuration,

            args=(
                inputs["input_signature"],
            ),

            use_container_width=True,
        )

    with validate_column:

        validate_clicked = st.button(
            "Validate configuration",

            key=get_widget_key(
                state,
                "validate",
            ),

            type="primary",

            disabled=bool(errors),

            use_container_width=True,
        )

    if validate_clicked:

        with st.spinner(
            "Validating configuration and workbook data..."
        ):

            validate_current_configuration(
                inputs,
                state,
            )

    if state.get(
        "validation_error"
    ):

        st.error(
            state["validation_error"]
        )

    validation = state.get(
        "pre_validation"
    )

    if isinstance(
        validation,
        ValidationReport,
    ):

        render_pre_validation_results(
            validation
        )

    confirmed = False

    try:

        get_confirmed_configuration(
            inputs
        )

        confirmed = True

    except ValueError:

        confirmed = False

    can_confirm = (
        not errors
        and isinstance(
            validation,
            ValidationReport,
        )
        and validation.is_valid
        and state.get(
            "validated_config"
        ) is not None
        and not confirmed
    )

    st.divider()

    confirm_clicked = st.button(
        (
            "Configuration confirmed"
            if confirmed
            else "Confirm matching configuration"
        ),

        key=get_widget_key(
            state,
            "confirm",
        ),

        type="primary",

        disabled=not can_confirm,

        use_container_width=True,
    )

    if confirm_clicked:

        if confirm_configuration(
            inputs,
            state,
        ):

            st.rerun()

        else:

            st.error(
                "Configuration confirmation failed. "
                "Validate the configuration again."
            )

    if confirmed:

        st.success(
            "Matching configuration "
            "confirmed successfully."
        )

        st.info(
            "The configuration is ready for "
            "migration execution. No workbook "
            "data has been modified."
        )

    elif not can_confirm:

        st.caption(
            "Confirmation is enabled after a successful "
            "pre-migration validation."
        )


# ==========================================================
# 24. MAIN CONFIGURATION INTERFACE
# ==========================================================

def render_matching_configuration(
    inputs: dict[str, Any],
) -> None:
    """Render the complete matching configuration interface."""

    try:

        state = initialize_configuration_state(
            inputs
        )

    except ValueError as exc:

        st.error(
            str(exc)
        )

        return

    render_configuration_header()

    st.markdown(
        "### 1. Select matching columns"
    )

    st.caption(
        "Choose the appropriate comparison and "
        "retrieval columns from each workbook."
    )

    source_column, destination_column, mapping_column = (
        st.columns(3)
    )

    draft = {}

    with source_column:

        draft.update(
            render_source_configuration(
                source=inputs["source"],

                state=state,
            )
        )

    with destination_column:

        draft.update(
            render_destination_configuration(
                destination=inputs["destination"],

                state=state,
            )
        )

    with mapping_column:

        draft.update(
            render_mapping_configuration(
                mapping=inputs["mapping"],

                state=state,
            )
        )

    st.divider()

    draft["overwrite_existing"] = (
        render_matching_preferences(
            state
        )
    )

    update_configuration_draft(
        state,
        draft,
    )

    st.divider()

    render_configuration_previews(
        inputs,
        draft,
    )

    st.divider()

    render_configuration_summary(
        draft
    )

    st.divider()

    render_configuration_controls(
        inputs,
        state,
    )


# ==========================================================
# 25. STANDALONE SAMPLE INPUT LOADER
# ==========================================================

def load_sample_inputs() -> dict[str, Any]:
    """
    Load synthetic test workbooks for standalone testing.

    Production workbook inputs will come from the
    completed Excel upload interface.
    """

    sample_files = {
        "source": (
            "01_Source_Supplier_Master.xlsx",
            "Legacy Suppliers",
            1,
        ),
        "destination": (
            "02_Destination_GRN.xlsx",
            "Purchase Receipts",
            1,
        ),
        "mapping": (
            "03_Supplier_Name_Mapping_Corrected.xlsx",
            "Name Mapping",
            1,
        ),
    }

    inputs = {}

    signatures = []

    for role, settings in sample_files.items():

        filename, sheet_name, header_row = settings

        path = (
            Path(SAMPLE_DATA_DIR)
            / filename
        )

        if not path.is_file():

            raise FileNotFoundError(
                f"Sample workbook not found: {path}"
            )

        content = path.read_bytes()

        sheet = read_sheet(
            content=content,

            filename=filename,

            sheet_name=sheet_name,

            header_row=header_row,
        )

        inputs[role] = sheet

        inputs[
            f"{role}_content"
        ] = content

        signatures.append(
            (
                role,

                filename,

                hashlib.sha256(
                    content
                ).hexdigest(),

                sheet_name,

                header_row,
            )
        )

    inputs["input_signature"] = tuple(
        signatures
    )

    return inputs


# ==========================================================
# 26. STANDALONE TEST APPLICATION
# ==========================================================

def render_standalone_test() -> None:
    """Test the configuration interface independently."""

    st.set_page_config(
        page_title=(
            f"{APP_NAME} | Configuration Test"
        ),

        page_icon="⚙️",

        layout="wide",

        initial_sidebar_state="collapsed",
    )

    st.info(
        "Standalone development test. "
        "Using synthetic workbooks from "
        "the sample_data folder."
    )

    sample_state_key = (
        "configuration_test_sample_inputs"
    )

    if sample_state_key not in st.session_state:

        try:

            with st.spinner(
                "Loading sample workbooks..."
            ):

                st.session_state[
                    sample_state_key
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
                "Place the three sample Excel "
                "workbooks in the sample_data folder."
            )

            return

    inputs = st.session_state[
        sample_state_key
    ]

    render_matching_configuration(
        inputs
    )

    if st.session_state.get(
        CONFIGURATION_CONFIRMED_KEY,
        False,
    ):

        try:

            config = get_confirmed_configuration(
                inputs
            )

        except ValueError as exc:

            st.error(
                str(exc)
            )

        else:

            with st.expander(
                "Developer verification - MigrationConfig"
            ):

                st.code(
                    repr(config),

                    language="python",
                )

    st.caption(
        f"{APP_NAME} · Version {APP_VERSION}"
    )


# ==========================================================
# 27. STANDALONE ENTRY POINT
# ==========================================================

if __name__ == "__main__":

    render_standalone_test()