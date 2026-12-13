"""
ERP Matcher - Workflow Automation Controller.

Step 6.2.1 - Workflow Automation Controller.

Responsibilities:
- Automated Guided Mode and Manual Mode.
- Automatic workflow transition decisions.
- Automatic workbook confirmation authorization.
- Automatic configuration validation authorization.
- Automatic configuration confirmation authorization.
- Manual migration start protection.
- Automatic report generation authorization.
- Section navigation requests.
- Controlled validation warning acknowledgement.
- Output filename confirmation.
- Automatic verified Excel generation authorization.
- Duplicate automatic action prevention.
- Explicit retry protection.
- Upstream automation state invalidation.

Privacy:
- Session-only automation state.
- No database.
- No permanent history.
- No file writes.
- No workbook content storage.
- No external network requests.
"""

from __future__ import annotations

import hashlib
import json

from dataclasses import dataclass
from typing import Any, Callable, MutableMapping


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

AUTOMATION_VERSION = "1.0.0"

AUTOMATION_STATE_VERSION = 1

AUTOMATION_STATE_KEY = (
    "excel_matching_automation_state"
)

AUTOMATION_WIDGET_PREFIX = (
    "excel_matching_automation_widget_"
)


# ==========================================================
# 2. PROCESSING MODES
# ==========================================================

MODE_AUTOMATED = "Automated Guided Mode"

MODE_MANUAL = "Manual Mode"

DEFAULT_AUTOMATION_MODE = MODE_AUTOMATED

AUTOMATION_MODES = (
    MODE_AUTOMATED,
    MODE_MANUAL,
)


# ==========================================================
# 3. WORKFLOW STAGES
# ==========================================================

STAGE_UPLOAD = "upload"

STAGE_CONFIGURATION = "configuration"

STAGE_MIGRATION = "migration"

STAGE_REVIEW = "review"

STAGE_EXPORT = "export"

STAGE_COMPLETED = "completed"

WORKFLOW_STAGES = (
    STAGE_UPLOAD,
    STAGE_CONFIGURATION,
    STAGE_MIGRATION,
    STAGE_REVIEW,
    STAGE_EXPORT,
    STAGE_COMPLETED,
)


# ==========================================================
# 4. AUTOMATION ACTIONS
# ==========================================================

ACTION_CONFIRM_WORKBOOKS = (
    "confirm_workbooks"
)

ACTION_VALIDATE_CONFIGURATION = (
    "validate_configuration"
)

ACTION_CONFIRM_CONFIGURATION = (
    "confirm_configuration"
)

ACTION_START_MIGRATION = (
    "start_migration"
)

ACTION_GENERATE_REPORT = (
    "generate_report"
)

ACTION_ACKNOWLEDGE_WARNINGS = (
    "acknowledge_warnings"
)

ACTION_GENERATE_EXPORT = (
    "generate_export"
)

AUTOMATION_ACTIONS = (
    ACTION_CONFIRM_WORKBOOKS,
    ACTION_VALIDATE_CONFIGURATION,
    ACTION_CONFIRM_CONFIGURATION,
    ACTION_GENERATE_REPORT,
    ACTION_ACKNOWLEDGE_WARNINGS,
    ACTION_GENERATE_EXPORT,
)

MANUAL_ONLY_ACTIONS = (
    ACTION_START_MIGRATION,
)

# Report generation is already automatic in the
# existing application, including Manual Mode.

ALWAYS_AUTOMATIC_ACTIONS = (
    ACTION_GENERATE_REPORT,
)

ACTION_STAGES = {
    ACTION_CONFIRM_WORKBOOKS:
        STAGE_UPLOAD,

    ACTION_VALIDATE_CONFIGURATION:
        STAGE_CONFIGURATION,

    ACTION_CONFIRM_CONFIGURATION:
        STAGE_CONFIGURATION,

    ACTION_GENERATE_REPORT:
        STAGE_REVIEW,

    ACTION_ACKNOWLEDGE_WARNINGS:
        STAGE_EXPORT,

    ACTION_GENERATE_EXPORT:
        STAGE_EXPORT,
}


# ==========================================================
# 5. ACTION STATUS VALUES
# ==========================================================

ACTION_STATUS_IDLE = "Idle"

ACTION_STATUS_RUNNING = "Running"

ACTION_STATUS_COMPLETED = "Completed"

ACTION_STATUS_FAILED = "Failed"

ACTION_STATUSES = (
    ACTION_STATUS_IDLE,
    ACTION_STATUS_RUNNING,
    ACTION_STATUS_COMPLETED,
    ACTION_STATUS_FAILED,
)


# ==========================================================
# 6. SECTION NAVIGATION TARGETS
# ==========================================================

SECTION_UPLOAD = "workbook-upload"

SECTION_CONFIGURATION = "matching-configuration"

SECTION_MIGRATION = "migration-execution"

SECTION_REVIEW = "matching-results"

SECTION_EXPORT = "excel-export"

SECTION_DOWNLOADS = "excel-downloads"

NAVIGATION_SECTIONS = (
    SECTION_UPLOAD,
    SECTION_CONFIGURATION,
    SECTION_MIGRATION,
    SECTION_REVIEW,
    SECTION_EXPORT,
    SECTION_DOWNLOADS,
)

SECTION_BY_STAGE = {
    STAGE_UPLOAD:
        SECTION_UPLOAD,

    STAGE_CONFIGURATION:
        SECTION_CONFIGURATION,

    STAGE_MIGRATION:
        SECTION_MIGRATION,

    STAGE_REVIEW:
        SECTION_REVIEW,

    STAGE_EXPORT:
        SECTION_EXPORT,

    STAGE_COMPLETED:
        SECTION_DOWNLOADS,
}


# ==========================================================
# 7. WARNING ACKNOWLEDGEMENT POLICIES
# ==========================================================

WARNING_POLICY_MANUAL = "Manual review"

WARNING_POLICY_ALLOWED_CODES = (
    "Automatically acknowledge permitted warnings"
)

DEFAULT_WARNING_POLICY = (
    WARNING_POLICY_ALLOWED_CODES
)

WARNING_POLICIES = (
    WARNING_POLICY_MANUAL,
    WARNING_POLICY_ALLOWED_CODES,
)

# Fail closed until exact validator issue codes have
# been reviewed during Step 6.2.4.
#
# Do not infer approval from warning descriptions or
# automatically acknowledge unknown warning codes.
#
# Genuine informational findings do not require
# warning acknowledgement.

DEFAULT_AUTO_ACKNOWLEDGE_WARNING_CODES = frozenset()


# ==========================================================
# 8. CUSTOM EXCEPTIONS
# ==========================================================

class WorkflowAutomationError(ValueError):
    """General workflow automation error."""


class AutomationStateError(WorkflowAutomationError):
    """Automation session state is invalid."""


class AutomationContextError(WorkflowAutomationError):
    """Automation context is missing or outdated."""


class AutomationActionError(WorkflowAutomationError):
    """The requested automatic action is invalid."""


class AutomationValidationError(WorkflowAutomationError):
    """Automation prerequisites are not satisfied."""


# ==========================================================
# 9. WORKFLOW SNAPSHOT MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkflowSnapshot:
    """
    Read-only summary of the current migration workflow.

    This model contains readiness indicators only.
    It does not contain workbook bytes, matching values,
    DataFrames or generated Excel content.

    The existing application modules remain responsible
    for calculating and verifying these indicators.
    """

    workbooks_ready: bool = False

    workbooks_confirmed: bool = False

    configuration_complete: bool = False

    configuration_validated: bool = False

    configuration_valid: bool = False

    configuration_confirmed: bool = False

    migration_running: bool = False

    migration_available: bool = False

    report_available: bool = False

    report_consistent: bool = False

    validation_eligible: bool = False

    validation_errors: int = 0

    validation_warnings: int = 0

    warning_codes: tuple[str, ...] = ()

    warnings_acknowledged: bool = False

    output_filenames_valid: bool = False

    output_filenames_confirmed: bool = False

    export_running: bool = False

    export_available: bool = False


# ==========================================================
# 10. AUTOMATION DECISION MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class AutomationDecision:
    """Describe the next permitted automatic action."""

    stage: str

    action: str | None = None

    navigation_target: str | None = None

    requires_user_action: bool = False

    blocked: bool = False

    reason: str = ""

    def summary(self) -> dict[str, Any]:

        return {
            "stage":
                self.stage,

            "action":
                self.action,

            "navigation_target":
                self.navigation_target,

            "requires_user_action":
                self.requires_user_action,

            "blocked":
                self.blocked,

            "reason":
                self.reason,
        }


# ==========================================================
# 11. WARNING DECISION MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class WarningDecision:
    """Describe whether validation permits continuation."""

    can_continue: bool

    can_auto_acknowledge: bool

    requires_manual_review: bool

    blocked: bool

    reason: str

    def summary(self) -> dict[str, Any]:

        return {
            "can_continue":
                self.can_continue,

            "can_auto_acknowledge":
                self.can_auto_acknowledge,

            "requires_manual_review":
                self.requires_manual_review,

            "blocked":
                self.blocked,

            "reason":
                self.reason,
        }


# ==========================================================
# 12. CONTEXT TOKEN VALIDATION
# ==========================================================

def validate_context_token(
    context_token: str,
) -> str:
    """
    Validate an opaque SHA-256 context identifier.

    Context tokens are used to distinguish different
    workbook selections, configurations, migrations,
    reports and export options.
    """

    if not isinstance(context_token, str):

        raise AutomationContextError(
            "Automation context must be a string."
        )

    if len(context_token) != 64:

        raise AutomationContextError(
            "Automation context token is invalid."
        )

    if any(
        character not in "0123456789abcdef"
        for character in context_token
    ):

        raise AutomationContextError(
            "Automation context token must be "
            "a SHA-256 hexadecimal identifier."
        )

    return context_token


# ==========================================================
# 13. CONTEXT TOKEN GENERATION
# ==========================================================

def build_context_token(
    *parts: Any,
) -> str:
    """
    Build a deterministic context token.

    Supply JSON-compatible metadata such as:
    - Existing workbook fingerprints.
    - Worksheet and header selections.
    - Selected matching column names.
    - Execution IDs.
    - Export filenames.
    - Validation warning codes.
    - Existing object identity integers.

    Do not pass workbook bytes, DataFrames or
    individual company record values.

    Only the resulting hash needs to be retained
    in the automation session state.
    """

    if not parts:

        raise AutomationContextError(
            "At least one context component is required."
        )

    try:

        serialized = json.dumps(
            parts,
            sort_keys=True,
            ensure_ascii=False,
            separators=(",", ":"),
            allow_nan=False,
        )

    except (TypeError, ValueError) as exc:

        raise AutomationContextError(
            "Automation context must contain "
            "JSON-compatible metadata only."
        ) from exc

    return hashlib.sha256(
        serialized.encode("utf-8")
    ).hexdigest()


# ==========================================================
# 14. MODE VALIDATION
# ==========================================================

def validate_automation_mode(
    mode: str,
) -> str:
    """Validate the selected processing mode."""

    if mode not in AUTOMATION_MODES:

        raise AutomationValidationError(
            "Unsupported automation mode."
        )

    return mode


def validate_warning_policy(
    policy: str,
) -> str:
    """Validate the warning acknowledgement policy."""

    if policy not in WARNING_POLICIES:

        raise AutomationValidationError(
            "Unsupported warning acknowledgement policy."
        )

    return policy


# ==========================================================
# 15. WORKFLOW STAGE VALIDATION
# ==========================================================

def validate_workflow_stage(
    stage: str,
) -> str:
    """Validate an automation workflow stage."""

    if stage not in WORKFLOW_STAGES:

        raise AutomationValidationError(
            "Invalid workflow stage."
        )

    return stage


def validate_automation_action(
    action: str,
) -> str:
    """Validate a supported automatic action."""

    if action in MANUAL_ONLY_ACTIONS:

        raise AutomationActionError(
            "Migration must be started explicitly "
            "by the user."
        )

    if action not in AUTOMATION_ACTIONS:

        raise AutomationActionError(
            "Unsupported automatic workflow action."
        )

    return action


# ==========================================================
# 16. WORKFLOW SNAPSHOT VALIDATION
# ==========================================================

def validate_workflow_snapshot(
    snapshot: WorkflowSnapshot,
) -> None:
    """Validate snapshot field types."""

    if not isinstance(snapshot, WorkflowSnapshot):

        raise AutomationValidationError(
            "A valid WorkflowSnapshot is required."
        )

    boolean_fields = (
        "workbooks_ready",
        "workbooks_confirmed",
        "configuration_complete",
        "configuration_validated",
        "configuration_valid",
        "configuration_confirmed",
        "migration_running",
        "migration_available",
        "report_available",
        "report_consistent",
        "validation_eligible",
        "warnings_acknowledged",
        "output_filenames_valid",
        "output_filenames_confirmed",
        "export_running",
        "export_available",
    )

    for field_name in boolean_fields:

        if type(
            getattr(snapshot, field_name)
        ) is not bool:

            raise AutomationValidationError(
                f"{field_name} must be Boolean."
            )

    for field_name in (
        "validation_errors",
        "validation_warnings",
    ):

        value = getattr(
            snapshot,
            field_name,
        )

        if type(value) is not int or value < 0:

            raise AutomationValidationError(
                f"{field_name} must be "
                "a non-negative integer."
            )

    if not isinstance(
        snapshot.warning_codes,
        tuple,
    ):

        raise AutomationValidationError(
            "Warning codes must be a tuple."
        )

    for code in snapshot.warning_codes:

        if not isinstance(code, str) or not code.strip():

            raise AutomationValidationError(
                "Validation warning code is invalid."
            )

    if (
        snapshot.validation_errors > 0
        and snapshot.validation_eligible
    ):

        raise AutomationValidationError(
            "Blocking errors conflict with "
            "export eligibility."
        )

    if (
        snapshot.migration_running
        and snapshot.migration_available
    ):

        raise AutomationValidationError(
            "Migration cannot be running and "
            "completed at the same time."
        )

    if (
        snapshot.export_running
        and snapshot.export_available
    ):

        raise AutomationValidationError(
            "Export cannot be running and "
            "completed at the same time."
        )

    if (
        snapshot.configuration_valid
        and not snapshot.configuration_validated
    ):

        raise AutomationValidationError(
            "Configuration validity requires "
            "completed validation."
        )


# ==========================================================
# 17. AUTOMATION STATE CREATION
# ==========================================================

def create_automation_state(
    mode: str = DEFAULT_AUTOMATION_MODE,
) -> dict[str, Any]:
    """Create a clean session-only automation state."""

    validate_automation_mode(mode)

    return {
        "version":
            AUTOMATION_STATE_VERSION,

        "mode":
            mode,

        "warning_policy":
            DEFAULT_WARNING_POLICY,

        "stage":
            STAGE_UPLOAD,

        "actions":
            {},

        "pending_navigation":
            None,

        "navigation_contexts":
            {},

        "navigation_sequence":
            0,

        "confirmed_output_context":
            None,

        "output_confirmation_sequence":
            0,
    }


# ==========================================================
# 18. INITIALIZE AUTOMATION STATE
# ==========================================================

def initialize_automation_state(
    session_state: MutableMapping[str, Any],
) -> dict[str, Any]:
    """Initialize automation state in the current session."""

    state = session_state.get(
        AUTOMATION_STATE_KEY
    )

    valid_state = (
        isinstance(state, dict)

        and state.get("version")
        == AUTOMATION_STATE_VERSION

        and state.get("mode") in AUTOMATION_MODES

        and state.get("warning_policy")
        in WARNING_POLICIES

        and state.get("stage") in WORKFLOW_STAGES

        and isinstance(
            state.get("actions"),
            dict,
        )

        and isinstance(
            state.get("navigation_contexts"),
            dict,
        )

        and type(
            state.get("navigation_sequence")
        ) is int

        and type(
            state.get("output_confirmation_sequence")
        ) is int

        and "pending_navigation" in state

        and "confirmed_output_context" in state
    )

    if not valid_state:

        state = create_automation_state()

        session_state[
            AUTOMATION_STATE_KEY
        ] = state

    return state


# ==========================================================
# 19. GET AUTOMATION MODE
# ==========================================================

def get_automation_mode(
    session_state: MutableMapping[str, Any],
) -> str:
    """Return the current processing mode."""

    state = initialize_automation_state(
        session_state
    )

    return state["mode"]


def is_automation_enabled(
    session_state: MutableMapping[str, Any],
) -> bool:
    """Check whether Automated Guided Mode is enabled."""

    return (
        get_automation_mode(session_state)
        == MODE_AUTOMATED
    )


# ==========================================================
# 20. SET AUTOMATION MODE
# ==========================================================

def set_automation_mode(
    session_state: MutableMapping[str, Any],
    mode: str,
) -> bool:
    """
    Change the selected automation mode.

    Changing mode does not clear workbook inputs,
    matching results, reports or verified exports.

    Returns True if the mode changed.
    """

    validate_automation_mode(mode)

    state = initialize_automation_state(
        session_state
    )

    if state["mode"] == mode:

        return False

    if any(
        isinstance(record, dict)
        and record.get("status") == ACTION_STATUS_RUNNING
        for record in state["actions"].values()
    ):

        raise AutomationActionError(
            "Processing mode cannot change while "
            "an automatic action is running."
        )

    state["mode"] = mode

    state["pending_navigation"] = None

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return True


# ==========================================================
# 21. WARNING POLICY MANAGEMENT
# ==========================================================

def get_warning_policy(
    session_state: MutableMapping[str, Any],
) -> str:
    """Return the current warning acknowledgement policy."""

    state = initialize_automation_state(
        session_state
    )

    return state["warning_policy"]


def set_warning_policy(
    session_state: MutableMapping[str, Any],
    policy: str,
) -> bool:
    """Set the warning acknowledgement policy."""

    validate_warning_policy(policy)

    state = initialize_automation_state(
        session_state
    )

    if state["warning_policy"] == policy:

        return False

    state["warning_policy"] = policy

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    invalidate_automation_from_stage(
        session_state,
        STAGE_EXPORT,
    )

    return True


# ==========================================================
# 22. WARNING ACKNOWLEDGEMENT DECISION
# ==========================================================

def evaluate_warning_acknowledgement(
    snapshot: WorkflowSnapshot,
    mode: str = DEFAULT_AUTOMATION_MODE,
    policy: str = DEFAULT_WARNING_POLICY,
    allowed_warning_codes: frozenset[str] = (
        DEFAULT_AUTO_ACKNOWLEDGE_WARNING_CODES
    ),
) -> WarningDecision:
    """
    Determine whether validation permits continuation.

    Unknown warnings always require manual review.

    Automatic acknowledgement is permitted only when:
    - No blocking errors exist.
    - Final validation permits further export checks.
    - Automated mode is enabled.
    - The policy permits automatic acknowledgement.
    - Every warning entry has an approved exact code.

    This function never changes validator results.
    """

    validate_workflow_snapshot(snapshot)

    validate_automation_mode(mode)

    validate_warning_policy(policy)

    if not isinstance(
        allowed_warning_codes,
        frozenset,
    ):

        raise AutomationValidationError(
            "Allowed warning codes must be a frozenset."
        )

    for code in allowed_warning_codes:

        if not isinstance(code, str) or not code.strip():

            raise AutomationValidationError(
                "Allowed warning code is invalid."
            )

    if (
        snapshot.validation_errors > 0
        or not snapshot.validation_eligible
    ):

        return WarningDecision(
            can_continue=False,
            can_auto_acknowledge=False,
            requires_manual_review=False,
            blocked=True,
            reason=(
                "Blocking validation findings "
                "prevent export."
            ),
        )

    if snapshot.validation_warnings == 0:

        return WarningDecision(
            can_continue=True,
            can_auto_acknowledge=False,
            requires_manual_review=False,
            blocked=False,
            reason=(
                "No validation warning "
                "acknowledgement is required."
            ),
        )

    if snapshot.warnings_acknowledged:

        return WarningDecision(
            can_continue=True,
            can_auto_acknowledge=False,
            requires_manual_review=False,
            blocked=False,
            reason=(
                "Applicable validation warnings "
                "have already been acknowledged."
            ),
        )

    if (
        mode == MODE_MANUAL
        or policy == WARNING_POLICY_MANUAL
    ):

        return WarningDecision(
            can_continue=False,
            can_auto_acknowledge=False,
            requires_manual_review=True,
            blocked=False,
            reason=(
                "Manual validation warning "
                "acknowledgement is required."
            ),
        )

    # A warning count without complete warning-code
    # information cannot be approved automatically.

    if (
        len(snapshot.warning_codes)
        != snapshot.validation_warnings
    ):

        return WarningDecision(
            can_continue=False,
            can_auto_acknowledge=False,
            requires_manual_review=True,
            blocked=False,
            reason=(
                "Complete warning classification "
                "is unavailable."
            ),
        )

    all_warnings_allowed = (
        bool(snapshot.warning_codes)

        and all(
            code in allowed_warning_codes
            for code in snapshot.warning_codes
        )
    )

    if all_warnings_allowed:

        return WarningDecision(
            can_continue=False,
            can_auto_acknowledge=True,
            requires_manual_review=False,
            blocked=False,
            reason=(
                "All current warning codes are "
                "permitted by the automation policy."
            ),
        )

    return WarningDecision(
        can_continue=False,
        can_auto_acknowledge=False,
        requires_manual_review=True,
        blocked=False,
        reason=(
            "One or more validation warnings "
            "require explicit user review."
        ),
    )


# ==========================================================
# 23. DETERMINE CURRENT WORKFLOW STAGE
# ==========================================================

def determine_workflow_stage(
    snapshot: WorkflowSnapshot,
) -> str:
    """Determine the stage from verified readiness values."""

    validate_workflow_snapshot(snapshot)

    if (
        not snapshot.workbooks_ready
        or not snapshot.workbooks_confirmed
    ):

        return STAGE_UPLOAD

    if (
        not snapshot.configuration_complete
        or not snapshot.configuration_validated
        or not snapshot.configuration_valid
        or not snapshot.configuration_confirmed
    ):

        return STAGE_CONFIGURATION

    if not snapshot.migration_available:

        return STAGE_MIGRATION

    if (
        not snapshot.report_available
        or not snapshot.report_consistent
        or not snapshot.validation_eligible
        or snapshot.validation_errors > 0
    ):

        return STAGE_REVIEW

    warnings_satisfied = (
        snapshot.validation_warnings == 0

        or snapshot.warnings_acknowledged
    )

    if (
        snapshot.export_available
        and snapshot.output_filenames_valid
        and snapshot.output_filenames_confirmed
        and warnings_satisfied
    ):

        return STAGE_COMPLETED

    return STAGE_EXPORT


# ==========================================================
# 24. BUILD NEXT AUTOMATION DECISION
# ==========================================================

def determine_next_action(
    snapshot: WorkflowSnapshot,
    mode: str = DEFAULT_AUTOMATION_MODE,
    warning_policy: str = DEFAULT_WARNING_POLICY,
    allowed_warning_codes: frozenset[str] = (
        DEFAULT_AUTO_ACKNOWLEDGE_WARNING_CODES
    ),
) -> AutomationDecision:
    """
    Determine the next permitted workflow action.

    This is a decision-only function.
    It does not call migration or exporter functions.
    """

    validate_workflow_snapshot(snapshot)

    validate_automation_mode(mode)

    validate_warning_policy(warning_policy)

    automated = mode == MODE_AUTOMATED

    stage = determine_workflow_stage(
        snapshot
    )

    navigation_target = (
        SECTION_BY_STAGE[stage]
        if automated
        else None
    )

    # ------------------------------------------------------
    # STAGE 1 - WORKBOOK UPLOAD
    # ------------------------------------------------------

    if not snapshot.workbooks_ready:

        return AutomationDecision(
            stage=STAGE_UPLOAD,
            requires_user_action=True,
            reason=(
                "Upload all three workbooks and "
                "complete valid worksheet selections."
            ),
        )

    if not snapshot.workbooks_confirmed:

        return AutomationDecision(
            stage=STAGE_UPLOAD,
            action=(
                ACTION_CONFIRM_WORKBOOKS
                if automated
                else None
            ),
            requires_user_action=not automated,
            reason=(
                "All required workbooks are ready "
                "for confirmation."
            ),
        )

    # ------------------------------------------------------
    # STAGE 2 - MATCHING CONFIGURATION
    # ------------------------------------------------------

    if not snapshot.configuration_complete:

        return AutomationDecision(
            stage=STAGE_CONFIGURATION,
            navigation_target=navigation_target,
            requires_user_action=True,
            reason=(
                "Select all required matching columns."
            ),
        )

    if not snapshot.configuration_validated:

        return AutomationDecision(
            stage=STAGE_CONFIGURATION,
            action=(
                ACTION_VALIDATE_CONFIGURATION
                if automated
                else None
            ),
            navigation_target=navigation_target,
            requires_user_action=not automated,
            reason=(
                "Matching configuration is ready "
                "for validation."
            ),
        )

    if not snapshot.configuration_valid:

        return AutomationDecision(
            stage=STAGE_CONFIGURATION,
            navigation_target=navigation_target,
            requires_user_action=True,
            blocked=True,
            reason=(
                "Correct the matching configuration "
                "validation findings."
            ),
        )

    if not snapshot.configuration_confirmed:

        return AutomationDecision(
            stage=STAGE_CONFIGURATION,
            action=(
                ACTION_CONFIRM_CONFIGURATION
                if automated
                else None
            ),
            navigation_target=navigation_target,
            requires_user_action=not automated,
            reason=(
                "Validated matching configuration "
                "is ready for confirmation."
            ),
        )

    # ------------------------------------------------------
    # STAGE 3 - MIGRATION EXECUTION
    # ------------------------------------------------------

    if snapshot.migration_running:

        return AutomationDecision(
            stage=STAGE_MIGRATION,
            reason=(
                "Migration execution is in progress."
            ),
        )

    if not snapshot.migration_available:

        return AutomationDecision(
            stage=STAGE_MIGRATION,
            navigation_target=navigation_target,
            requires_user_action=True,
            reason=(
                "Click Start Migration to begin "
                "processing destination records."
            ),
        )

    # ------------------------------------------------------
    # STAGE 4 - MATCHING REPORT
    # ------------------------------------------------------

    if not snapshot.report_available:

        return AutomationDecision(
            stage=STAGE_REVIEW,
            action=ACTION_GENERATE_REPORT,
            reason=(
                "Generate the detailed matching report "
                "for the completed migration."
            ),
        )

    if not snapshot.report_consistent:

        return AutomationDecision(
            stage=STAGE_REVIEW,
            navigation_target=navigation_target,
            blocked=True,
            requires_user_action=True,
            reason=(
                "Matching report consistency "
                "checks must be resolved."
            ),
        )

    if (
        not snapshot.validation_eligible
        or snapshot.validation_errors > 0
    ):

        return AutomationDecision(
            stage=STAGE_REVIEW,
            navigation_target=navigation_target,
            blocked=True,
            requires_user_action=True,
            reason=(
                "Blocking validation errors "
                "prevent Excel export."
            ),
        )

    # ------------------------------------------------------
    # STAGE 5 - EXCEL EXPORT
    # ------------------------------------------------------

    if snapshot.export_running:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            reason=(
                "Verified Excel generation is in progress."
            ),
        )

    warning_decision = (
        evaluate_warning_acknowledgement(
            snapshot=snapshot,
            mode=mode,
            policy=warning_policy,
            allowed_warning_codes=allowed_warning_codes,
        )
    )

    if warning_decision.blocked:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            navigation_target=navigation_target,
            requires_user_action=True,
            blocked=True,
            reason=warning_decision.reason,
        )

    if warning_decision.can_auto_acknowledge:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            action=ACTION_ACKNOWLEDGE_WARNINGS,
            navigation_target=navigation_target,
            reason=warning_decision.reason,
        )

    if warning_decision.requires_manual_review:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            navigation_target=navigation_target,
            requires_user_action=True,
            reason=warning_decision.reason,
        )

    if not snapshot.output_filenames_valid:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            navigation_target=navigation_target,
            requires_user_action=True,
            reason=(
                "Enter valid output filenames."
            ),
        )

    if not snapshot.output_filenames_confirmed:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            navigation_target=navigation_target,
            requires_user_action=True,
            reason=(
                "Confirm the destination and "
                "audit report filenames."
            ),
        )

    if snapshot.export_available:

        return AutomationDecision(
            stage=STAGE_COMPLETED,
            navigation_target=(
                SECTION_DOWNLOADS
                if automated
                else None
            ),
            reason=(
                "Both verified Excel files "
                "are available for download."
            ),
        )

    if not warning_decision.can_continue:

        return AutomationDecision(
            stage=STAGE_EXPORT,
            requires_user_action=True,
            reason=(
                "Export authorization is incomplete."
            ),
        )

    return AutomationDecision(
        stage=STAGE_EXPORT,
        action=(
            ACTION_GENERATE_EXPORT
            if automated
            else None
        ),
        navigation_target=navigation_target,
        requires_user_action=not automated,
        reason=(
            "Confirmed export options are ready "
            "for verified Excel generation."
        ),
    )


# ==========================================================
# 25. GET AUTOMATIC ACTION RECORD
# ==========================================================

def get_action_record(
    session_state: MutableMapping[str, Any],
    action: str,
) -> dict[str, Any] | None:
    """Return the current record for one automatic action."""

    validate_automation_action(action)

    state = initialize_automation_state(
        session_state
    )

    record = state["actions"].get(
        action
    )

    if not isinstance(record, dict):

        return None

    return dict(record)


# ==========================================================
# 26. GET ACTION STATUS
# ==========================================================

def get_action_status(
    session_state: MutableMapping[str, Any],
    action: str,
    context_token: str | None = None,
) -> str:
    """Return the action status for the requested context."""

    if context_token is not None:

        validate_context_token(
            context_token
        )

    record = get_action_record(
        session_state,
        action,
    )

    if record is None:

        return ACTION_STATUS_IDLE

    if (
        context_token is not None
        and record.get("context") != context_token
    ):

        return ACTION_STATUS_IDLE

    status = record.get(
        "status",
        ACTION_STATUS_IDLE,
    )

    if status not in ACTION_STATUSES:

        return ACTION_STATUS_IDLE

    return status


# ==========================================================
# 27. DUPLICATE ACTION PROTECTION
# ==========================================================

def can_run_automatic_action(
    session_state: MutableMapping[str, Any],
    action: str,
    context_token: str,
) -> bool:
    """
    Check whether an automatic action can be attempted.

    The same completed or failed action cannot run
    repeatedly during Streamlit reruns.

    Failed actions require an explicit retry or
    a genuinely changed context.

    This is a duplicate-execution guard, not a
    replacement for backend prerequisite validation.
    """

    validate_automation_action(action)

    validate_context_token(context_token)

    state = initialize_automation_state(
        session_state
    )

    if (
        state["mode"] == MODE_MANUAL
        and action not in ALWAYS_AUTOMATIC_ACTIONS
    ):

        return False

    # Do not begin another action while any existing
    # automatic action is still running.

    for record in state["actions"].values():

        if (
            isinstance(record, dict)
            and record.get("status")
            == ACTION_STATUS_RUNNING
        ):

            return False

    status = get_action_status(
        session_state=session_state,
        action=action,
        context_token=context_token,
    )

    return status == ACTION_STATUS_IDLE


# ==========================================================
# 28. CLAIM AUTOMATIC ACTION
# ==========================================================

def claim_automatic_action(
    session_state: MutableMapping[str, Any],
    action: str,
    context_token: str,
) -> bool:
    """Mark a permitted automatic action as running."""

    if not can_run_automatic_action(
        session_state,
        action,
        context_token,
    ):

        return False

    state = initialize_automation_state(
        session_state
    )

    state["actions"][action] = {
        "context":
            context_token,

        "status":
            ACTION_STATUS_RUNNING,

        "error_code":
            None,
    }

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return True


# ==========================================================
# 29. FINISH AUTOMATIC ACTION
# ==========================================================

def finish_automatic_action(
    session_state: MutableMapping[str, Any],
    action: str,
    context_token: str,
    success: bool,
) -> None:
    """
    Record a completed or failed automatic action.

    Raw exception messages are intentionally excluded
    from automation state.
    """

    validate_automation_action(action)

    validate_context_token(context_token)

    if type(success) is not bool:

        raise AutomationValidationError(
            "Action success must be Boolean."
        )

    state = initialize_automation_state(
        session_state
    )

    record = state["actions"].get(
        action
    )

    if (
        not isinstance(record, dict)

        or record.get("context") != context_token

        or record.get("status")
        != ACTION_STATUS_RUNNING
    ):

        raise AutomationStateError(
            "The automatic action is not running "
            "for the supplied context."
        )

    record["status"] = (
        ACTION_STATUS_COMPLETED
        if success
        else ACTION_STATUS_FAILED
    )

    record["error_code"] = (
        None
        if success
        else "AUTOMATIC_ACTION_FAILED"
    )

    session_state[
        AUTOMATION_STATE_KEY
    ] = state


# ==========================================================
# 30. SAFE AUTOMATIC ACTION EXECUTION
# ==========================================================

def execute_automatic_action(
    session_state: MutableMapping[str, Any],
    action: str,
    context_token: str,
    operation: Callable[[], bool],
    snapshot_provider: Callable[[], WorkflowSnapshot],
    allowed_warning_codes: frozenset[str] = (
        DEFAULT_AUTO_ACKNOWLEDGE_WARNING_CODES
    ),
) -> bool:
    """
    Execute one permitted automatic operation.

    Requirements:
    - operation returns True only after success.
    - snapshot_provider retrieves current verified state.
    - Backend validation and context checks remain active.
    - A completed or failed context cannot rerun automatically.

    Returns False if the action is not currently permitted.

    This function does not call st.rerun().
    UI integration must rerun only after this function
    returns and action state has been finalized.
    """

    validate_automation_action(action)

    validate_context_token(context_token)

    if not callable(operation):

        raise AutomationActionError(
            "Automatic operation must be callable."
        )

    if not callable(snapshot_provider):

        raise AutomationActionError(
            "A current workflow snapshot provider "
            "is required."
        )

    snapshot = snapshot_provider()

    decision = determine_next_action(
        snapshot=snapshot,
        mode=get_automation_mode(session_state),
        warning_policy=get_warning_policy(session_state),
        allowed_warning_codes=allowed_warning_codes,
    )

    if decision.action != action:

        return False

    if action == ACTION_GENERATE_EXPORT:

        if not output_filenames_are_confirmed(
            session_state,
            context_token,
        ):

            return False

    if not claim_automatic_action(
        session_state,
        action,
        context_token,
    ):

        return False

    try:

        success = operation()

        if type(success) is not bool:

            raise AutomationActionError(
                "An automatic operation must return "
                "a Boolean success result."
            )

    except BaseException:

        # Record failure only if the same action remains
        # active. An upstream reset may have removed it.

        record = get_action_record(
            session_state,
            action,
        )

        if (
            record is not None

            and record.get("context") == context_token

            and record.get("status")
            == ACTION_STATUS_RUNNING
        ):

            finish_automatic_action(
                session_state,
                action,
                context_token,
                success=False,
            )

        raise

    finish_automatic_action(
        session_state,
        action,
        context_token,
        success=success,
    )

    return success


# ==========================================================
# 31. EXPLICIT ACTION RETRY
# ==========================================================

def retry_automatic_action(
    session_state: MutableMapping[str, Any],
    action: str,
    context_token: str,
) -> bool:
    """
    Permit retry of a failed automatic action.

    Call only after an explicit user retry request.

    Completed and currently running actions cannot
    be retried through this function.
    """

    validate_automation_action(action)

    validate_context_token(context_token)

    state = initialize_automation_state(
        session_state
    )

    record = state["actions"].get(
        action
    )

    if (
        not isinstance(record, dict)

        or record.get("context") != context_token

        or record.get("status")
        != ACTION_STATUS_FAILED
    ):

        return False

    del state["actions"][action]

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return True


# ==========================================================
# 32. INTERRUPTED ACTION RECOVERY
# ==========================================================

def recover_interrupted_actions(
    session_state: MutableMapping[str, Any],
) -> int:
    """
    Recover actions interrupted during a previous rerun.

    Call at the beginning of a new synchronous
    application run, before starting automatic actions.

    Interrupted actions become failed rather than
    being automatically executed again.
    """

    state = initialize_automation_state(
        session_state
    )

    recovered = 0

    for record in state["actions"].values():

        if (
            isinstance(record, dict)
            and record.get("status")
            == ACTION_STATUS_RUNNING
        ):

            record["status"] = (
                ACTION_STATUS_FAILED
            )

            record["error_code"] = (
                "AUTOMATIC_ACTION_INTERRUPTED"
            )

            recovered += 1

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return recovered


# ==========================================================
# 33. OUTPUT FILENAME CONFIRMATION
# ==========================================================

def confirm_output_filenames(
    session_state: MutableMapping[str, Any],
    export_context_token: str,
    filenames_valid: bool,
) -> bool:
    """
    Confirm output filenames for the current export context.

    The token must be built from the current verified
    execution, report identity, filenames, validation
    options and warning authorization.

    Call after explicit filename submission.
    Do not call merely because default names are visible.
    """

    validate_context_token(
        export_context_token
    )

    if type(filenames_valid) is not bool:

        raise AutomationValidationError(
            "Filename validity must be Boolean."
        )

    if not filenames_valid:

        clear_output_confirmation(
            session_state
        )

        return False

    state = initialize_automation_state(
        session_state
    )

    if (
        state["confirmed_output_context"]
        == export_context_token
    ):

        return True

    state["confirmed_output_context"] = (
        export_context_token
    )

    state["output_confirmation_sequence"] += 1

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return True


# ==========================================================
# 34. CHECK OUTPUT FILENAME CONFIRMATION
# ==========================================================

def output_filenames_are_confirmed(
    session_state: MutableMapping[str, Any],
    export_context_token: str,
) -> bool:
    """Check confirmation against the current export options."""

    validate_context_token(
        export_context_token
    )

    state = initialize_automation_state(
        session_state
    )

    return (
        state["confirmed_output_context"]
        == export_context_token
    )


# ==========================================================
# 35. CLEAR OUTPUT CONFIRMATION
# ==========================================================

def clear_output_confirmation(
    session_state: MutableMapping[str, Any],
) -> None:
    """Clear the current filename submission."""

    state = initialize_automation_state(
        session_state
    )

    state["confirmed_output_context"] = None

    session_state[
        AUTOMATION_STATE_KEY
    ] = state


def synchronize_output_confirmation(
    session_state: MutableMapping[str, Any],
    export_context_token: str,
    filenames_valid: bool = True,
) -> bool:
    """
    Invalidate confirmation when output options change.

    Editing a filename does not automatically confirm
    the new filename.
    """

    validate_context_token(
        export_context_token
    )

    if type(filenames_valid) is not bool:

        raise AutomationValidationError(
            "Filename validity must be Boolean."
        )

    if not filenames_valid:

        clear_output_confirmation(
            session_state
        )

        return False

    if not output_filenames_are_confirmed(
        session_state,
        export_context_token,
    ):

        clear_output_confirmation(
            session_state
        )

        return False

    return True


# ==========================================================
# 36. REQUEST AUTOMATIC SECTION NAVIGATION
# ==========================================================

def request_navigation(
    session_state: MutableMapping[str, Any],
    target: str,
    context_token: str,
) -> bool:
    """
    Request one automatic navigation transition.

    A request is generated only once per target and
    context, preventing repeated scrolling on reruns.

    Actual scrolling or stage navigation is handled
    by the future Streamlit page integration.
    """

    if target not in NAVIGATION_SECTIONS:

        raise AutomationValidationError(
            "Invalid navigation target."
        )

    validate_context_token(
        context_token
    )

    state = initialize_automation_state(
        session_state
    )

    if state["mode"] != MODE_AUTOMATED:

        return False

    previous_context = (
        state["navigation_contexts"].get(target)
    )

    if previous_context == context_token:

        return False

    state["navigation_sequence"] += 1

    state["pending_navigation"] = {
        "target":
            target,

        "context":
            context_token,

        "sequence":
            state["navigation_sequence"],
    }

    state["navigation_contexts"][target] = (
        context_token
    )

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return True


# ==========================================================
# 37. RETRIEVE NAVIGATION REQUEST
# ==========================================================

def get_pending_navigation(
    session_state: MutableMapping[str, Any],
) -> dict[str, Any] | None:
    """Retrieve a pending navigation request."""

    state = initialize_automation_state(
        session_state
    )

    if state["mode"] != MODE_AUTOMATED:

        return None

    request = state.get(
        "pending_navigation"
    )

    if not isinstance(request, dict):

        return None

    return dict(request)


# ==========================================================
# 38. CONSUME NAVIGATION REQUEST
# ==========================================================

def consume_navigation(
    session_state: MutableMapping[str, Any],
    expected_sequence: int,
) -> dict[str, Any] | None:
    """
    Consume the expected navigation request once.

    The page must call this only after the navigation
    target is available and the request is dispatched.

    An outdated request cannot consume a newer request.
    """

    if (
        type(expected_sequence) is not int
        or expected_sequence < 1
    ):

        raise AutomationValidationError(
            "Navigation sequence is invalid."
        )

    state = initialize_automation_state(
        session_state
    )

    request = get_pending_navigation(
        session_state
    )

    if request is None:

        return None

    if request.get("sequence") != expected_sequence:

        return None

    state["pending_navigation"] = None

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    return request


# ==========================================================
# 39. SYNCHRONIZE AUTOMATION WORKFLOW STAGE
# ==========================================================

def synchronize_workflow_stage(
    session_state: MutableMapping[str, Any],
    snapshot: WorkflowSnapshot,
    context_token: str,
) -> str:
    """
    Synchronize automation stage with verified workflow.

    Request navigation on a genuine stage transition.
    """

    validate_context_token(
        context_token
    )

    state = initialize_automation_state(
        session_state
    )

    previous_stage = state["stage"]

    current_stage = determine_workflow_stage(
        snapshot
    )

    state["stage"] = current_stage

    session_state[
        AUTOMATION_STATE_KEY
    ] = state

    if (
        current_stage != previous_stage

        and is_automation_enabled(
            session_state
        )
    ):

        request_navigation(
            session_state=session_state,
            target=SECTION_BY_STAGE[current_stage],
            context_token=context_token,
        )

    return current_stage


# ==========================================================
# 40. UPSTREAM AUTOMATION INVALIDATION
# ==========================================================

def invalidate_automation_from_stage(
    session_state: MutableMapping[str, Any],
    stage: str,
) -> None:
    """
    Remove automatic action state from the specified
    stage and all dependent downstream stages.

    This does not modify actual migration results,
    matching reports or generated Excel files.

    Existing application invalidation functions remain
    responsible for clearing those objects.
    """

    validate_workflow_stage(stage)

    state = initialize_automation_state(
        session_state
    )

    invalidation_index = WORKFLOW_STAGES.index(
        stage
    )

    for action in list(
        state["actions"].keys()
    ):

        action_stage = ACTION_STAGES.get(
            action
        )

        if action_stage is None:

            del state["actions"][action]

            continue

        action_index = WORKFLOW_STAGES.index(
            action_stage
        )

        if action_index >= invalidation_index:

            del state["actions"][action]

    for target in list(
        state["navigation_contexts"].keys()
    ):

        target_stages = [
            name
            for name, section in SECTION_BY_STAGE.items()
            if section == target
        ]

        if not target_stages:

            del state["navigation_contexts"][target]

            continue

        target_index = WORKFLOW_STAGES.index(
            target_stages[0]
        )

        if target_index >= invalidation_index:

            del state["navigation_contexts"][target]

    state["pending_navigation"] = None

    if invalidation_index <= WORKFLOW_STAGES.index(
        STAGE_EXPORT
    ):

        state["confirmed_output_context"] = None

    current_index = WORKFLOW_STAGES.index(
        state["stage"]
    )

    if current_index > invalidation_index:

        state["stage"] = stage

    session_state[
        AUTOMATION_STATE_KEY
    ] = state


# ==========================================================
# 41. COMPLETE AUTOMATION RESET
# ==========================================================

def reset_automation_state(
    session_state: MutableMapping[str, Any],
    preserve_mode: bool = True,
) -> None:
    """
    Reset all automation state.

    Other application session data is not modified.

    The existing Clear All Session Data control
    removes the automation state automatically
    because it clears all public session-state keys.
    """

    if type(preserve_mode) is not bool:

        raise AutomationValidationError(
            "Preserve mode must be Boolean."
        )

    previous_state = initialize_automation_state(
        session_state
    )

    mode = (
        previous_state["mode"]
        if preserve_mode
        else DEFAULT_AUTOMATION_MODE
    )

    warning_policy = (
        previous_state["warning_policy"]
        if preserve_mode
        else DEFAULT_WARNING_POLICY
    )

    new_state = create_automation_state(
        mode
    )

    new_state["warning_policy"] = (
        warning_policy
    )

    # Keep request identifiers increasing across
    # an ordinary automation reset.

    new_state["navigation_sequence"] = (
        previous_state["navigation_sequence"]
    )

    new_state["output_confirmation_sequence"] = (
        previous_state["output_confirmation_sequence"]
    )

    session_state[
        AUTOMATION_STATE_KEY
    ] = new_state


# ==========================================================
# 42. AUTOMATION DIAGNOSTICS
# ==========================================================

def get_automation_diagnostics(
    session_state: MutableMapping[str, Any],
) -> dict[str, Any]:
    """
    Return non-content automation diagnostics.

    No workbook names, worksheet values, account codes,
    output filenames or raw context data are displayed.
    """

    state = initialize_automation_state(
        session_state
    )

    action_statuses = {}

    failed_actions = []

    running_actions = []

    completed_actions = []

    for action in AUTOMATION_ACTIONS:

        status = get_action_status(
            session_state,
            action,
        )

        action_statuses[action] = status

        if status == ACTION_STATUS_COMPLETED:

            completed_actions.append(action)

        elif status == ACTION_STATUS_FAILED:

            failed_actions.append(action)

        elif status == ACTION_STATUS_RUNNING:

            running_actions.append(action)

    navigation = get_pending_navigation(
        session_state
    )

    return {
        "automation_version":
            AUTOMATION_VERSION,

        "mode":
            state["mode"],

        "automation_enabled":
            state["mode"] == MODE_AUTOMATED,

        "warning_policy":
            state["warning_policy"],

        "workflow_stage":
            state["stage"],

        "action_statuses":
            action_statuses,

        "completed_actions":
            tuple(completed_actions),

        "failed_actions":
            tuple(failed_actions),

        "running_actions":
            tuple(running_actions),

        "output_filenames_confirmed":
            state["confirmed_output_context"] is not None,

        "pending_navigation":
            navigation is not None,

        "navigation_target":
            (
                navigation["target"]
                if navigation is not None
                else None
            ),

        "navigation_sequence":
            state["navigation_sequence"],

        "manual_migration_start_required":
            True,

        "persistent_storage":
            False,
    }


# ==========================================================
# 43. STANDALONE VERIFICATION
# ==========================================================

def run_standalone_verification() -> None:
    """Verify basic automation controller functionality."""

    session = {}

    initialize_automation_state(
        session
    )

    initial_snapshot = WorkflowSnapshot()

    initial_decision = determine_next_action(
        initial_snapshot
    )

    ready_snapshot = WorkflowSnapshot(
        workbooks_ready=True,
    )

    ready_decision = determine_next_action(
        ready_snapshot
    )

    context_token = build_context_token(
        "synthetic-workbook-selection",
        1,
    )

    executed = execute_automatic_action(
        session_state=session,
        action=ACTION_CONFIRM_WORKBOOKS,
        context_token=context_token,
        operation=lambda: True,
        snapshot_provider=lambda: ready_snapshot,
    )

    repeated = execute_automatic_action(
        session_state=session,
        action=ACTION_CONFIRM_WORKBOOKS,
        context_token=context_token,
        operation=lambda: True,
        snapshot_provider=lambda: ready_snapshot,
    )

    assert executed is True

    assert repeated is False

    diagnostics = get_automation_diagnostics(
        session
    )

    print("=" * 65)

    print("ERP MATCHER - WORKFLOW AUTOMATION CONTROLLER")

    print("=" * 65)

    print("\nInitial decision:")

    for key, value in initial_decision.summary().items():

        print(f"{key:32}: {value}")

    print("\nWorkbook-ready decision:")

    for key, value in ready_decision.summary().items():

        print(f"{key:32}: {value}")

    print("\nAutomatic confirmation executed:", executed)

    print("Duplicate action prevented:", not repeated)

    print("\nAutomation diagnostics:")

    for key, value in diagnostics.items():

        print(f"{key:32}: {value}")

    print("\n" + "=" * 65)

    print("WORKFLOW AUTOMATION VERIFICATION PASSED")

    print("=" * 65)


# ==========================================================
# 44. STANDALONE ENTRY POINT
# ==========================================================

if __name__ == "__main__":

    run_standalone_verification()