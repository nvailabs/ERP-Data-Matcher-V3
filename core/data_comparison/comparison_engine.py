
"""
ERP Data Migration Assistant - Complete Data Comparison Engine.

Version: 1.0.0

Responsibilities:
    - Load original old, new and mapping workbooks.
    - Authorize mapping-driven comparisons.
    - Prepare dynamic transaction identities.
    - Integrate record grouping and individual item matching.
    - Integrate explicitly configured Voucher aggregation.
    - Construct the existing immutable ComparisonResult.
    - Preserve complete original source records.
    - Retain unresolved mappings and validation findings.
    - Separate selected, unselected and unassigned records.
    - Provide unified summaries and inspection previews.
    - Verify structural pipeline coverage.

Important:
    Structural verification is not independent integrity
    certification.

    This module must never mark an unverified result as
    independently verified or authorize report export.

    Independent verification belongs to Phase 11.

All processing is performed in memory.
No permanent comparison history is maintained.
"""

from __future__ import annotations

from dataclasses import dataclass, replace

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookData,
    WorkbookRole,
    MappingData,
    ComparisonConfig,
    ComparisonMode,
    ComparisonStatus,
    ComparisonResult,
    ColumnMappingPlan,
    RecordIdentity,
    IntegrityReport,
    ValidationFinding,
    ValidationSeverity,
    FieldStatus,
    MatchStatus,
    GroupedRecord as ComparisonGroupedRecord,
)

from core.data_comparison.excel_reader import (
    read_old_workbook,
    read_new_workbook,
    read_mapping_workbook,
)

from core.data_comparison.column_mapper import (
    authorize_mapping_plan,
    get_mapping_plan_summary,
    get_mapping_plan_preview,
)

from core.data_comparison.record_grouping import (
    RecordGroupingResult,
    select_transaction_pairs,
)

from core.data_comparison.item_matcher import (
    ItemMatchingResult,
    authorize_record_grouping,
    adapt_grouped_record,
    adapt_unassigned_records,
    match_selected_transactions,
    verify_complete_matching_coverage,
    get_item_matching_summary,
    get_record_match_preview,
    get_transaction_match_preview,
)

from core.data_comparison.aggregation_engine import (
    AggregationEngineResult,
    build_aggregation_result,
    verify_aggregation_coverage,
    get_aggregation_summary,
    get_aggregate_preview,
    get_aggregate_audit_preview,
)


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

COMPARISON_ENGINE_VERSION = "1.0.0"

MAX_COMPARISON_RECORDS = 500_000

MAX_PREVIEW_ROWS = 10_000


# ==========================================================
# 2. MODULE EXCEPTIONS
# ==========================================================

class ComparisonEngineError(DataComparisonError):
    """Raised when the complete comparison cannot proceed."""


class ComparisonPipelineIntegrityError(ComparisonEngineError):
    """Raised when structural pipeline coverage is inconsistent."""


# ==========================================================
# 3. LOADED ORIGINAL WORKBOOKS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ComparisonWorkbooks:
    """
    Original immutable workbook models.

    These models can be reused when the user switches
    between Sheet and Voucher Comparison.

    Original uploaded Excel bytes are not retained by
    this container.
    """

    old_data: WorkbookData

    new_data: WorkbookData

    mapping_data: MappingData

    def __post_init__(self) -> None:

        validate_comparison_workbooks(self)

    @property
    def old_record_count(self) -> int:

        return self.old_data.row_count

    @property
    def new_record_count(self) -> int:

        return self.new_data.row_count

    @property
    def total_original_records(self) -> int:

        return (
            self.old_record_count
            + self.new_record_count
        )


# ==========================================================
# 4. PREPARED COMPARISON
# ==========================================================

@dataclass(frozen=True, slots=True)
class PreparedComparison:
    """
    Authorized comparison preparation.

    Contains:
        - Original workbook models.
        - Authoritative configuration.
        - Authorized mapping plan.
        - Complete original record grouping.

    Preparation does not perform item matching or
    financial aggregation.
    """

    workbooks: ComparisonWorkbooks

    config: ComparisonConfig

    mapping_plan: ColumnMappingPlan

    grouping: RecordGroupingResult

    require_all_mappings: bool = False

    @property
    def available_transaction_count(self) -> int:

        return self.grouping.transaction_count

    @property
    def resolved_mapping_count(self) -> int:

        return self.mapping_plan.resolved_count

    @property
    def unresolved_mapping_count(self) -> int:

        return self.mapping_plan.unresolved_count


# ==========================================================
# 5. COMPLETE COMPARISON EXECUTION
# ==========================================================

@dataclass(frozen=True, slots=True)
class ComparisonExecution:
    """
    Complete Phase 10 comparison execution.

    ComparisonResult remains the official result model.

    This wrapper retains additional processing metadata,
    aggregation audits and original unselected records
    that are needed by the future validator and UI.
    """

    preparation: PreparedComparison

    aggregation_result: AggregationEngineResult

    result: ComparisonResult

    old_unselected_records: tuple[
        ComparisonGroupedRecord, ...
    ] = ()

    new_unselected_records: tuple[
        ComparisonGroupedRecord, ...
    ] = ()

    @property
    def workbooks(self) -> ComparisonWorkbooks:

        return self.preparation.workbooks

    @property
    def config(self) -> ComparisonConfig:

        return self.preparation.config

    @property
    def mapping_plan(self) -> ColumnMappingPlan:

        return self.preparation.mapping_plan

    @property
    def grouping(self) -> RecordGroupingResult:

        return self.preparation.grouping

    @property
    def item_matching_result(self) -> ItemMatchingResult:

        return self.aggregation_result.item_matching_result

    @property
    def integrity_verified(self) -> bool:

        return self.result.integrity_verified

    @property
    def can_export_report(self) -> bool:

        return self.result.can_export_report

    @property
    def observed_status(self) -> ComparisonStatus:
        """
        Provisional interpretation of comparison outcomes.

        This is not independent certification and must
        not replace the official ComparisonResult status.
        """

        return determine_observed_status(self)

    @property
    def official_status(self) -> ComparisonStatus:

        return self.result.status

    @property
    def old_original_accounted_records(self) -> int:

        return (
            self.result.old_compared_records
            + len(self.result.old_unassigned_records)
            + len(self.old_unselected_records)
        )

    @property
    def new_original_accounted_records(self) -> int:

        return (
            self.result.new_compared_records
            + len(self.result.new_unassigned_records)
            + len(self.new_unselected_records)
        )


# ==========================================================
# 6. GENERAL INPUT VALIDATION
# ==========================================================

def validate_comparison_workbooks(
    workbooks: ComparisonWorkbooks,
) -> None:

    if not isinstance(
        workbooks,
        ComparisonWorkbooks,
    ):

        raise ComparisonEngineError(
            "Invalid comparison workbook container."
        )

    if not isinstance(
        workbooks.old_data,
        WorkbookData,
    ):

        raise ComparisonEngineError(
            "Invalid original old workbook."
        )

    if not isinstance(
        workbooks.new_data,
        WorkbookData,
    ):

        raise ComparisonEngineError(
            "Invalid original new workbook."
        )

    if not isinstance(
        workbooks.mapping_data,
        MappingData,
    ):

        raise ComparisonEngineError(
            "Invalid original mapping workbook."
        )

    if (
        workbooks.old_data.reference.role
        != WorkbookRole.OLD
    ):

        raise ComparisonEngineError(
            "Old workbook has an incorrect role."
        )

    if (
        workbooks.new_data.reference.role
        != WorkbookRole.NEW
    ):

        raise ComparisonEngineError(
            "New workbook has an incorrect role."
        )

    if (
        workbooks.mapping_data.reference.role
        != WorkbookRole.MAPPING
    ):

        raise ComparisonEngineError(
            "Mapping workbook has an incorrect role."
        )

    if (
        workbooks.old_data.row_count
        + workbooks.new_data.row_count
        > MAX_COMPARISON_RECORDS
    ):

        raise ComparisonEngineError(
            "Combined original record count exceeds "
            "the comparison safety limit."
        )


def validate_comparison_config(
    config: ComparisonConfig,
) -> None:

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise ComparisonEngineError(
            "Invalid comparison configuration."
        )

    if not (
        config.is_sheet_comparison
        or config.is_voucher_comparison
    ):

        raise ComparisonEngineError(
            "Unsupported comparison mode."
        )


def validate_boolean_flag(
    value: bool,
    name: str,
) -> None:

    if type(value) is not bool:

        raise ComparisonEngineError(
            f"{name} must be Boolean."
        )


# ==========================================================
# 7. LOAD THREE ORIGINAL EXCEL WORKBOOKS
# ==========================================================

def load_comparison_workbooks(
    old_content: bytes,
    old_filename: str,
    old_sheet_name: str,

    new_content: bytes,
    new_filename: str,
    new_sheet_name: str,

    mapping_content: bytes,
    mapping_filename: str,
    mapping_sheet_name: str,

    *,
    old_header_row: int = 1,
    old_data_start_row: int | None = None,

    new_header_row: int = 1,
    new_data_start_row: int | None = None,

    mapping_header_row: int = 1,
    mapping_data_start_row: int | None = None,

    mapping_old_column: int = 1,
    mapping_new_column: int = 2,
) -> ComparisonWorkbooks:
    """
    Read original Excel workbooks using the existing
    precision-preserving Excel Reader.

    Header rows, data starting rows and mapping columns
    can be configured independently.

    No source rows are modified, sorted or deduplicated.
    No workbook is saved to disk.
    """

    old_data = read_old_workbook(
        old_content,
        old_filename,
        old_sheet_name,

        header_row=old_header_row,

        data_start_row=old_data_start_row,
    )

    new_data = read_new_workbook(
        new_content,
        new_filename,
        new_sheet_name,

        header_row=new_header_row,

        data_start_row=new_data_start_row,
    )

    mapping_data = read_mapping_workbook(
        mapping_content,
        mapping_filename,
        mapping_sheet_name,

        mapping_old_column=mapping_old_column,

        mapping_new_column=mapping_new_column,

        header_row=mapping_header_row,

        data_start_row=mapping_data_start_row,
    )

    return ComparisonWorkbooks(
        old_data=old_data,

        new_data=new_data,

        mapping_data=mapping_data,
    )


# ==========================================================
# 8. PREPARE AUTHORIZED COMPARISON
# ==========================================================

def prepare_comparison(
    workbooks: ComparisonWorkbooks,
    config: ComparisonConfig,

    *,
    plan: ColumnMappingPlan | None = None,

    grouping: RecordGroupingResult | None = None,

    require_all_mappings: bool = False,
) -> PreparedComparison:
    """
    Prepare mapping and complete record grouping.

    Supplied plans and grouping results are freshly
    authorized using the original workbook models.

    Blocked mappings raise an existing DataComparisonError
    rather than creating fabricated comparison outcomes.
    """

    validate_comparison_workbooks(
        workbooks
    )

    validate_comparison_config(
        config
    )

    validate_boolean_flag(
        require_all_mappings,
        "Mapping completeness flag",
    )

    authorized_plan = authorize_mapping_plan(
        old_data=workbooks.old_data,

        new_data=workbooks.new_data,

        mapping_data=workbooks.mapping_data,

        config=config,

        plan=plan,

        require_all_mappings=require_all_mappings,
    )

    authorized_grouping = authorize_record_grouping(
        old_data=workbooks.old_data,

        new_data=workbooks.new_data,

        config=config,

        grouping=grouping,
    )

    # Validate the selected comparison scope.
    #
    # For Voucher Comparison, an unknown selected
    # identity must not produce an empty successful
    # comparison.

    select_transaction_pairs(
        authorized_grouping,
        config,
    )

    return PreparedComparison(
        workbooks=workbooks,

        config=config,

        mapping_plan=authorized_plan,

        grouping=authorized_grouping,

        require_all_mappings=require_all_mappings,
    )


# ==========================================================
# 9. PREPARE FOR TRANSACTION SELECTION
# ==========================================================

def prepare_transaction_selection(
    workbooks: ComparisonWorkbooks,
    config: ComparisonConfig,

    *,
    require_all_mappings: bool = False,
) -> PreparedComparison:
    """
    Prepare the full transaction identity union for
    selection and searching.

    The existing configuration is copied into Sheet
    mode without modifying the original configuration.

    This allows transaction selection to be prepared
    before the final Voucher identity is chosen.
    """

    validate_comparison_config(
        config
    )

    selection_config = replace(
        config,

        mode=ComparisonMode.SHEET,

        selected_identity=None,
    )

    return prepare_comparison(
        workbooks,

        selection_config,

        require_all_mappings=require_all_mappings,
    )


# ==========================================================
# 10. DISPLAY TRANSACTION IDENTITIES
# ==========================================================

def format_transaction_identity(
    identity: RecordIdentity,
) -> str:
    """
    Produce a human-readable identity label.

    The structured identity tuple remains the real
    selection value.

    Display labels must never be used as matching keys.
    """

    if not isinstance(identity, tuple):

        raise ComparisonEngineError(
            "Invalid transaction identity."
        )

    if not identity:

        raise ComparisonEngineError(
            "Empty transaction identity."
        )

    values = []

    for component in identity:

        if (
            not isinstance(component, tuple)
            or len(component) != 2
            or not isinstance(component[0], str)
            or not isinstance(component[1], str)
        ):

            raise ComparisonEngineError(
                "Invalid transaction identity component."
            )

        values.append(
            component[1]
        )

    return " | ".join(values)


# ==========================================================
# 11. AVAILABLE TRANSACTION OPTIONS
# ==========================================================

def get_available_transactions(
    preparation: PreparedComparison,

    search: str = "",
) -> tuple[dict[str, object], ...]:
    """
    Return searchable options from the complete union
    of original old and new transaction identities.

    Search is case-insensitive for display purposes
    only. It does not change exact identity matching.
    """

    if not isinstance(
        preparation,
        PreparedComparison,
    ):

        raise ComparisonEngineError(
            "Invalid prepared comparison."
        )

    if not isinstance(search, str):

        raise ComparisonEngineError(
            "Transaction search must be text."
        )

    query = search.strip().casefold()

    result = []

    for pair in preparation.grouping.transaction_pairs:

        label = format_transaction_identity(
            pair.identity
        )

        type_label = " | ".join(
            f"{kind}: {value}"
            for kind, value in pair.identity
        )

        if query:

            if (
                query not in label.casefold()
                and query not in type_label.casefold()
            ):

                continue

        old_count = (
            len(pair.old_group.records)

            if pair.old_group is not None

            else 0
        )

        new_count = (
            len(pair.new_group.records)

            if pair.new_group is not None

            else 0
        )

        if pair.old_group is None:

            availability = "New Only"

        elif pair.new_group is None:

            availability = "Old Only"

        else:

            availability = "Both Workbooks"

        result.append(
            {
                "Identity":
                    pair.identity,

                "Label":
                    label,

                "Typed Label":
                    type_label,

                "Old Records":
                    old_count,

                "New Records":
                    new_count,

                "Availability":
                    availability,
            }
        )

    return tuple(result)


# ==========================================================
# 12. VALIDATION FINDING DEDUPLICATION
# ==========================================================

def deduplicate_findings(
    findings: tuple[ValidationFinding, ...],
) -> tuple[ValidationFinding, ...]:
    """
    Remove repeated identical findings only.

    Findings referring to different physical rows,
    columns or messages remain distinct.
    """

    if not isinstance(findings, tuple):

        raise ComparisonEngineError(
            "Validation findings must be a tuple."
        )

    result = []

    seen = set()

    for finding in findings:

        if not isinstance(
            finding,
            ValidationFinding,
        ):

            raise ComparisonEngineError(
                "Invalid comparison validation finding."
            )

        if finding not in seen:

            seen.add(finding)

            result.append(finding)

    return tuple(result)


# ==========================================================
# 13. GROUPING FINDING COMPATIBILITY
# ==========================================================

def get_grouping_validation_findings(
    grouping: RecordGroupingResult,
) -> tuple[ValidationFinding, ...]:
    """
    Retain compatible validation findings from
    the existing grouping implementation.

    Grouping-specific diagnostic models remain
    available through the complete grouping result.

    This adapter avoids silently interpreting an
    unfamiliar diagnostic structure as a successful
    or harmless finding.
    """

    result = []

    containers = (
        grouping,

        grouping.old_result,

        grouping.new_result,
    )

    for container in containers:

        findings = getattr(
            container,
            "findings",
            (),
        )

        if findings is None:

            continue

        if not isinstance(findings, (tuple, list)):

            raise ComparisonEngineError(
                "Unsupported grouping findings collection."
            )

        for finding in findings:

            if isinstance(
                finding,
                ValidationFinding,
            ):

                result.append(finding)

                continue

            # Preserve grouping-specific diagnostics
            # without guessing their exact model schema.

            code = getattr(
                finding,
                "code",
                "GROUPING_DIAGNOSTIC",
            )

            message = getattr(
                finding,
                "message",
                None,
            )

            if not isinstance(code, str) or not code.strip():

                code = "GROUPING_DIAGNOSTIC"

            if (
                not isinstance(message, str)
                or not message.strip()
            ):

                message = (
                    "A grouping-specific diagnostic "
                    "requires inspection of the original "
                    "grouping metadata."
                )

            raw_severity = getattr(
                finding,
                "severity",
                None,
            )

            severity_value = getattr(
                raw_severity,
                "value",
                raw_severity,
            )

            if isinstance(severity_value, str):

                severity_value = (
                    severity_value.strip().upper()
                )

            if severity_value == "ERROR":

                severity = ValidationSeverity.ERROR

            elif severity_value == "INFO":

                severity = ValidationSeverity.INFO

            else:

                # Unknown severities are never
                # automatically treated as harmless.

                severity = ValidationSeverity.WARNING

            coordinates = {}

            for name in (
                "old_excel_row",
                "new_excel_row",
                "old_excel_column",
                "new_excel_column",
                "mapping_excel_row",
            ):

                value = getattr(
                    finding,
                    name,
                    None,
                )

                if type(value) is int and value > 0:

                    coordinates[name] = value

            # Support diagnostics using a common
            # role plus physical Excel row structure.

            row = getattr(
                finding,
                "excel_row",
                None,
            )

            role = getattr(
                finding,
                "role",
                getattr(container, "role", None),
            )

            if role is None:

                workbook = getattr(
                    container,
                    "workbook",
                    None,
                )

                if workbook is not None:

                    role = workbook.reference.role

            if type(row) is int and row > 0:

                if role == WorkbookRole.OLD:

                    coordinates.setdefault(
                        "old_excel_row",
                        row,
                    )

                elif role == WorkbookRole.NEW:

                    coordinates.setdefault(
                        "new_excel_row",
                        row,
                    )

            recommendation = getattr(
                finding,
                "recommendation",
                "",
            )

            if not isinstance(recommendation, str):

                recommendation = ""

            result.append(
                ValidationFinding(
                    severity=severity,

                    code=code,

                    message=message,

                    recommendation=recommendation,

                    **coordinates,
                )
            )

    return deduplicate_findings(
        tuple(result)
    )


# ==========================================================
# 14. ORIGINAL UNASSIGNED RECORD FINDINGS
# ==========================================================

def build_unassigned_record_findings(
    matching: ItemMatchingResult,
) -> tuple[ValidationFinding, ...]:
    """
    Explicitly retain unresolved primary identities.

    Even a fully matching selected transaction cannot
    establish that unassigned source records belong
    elsewhere.
    """

    findings = []

    for role, records in (
        (
            WorkbookRole.OLD,

            matching.old_unassigned_records,
        ),
        (
            WorkbookRole.NEW,

            matching.new_unassigned_records,
        ),
    ):

        for assignment in records:

            coordinates = (
                {
                    "old_excel_row":
                        assignment.excel_row
                }

                if role == WorkbookRole.OLD

                else {
                    "new_excel_row":
                        assignment.excel_row
                }
            )

            findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.WARNING,

                    code="UNASSIGNED_SOURCE_RECORD",

                    message=(
                        "An original source record has no "
                        "reliably assigned transaction identity."
                    ),

                    recommendation=(
                        "Inspect the original primary identity "
                        "and configured inheritance settings."
                    ),

                    **coordinates,
                )
            )

    return tuple(findings)


# ==========================================================
# 15. SELECTED AND UNSELECTED ORIGINAL RECORDS
# ==========================================================

def collect_unselected_records(
    matching: ItemMatchingResult,
) -> tuple[
    tuple[ComparisonGroupedRecord, ...],
    tuple[ComparisonGroupedRecord, ...],
]:
    """
    Retain original assigned records outside the
    selected Voucher comparison scope.

    These records are not missing, extra or ambiguous
    comparison outcomes.
    """

    selected_identities = {
        transaction.identity

        for transaction in matching.transactions
    }

    result = []

    for grouping_result in (
        matching.grouping.old_result,

        matching.grouping.new_result,
    ):

        unselected = []

        for group in grouping_result.groups:

            if group.identity in selected_identities:

                continue

            for assignment in group.records:

                unselected.append(
                    adapt_grouped_record(
                        assignment
                    )
                )

        result.append(
            tuple(
                sorted(
                    unselected,

                    key=lambda record:
                        record.excel_row,
                )
            )
        )

    old_records, new_records = result

    if (
        len(old_records)
        != matching.old_unselected_records

        or

        len(new_records)
        != matching.new_unselected_records
    ):

        raise ComparisonPipelineIntegrityError(
            "Unselected original record coverage differs "
            "from item matching scope."
        )

    if matching.config.is_sheet_comparison:

        if old_records or new_records:

            raise ComparisonPipelineIntegrityError(
                "Sheet Comparison contains unselected "
                "assigned transaction records."
            )

    return (
        old_records,
        new_records,
    )


# ==========================================================
# 16. CONSOLIDATED PIPELINE FINDINGS
# ==========================================================

def build_pipeline_findings(
    preparation: PreparedComparison,

    aggregation: AggregationEngineResult,
) -> tuple[ValidationFinding, ...]:
    """
    Consolidate pipeline-level findings.

    Mapping findings remain in ColumnMappingPlan.

    Transaction findings remain within each
    TransactionComparison.

    This function does not duplicate those collections
    into the top-level result.
    """

    matching = aggregation.item_matching_result

    findings = list(
        get_grouping_validation_findings(
            preparation.grouping
        )
    )

    findings.extend(
        build_unassigned_record_findings(
            matching
        )
    )

    if preparation.mapping_plan.unresolved_count:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,

                code="PARTIAL_MAPPING_COMPARISON",

                message=(
                    "Comparison was performed using resolved "
                    "mapped fields only. One or more mapping "
                    "entries remain unresolved."
                ),

                recommendation=(
                    "Resolve all remaining mapping entries "
                    "before claiming complete verification."
                ),
            )
        )

    if (
        matching.old_unselected_records
        or matching.new_unselected_records
    ):

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.INFO,

                code="VOUCHER_SCOPE_APPLIED",

                message=(
                    "Assigned records outside the selected "
                    "voucher were retained separately and "
                    "excluded from item and aggregate comparison."
                ),
            )
        )

    if matching.ambiguous_count:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,

                code="AMBIGUOUS_RECORDS_PRESENT",

                message=(
                    "Some original records have ambiguous "
                    "correspondence and were not paired."
                ),

                recommendation=(
                    "Review the configured item and line "
                    "identity columns."
                ),
            )
        )

    if matching.not_comparable_count:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,

                code="ITEM_VALUES_REQUIRE_REVIEW",

                message=(
                    "One or more paired records contain "
                    "mapped values that cannot be compared safely."
                ),
            )
        )

    if aggregation.not_comparable_count:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,

                code="AGGREGATE_VALUES_REQUIRE_REVIEW",

                message=(
                    "One or more configured aggregate "
                    "comparisons could not be completed safely."
                ),

                recommendation=(
                    "Inspect the aggregate side audits "
                    "and original contributing cells."
                ),
            )
        )

    if not (
        matching.old_compared_records
        or matching.new_compared_records
    ):

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,

                code="NO_COMPARABLE_RECORDS",

                message=(
                    "No assigned original records were "
                    "available within the comparison scope."
                ),
            )
        )

    findings.append(
        ValidationFinding(
            severity=ValidationSeverity.INFO,

            code="INDEPENDENT_VERIFICATION_PENDING",

            message=(
                "Comparison processing and structural "
                "coverage checks have completed. "
                "Independent integrity verification "
                "has not yet been performed."
            ),
        )
    )

    return deduplicate_findings(
        tuple(findings)
    )


# ==========================================================
# 17. BUILD THE OFFICIAL COMPARISON RESULT
# ==========================================================

def build_comparison_model(
    preparation: PreparedComparison,

    aggregation: AggregationEngineResult,
) -> ComparisonResult:
    """
    Construct the existing immutable ComparisonResult.

    Never certify integrity in Phase 10.
    """

    workbooks = preparation.workbooks

    matching = aggregation.item_matching_result

    old_unassigned = adapt_unassigned_records(
        matching.old_unassigned_records
    )

    new_unassigned = adapt_unassigned_records(
        matching.new_unassigned_records
    )

    findings = build_pipeline_findings(
        preparation,

        aggregation,
    )

    pending_integrity_report = IntegrityReport(
        checks=(),

        findings=(),

        verification_completed=False,
    )

    return ComparisonResult(
        old_reference=(
            workbooks.old_data.reference
        ),

        new_reference=(
            workbooks.new_data.reference
        ),

        mapping_reference=(
            workbooks.mapping_data.reference
        ),

        config=preparation.config,

        mapping_plan=preparation.mapping_plan,

        transactions=aggregation.transactions,

        old_unassigned_records=old_unassigned,

        new_unassigned_records=new_unassigned,

        findings=findings,

        integrity_report=pending_integrity_report,
    )


# ==========================================================
# 18. EXECUTE A PREPARED COMPARISON
# ==========================================================

def execute_prepared_comparison(
    preparation: PreparedComparison,
) -> ComparisonExecution:
    """
    Execute the complete prepared comparison.

    Reauthorize preparation because a frozen data
    container alone is not proof of authorization.
    """

    if not isinstance(
        preparation,
        PreparedComparison,
    ):

        raise ComparisonEngineError(
            "Invalid prepared comparison."
        )

    authorized = prepare_comparison(
        workbooks=preparation.workbooks,

        config=preparation.config,

        plan=preparation.mapping_plan,

        grouping=preparation.grouping,

        require_all_mappings=(
            preparation.require_all_mappings
        ),
    )

    workbooks = authorized.workbooks

    matching = match_selected_transactions(
        old_data=workbooks.old_data,

        new_data=workbooks.new_data,

        mapping_data=workbooks.mapping_data,

        config=authorized.config,

        plan=authorized.mapping_plan,

        grouping=authorized.grouping,

        require_all_mappings=(
            authorized.require_all_mappings
        ),
    )

    aggregation = build_aggregation_result(
        old_data=workbooks.old_data,

        new_data=workbooks.new_data,

        mapping_data=workbooks.mapping_data,

        config=authorized.config,

        matching_result=matching,

        plan=authorized.mapping_plan,

        require_all_mappings=(
            authorized.require_all_mappings
        ),
    )

    comparison = build_comparison_model(
        authorized,

        aggregation,
    )

    (
        old_unselected,

        new_unselected,
    ) = collect_unselected_records(
        matching
    )

    execution = ComparisonExecution(
        preparation=authorized,

        aggregation_result=aggregation,

        result=comparison,

        old_unselected_records=old_unselected,

        new_unselected_records=new_unselected,
    )

    verify_pipeline_coverage(
        execution
    )

    return execution


# ==========================================================
# 19. PUBLIC LOADED-WORKBOOK ENTRY POINT
# ==========================================================

def execute_comparison(
    workbooks: ComparisonWorkbooks,

    config: ComparisonConfig,

    *,
    plan: ColumnMappingPlan | None = None,

    grouping: RecordGroupingResult | None = None,

    require_all_mappings: bool = False,
) -> ComparisonExecution:
    """
    Run the complete Data Comparison pipeline using
    already-loaded original workbook models.

    This is the preferred entry point when switching
    between Sheet and Voucher modes in the future UI.
    """

    preparation = prepare_comparison(
        workbooks=workbooks,

        config=config,

        plan=plan,

        grouping=grouping,

        require_all_mappings=require_all_mappings,
    )

    return execute_prepared_comparison(
        preparation
    )


# ==========================================================
# 20. PUBLIC EXCEL-BYTES ENTRY POINT
# ==========================================================

def run_workbook_comparison(
    old_content: bytes,
    old_filename: str,
    old_sheet_name: str,

    new_content: bytes,
    new_filename: str,
    new_sheet_name: str,

    mapping_content: bytes,
    mapping_filename: str,
    mapping_sheet_name: str,

    config: ComparisonConfig,

    *,
    old_header_row: int = 1,

    old_data_start_row: int | None = None,

    new_header_row: int = 1,

    new_data_start_row: int | None = None,

    mapping_header_row: int = 1,

    mapping_data_start_row: int | None = None,

    require_all_mappings: bool = False,
) -> ComparisonExecution:
    """
    Run a complete comparison directly from the
    three original Excel workbook byte sequences.

    Mapping column selection is taken from the
    authoritative ComparisonConfig.
    """

    validate_comparison_config(
        config
    )

    validate_boolean_flag(
        require_all_mappings,

        "Mapping completeness flag",
    )

    workbooks = load_comparison_workbooks(
        old_content,

        old_filename,

        old_sheet_name,

        new_content,

        new_filename,

        new_sheet_name,

        mapping_content,

        mapping_filename,

        mapping_sheet_name,

        old_header_row=old_header_row,

        old_data_start_row=old_data_start_row,

        new_header_row=new_header_row,

        new_data_start_row=new_data_start_row,

        mapping_header_row=mapping_header_row,

        mapping_data_start_row=mapping_data_start_row,

        mapping_old_column=(
            config.mapping_old_column
        ),

        mapping_new_column=(
            config.mapping_new_column
        ),
    )

    return execute_comparison(
        workbooks,

        config,

        require_all_mappings=require_all_mappings,
    )


# ==========================================================
# 21. SWITCH COMPARISON MODE WITHOUT READING EXCEL AGAIN
# ==========================================================

def change_comparison_scope(
    execution: ComparisonExecution,

    mode: ComparisonMode,

    selected_identity: RecordIdentity | None = None,
) -> ComparisonExecution:
    """
    Reuse original workbook models while changing
    the selected comparison scope.

    Mapping is freshly authorized for the new mode.

    Original record grouping is reused only after
    authorization by the existing grouping boundary.

    The previous execution is never modified.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid original comparison execution."
        )

    if not isinstance(mode, ComparisonMode):

        raise ComparisonEngineError(
            "Invalid requested comparison mode."
        )

    if mode == ComparisonMode.SHEET:

        if selected_identity is not None:

            raise ComparisonEngineError(
                "Sheet Comparison cannot select "
                "an individual voucher."
            )

    elif mode == ComparisonMode.VOUCHER:

        if selected_identity is None:

            raise ComparisonEngineError(
                "Voucher Comparison requires "
                "a selected transaction identity."
            )

    else:

        raise ComparisonEngineError(
            "Unsupported requested comparison mode."
        )

    config = replace(
        execution.config,

        mode=mode,

        selected_identity=selected_identity,
    )

    return execute_comparison(
        workbooks=execution.workbooks,

        config=config,

        grouping=execution.grouping,

        require_all_mappings=(
            execution.preparation.require_all_mappings
        ),
    )


# ==========================================================
# 22. OBSERVED COMPARISON STATUS
# ==========================================================

def determine_observed_status(
    execution: ComparisonExecution,
) -> ComparisonStatus:
    """
    Determine the provisional comparison outcome.

    This status describes observed calculated results.
    It does not certify the comparison.

    The official ComparisonResult status remains
    authoritative for integrity and export authorization.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    result = execution.result

    matching = execution.item_matching_result

    aggregation = execution.aggregation_result

    if not result.mapping_plan.can_compare:

        return ComparisonStatus.BLOCKED

    if (
        result.integrity_report.verification_completed

        and

        not result.integrity_verified
    ):

        return ComparisonStatus.BLOCKED

    if (
        result.error_count

        or result.mapping_plan.unresolved_count

        or result.old_unassigned_records

        or result.new_unassigned_records

        or matching.ambiguous_count

        or matching.not_comparable_count

        or aggregation.not_comparable_count
    ):

        return ComparisonStatus.REVIEW_REQUIRED

    if not (
        result.old_compared_records

        or result.new_compared_records
    ):

        return ComparisonStatus.NOT_STARTED

    if (
        matching.mismatched_count

        or matching.within_tolerance_count

        or matching.missing_count

        or matching.extra_count

        or aggregation.mismatched_count

        or aggregation.within_tolerance_count
    ):

        return ComparisonStatus.DIFFERENCES_FOUND

    if not result.transactions:

        return ComparisonStatus.NOT_STARTED

    if any(
        not transaction.is_fully_matched

        for transaction in result.transactions
    ):

        return ComparisonStatus.REVIEW_REQUIRED

    return ComparisonStatus.FULLY_MATCHED


# ==========================================================
# 23. VERIFY ORIGINAL RECORD OBJECT COVERAGE
# ==========================================================

def verify_original_side_coverage(
    workbook: WorkbookData,

    compared_records: tuple[
        ComparisonGroupedRecord, ...
    ],

    unassigned_records: tuple[
        ComparisonGroupedRecord, ...
    ],

    unselected_records: tuple[
        ComparisonGroupedRecord, ...
    ],
) -> None:
    """
    Verify every original physical source row occurs
    in exactly one accounting category.

    Compared, unassigned and unselected categories
    must never overlap.

    Original SourceRecord objects must be retained.
    """

    original_index = {
        record.excel_row: record

        for record in workbook.records
    }

    accounted = set()

    for category, records in (
        (
            "Compared",
            compared_records,
        ),
        (
            "Unassigned",
            unassigned_records,
        ),
        (
            "Unselected",
            unselected_records,
        ),
    ):

        for record in records:

            if not isinstance(
                record,
                ComparisonGroupedRecord,
            ):

                raise ComparisonPipelineIntegrityError(
                    "Invalid original record model "
                    "in pipeline coverage."
                )

            if record.role != workbook.reference.role:

                raise ComparisonPipelineIntegrityError(
                    "Original source record has "
                    "an incorrect workbook role."
                )

            row = record.excel_row

            if row in accounted:

                raise ComparisonPipelineIntegrityError(
                    "Original source row was accounted "
                    "for more than once."
                )

            original = original_index.get(
                row
            )

            if original is None:

                raise ComparisonPipelineIntegrityError(
                    "Pipeline contains an unknown "
                    "original source row."
                )

            if record.record is not original:

                raise ComparisonPipelineIntegrityError(
                    "Pipeline does not retain the "
                    "original source record object."
                )

            if category == "Unassigned":

                if record.transaction_identity is not None:

                    raise ComparisonPipelineIntegrityError(
                        "Unassigned record contains "
                        "an assigned transaction identity."
                    )

            elif record.transaction_identity is None:

                raise ComparisonPipelineIntegrityError(
                    "Assigned record has no "
                    "transaction identity."
                )

            accounted.add(row)

    if accounted != set(original_index):

        raise ComparisonPipelineIntegrityError(
            "Complete original source row coverage "
            "is incomplete."
        )


# ==========================================================
# 24. COMPLETE STRUCTURAL PIPELINE VERIFICATION
# ==========================================================

def verify_pipeline_coverage(
    execution: ComparisonExecution,
) -> None:
    """
    Verify structural integration and source coverage.

    This operation does not:
        - Independently reconstruct every match.
        - Independently recalculate all field differences.
        - Independently recalculate aggregate side values.
        - Authorize report export.
        - Certify integrity.

    Those responsibilities belong to Phase 11.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonPipelineIntegrityError(
            "Invalid complete comparison execution."
        )

    preparation = execution.preparation

    aggregation = execution.aggregation_result

    matching = aggregation.item_matching_result

    result = execution.result

    workbooks = preparation.workbooks

    validate_comparison_workbooks(
        workbooks
    )

    if not (
        preparation.config
        == matching.config
        == aggregation.config
        == result.config
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline comparison configurations differ."
        )

    if not (
        preparation.mapping_plan
        == matching.mapping_plan
        == aggregation.mapping_plan
        == result.mapping_plan
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline mapping authorization differs."
        )

    if matching.grouping is not preparation.grouping:

        raise ComparisonPipelineIntegrityError(
            "Pipeline grouping reference differs."
        )

    if (
        matching.grouping.old_result.workbook
        is not workbooks.old_data

        or

        matching.grouping.new_result.workbook
        is not workbooks.new_data
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline does not retain original "
            "workbook objects."
        )

    if (
        result.old_reference
        != workbooks.old_data.reference

        or

        result.new_reference
        != workbooks.new_data.reference

        or

        result.mapping_reference
        != workbooks.mapping_data.reference
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline original workbook references differ."
        )

    verify_complete_matching_coverage(
        matching
    )

    verify_aggregation_coverage(
        aggregation
    )

    if result.transactions is not aggregation.transactions:

        raise ComparisonPipelineIntegrityError(
            "Official comparison transactions do not "
            "retain the original aggregation output."
        )

    expected_old_unassigned = adapt_unassigned_records(
        matching.old_unassigned_records
    )

    expected_new_unassigned = adapt_unassigned_records(
        matching.new_unassigned_records
    )

    if (
        result.old_unassigned_records
        != expected_old_unassigned

        or

        result.new_unassigned_records
        != expected_new_unassigned
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline unassigned record metadata differs."
        )

    (
        expected_old_unselected,

        expected_new_unselected,
    ) = collect_unselected_records(
        matching
    )

    if (
        execution.old_unselected_records
        != expected_old_unselected

        or

        execution.new_unselected_records
        != expected_new_unselected
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline unselected record metadata differs."
        )

    old_compared = tuple(
        match.old_record

        for transaction in result.transactions

        for match in transaction.record_matches

        if match.old_record is not None
    )

    new_compared = tuple(
        match.new_record

        for transaction in result.transactions

        for match in transaction.record_matches

        if match.new_record is not None
    )

    verify_original_side_coverage(
        workbook=workbooks.old_data,

        compared_records=old_compared,

        unassigned_records=(
            result.old_unassigned_records
        ),

        unselected_records=(
            execution.old_unselected_records
        ),
    )

    verify_original_side_coverage(
        workbook=workbooks.new_data,

        compared_records=new_compared,

        unassigned_records=(
            result.new_unassigned_records
        ),

        unselected_records=(
            execution.new_unselected_records
        ),
    )

    if (
        execution.old_original_accounted_records
        != workbooks.old_record_count

        or

        execution.new_original_accounted_records
        != workbooks.new_record_count
    ):

        raise ComparisonPipelineIntegrityError(
            "Pipeline original workbook counts differ."
        )

    if preparation.config.is_sheet_comparison:

        if (
            execution.old_unselected_records

            or execution.new_unselected_records

            or aggregation.aggregate_count
        ):

            raise ComparisonPipelineIntegrityError(
                "Sheet Comparison violated its "
                "scope or aggregation restrictions."
            )

    if preparation.config.is_voucher_comparison:

        if len(result.transactions) != 1:

            raise ComparisonPipelineIntegrityError(
                "Voucher Comparison must contain "
                "exactly one selected transaction."
            )

        if (
            result.transactions[0].identity
            != preparation.config.selected_identity
        ):

            raise ComparisonPipelineIntegrityError(
                "Voucher comparison identity differs "
                "from the selected configuration."
            )

    expected_findings = build_pipeline_findings(
        preparation,

        aggregation,
    )

    if result.findings != expected_findings:

        raise ComparisonPipelineIntegrityError(
            "Pipeline validation findings differ."
        )

    # Phase 10 must never manufacture independent
    # integrity certification.

    if result.integrity_report.verification_completed:

        raise ComparisonPipelineIntegrityError(
            "Phase 10 cannot certify independent "
            "integrity verification."
        )

    if (
        result.integrity_report.checks

        or result.integrity_report.findings
    ):

        raise ComparisonPipelineIntegrityError(
            "Independent integrity checks must remain "
            "pending until Phase 11."
        )

    if result.integrity_verified:

        raise ComparisonPipelineIntegrityError(
            "Unverified comparison marked as verified."
        )

    if result.can_export_report:

        raise ComparisonPipelineIntegrityError(
            "Unverified comparison authorized "
            "report export."
        )

    if result.is_fully_matched:

        raise ComparisonPipelineIntegrityError(
            "Unverified comparison officially marked "
            "as fully matched."
        )


# ==========================================================
# 25. COMPLETE COMPARISON SUMMARY
# ==========================================================

def get_comparison_summary(
    execution: ComparisonExecution,
) -> dict[str, object]:
    """
    Unified summary.

    Keep observed matching outcomes separate from
    official integrity-controlled result status.

    Original accounting includes unselected vouchers.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    result = execution.result

    matching = execution.item_matching_result

    aggregation = execution.aggregation_result

    summary = dict(
        result.summary()
    )

    summary.update(
        {
            "comparison_engine_version":
                COMPARISON_ENGINE_VERSION,

            "comparison_mode":
                execution.config.mode.value,

            "comparison_status":
                execution.official_status.value,

            "observed_comparison_status":
                execution.observed_status.value,

            "available_transactions":
                execution.grouping.transaction_count,

            "selected_transactions":
                len(result.transactions),

            "resolved_mappings":
                execution.mapping_plan.resolved_count,

            "unresolved_mappings":
                execution.mapping_plan.unresolved_count,

            "old_original_records":
                execution.workbooks.old_record_count,

            "new_original_records":
                execution.workbooks.new_record_count,

            "old_compared_records":
                result.old_compared_records,

            "new_compared_records":
                result.new_compared_records,

            "old_unassigned_records":
                len(result.old_unassigned_records),

            "new_unassigned_records":
                len(result.new_unassigned_records),

            "old_unselected_records":
                len(execution.old_unselected_records),

            "new_unselected_records":
                len(execution.new_unselected_records),

            "old_original_accounted_records":
                execution.old_original_accounted_records,

            "new_original_accounted_records":
                execution.new_original_accounted_records,

            "paired_records":
                matching.paired_count,

            "matched_records":
                matching.matched_count,

            "mismatched_records":
                matching.mismatched_count,

            "within_tolerance_records":
                matching.within_tolerance_count,

            "missing_records":
                matching.missing_count,

            "extra_records":
                matching.extra_count,

            "ambiguous_records":
                matching.ambiguous_count,

            "not_comparable_records":
                matching.not_comparable_count,

            "aggregate_fields":
                aggregation.aggregate_count,

            "matched_aggregates":
                aggregation.matched_count,

            "mismatched_aggregates":
                aggregation.mismatched_count,

            "within_tolerance_aggregates":
                aggregation.within_tolerance_count,

            "not_comparable_aggregates":
                aggregation.not_comparable_count,

            "aggregation_performed":
                aggregation.aggregation_performed,

            "integrity_verification_completed":
                result.integrity_report.verification_completed,

            "integrity_verified":
                result.integrity_verified,

            "can_export_report":
                result.can_export_report,

            "fully_matched":
                result.is_fully_matched,
        }
    )

    return summary


# ==========================================================
# 26. PREVIEW LIMIT VALIDATION
# ==========================================================

def validate_preview_limit(
    limit: int | None,
) -> None:

    if limit is None:

        return

    if (
        type(limit) is not int

        or limit < 1

        or limit > MAX_PREVIEW_ROWS
    ):

        raise ComparisonEngineError(
            "Preview limit must be between 1 and "
            f"{MAX_PREVIEW_ROWS}, or None."
        )


def limit_preview(
    rows: tuple[dict[str, object], ...],

    limit: int | None,
) -> tuple[dict[str, object], ...]:

    validate_preview_limit(
        limit
    )

    if limit is None:

        return rows

    return rows[:limit]


# ==========================================================
# 27. ORIGINAL RECORD MATCH PREVIEW
# ==========================================================

def get_comparison_record_preview(
    execution: ComparisonExecution,

    *,
    differences_only: bool = False,

    limit: int | None = 1_000,
) -> tuple[dict[str, object], ...]:
    """
    Return original matched and unmatched records.

    Limiting the preview never removes records from
    the actual comparison result.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    validate_boolean_flag(
        differences_only,

        "Differences-only flag",
    )

    validate_preview_limit(
        limit
    )

    rows = get_record_match_preview(
        execution.item_matching_result,

        differences_only=differences_only,
    )

    return limit_preview(
        rows,

        limit,
    )


# ==========================================================
# 28. INDIVIDUAL MAPPED FIELD DIFFERENCE PREVIEW
# ==========================================================

def get_field_difference_preview(
    execution: ComparisonExecution,

    *,
    include_matched: bool = False,

    limit: int | None = 1_000,
) -> tuple[dict[str, object], ...]:
    """
    Return physical original cell values and exact
    mapped field comparison results.

    Unmapped columns are never included as field
    differences.

    Full original rows remain available through the
    original record preview.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    validate_boolean_flag(
        include_matched,

        "Include-matched flag",
    )

    validate_preview_limit(
        limit
    )

    preview = []

    for transaction in execution.result.transactions:

        for match in transaction.record_matches:

            for field in match.fields:

                if (
                    not include_matched

                    and field.status == FieldStatus.MATCHED
                ):

                    continue

                preview.append(
                    {
                        "Transaction Identity":
                            transaction.identity,

                        "Record Status":
                            match.status.value,

                        "Old Excel Row":
                            match.old_record.excel_row,

                        "New Excel Row":
                            match.new_record.excel_row,

                        "Old Field":
                            field.old_column.name,

                        "New Field":
                            field.new_column.name,

                        "Old Excel Column":
                            field.old_column.excel_column,

                        "New Excel Column":
                            field.new_column.excel_column,

                        "Old Value":
                            field.old_cell.value,

                        "New Value":
                            field.new_cell.value,

                        "Old Cell Kind":
                            field.old_cell.kind.value,

                        "New Cell Kind":
                            field.new_cell.kind.value,

                        "Old Raw Numeric Text":
                            field.old_cell.raw_numeric_text,

                        "New Raw Numeric Text":
                            field.new_cell.raw_numeric_text,

                        "Old Number Format":
                            field.old_cell.number_format,

                        "New Number Format":
                            field.new_cell.number_format,

                        "Numeric Difference":
                            field.numeric_difference,

                        "Field Status":
                            field.status.value,

                        "Details":
                            field.details,
                    }
                )

                if (
                    limit is not None

                    and len(preview) >= limit
                ):

                    return tuple(preview)

    return tuple(preview)


# ==========================================================
# 29. ORIGINAL UNASSIGNED RECORD PREVIEW
# ==========================================================

def get_unassigned_record_preview(
    execution: ComparisonExecution,

    *,
    limit: int | None = 1_000,
) -> tuple[dict[str, object], ...]:
    """
    Preserve original unassigned records for review.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    validate_preview_limit(
        limit
    )

    preview = []

    for record in (
        execution.result.old_unassigned_records
        + execution.result.new_unassigned_records
    ):

        preview.append(
            {
                "Workbook Role":
                    record.role.value,

                "Excel Row":
                    record.excel_row,

                "Transaction Identity":
                    record.transaction_identity,

                "Item Identity":
                    record.item_identity,

                "Line Identity":
                    record.line_identity,

                "Original Record":
                    record.record,

                "Status":
                    "Unassigned",

                "Details":
                    (
                        "No reliably assigned original "
                        "transaction identity."
                    ),
            }
        )

        if (
            limit is not None

            and len(preview) >= limit
        ):

            break

    return tuple(preview)


# ==========================================================
# 30. ORIGINAL UNSELECTED RECORD PREVIEW
# ==========================================================

def get_unselected_record_preview(
    execution: ComparisonExecution,

    *,
    limit: int | None = 1_000,
) -> tuple[dict[str, object], ...]:
    """
    Return original records outside the selected
    Voucher scope.

    These records are not matching failures.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    validate_preview_limit(
        limit
    )

    preview = []

    for record in (
        execution.old_unselected_records
        + execution.new_unselected_records
    ):

        preview.append(
            {
                "Workbook Role":
                    record.role.value,

                "Excel Row":
                    record.excel_row,

                "Transaction Identity":
                    record.transaction_identity,

                "Item Identity":
                    record.item_identity,

                "Line Identity":
                    record.line_identity,

                "Original Record":
                    record.record,

                "Status":
                    "Outside Selected Voucher",

                "Details":
                    (
                        "Original assigned record excluded "
                        "from the selected voucher scope."
                    ),
            }
        )

        if (
            limit is not None

            and len(preview) >= limit
        ):

            break

    return tuple(preview)


# ==========================================================
# 31. TRANSACTION COMPARISON PREVIEW
# ==========================================================

def get_comparison_transaction_preview(
    execution: ComparisonExecution,
) -> tuple[dict[str, object], ...]:
    """
    Return transaction matching outcomes with configured
    aggregate outcomes attached.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    matching_preview = get_transaction_match_preview(
        execution.item_matching_result
    )

    preview = []

    for row, transaction in zip(
        matching_preview,

        execution.result.transactions,

        strict=True,
    ):

        updated = dict(row)

        updated.update(
            {
                "Status":
                    transaction.status.value,

                "Aggregate Fields":
                    len(transaction.aggregates),

                "Matched Aggregates":
                    sum(
                        aggregate.status == FieldStatus.MATCHED

                        for aggregate in transaction.aggregates
                    ),

                "Mismatched Aggregates":
                    sum(
                        aggregate.status == FieldStatus.MISMATCHED

                        for aggregate in transaction.aggregates
                    ),

                "Within Tolerance Aggregates":
                    sum(
                        aggregate.status
                        == FieldStatus.WITHIN_TOLERANCE

                        for aggregate in transaction.aggregates
                    ),

                "Not Comparable Aggregates":
                    sum(
                        aggregate.status
                        == FieldStatus.NOT_COMPARABLE

                        for aggregate in transaction.aggregates
                    ),

                "Independent Verification":
                    "Pending",
            }
        )

        preview.append(
            updated
        )

    return tuple(preview)


# ==========================================================
# 32. CONFIGURED AGGREGATE PREVIEWS
# ==========================================================

def get_comparison_aggregate_preview(
    execution: ComparisonExecution,

    *,
    differences_only: bool = False,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    return get_aggregate_preview(
        execution.aggregation_result,

        differences_only=differences_only,
    )


def get_comparison_aggregate_audit_preview(
    execution: ComparisonExecution,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    return get_aggregate_audit_preview(
        execution.aggregation_result
    )


# ==========================================================
# 33. MAPPING PREVIEWS
# ==========================================================

def get_comparison_mapping_summary(
    preparation: PreparedComparison,
) -> dict[str, object]:

    if not isinstance(
        preparation,
        PreparedComparison,
    ):

        raise ComparisonEngineError(
            "Invalid prepared comparison."
        )

    return get_mapping_plan_summary(
        preparation.mapping_plan
    )


def get_comparison_mapping_preview(
    preparation: PreparedComparison,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        preparation,
        PreparedComparison,
    ):

        raise ComparisonEngineError(
            "Invalid prepared comparison."
        )

    return get_mapping_plan_preview(
        preparation.mapping_plan,

        preparation.config,
    )


# ==========================================================
# 34. CONSOLIDATED VALIDATION FINDINGS PREVIEW
# ==========================================================

def get_comparison_findings_preview(
    execution: ComparisonExecution,

    severity: ValidationSeverity | None = None,
) -> tuple[dict[str, object], ...]:
    """
    Combine mapping, transaction and pipeline findings.

    Identical duplicate findings are removed from
    the preview without modifying original findings.
    """

    if not isinstance(
        execution,
        ComparisonExecution,
    ):

        raise ComparisonEngineError(
            "Invalid comparison execution."
        )

    if (
        severity is not None

        and not isinstance(
            severity,
            ValidationSeverity,
        )
    ):

        raise ComparisonEngineError(
            "Invalid requested finding severity."
        )

    findings = deduplicate_findings(
        tuple(
            execution.result.all_findings
        )
    )

    preview = []

    for finding in findings:

        if (
            severity is not None

            and finding.severity != severity
        ):

            continue

        preview.append(
            {
                "Severity":
                    finding.severity.value,

                "Code":
                    finding.code,

                "Message":
                    finding.message,

                "Old Excel Row":
                    finding.old_excel_row,

                "New Excel Row":
                    finding.new_excel_row,

                "Old Excel Column":
                    finding.old_excel_column,

                "New Excel Column":
                    finding.new_excel_column,

                "Mapping Row":
                    finding.mapping_excel_row,

                "Recommendation":
                    finding.recommendation,
            }
        )

    return tuple(preview)


# ==========================================================
# 35. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "COMPARISON_ENGINE_VERSION",

    "MAX_COMPARISON_RECORDS",

    "MAX_PREVIEW_ROWS",

    "ComparisonEngineError",

    "ComparisonPipelineIntegrityError",

    "ComparisonWorkbooks",

    "PreparedComparison",

    "ComparisonExecution",

    "load_comparison_workbooks",

    "prepare_comparison",

    "prepare_transaction_selection",

    "format_transaction_identity",

    "get_available_transactions",

    "execute_prepared_comparison",

    "execute_comparison",

    "run_workbook_comparison",

    "change_comparison_scope",

    "determine_observed_status",

    "verify_pipeline_coverage",

    "get_comparison_summary",

    "get_comparison_record_preview",

    "get_field_difference_preview",

    "get_unassigned_record_preview",

    "get_unselected_record_preview",

    "get_comparison_transaction_preview",

    "get_comparison_aggregate_preview",

    "get_comparison_aggregate_audit_preview",

    "get_comparison_mapping_summary",

    "get_comparison_mapping_preview",

    "get_comparison_findings_preview",
]
