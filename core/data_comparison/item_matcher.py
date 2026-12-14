
"""
ERP Data Migration Assistant - Data Comparison Item Matcher.

Version: 1.0.0

Responsibilities:
    - Authorize mapping-driven comparison.
    - Validate grouping and inheritance configuration.
    - Bridge grouping-specific and comparison models.
    - Match exact mapped-value occurrences.
    - Preserve duplicate original records.
    - Resolve unambiguous remaining record pairs.
    - Identify missing and additional records.
    - Report ambiguous records without guessing.
    - Compare every authorized mapped field.
    - Verify complete selected and original row coverage.

The matcher does not:
    - Modify original workbook records.
    - Automatically normalize original values.
    - Use fuzzy matching.
    - Pair different configured identities.
    - Calculate financial aggregates.
    - Write Excel reports.
    - Store permanent comparison history.
    - Modify existing migration modules.

All processing is performed in memory.
"""

from __future__ import annotations

from collections import defaultdict, deque
from dataclasses import dataclass

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookData,
    WorkbookRole,
    MappingData,
    ComparisonConfig,
    ColumnMappingPlan,
    RecordIdentity,
    GroupedRecord as ComparisonGroupedRecord,
    RecordMatch,
    TransactionComparison,
    MatchStatus,
    MatchMethod,
    FieldStatus,
)

from core.data_comparison.column_mapper import (
    authorize_mapping_plan,
)

from core.data_comparison.value_comparator import (
    NotComparableError,
    build_record_signature,
    compare_record_fields,
)

from core.data_comparison.record_grouping import (
    GroupedRecord as OriginalGroupedRecord,
    TransactionGroupPair,
    RecordGroupingOptions,
    RecordGroupingResult,
    build_record_grouping,
    select_transaction_pairs,
    verify_complete_grouping_coverage,
)


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

ITEM_MATCHER_VERSION = "1.0.0"

MAX_MATCHING_RECORDS = 500_000


# ==========================================================
# 2. MODULE EXCEPTIONS
# ==========================================================

class ItemMatchingError(DataComparisonError):
    """Raised when item matching cannot proceed safely."""


class MatchingIntegrityError(ItemMatchingError):
    """Raised when item matching coverage is inconsistent."""


# ==========================================================
# 3. MATCHING RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class ItemMatchingResult:
    """
    Complete item matching result.

    Grouping metadata is retained so original records,
    inheritance references and identity findings remain
    available.

    Transactions contain only the selected comparison
    scope.

    Unselected Voucher records are not treated as missing
    or extra records.
    """

    config: ComparisonConfig

    mapping_plan: ColumnMappingPlan

    grouping: RecordGroupingResult

    transactions: tuple[TransactionComparison, ...]

    @property
    def transaction_count(self) -> int:

        return len(self.transactions)

    @property
    def record_matches(self) -> tuple[RecordMatch, ...]:

        return tuple(
            match

            for transaction in self.transactions

            for match in transaction.record_matches
        )

    def count_by_status(
        self,
        status: MatchStatus,
    ) -> int:

        if not isinstance(status, MatchStatus):

            raise ItemMatchingError(
                "Invalid record matching status."
            )

        return sum(
            match.status == status

            for transaction in self.transactions

            for match in transaction.record_matches
        )

    @property
    def matched_count(self) -> int:

        return self.count_by_status(
            MatchStatus.MATCHED
        )

    @property
    def mismatched_count(self) -> int:

        return self.count_by_status(
            MatchStatus.MISMATCHED
        )

    @property
    def within_tolerance_count(self) -> int:

        return self.count_by_status(
            MatchStatus.WITHIN_TOLERANCE
        )

    @property
    def missing_count(self) -> int:

        return self.count_by_status(
            MatchStatus.MISSING_IN_NEW
        )

    @property
    def extra_count(self) -> int:

        return self.count_by_status(
            MatchStatus.EXTRA_IN_NEW
        )

    @property
    def ambiguous_count(self) -> int:

        return self.count_by_status(
            MatchStatus.AMBIGUOUS
        )

    @property
    def not_comparable_count(self) -> int:

        return self.count_by_status(
            MatchStatus.NOT_COMPARABLE
        )

    @property
    def paired_count(self) -> int:

        return sum(
            match.old_record is not None
            and match.new_record is not None

            for transaction in self.transactions

            for match in transaction.record_matches
        )

    @property
    def old_compared_records(self) -> int:

        return sum(
            transaction.old_record_count

            for transaction in self.transactions
        )

    @property
    def new_compared_records(self) -> int:

        return sum(
            transaction.new_record_count

            for transaction in self.transactions
        )

    @property
    def old_unassigned_records(
        self,
    ) -> tuple[OriginalGroupedRecord, ...]:

        return self.grouping.old_result.unassigned_records

    @property
    def new_unassigned_records(
        self,
    ) -> tuple[OriginalGroupedRecord, ...]:

        return self.grouping.new_result.unassigned_records

    @property
    def old_unselected_records(self) -> int:

        return (
            self.grouping.old_result.assigned_record_count
            - self.old_compared_records
        )

    @property
    def new_unselected_records(self) -> int:

        return (
            self.grouping.new_result.assigned_record_count
            - self.new_compared_records
        )

    @property
    def old_accounted_records(self) -> int:

        return (
            self.old_compared_records
            + len(self.old_unassigned_records)
            + self.old_unselected_records
        )

    @property
    def new_accounted_records(self) -> int:

        return (
            self.new_compared_records
            + len(self.new_unassigned_records)
            + self.new_unselected_records
        )


# ==========================================================
# 4. AUTHORITATIVE INHERITANCE CONFIGURATION
# ==========================================================

def get_grouping_options(
    config: ComparisonConfig,
) -> RecordGroupingOptions:
    """
    ComparisonConfig is authoritative.

    Derive the grouping-specific inheritance settings
    instead of allowing two independent configurations.
    """

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise ItemMatchingError(
            "Invalid comparison configuration."
        )

    return RecordGroupingOptions(
        inherit_old_primary_id=(
            config.inherit_old_parent_id
        ),
        inherit_new_primary_id=(
            config.inherit_new_parent_id
        ),
    )


# ==========================================================
# 5. MATCHING INPUT VALIDATION
# ==========================================================

def validate_matching_inputs(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
) -> None:

    if not isinstance(
        old_data,
        WorkbookData,
    ):

        raise ItemMatchingError(
            "Invalid old workbook data."
        )

    if not isinstance(
        new_data,
        WorkbookData,
    ):

        raise ItemMatchingError(
            "Invalid new workbook data."
        )

    if not isinstance(
        mapping_data,
        MappingData,
    ):

        raise ItemMatchingError(
            "Invalid mapping workbook data."
        )

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise ItemMatchingError(
            "Invalid comparison configuration."
        )

    if old_data.reference.role != WorkbookRole.OLD:

        raise ItemMatchingError(
            "Old workbook has incorrect role."
        )

    if new_data.reference.role != WorkbookRole.NEW:

        raise ItemMatchingError(
            "New workbook has incorrect role."
        )

    if mapping_data.reference.role != WorkbookRole.MAPPING:

        raise ItemMatchingError(
            "Mapping workbook has incorrect role."
        )

    if (
        old_data.row_count
        + new_data.row_count
        > MAX_MATCHING_RECORDS
    ):

        raise ItemMatchingError(
            "Combined record count exceeds "
            "the matching safety limit."
        )


# ==========================================================
# 6. GROUPING AUTHORIZATION
# ==========================================================

def authorize_record_grouping(
    old_data: WorkbookData,
    new_data: WorkbookData,
    config: ComparisonConfig,
    grouping: RecordGroupingResult | None = None,
) -> RecordGroupingResult:
    """
    Build or validate a grouping result against original
    inputs and the authoritative ComparisonConfig.

    A supplied grouping result is never accepted solely
    because its record counts are correct.

    Rebuilding also checks secondary and additional line
    identity extraction against original records.
    """

    options = get_grouping_options(config)

    if grouping is None:

        return build_record_grouping(
            old_data,
            new_data,
            config,
            options,
        )

    if not isinstance(
        grouping,
        RecordGroupingResult,
    ):

        raise ItemMatchingError(
            "Invalid supplied record grouping."
        )

    if (
        grouping.old_result.workbook is not old_data
        or grouping.new_result.workbook is not new_data
    ):

        raise ItemMatchingError(
            "Supplied grouping does not belong "
            "to the current original workbook objects."
        )

    if grouping.options != options:

        raise ItemMatchingError(
            "Grouping inheritance configuration differs "
            "from the authoritative comparison configuration."
        )

    if (
        grouping.old_result.primary_key != config.primary_key
        or grouping.new_result.primary_key != config.primary_key
        or grouping.old_result.item_key != config.item_key
        or grouping.new_result.item_key != config.item_key
        or grouping.old_result.line_identity_columns
        != config.line_identity_columns
        or grouping.new_result.line_identity_columns
        != config.line_identity_columns
    ):

        raise ItemMatchingError(
            "Grouping identity configuration is stale."
        )

    verify_complete_grouping_coverage(
        grouping
    )

    expected = build_record_grouping(
        old_data,
        new_data,
        config,
        options,
    )

    if grouping != expected:

        raise MatchingIntegrityError(
            "Supplied grouping differs from grouping "
            "reconstructed from the original workbooks."
        )

    return grouping


# ==========================================================
# 7. GROUPING MODEL COMPATIBILITY ADAPTER
# ==========================================================

def adapt_grouped_record(
    assignment: OriginalGroupedRecord,
) -> ComparisonGroupedRecord:
    """
    Convert grouping-specific metadata into the
    original immutable comparison model.

    Original records and their cell objects are retained
    by reference.

    Missing identity values are represented by empty
    tuples in the comparison model.

    Full grouping status remains available through the
    original grouping result.
    """

    if not isinstance(
        assignment,
        OriginalGroupedRecord,
    ):

        raise ItemMatchingError(
            "Invalid original grouped record."
        )

    if not isinstance(
        assignment.role,
        WorkbookRole,
    ):

        raise ItemMatchingError(
            "Invalid grouped record workbook role."
        )

    if assignment.role not in (
        WorkbookRole.OLD,
        WorkbookRole.NEW,
    ):

        raise ItemMatchingError(
            "Unsupported grouped record workbook role."
        )

    if assignment.is_assigned:

        if assignment.primary_identity is None:

            raise MatchingIntegrityError(
                "Assigned record has no transaction identity."
            )

    else:

        if assignment.primary_identity is not None:

            raise MatchingIntegrityError(
                "Unassigned record contains "
                "an effective transaction identity."
            )

    return ComparisonGroupedRecord(
        role=assignment.role,
        record=assignment.record,

        transaction_identity=(
            assignment.primary_identity
        ),

        item_identity=(
            assignment.item_identity or ()
        ),

        line_identity=(
            assignment.line_identity or ()
        ),

        inherited_parent_row=(
            assignment.inherited_from_excel_row
        ),
    )


def adapt_unassigned_records(
    records: tuple[OriginalGroupedRecord, ...],
) -> tuple[ComparisonGroupedRecord, ...]:
    """
    Prepare unassigned records for the future
    ComparisonResult model.

    No unassigned original record is removed.
    """

    if not isinstance(records, tuple):

        raise ItemMatchingError(
            "Unassigned records must be a tuple."
        )

    result = []

    for record in records:

        if not isinstance(
            record,
            OriginalGroupedRecord,
        ):

            raise ItemMatchingError(
                "Invalid unassigned grouped record."
            )

        if record.is_assigned:

            raise MatchingIntegrityError(
                "Assigned record cannot be converted "
                "as unassigned."
            )

        result.append(
            adapt_grouped_record(record)
        )

    return tuple(result)


# ==========================================================
# 8. CONFIGURED MATCHING IDENTITY
# ==========================================================

def get_matching_bucket(
    assignment: OriginalGroupedRecord,
    config: ComparisonConfig,
) -> tuple[
    RecordIdentity,
    RecordIdentity,
] | None:
    """
    Return an exact structured matching bucket.

    Item and line identities remain distinct.

    If a configured identity is missing or invalid,
    return None to indicate that reliable automatic
    matching is not permitted.

    An empty tuple is used only when a corresponding
    identity has not been configured.
    """

    if not assignment.is_assigned:

        return None

    if assignment.has_identity_review:

        return None

    if config.item_key is not None:

        if not assignment.item_identity:

            return None

        if len(assignment.item_identity) != 1:

            raise MatchingIntegrityError(
                "Secondary identity has an invalid "
                "component count."
            )

        item_identity = assignment.item_identity

    else:

        if assignment.item_identity is not None:

            raise MatchingIntegrityError(
                "Unexpected unconfigured secondary identity."
            )

        item_identity = ()

    if config.line_identity_columns:

        if not assignment.line_identity:

            return None

        if (
            len(assignment.line_identity)
            != len(config.line_identity_columns)
        ):

            raise MatchingIntegrityError(
                "Additional line identity has an "
                "invalid component count."
            )

        line_identity = assignment.line_identity

    else:

        if assignment.line_identity is not None:

            raise MatchingIntegrityError(
                "Unexpected unconfigured line identity."
            )

        line_identity = ()

    return (
        item_identity,
        line_identity,
    )


# ==========================================================
# 9. PARTITION RECORDS BY EXACT IDENTITIES
# ==========================================================

def partition_records(
    records: tuple[OriginalGroupedRecord, ...],
    config: ComparisonConfig,
) -> tuple[
    dict[
        tuple[RecordIdentity, RecordIdentity],
        list[OriginalGroupedRecord],
    ],
    tuple[OriginalGroupedRecord, ...],
]:
    """
    Separate eligible records from records requiring
    identity review.

    No missing configured identity is ignored.

    With primary-only matching, all eligible records
    belong to the same transaction-local bucket.
    """

    buckets = defaultdict(list)

    incomplete = []

    for record in records:

        bucket = get_matching_bucket(
            record,
            config,
        )

        if bucket is None:

            incomplete.append(record)

        else:

            buckets[bucket].append(record)

    return (
        dict(buckets),
        tuple(incomplete),
    )


# ==========================================================
# 10. EXACT MAPPED RECORD SIGNATURE
# ==========================================================

def get_exact_record_signature(
    workbook: WorkbookData,
    assignment: OriginalGroupedRecord,
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> RecordIdentity | None:
    """
    Obtain a signature using only authorized mapped
    fields.

    Unsupported values cannot produce an exact
    successful signature.

    Numeric tolerance is not used.
    """

    try:

        return build_record_signature(
            workbook=workbook,
            record=assignment.record,
            plan=plan,
            config=config,
        )

    except NotComparableError:

        return None


# ==========================================================
# 11. RECORD MATCH STATUS DERIVATION
# ==========================================================

def derive_paired_match_status(
    fields,
) -> MatchStatus:
    """
    Derive record status from every mapped field.

    Status precedence follows the existing immutable
    RecordMatch model.

    A protected or unsupported value takes priority
    over an ordinary mismatch.
    """

    if not fields:

        return MatchStatus.NOT_COMPARABLE

    statuses = {
        field.status
        for field in fields
    }

    if FieldStatus.NOT_COMPARABLE in statuses:

        return MatchStatus.NOT_COMPARABLE

    if FieldStatus.MISMATCHED in statuses:

        return MatchStatus.MISMATCHED

    if FieldStatus.WITHIN_TOLERANCE in statuses:

        return MatchStatus.WITHIN_TOLERANCE

    if statuses == {FieldStatus.MATCHED}:

        return MatchStatus.MATCHED

    raise MatchingIntegrityError(
        "Unsupported mapped-field comparison status."
    )


# ==========================================================
# 12. CREATE A PAIRED RECORD MATCH
# ==========================================================

def create_paired_match(
    old_data: WorkbookData,
    new_data: WorkbookData,
    old_assignment: OriginalGroupedRecord,
    new_assignment: OriginalGroupedRecord,
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
    method: MatchMethod,
    details: str = "",
) -> RecordMatch:

    if old_assignment.role != WorkbookRole.OLD:

        raise MatchingIntegrityError(
            "Old assignment has incorrect role."
        )

    if new_assignment.role != WorkbookRole.NEW:

        raise MatchingIntegrityError(
            "New assignment has incorrect role."
        )

    if (
        not old_assignment.is_assigned
        or not new_assignment.is_assigned
    ):

        raise MatchingIntegrityError(
            "Unassigned records cannot be paired."
        )

    if (
        old_assignment.primary_identity
        != new_assignment.primary_identity
    ):

        raise MatchingIntegrityError(
            "Records from different transactions "
            "cannot be paired."
        )

    old_bucket = get_matching_bucket(
        old_assignment,
        config,
    )

    new_bucket = get_matching_bucket(
        new_assignment,
        config,
    )

    if (
        old_bucket is None
        or new_bucket is None
        or old_bucket != new_bucket
    ):

        raise MatchingIntegrityError(
            "Records do not have equivalent complete "
            "configured matching identities."
        )

    if (
        not isinstance(method, MatchMethod)
        or method == MatchMethod.NONE
    ):

        raise ItemMatchingError(
            "Paired records require a valid "
            "matching method."
        )

    fields = compare_record_fields(
        old_data=old_data,
        new_data=new_data,
        old_record=old_assignment.record,
        new_record=new_assignment.record,
        plan=plan,
        config=config,
    )

    status = derive_paired_match_status(
        fields
    )

    if method == MatchMethod.EXACT_SIGNATURE:

        if status != MatchStatus.MATCHED:

            raise MatchingIntegrityError(
                "Equal record signatures did not produce "
                "an exact mapped-field match."
            )

    return RecordMatch(
        status=status,
        method=method,

        old_record=adapt_grouped_record(
            old_assignment
        ),

        new_record=adapt_grouped_record(
            new_assignment
        ),

        fields=fields,
        details=details,
    )


# ==========================================================
# 13. CREATE UNPAIRED RECORD MATCH
# ==========================================================

def create_unpaired_match(
    assignment: OriginalGroupedRecord,
    status: MatchStatus,
    details: str,
) -> RecordMatch:
    """
    Preserve one original record without inventing
    a corresponding record on the other side.
    """

    if not assignment.is_assigned:

        raise MatchingIntegrityError(
            "Unassigned transaction record cannot "
            "be represented as a matched transaction item."
        )

    if status not in (
        MatchStatus.MISSING_IN_NEW,
        MatchStatus.EXTRA_IN_NEW,
        MatchStatus.AMBIGUOUS,
    ):

        raise ItemMatchingError(
            "Invalid unpaired record status."
        )

    if (
        status == MatchStatus.MISSING_IN_NEW
        and assignment.role != WorkbookRole.OLD
    ):

        raise MatchingIntegrityError(
            "Missing-in-new status requires an old record."
        )

    if (
        status == MatchStatus.EXTRA_IN_NEW
        and assignment.role != WorkbookRole.NEW
    ):

        raise MatchingIntegrityError(
            "Extra-in-new status requires a new record."
        )

    record = adapt_grouped_record(
        assignment
    )

    return RecordMatch(
        status=status,
        method=MatchMethod.NONE,

        old_record=(
            record
            if assignment.role == WorkbookRole.OLD
            else None
        ),

        new_record=(
            record
            if assignment.role == WorkbookRole.NEW
            else None
        ),

        fields=(),
        details=details,
    )


# ==========================================================
# 14. MATCH EXACT DUPLICATE OCCURRENCES
# ==========================================================

def match_exact_occurrences(
    old_data: WorkbookData,
    new_data: WorkbookData,
    old_records: list[OriginalGroupedRecord],
    new_records: list[OriginalGroupedRecord],
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> tuple[
    tuple[RecordMatch, ...],
    tuple[OriginalGroupedRecord, ...],
    tuple[OriginalGroupedRecord, ...],
]:
    """
    Match identical mapped-value occurrences within one
    complete configured identity bucket.

    Duplicate signatures are stored in queues rather
    than a dictionary containing only one record.

    For indistinguishable mapped-value occurrences,
    physical row order provides deterministic occurrence
    accounting only.

    It does not establish a unique business-level
    correspondence between otherwise identical records.
    """

    new_signature_index = defaultdict(deque)

    for assignment in new_records:

        signature = get_exact_record_signature(
            new_data,
            assignment,
            plan,
            config,
        )

        if signature is not None:

            new_signature_index[
                signature
            ].append(assignment)

    matches = []

    remaining_old = []

    consumed_new_rows = set()

    for old_assignment in old_records:

        signature = get_exact_record_signature(
            old_data,
            old_assignment,
            plan,
            config,
        )

        if signature is None:

            remaining_old.append(
                old_assignment
            )

            continue

        candidates = new_signature_index.get(
            signature
        )

        if not candidates:

            remaining_old.append(
                old_assignment
            )

            continue

        new_assignment = candidates.popleft()

        if new_assignment.excel_row in consumed_new_rows:

            raise MatchingIntegrityError(
                "A new duplicate occurrence was reused."
            )

        match = create_paired_match(
            old_data=old_data,
            new_data=new_data,

            old_assignment=old_assignment,
            new_assignment=new_assignment,

            plan=plan,
            config=config,

            method=MatchMethod.EXACT_SIGNATURE,

            details=(
                "Exact mapped-value occurrence matched "
                "within the configured identity bucket."
            ),
        )

        matches.append(match)

        consumed_new_rows.add(
            new_assignment.excel_row
        )

    remaining_new = tuple(
        assignment

        for assignment in new_records

        if assignment.excel_row not in consumed_new_rows
    )

    return (
        tuple(matches),
        tuple(remaining_old),
        remaining_new,
    )


# ==========================================================
# 15. UNIQUE REMAINING RECORD METHOD
# ==========================================================

def get_unique_matching_method(
    config: ComparisonConfig,
) -> MatchMethod:
    """
    Classify the evidence used for an unambiguous
    residual one-to-one pair.

    This method refers to the remaining eligible
    records, not necessarily uniqueness across every
    original occurrence.
    """

    if config.line_identity_columns:

        return MatchMethod.UNIQUE_LINE_ID

    if config.item_key is not None:

        return MatchMethod.UNIQUE_ITEM_KEY

    return MatchMethod.UNIQUE_REMAINING_RECORD


# ==========================================================
# 16. CHECK INCOMPLETE IDENTITY COMPATIBILITY
# ==========================================================

def could_share_identity(
    complete: OriginalGroupedRecord,
    incomplete: OriginalGroupedRecord,
    config: ComparisonConfig,
) -> bool:
    """
    Determine whether an incomplete opposite-side
    identity could overlap a complete record.

    Known, valid conflicting components rule out
    correspondence.

    Missing or invalid configured components do not
    provide evidence of a different identity.

    No value similarity or fuzzy matching is used.
    """

    if (
        complete.primary_identity
        != incomplete.primary_identity
    ):

        return False

    if config.item_key is not None:

        if (
            incomplete.item_identity is not None
            and incomplete.item_identity
            != complete.item_identity
        ):

            return False

    if config.line_identity_columns:

        if (
            incomplete.line_identity is not None
            and incomplete.line_identity
            != complete.line_identity
        ):

            return False

    return True


def build_incomplete_identity_index(
    records: tuple[OriginalGroupedRecord, ...],
) -> frozenset[
    tuple[
        RecordIdentity | None,
        RecordIdentity | None,
    ]
]:
    """
    Index incomplete identities by their available
    item and line components.

    Repeated incomplete identities do not require
    repeated candidate scans.
    """

    return frozenset(
        (
            record.item_identity,
            record.line_identity,
        )

        for record in records
    )


def has_possible_incomplete_candidate(
    assignment: OriginalGroupedRecord,
    incomplete_index: frozenset,
) -> bool:
    """
    Check for an incomplete candidate using exact
    available identity components.

    This is transaction-local. A None component
    represents unknown identity information.

    Complete records remain protected against
    arbitrary residual pairing.
    """

    item = assignment.item_identity

    line = assignment.line_identity

    candidate_keys = (
        (item, line),
        (item, None),
        (None, line),
        (None, None),
    )

    return any(
        key in incomplete_index
        for key in candidate_keys
    )


# ==========================================================
# 17. RESOLVE REMAINING RECORDS
# ==========================================================

def resolve_remaining_records(
    old_data: WorkbookData,
    new_data: WorkbookData,
    remaining_old: tuple[OriginalGroupedRecord, ...],
    remaining_new: tuple[OriginalGroupedRecord, ...],
    old_incomplete_index: frozenset,
    new_incomplete_index: frozenset,
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> tuple[RecordMatch, ...]:
    """
    Resolve records remaining after exact occurrence
    matching.

    Rules:
        - A single remaining old and new record can be
          paired only within the same complete identity.
        - Incomplete opposite-side identities may make
          residual correspondence uncertain.
        - Multiple unresolved candidates are ambiguous.
        - One-sided records are missing or extra only
          when no eligible opposite-side candidate exists.
    """

    if not remaining_old and not remaining_new:

        return ()

    old_has_uncertain_candidate = (
        bool(remaining_old)
        and has_possible_incomplete_candidate(
            remaining_old[0],
            new_incomplete_index,
        )
    )

    new_has_uncertain_candidate = (
        bool(remaining_new)
        and has_possible_incomplete_candidate(
            remaining_new[0],
            old_incomplete_index,
        )
    )

    # ------------------------------------------------------
    # A. Unambiguous residual one-to-one correspondence
    # ------------------------------------------------------

    if (
        len(remaining_old) == 1
        and len(remaining_new) == 1
        and not old_has_uncertain_candidate
        and not new_has_uncertain_candidate
    ):

        match = create_paired_match(
            old_data=old_data,
            new_data=new_data,

            old_assignment=remaining_old[0],
            new_assignment=remaining_new[0],

            plan=plan,
            config=config,

            method=get_unique_matching_method(
                config
            ),

            details=(
                "Unique remaining correspondence "
                "within the configured identity bucket."
            ),
        )

        return (match,)

    # ------------------------------------------------------
    # B. Multiple candidates or uncertain identity
    # ------------------------------------------------------

    result = []

    old_count = len(remaining_old)

    new_count = len(remaining_new)

    for assignment in remaining_old:

        if (
            new_count > 0
            or old_has_uncertain_candidate
        ):

            status = MatchStatus.AMBIGUOUS

            details = (
                "Old record has unresolved opposite-side "
                "candidates. Automatic pairing is unsafe. "
                f"Remaining complete old records: {old_count}; "
                f"remaining complete new records: {new_count}."
            )

        else:

            status = MatchStatus.MISSING_IN_NEW

            details = (
                "No remaining eligible new record "
                "for this configured identity."
            )

        result.append(
            create_unpaired_match(
                assignment,
                status,
                details,
            )
        )

    for assignment in remaining_new:

        if (
            old_count > 0
            or new_has_uncertain_candidate
        ):

            status = MatchStatus.AMBIGUOUS

            details = (
                "New record has unresolved opposite-side "
                "candidates. Automatic pairing is unsafe. "
                f"Remaining complete old records: {old_count}; "
                f"remaining complete new records: {new_count}."
            )

        else:

            status = MatchStatus.EXTRA_IN_NEW

            details = (
                "No remaining eligible old record "
                "for this configured identity."
            )

        result.append(
            create_unpaired_match(
                assignment,
                status,
                details,
            )
        )

    return tuple(result)


# ==========================================================
# 18. MATCH ONE COMPLETE IDENTITY BUCKET
# ==========================================================

def match_identity_bucket(
    old_data: WorkbookData,
    new_data: WorkbookData,
    old_records: list[OriginalGroupedRecord],
    new_records: list[OriginalGroupedRecord],
    old_incomplete_index: frozenset,
    new_incomplete_index: frozenset,
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> tuple[RecordMatch, ...]:

    (
        exact_matches,
        remaining_old,
        remaining_new,
    ) = match_exact_occurrences(
        old_data,
        new_data,
        old_records,
        new_records,
        plan,
        config,
    )

    remaining_matches = resolve_remaining_records(
        old_data=old_data,
        new_data=new_data,

        remaining_old=remaining_old,
        remaining_new=remaining_new,

        old_incomplete_index=old_incomplete_index,
        new_incomplete_index=new_incomplete_index,

        plan=plan,
        config=config,
    )

    return (
        exact_matches
        + remaining_matches
    )


# ==========================================================
# 19. HANDLE ENTIRELY ONE-SIDED TRANSACTIONS
# ==========================================================

def match_one_sided_transaction(
    pair: TransactionGroupPair,
) -> tuple[RecordMatch, ...]:
    """
    When a transaction itself is absent from one
    workbook, all its original assigned records
    are missing or extra.

    An incomplete secondary identity cannot create
    uncertainty about transaction-level absence.
    """

    if pair.old_group is not None:

        if pair.new_group is not None:

            raise ItemMatchingError(
                "Transaction is not one-sided."
            )

        return tuple(
            create_unpaired_match(
                assignment,
                MatchStatus.MISSING_IN_NEW,
                (
                    "The effective transaction identity "
                    "is absent from the new workbook."
                ),
            )

            for assignment in pair.old_group.records
        )

    if pair.new_group is not None:

        return tuple(
            create_unpaired_match(
                assignment,
                MatchStatus.EXTRA_IN_NEW,
                (
                    "The effective transaction identity "
                    "is absent from the old workbook."
                ),
            )

            for assignment in pair.new_group.records
        )

    raise MatchingIntegrityError(
        "Transaction contains no original records."
    )


# ==========================================================
# 20. MATCH A SINGLE AUTHORIZED TRANSACTION
# ==========================================================

def _match_transaction(
    old_data: WorkbookData,
    new_data: WorkbookData,
    pair: TransactionGroupPair,
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> TransactionComparison:
    """
    Internal transaction matching operation.

    Called only after original grouping and mapping
    authorization by the public matching entry point.
    """

    if (
        pair.old_group is None
        or pair.new_group is None
    ):

        matches = match_one_sided_transaction(
            pair
        )

    else:

        old_records = pair.old_group.records

        new_records = pair.new_group.records

        (
            old_buckets,
            old_incomplete,
        ) = partition_records(
            old_records,
            config,
        )

        (
            new_buckets,
            new_incomplete,
        ) = partition_records(
            new_records,
            config,
        )

        old_incomplete_index = (
            build_incomplete_identity_index(
                old_incomplete
            )
        )

        new_incomplete_index = (
            build_incomplete_identity_index(
                new_incomplete
            )
        )

        keys = list(old_buckets)

        keys.extend(
            key

            for key in new_buckets

            if key not in old_buckets
        )

        result = []

        # Match only within identical complete
        # item and additional line identity buckets.

        for key in keys:

            result.extend(
                match_identity_bucket(
                    old_data=old_data,
                    new_data=new_data,

                    old_records=old_buckets.get(
                        key,
                        [],
                    ),

                    new_records=new_buckets.get(
                        key,
                        [],
                    ),

                    old_incomplete_index=(
                        old_incomplete_index
                    ),

                    new_incomplete_index=(
                        new_incomplete_index
                    ),

                    plan=plan,
                    config=config,
                )
            )

        # Preserve every incomplete original record
        # as an individual ambiguity for review.

        for assignment in old_incomplete:

            result.append(
                create_unpaired_match(
                    assignment,
                    MatchStatus.AMBIGUOUS,
                    (
                        "Old record contains a missing "
                        "or invalid configured item or "
                        "additional line identity."
                    ),
                )
            )

        for assignment in new_incomplete:

            result.append(
                create_unpaired_match(
                    assignment,
                    MatchStatus.AMBIGUOUS,
                    (
                        "New record contains a missing "
                        "or invalid configured item or "
                        "additional line identity."
                    ),
                )
            )

        matches = tuple(result)

    # Deterministic report ordering:
    # old-associated records in original row order,
    # followed by remaining new-only records.

    matches = tuple(
        sorted(
            matches,
            key=lambda match: (
                0,
                match.old_record.excel_row,
            )
            if match.old_record is not None
            else (
                1,
                match.new_record.excel_row,
            ),
        )
    )

    transaction = TransactionComparison(
        identity=pair.identity,
        record_matches=matches,
        aggregates=(),
        findings=(),
    )

    verify_transaction_match_coverage(
        pair,
        transaction,
        plan,
        config,
    )

    return transaction


# ==========================================================
# 21. ORIGINAL GROUP RECORD INDEX
# ==========================================================

def get_original_group_index(
    pair: TransactionGroupPair,
    role: WorkbookRole,
) -> dict[int, OriginalGroupedRecord]:

    if role == WorkbookRole.OLD:

        group = pair.old_group

    elif role == WorkbookRole.NEW:

        group = pair.new_group

    else:

        raise MatchingIntegrityError(
            "Invalid source role for record coverage."
        )

    if group is None:

        return {}

    result = {}

    for assignment in group.records:

        if assignment.excel_row in result:

            raise MatchingIntegrityError(
                "Original transaction contains "
                "duplicate physical row positions."
            )

        result[
            assignment.excel_row
        ] = assignment

    return result


# ==========================================================
# 22. VERIFY ONE ORIGINAL RECORD REFERENCE
# ==========================================================

def verify_match_record_reference(
    record: ComparisonGroupedRecord,
    original_index: dict[int, OriginalGroupedRecord],
    accounted_rows: set[int],
    expected_role: WorkbookRole,
) -> None:

    if record.role != expected_role:

        raise MatchingIntegrityError(
            "Matched record has an incorrect source role."
        )

    row = record.excel_row

    if row in accounted_rows:

        raise MatchingIntegrityError(
            "Original source record was used more than once."
        )

    original = original_index.get(row)

    if original is None:

        raise MatchingIntegrityError(
            "Matching output contains an unknown "
            "original transaction row."
        )

    if record.record is not original.record:

        raise MatchingIntegrityError(
            "Matching output does not retain the "
            "original source record object."
        )

    expected = adapt_grouped_record(
        original
    )

    if record != expected:

        raise MatchingIntegrityError(
            "Matched record metadata differs from "
            "its original grouping assignment."
        )

    accounted_rows.add(row)


# ==========================================================
# 23. VERIFY MAPPED FIELD COVERAGE
# ==========================================================

def verify_match_field_coverage(
    match: RecordMatch,
    plan: ColumnMappingPlan,
) -> None:

    paired = (
        match.old_record is not None
        and match.new_record is not None
    )

    if not paired:

        if match.fields:

            raise MatchingIntegrityError(
                "Unpaired record contains field comparisons."
            )

        if match.method != MatchMethod.NONE:

            raise MatchingIntegrityError(
                "Unpaired record has a matching method."
            )

        return

    expected_pairs = tuple(
        (
            mapping.old_column.excel_column,
            mapping.new_column.excel_column,
        )

        for mapping in plan.mappings

        if mapping.is_resolved
    )

    actual_pairs = tuple(
        (
            field.old_column.excel_column,
            field.new_column.excel_column,
        )

        for field in match.fields
    )

    if actual_pairs != expected_pairs:

        raise MatchingIntegrityError(
            "Mapped field comparison coverage "
            "or ordering is inconsistent."
        )

    if (
        derive_paired_match_status(match.fields)
        != match.status
    ):

        raise MatchingIntegrityError(
            "Record status differs from mapped field results."
        )

    if (
        match.method == MatchMethod.EXACT_SIGNATURE
        and match.status != MatchStatus.MATCHED
    ):

        raise MatchingIntegrityError(
            "Exact occurrence has a nonmatching status."
        )


# ==========================================================
# 24. TRANSACTION MATCH COVERAGE VERIFICATION
# ==========================================================

def verify_transaction_match_coverage(
    pair: TransactionGroupPair,
    transaction: TransactionComparison,
    plan: ColumnMappingPlan,
    config: ComparisonConfig,
) -> None:
    """
    Verify each selected original transaction row is
    represented exactly once.

    This verifies structural consistency and the model
    adapter.

    Independent field recalculation and matching
    correctness certification belong to Phase 11.
    """

    if not isinstance(
        pair,
        TransactionGroupPair,
    ):

        raise MatchingIntegrityError(
            "Invalid original transaction group pair."
        )

    if not isinstance(
        transaction,
        TransactionComparison,
    ):

        raise MatchingIntegrityError(
            "Invalid transaction comparison."
        )

    if transaction.identity != pair.identity:

        raise MatchingIntegrityError(
            "Transaction comparison identity differs "
            "from its original grouping identity."
        )

    if transaction.aggregates:

        raise MatchingIntegrityError(
            "Item Matcher must not calculate aggregates."
        )

    old_index = get_original_group_index(
        pair,
        WorkbookRole.OLD,
    )

    new_index = get_original_group_index(
        pair,
        WorkbookRole.NEW,
    )

    accounted_old = set()

    accounted_new = set()

    for match in transaction.record_matches:

        if match.old_record is not None:

            verify_match_record_reference(
                match.old_record,
                old_index,
                accounted_old,
                WorkbookRole.OLD,
            )

        if match.new_record is not None:

            verify_match_record_reference(
                match.new_record,
                new_index,
                accounted_new,
                WorkbookRole.NEW,
            )

        if (
            match.old_record is not None
            and match.new_record is not None
        ):

            old_assignment = old_index[
                match.old_record.excel_row
            ]

            new_assignment = new_index[
                match.new_record.excel_row
            ]

            old_bucket = get_matching_bucket(
                old_assignment,
                config,
            )

            new_bucket = get_matching_bucket(
                new_assignment,
                config,
            )

            if (
                old_bucket is None
                or new_bucket is None
                or old_bucket != new_bucket
            ):

                raise MatchingIntegrityError(
                    "Paired records violate configured "
                    "identity boundaries."
                )

        verify_match_field_coverage(
            match,
            plan,
        )

    if accounted_old != set(old_index):

        raise MatchingIntegrityError(
            "Old transaction row coverage is incomplete."
        )

    if accounted_new != set(new_index):

        raise MatchingIntegrityError(
            "New transaction row coverage is incomplete."
        )

    if transaction.old_record_count != len(old_index):

        raise MatchingIntegrityError(
            "Old transaction record count is inconsistent."
        )

    if transaction.new_record_count != len(new_index):

        raise MatchingIntegrityError(
            "New transaction record count is inconsistent."
        )


# ==========================================================
# 25. PUBLIC ITEM MATCHING ENTRY POINT
# ==========================================================

def match_selected_transactions(
    old_data: WorkbookData,
    new_data: WorkbookData,
    mapping_data: MappingData,
    config: ComparisonConfig,
    plan: ColumnMappingPlan | None = None,
    grouping: RecordGroupingResult | None = None,
    require_all_mappings: bool = False,
) -> ItemMatchingResult:
    """
    Public, mapping-authorized item matching entry point.

    Sheet Comparison:
        Match every transaction identity in the union.

    Voucher Comparison:
        Match only the explicitly selected transaction.

    The complete grouping result remains available
    in either mode.

    A supplied mapping plan is freshly authorized
    against the original mapping workbook.

    A supplied grouping is checked against original
    workbook records and authoritative configuration.
    """

    validate_matching_inputs(
        old_data,
        new_data,
        mapping_data,
        config,
    )

    if type(require_all_mappings) is not bool:

        raise ItemMatchingError(
            "Mapping completeness flag must be Boolean."
        )

    authorized_plan = authorize_mapping_plan(
        old_data=old_data,
        new_data=new_data,
        mapping_data=mapping_data,
        config=config,
        plan=plan,
        require_all_mappings=(
            require_all_mappings
        ),
    )

    authorized_grouping = authorize_record_grouping(
        old_data=old_data,
        new_data=new_data,
        config=config,
        grouping=grouping,
    )

    selected_pairs = select_transaction_pairs(
        authorized_grouping,
        config,
    )

    transactions = tuple(
        _match_transaction(
            old_data=old_data,
            new_data=new_data,
            pair=pair,
            plan=authorized_plan,
            config=config,
        )

        for pair in selected_pairs
    )

    result = ItemMatchingResult(
        config=config,
        mapping_plan=authorized_plan,
        grouping=authorized_grouping,
        transactions=transactions,
    )

    verify_complete_matching_coverage(
        result
    )

    return result


# ==========================================================
# 26. COMPLETE MATCHING COVERAGE
# ==========================================================

def verify_complete_matching_coverage(
    result: ItemMatchingResult,
) -> None:
    """
    Verify selected transaction coverage and complete
    original workbook row accounting.

    Every original row belongs to exactly one category:

        1. Selected transaction comparison.
        2. Unassigned original record.
        3. Unselected Voucher transaction.

    Unselected Voucher records are not missing records.
    """

    if not isinstance(
        result,
        ItemMatchingResult,
    ):

        raise MatchingIntegrityError(
            "Invalid complete item matching result."
        )

    if not result.mapping_plan.can_compare:

        raise MatchingIntegrityError(
            "Matching result contains a blocked mapping plan."
        )

    if result.grouping.options != get_grouping_options(
        result.config
    ):

        raise MatchingIntegrityError(
            "Matching inheritance configuration is inconsistent."
        )

    verify_complete_grouping_coverage(
        result.grouping
    )

    selected_pairs = select_transaction_pairs(
        result.grouping,
        result.config,
    )

    expected_identities = tuple(
        pair.identity
        for pair in selected_pairs
    )

    actual_identities = tuple(
        transaction.identity

        for transaction in result.transactions
    )

    if actual_identities != expected_identities:

        raise MatchingIntegrityError(
            "Selected transaction coverage is incomplete "
            "or incorrectly ordered."
        )

    selected_old = set()

    selected_new = set()

    for pair, transaction in zip(
        selected_pairs,
        result.transactions,
        strict=True,
    ):

        verify_transaction_match_coverage(
            pair,
            transaction,
            result.mapping_plan,
            result.config,
        )

        for match in transaction.record_matches:

            if match.old_record is not None:

                row = match.old_record.excel_row

                if row in selected_old:

                    raise MatchingIntegrityError(
                        "Old source row reused across transactions."
                    )

                selected_old.add(row)

            if match.new_record is not None:

                row = match.new_record.excel_row

                if row in selected_new:

                    raise MatchingIntegrityError(
                        "New source row reused across transactions."
                    )

                selected_new.add(row)

    selected_identities = set(
        expected_identities
    )

    for grouping_result, compared_rows in (
        (
            result.grouping.old_result,
            selected_old,
        ),
        (
            result.grouping.new_result,
            selected_new,
        ),
    ):

        unassigned_rows = {
            assignment.excel_row

            for assignment
            in grouping_result.unassigned_records
        }

        unselected_rows = {
            assignment.excel_row

            for group in grouping_result.groups

            if group.identity not in selected_identities

            for assignment in group.records
        }

        if (
            compared_rows & unassigned_rows
            or compared_rows & unselected_rows
            or unassigned_rows & unselected_rows
        ):

            raise MatchingIntegrityError(
                "Original record accounting categories overlap."
            )

        accounted_rows = (
            compared_rows
            | unassigned_rows
            | unselected_rows
        )

        original_rows = set(
            grouping_result.workbook.excel_rows
        )

        if accounted_rows != original_rows:

            raise MatchingIntegrityError(
                "Complete original workbook row "
                "coverage is incomplete."
            )

    if (
        result.old_accounted_records
        != result.grouping.old_result.original_record_count
    ):

        raise MatchingIntegrityError(
            "Complete old workbook count is inconsistent."
        )

    if (
        result.new_accounted_records
        != result.grouping.new_result.original_record_count
    ):

        raise MatchingIntegrityError(
            "Complete new workbook count is inconsistent."
        )

    if result.config.is_sheet_comparison:

        if (
            result.old_unselected_records != 0
            or result.new_unselected_records != 0
        ):

            raise MatchingIntegrityError(
                "Sheet Comparison contains "
                "unselected assigned records."
            )


# ==========================================================
# 27. MATCHING SUMMARY
# ==========================================================

def get_item_matching_summary(
    result: ItemMatchingResult,
) -> dict[str, object]:

    if not isinstance(
        result,
        ItemMatchingResult,
    ):

        raise ItemMatchingError(
            "Invalid item matching result."
        )

    return {
        "item_matcher_version":
            ITEM_MATCHER_VERSION,

        "comparison_mode":
            result.config.mode.value,

        "transactions":
            result.transaction_count,

        "available_transactions":
            result.grouping.transaction_count,

        "resolved_mappings":
            result.mapping_plan.resolved_count,

        "unresolved_mappings":
            result.mapping_plan.unresolved_count,

        "paired_records":
            result.paired_count,

        "matched_records":
            result.matched_count,

        "mismatched_records":
            result.mismatched_count,

        "within_tolerance_records":
            result.within_tolerance_count,

        "missing_records":
            result.missing_count,

        "extra_records":
            result.extra_count,

        "ambiguous_records":
            result.ambiguous_count,

        "not_comparable_records":
            result.not_comparable_count,

        "old_compared_records":
            result.old_compared_records,

        "new_compared_records":
            result.new_compared_records,

        "old_unassigned_records":
            len(result.old_unassigned_records),

        "new_unassigned_records":
            len(result.new_unassigned_records),

        "old_unselected_records":
            result.old_unselected_records,

        "new_unselected_records":
            result.new_unselected_records,

        "old_accounted_records":
            result.old_accounted_records,

        "new_accounted_records":
            result.new_accounted_records,

        "aggregate_calculations_performed":
            False,
    }


# ==========================================================
# 28. INDIVIDUAL RECORD MATCH PREVIEW
# ==========================================================

def get_record_match_preview(
    result: ItemMatchingResult,
    differences_only: bool = False,
) -> tuple[dict[str, object], ...]:
    """
    Retain complete original row objects.

    Unmapped values remain available for inspection
    without contributing to field mismatch results.
    """

    if not isinstance(
        result,
        ItemMatchingResult,
    ):

        raise ItemMatchingError(
            "Invalid item matching result."
        )

    if type(differences_only) is not bool:

        raise ItemMatchingError(
            "Differences-only flag must be Boolean."
        )

    preview = []

    for transaction in result.transactions:

        for match in transaction.record_matches:

            if (
                differences_only
                and match.status == MatchStatus.MATCHED
            ):

                continue

            old_record = match.old_record

            new_record = match.new_record

            preview.append(
                {
                    "Transaction Identity":
                        transaction.identity,

                    "Status":
                        match.status.value,

                    "Matching Method":
                        match.method.value,

                    "Old Excel Row":
                        (
                            old_record.excel_row

                            if old_record is not None

                            else None
                        ),

                    "New Excel Row":
                        (
                            new_record.excel_row

                            if new_record is not None

                            else None
                        ),

                    "Old Item Identity":
                        (
                            old_record.item_identity

                            if old_record is not None

                            else ()
                        ),

                    "New Item Identity":
                        (
                            new_record.item_identity

                            if new_record is not None

                            else ()
                        ),

                    "Old Line Identity":
                        (
                            old_record.line_identity

                            if old_record is not None

                            else ()
                        ),

                    "New Line Identity":
                        (
                            new_record.line_identity

                            if new_record is not None

                            else ()
                        ),

                    "Old Inherited Parent Row":
                        (
                            old_record.inherited_parent_row

                            if old_record is not None

                            else None
                        ),

                    "New Inherited Parent Row":
                        (
                            new_record.inherited_parent_row

                            if new_record is not None

                            else None
                        ),

                    "Compared Fields":
                        len(match.fields),

                    "Different Fields":
                        sum(
                            field.status
                            != FieldStatus.MATCHED

                            for field in match.fields
                        ),

                    "Old Original Record":
                        (
                            old_record.record

                            if old_record is not None

                            else None
                        ),

                    "New Original Record":
                        (
                            new_record.record

                            if new_record is not None

                            else None
                        ),

                    "Details":
                        match.details,
                }
            )

    return tuple(preview)


# ==========================================================
# 29. TRANSACTION MATCH PREVIEW
# ==========================================================

def get_transaction_match_preview(
    result: ItemMatchingResult,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        result,
        ItemMatchingResult,
    ):

        raise ItemMatchingError(
            "Invalid item matching result."
        )

    preview = []

    for transaction in result.transactions:

        counts = {
            status: 0
            for status in MatchStatus
        }

        for match in transaction.record_matches:

            counts[match.status] += 1

        preview.append(
            {
                "Transaction Identity":
                    transaction.identity,

                "Status":
                    transaction.status.value,

                "Old Records":
                    transaction.old_record_count,

                "New Records":
                    transaction.new_record_count,

                "Matched Records":
                    counts[MatchStatus.MATCHED],

                "Mismatched Records":
                    counts[MatchStatus.MISMATCHED],

                "Within Tolerance":
                    counts[MatchStatus.WITHIN_TOLERANCE],

                "Missing Records":
                    counts[MatchStatus.MISSING_IN_NEW],

                "Extra Records":
                    counts[MatchStatus.EXTRA_IN_NEW],

                "Ambiguous Records":
                    counts[MatchStatus.AMBIGUOUS],

                "Not Comparable Records":
                    counts[MatchStatus.NOT_COMPARABLE],
            }
        )

    return tuple(preview)


# ==========================================================
# 30. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "ITEM_MATCHER_VERSION",
    "MAX_MATCHING_RECORDS",
    "ItemMatchingError",
    "MatchingIntegrityError",
    "ItemMatchingResult",
    "get_grouping_options",
    "authorize_record_grouping",
    "adapt_grouped_record",
    "adapt_unassigned_records",
    "derive_paired_match_status",
    "match_selected_transactions",
    "verify_transaction_match_coverage",
    "verify_complete_matching_coverage",
    "get_item_matching_summary",
    "get_record_match_preview",
    "get_transaction_match_preview",
]
