
"""
ERP Data Migration Assistant - Data Comparison Record Grouping.

Version: 1.0.0

Responsibilities:
    - Group original records by dynamic primary identity.
    - Extract secondary and additional line identities.
    - Preserve all duplicate record occurrences.
    - Support optional parent-child ID inheritance.
    - Retain original blank and invalid records.
    - Identify common, old-only and new-only transactions.
    - Select transaction groups for Sheet and Voucher modes.
    - Verify complete original row coverage.

Original workbook records are never modified.

Effective inherited identities remain separate from
original cell values.

This module does not pair individual items, compare
mapped field values, calculate totals or write files.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from enum import Enum

from core.data_comparison.models import (
    CellData,
    ColumnPair,
    ComparisonConfig,
    DataComparisonError,
    RecordIdentity,
    SourceRecord,
    WorkbookData,
    WorkbookRole,
)

from core.data_comparison.value_comparator import (
    IdentityValueError,
    build_identity_component,
)


# ==========================================================
# 1. MODULE CONSTANTS
# ==========================================================

RECORD_GROUPING_VERSION = "1.0.0"

MAX_GROUPING_RECORDS = 250_000


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class RecordGroupingError(DataComparisonError):
    """Raised when record grouping cannot proceed safely."""


class GroupingIntegrityError(RecordGroupingError):
    """Raised when original record coverage is invalid."""


# ==========================================================
# 3. GROUPING ENUMERATIONS
# ==========================================================

class AssignmentStatus(str, Enum):

    ASSIGNED = "Assigned"

    INHERITED = "Inherited"

    BLANK_ROW = "Blank Row"

    MISSING_PRIMARY_ID = "Missing Primary ID"

    INVALID_PRIMARY_ID = "Invalid Primary ID"


class ItemIdentityStatus(str, Enum):

    NOT_CONFIGURED = "Not Configured"

    VALID = "Valid"

    MISSING = "Missing"

    INVALID = "Invalid"


class TransactionPresence(str, Enum):

    BOTH = "Both Workbooks"

    OLD_ONLY = "Old Only"

    NEW_ONLY = "New Only"


# ==========================================================
# 4. GROUPING OPTIONS
# ==========================================================

@dataclass(frozen=True, slots=True)
class RecordGroupingOptions:
    """
    Explicit parent-child inheritance options.

    Old and new workbooks can be configured independently.

    Inheritance is disabled by default.

    Blank rows and invalid parent identities always
    reset the current inheritance context.
    """

    inherit_old_primary_id: bool = False

    inherit_new_primary_id: bool = False

    def __post_init__(self):

        for value in (
            self.inherit_old_primary_id,
            self.inherit_new_primary_id,
        ):

            if type(value) is not bool:

                raise RecordGroupingError(
                    "Inheritance options must be Boolean."
                )

   
    def inheritance_enabled(
        self,
        role: WorkbookRole,
    ) -> bool:

        if not isinstance(role, WorkbookRole):

            raise RecordGroupingError(
                "Workbook role must be a valid WorkbookRole enumeration."
            )

        if role == WorkbookRole.OLD:

            return self.inherit_old_primary_id

        if role == WorkbookRole.NEW:

            return self.inherit_new_primary_id

        raise RecordGroupingError(
            "Invalid workbook role for inheritance."
        )


# ==========================================================
# 5. INDIVIDUAL ORIGINAL RECORD ASSIGNMENT
# ==========================================================

@dataclass(frozen=True, slots=True)
class GroupedRecord:
    """
    Original source record and its effective identities.

    The original SourceRecord remains unchanged.

    primary_identity:
        Effective transaction identity.

    original_primary_identity:
        Identity extracted from the original primary cell.

    inherited_from_excel_row:
        Physical row containing the original parent ID.

    item_identity:
        Secondary item identity, if configured and valid.

    line_identity:
        Composite additional line identity, if configured
        and valid.
    """

    role: WorkbookRole

    record: SourceRecord

    assignment_status: AssignmentStatus

    primary_identity: RecordIdentity | None = None

    original_primary_identity: RecordIdentity | None = None

    inherited_from_excel_row: int | None = None

    item_identity: RecordIdentity | None = None

    item_identity_status: ItemIdentityStatus = (
        ItemIdentityStatus.NOT_CONFIGURED
    )

    line_identity: RecordIdentity | None = None

    line_identity_status: ItemIdentityStatus = (
        ItemIdentityStatus.NOT_CONFIGURED
    )

    details: str = ""

    item_details: str = ""

    line_details: str = ""

    @property
    def excel_row(self) -> int:

        return self.record.excel_row

    @property
    def is_assigned(self) -> bool:

        return self.assignment_status in (
            AssignmentStatus.ASSIGNED,
            AssignmentStatus.INHERITED,
        )

    @property
    def is_inherited(self) -> bool:

        return (
            self.assignment_status
            == AssignmentStatus.INHERITED
        )

    @property
    def is_blank_row(self) -> bool:

        return (
            self.assignment_status
            == AssignmentStatus.BLANK_ROW
        )

    @property
    def has_identity_review(self) -> bool:

        if not self.is_assigned:

            return not self.is_blank_row

        return (
            self.item_identity_status in (
                ItemIdentityStatus.MISSING,
                ItemIdentityStatus.INVALID,
            )
            or self.line_identity_status in (
                ItemIdentityStatus.MISSING,
                ItemIdentityStatus.INVALID,
            )
        )

    @property
    def matching_identity(
        self,
    ) -> RecordIdentity | None:
        """
        Combine valid configured item and line identities.

        Missing configured identity components are never
        silently omitted.

        None also indicates that no secondary or line
        identity was configured.
        """

        if not self.is_assigned:

            return None

        if self.has_identity_review:

            return None

        components = ()

        if self.item_identity is not None:

            components += self.item_identity

        if self.line_identity is not None:

            components += self.line_identity

        return components or None


# ==========================================================
# 6. TRANSACTION GROUP
# ==========================================================

@dataclass(frozen=True, slots=True)
class TransactionGroup:
    """
    All original records belonging to one effective
    primary identity within one workbook.
    """

    role: WorkbookRole

    identity: RecordIdentity

    records: tuple[GroupedRecord, ...]

    @property
    def record_count(self) -> int:

        return len(self.records)

    @property
    def excel_rows(self) -> tuple[int, ...]:

        return tuple(
            record.excel_row
            for record in self.records
        )

    @property
    def inherited_count(self) -> int:

        return sum(
            record.is_inherited
            for record in self.records
        )

    @property
    def identity_review_count(self) -> int:

        return sum(
            record.has_identity_review
            for record in self.records
        )


# ==========================================================
# 7. INDIVIDUAL WORKBOOK GROUPING RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkbookGroupingResult:

    workbook: WorkbookData

    primary_key: ColumnPair

    item_key: ColumnPair | None

    line_identity_columns: tuple[ColumnPair, ...]

    inheritance_enabled: bool

    groups: tuple[TransactionGroup, ...]

    unassigned_records: tuple[GroupedRecord, ...]

    @property
    def role(self) -> WorkbookRole:

        return self.workbook.reference.role

    @property
    def group_count(self) -> int:

        return len(self.groups)

    @property
    def original_record_count(self) -> int:

        return self.workbook.row_count

    @property
    def assigned_record_count(self) -> int:

        return sum(
            group.record_count
            for group in self.groups
        )

    @property
    def unassigned_record_count(self) -> int:

        return len(self.unassigned_records)

    @property
    def total_accounted_records(self) -> int:

        return (
            self.assigned_record_count
            + self.unassigned_record_count
        )

    @property
    def inherited_record_count(self) -> int:

        return sum(
            group.inherited_count
            for group in self.groups
        )

    @property
    def blank_row_count(self) -> int:

        return sum(
            record.is_blank_row
            for record in self.unassigned_records
        )

    @property
    def invalid_primary_count(self) -> int:

        return sum(
            record.assignment_status
            == AssignmentStatus.INVALID_PRIMARY_ID

            for record in self.unassigned_records
        )

    @property
    def missing_primary_count(self) -> int:

        return sum(
            record.assignment_status
            == AssignmentStatus.MISSING_PRIMARY_ID

            for record in self.unassigned_records
        )

    @property
    def identity_review_count(self) -> int:

        return (
            self.invalid_primary_count
            + self.missing_primary_count
            + sum(
                group.identity_review_count
                for group in self.groups
            )
        )

    @property
    def identities(
        self,
    ) -> tuple[RecordIdentity, ...]:

        return tuple(
            group.identity
            for group in self.groups
        )

    def get_group(
        self,
        identity: RecordIdentity,
    ) -> TransactionGroup | None:

        return next(
            (
                group

                for group in self.groups

                if group.identity == identity
            ),
            None,
        )


# ==========================================================
# 8. OLD AND NEW TRANSACTION GROUP RELATIONSHIP
# ==========================================================

@dataclass(frozen=True, slots=True)
class TransactionGroupPair:

    identity: RecordIdentity

    old_group: TransactionGroup | None = None

    new_group: TransactionGroup | None = None

    def __post_init__(self):

        if (
            self.old_group is None
            and self.new_group is None
        ):

            raise RecordGroupingError(
                "Transaction relationship must "
                "contain at least one workbook group."
            )

        if self.old_group is not None:

            if (
                self.old_group.role != WorkbookRole.OLD
                or self.old_group.identity != self.identity
            ):

                raise RecordGroupingError(
                    "Invalid old transaction group."
                )

        if self.new_group is not None:

            if (
                self.new_group.role != WorkbookRole.NEW
                or self.new_group.identity != self.identity
            ):

                raise RecordGroupingError(
                    "Invalid new transaction group."
                )

    @property
    def presence(self) -> TransactionPresence:

        if self.old_group is None:

            return TransactionPresence.NEW_ONLY

        if self.new_group is None:

            return TransactionPresence.OLD_ONLY

        return TransactionPresence.BOTH

    @property
    def old_record_count(self) -> int:

        return (
            self.old_group.record_count

            if self.old_group is not None

            else 0
        )

    @property
    def new_record_count(self) -> int:

        return (
            self.new_group.record_count

            if self.new_group is not None

            else 0
        )


# ==========================================================
# 9. COMPLETE GROUPING RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class RecordGroupingResult:

    old_result: WorkbookGroupingResult

    new_result: WorkbookGroupingResult

    transaction_pairs: tuple[TransactionGroupPair, ...]

    options: RecordGroupingOptions

    @property
    def transaction_count(self) -> int:

        return len(self.transaction_pairs)

    @property
    def common_transaction_count(self) -> int:

        return sum(
            pair.presence == TransactionPresence.BOTH
            for pair in self.transaction_pairs
        )

    @property
    def old_only_transaction_count(self) -> int:

        return sum(
            pair.presence == TransactionPresence.OLD_ONLY
            for pair in self.transaction_pairs
        )

    @property
    def new_only_transaction_count(self) -> int:

        return sum(
            pair.presence == TransactionPresence.NEW_ONLY
            for pair in self.transaction_pairs
        )

    @property
    def available_identities(
        self,
    ) -> tuple[RecordIdentity, ...]:

        return tuple(
            pair.identity
            for pair in self.transaction_pairs
        )


# ==========================================================
# 10. INPUT AND CONFIGURATION VALIDATION
# ==========================================================

def validate_grouping_inputs(
    workbook: WorkbookData,
    config: ComparisonConfig,
    inheritance_enabled: bool,
) -> None:

    if not isinstance(
        workbook,
        WorkbookData,
    ):

        raise RecordGroupingError(
            "Invalid original workbook data."
        )

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise RecordGroupingError(
            "Invalid comparison configuration."
        )

    if workbook.reference.role not in (
        WorkbookRole.OLD,
        WorkbookRole.NEW,
    ):

        raise RecordGroupingError(
            "Only old and new ERP workbooks "
            "can be grouped."
        )

    if type(inheritance_enabled) is not bool:

        raise RecordGroupingError(
            "Inheritance indicator must be Boolean."
        )

    if workbook.row_count > MAX_GROUPING_RECORDS:

        raise RecordGroupingError(
            "Workbook exceeds the record "
            "grouping safety limit."
        )

    pairs = [config.primary_key]

    if config.item_key is not None:

        pairs.append(config.item_key)

    pairs.extend(config.line_identity_columns)

    available_positions = {
        column.excel_column
        for column in workbook.columns
    }

    for pair in pairs:

        if not isinstance(pair, ColumnPair):

            raise RecordGroupingError(
                "Invalid identity column pair."
            )

        position = get_physical_position(
            pair,
            workbook.reference.role,
        )

        if position not in available_positions:

            raise RecordGroupingError(
                "Selected identity column does "
                "not exist in the workbook."
            )

    previous_row = (
        workbook.reference.data_start_row - 1
    )

    for record in workbook.records:

        if record.column_count != workbook.column_count:

            raise RecordGroupingError(
                "Original record width does not "
                "match workbook columns."
            )

        if record.excel_row <= previous_row:

            raise RecordGroupingError(
                "Original records must have unique "
                "ascending physical row positions."
            )

        previous_row = record.excel_row


# ==========================================================
# 11. PHYSICAL IDENTITY COLUMN ACCESS
# ==========================================================

def get_physical_position(
    pair: ColumnPair,
    role: WorkbookRole,
) -> int:

    if role == WorkbookRole.OLD:

        return pair.old_excel_column

    if role == WorkbookRole.NEW:

        return pair.new_excel_column

    raise RecordGroupingError(
        "Unsupported identity workbook role."
    )


def build_position_index(
    workbook: WorkbookData,
) -> dict[int, int]:
    """
    Map physical Excel column numbers to original
    record tuple indexes.

    This index is built once per workbook.
    """

    return {
        column.excel_column: index

        for index, column in enumerate(
            workbook.columns
        )
    }


def get_identity_cell(
    record: SourceRecord,
    pair: ColumnPair,
    role: WorkbookRole,
    position_index: dict[int, int],
) -> CellData:

    position = get_physical_position(
        pair,
        role,
    )

    index = position_index.get(position)

    if index is None:

        raise RecordGroupingError(
            "Identity column position is unavailable."
        )

    return record.cells[index]


# ==========================================================
# 12. IDENTITY EXTRACTION
# ==========================================================

def is_missing_identity_cell(
    cell: CellData,
) -> bool:
    """
    Classify blank, empty and whitespace-only identities.

    Protected formula or error cells are never
    treated as ordinary missing identities.
    """

    if cell.is_protected:

        return False

    return (
        cell.is_blank
        or (
            isinstance(cell.value, str)
            and not cell.value.strip()
        )
    )


def extract_optional_identity(
    record: SourceRecord,
    pairs: tuple[ColumnPair, ...],
    role: WorkbookRole,
    position_index: dict[int, int],
) -> tuple[
    RecordIdentity | None,
    ItemIdentityStatus,
    str,
]:
    """
    Extract a configured item or additional line identity.

    A composite identity must contain every selected
    component. Missing components are not dropped.
    """

    if not pairs:

        return (
            None,
            ItemIdentityStatus.NOT_CONFIGURED,
            "",
        )

    components = []

    missing_component = False

    invalid_component = False

    for pair in pairs:

        cell = get_identity_cell(
            record,
            pair,
            role,
            position_index,
        )

        if is_missing_identity_cell(cell):

            missing_component = True

            continue

        try:

            component = build_identity_component(
                cell,
                pair.comparison_type,
            )

            components.append(component)

        except IdentityValueError:

            invalid_component = True

    # Invalid identity components have priority
    # over missing identity components.

    if invalid_component:

        return (
            None,
            ItemIdentityStatus.INVALID,
            "A configured identity component "
            "cannot be compared safely.",
        )

    if missing_component:

        return (
            None,
            ItemIdentityStatus.MISSING,
            "A configured identity component is missing.",
        )

    return (
        tuple(components),
        ItemIdentityStatus.VALID,
        "",
    )


# ==========================================================
# 13. ORIGINAL ROW CLASSIFICATION
# ==========================================================

def classify_original_records(
    workbook: WorkbookData,
    config: ComparisonConfig,
    inheritance_enabled: bool = False,
) -> tuple[GroupedRecord, ...]:
    """
    Classify every original row exactly once.

    Inheritance rules:
        - Only genuinely blank primary cells inherit.
        - Empty or whitespace-only text does not inherit.
        - Completely blank rows reset the parent context.
        - Invalid primary values reset the parent context.
        - Gaps in physical row positions reset the context.
        - The inherited identity always references the
          most recent explicit valid parent row.
    """

    validate_grouping_inputs(
        workbook,
        config,
        inheritance_enabled,
    )

    role = workbook.reference.role

    position_index = build_position_index(
        workbook
    )

    current_parent_identity = None

    current_parent_row = None

    previous_row = None

    result = []

    item_pairs = (
        (config.item_key,)

        if config.item_key is not None

        else ()
    )

    for record in workbook.records:

        # Never inherit across a physical row gap.

        if (
            previous_row is not None
            and record.excel_row != previous_row + 1
        ):

            current_parent_identity = None

            current_parent_row = None

        previous_row = record.excel_row

        # ----------------------------------------------
        # Completely blank original row
        # ----------------------------------------------

        if record.is_blank:

            current_parent_identity = None

            current_parent_row = None

            result.append(
                GroupedRecord(
                    role=role,
                    record=record,
                    assignment_status=(
                        AssignmentStatus.BLANK_ROW
                    ),
                    details=(
                        "Original blank row retained. "
                        "Parent inheritance context reset."
                    ),
                )
            )

            continue

        # ----------------------------------------------
        # Extract primary identity
        # ----------------------------------------------

        primary_cell = get_identity_cell(
            record,
            config.primary_key,
            role,
            position_index,
        )

        original_identity = None

        effective_identity = None

        inherited_from_row = None

        details = ""

        if (
            primary_cell.is_blank
            and not primary_cell.is_protected
        ):

            if (
                inheritance_enabled
                and current_parent_identity is not None
                and current_parent_row is not None
            ):

                effective_identity = (
                    current_parent_identity
                )

                inherited_from_row = current_parent_row

                assignment_status = (
                    AssignmentStatus.INHERITED
                )

                details = (
                    "Effective primary identity inherited "
                    "from the preceding explicit parent."
                )

            else:

                assignment_status = (
                    AssignmentStatus.MISSING_PRIMARY_ID
                )

                details = (
                    "Primary identity is blank and no "
                    "authorized parent is available."
                )

        elif is_missing_identity_cell(primary_cell):

            # Explicit empty text and whitespace are not
            # automatically treated as child continuation.

            current_parent_identity = None

            current_parent_row = None

            assignment_status = (
                AssignmentStatus.MISSING_PRIMARY_ID
            )

            details = (
                "Empty or whitespace-only primary "
                "identity requires review."
            )

        else:

            try:

                original_identity = (
                    build_identity_component(
                        primary_cell,
                        config.primary_key.comparison_type,
                    ),
                )

            except IdentityValueError:

                current_parent_identity = None

                current_parent_row = None

                assignment_status = (
                    AssignmentStatus.INVALID_PRIMARY_ID
                )

                details = (
                    "Original primary identity cannot "
                    "be compared safely."
                )

            else:

                effective_identity = original_identity

                current_parent_identity = (
                    original_identity
                )

                current_parent_row = record.excel_row

                assignment_status = (
                    AssignmentStatus.ASSIGNED
                )

                details = (
                    "Assigned using original primary "
                    "identity."
                )

        # ----------------------------------------------
        # Extract secondary item identity
        # ----------------------------------------------

        (
            item_identity,
            item_status,
            item_details,
        ) = extract_optional_identity(
            record,
            item_pairs,
            role,
            position_index,
        )

        # ----------------------------------------------
        # Extract additional line identity
        # ----------------------------------------------

        (
            line_identity,
            line_status,
            line_details,
        ) = extract_optional_identity(
            record,
            config.line_identity_columns,
            role,
            position_index,
        )

        # ----------------------------------------------
        # Retain the original complete row
        # ----------------------------------------------

        result.append(
            GroupedRecord(
                role=role,
                record=record,
                assignment_status=assignment_status,
                primary_identity=effective_identity,
                original_primary_identity=(
                    original_identity
                ),
                inherited_from_excel_row=(
                    inherited_from_row
                ),
                item_identity=item_identity,
                item_identity_status=item_status,
                line_identity=line_identity,
                line_identity_status=line_status,
                details=details,
                item_details=item_details,
                line_details=line_details,
            )
        )

    return tuple(result)


# ==========================================================
# 14. GROUP AN INDIVIDUAL WORKBOOK
# ==========================================================

def group_workbook_records(
    workbook: WorkbookData,
    config: ComparisonConfig,
    inheritance_enabled: bool = False,
) -> WorkbookGroupingResult:
    """
    Group all original records by effective primary key.

    Transaction order follows first occurrence.

    Record order inside each transaction follows original
    physical Excel row order.

    Duplicate business records are never removed.
    """

    classified = classify_original_records(
        workbook,
        config,
        inheritance_enabled,
    )

    grouped = defaultdict(list)

    unassigned = []

    for record in classified:

        if record.is_assigned:

            if record.primary_identity is None:

                raise GroupingIntegrityError(
                    "Assigned record has no "
                    "effective primary identity."
                )

            grouped[
                record.primary_identity
            ].append(record)

        else:

            unassigned.append(record)

    groups = tuple(
        TransactionGroup(
            role=workbook.reference.role,
            identity=identity,
            records=tuple(records),
        )

        for identity, records in grouped.items()
    )

    result = WorkbookGroupingResult(
        workbook=workbook,
        primary_key=config.primary_key,
        item_key=config.item_key,
        line_identity_columns=(
            config.line_identity_columns
        ),
        inheritance_enabled=inheritance_enabled,
        groups=groups,
        unassigned_records=tuple(unassigned),
    )

    verify_workbook_grouping_coverage(result)

    return result


# ==========================================================
# 15. ORIGINAL RECORD COVERAGE VERIFICATION
# ==========================================================

def verify_workbook_grouping_coverage(
    result: WorkbookGroupingResult,
) -> None:
    """
    Verify structural integrity and complete row coverage.

    Each original row must occur exactly once, either
    inside a transaction group or in unassigned records.

    This verifies grouping structure. Full independent
    business-data verification belongs to Phase 11.
    """

    if not isinstance(
        result,
        WorkbookGroupingResult,
    ):

        raise GroupingIntegrityError(
            "Invalid workbook grouping result."
        )

    workbook = result.workbook

    original_records = {
        record.excel_row: record
        for record in workbook.records
    }

    if len(original_records) != workbook.row_count:

        raise GroupingIntegrityError(
            "Duplicate original physical row positions."
        )

    accounted_rows = set()

    grouped_identities = set()

    assignments_by_row = {}

    def verify_original_record(
        assignment: GroupedRecord,
    ) -> None:

        if assignment.role != result.role:

            raise GroupingIntegrityError(
                "Record has an incorrect workbook role."
            )

        row = assignment.excel_row

        if row in accounted_rows:

            raise GroupingIntegrityError(
                "Original record accounted for "
                "more than once."
            )

        if row not in original_records:

            raise GroupingIntegrityError(
                "Grouping contains an unknown "
                "physical Excel row."
            )

        if assignment.record is not original_records[row]:

            raise GroupingIntegrityError(
                "Grouped record does not retain "
                "the original source record object."
            )

        accounted_rows.add(row)

        assignments_by_row[row] = assignment

    for group in result.groups:

        if group.role != result.role:

            raise GroupingIntegrityError(
                "Transaction group has an "
                "incorrect workbook role."
            )

        if not group.identity or not group.records:

            raise GroupingIntegrityError(
                "Empty transaction group detected."
            )

        if group.identity in grouped_identities:

            raise GroupingIntegrityError(
                "Duplicate transaction group identity."
            )

        grouped_identities.add(group.identity)

        if group.excel_rows != tuple(
            sorted(group.excel_rows)
        ):

            raise GroupingIntegrityError(
                "Original record order was not preserved."
            )

        for assignment in group.records:

            verify_original_record(assignment)

            if not assignment.is_assigned:

                raise GroupingIntegrityError(
                    "Unassigned record found inside "
                    "a transaction group."
                )

            if assignment.primary_identity != group.identity:

                raise GroupingIntegrityError(
                    "Record identity differs from "
                    "its transaction group."
                )

            if assignment.record.is_blank:

                raise GroupingIntegrityError(
                    "Completely blank row found "
                    "inside a transaction group."
                )

    for assignment in result.unassigned_records:

        verify_original_record(assignment)

        if assignment.is_assigned:

            raise GroupingIntegrityError(
                "Assigned record found in the "
                "unassigned collection."
            )

        if assignment.primary_identity is not None:

            raise GroupingIntegrityError(
                "Unassigned record has an "
                "effective primary identity."
            )

        if assignment.inherited_from_excel_row is not None:

            raise GroupingIntegrityError(
                "Unassigned record has an "
                "inheritance reference."
            )

        if (
            assignment.is_blank_row
            != assignment.record.is_blank
        ):

            raise GroupingIntegrityError(
                "Original blank-row status is inconsistent."
            )

    if accounted_rows != set(original_records):

        raise GroupingIntegrityError(
            "Original record coverage is incomplete."
        )

    if (
        result.total_accounted_records
        != result.original_record_count
    ):

        raise GroupingIntegrityError(
            "Accounted record count does not "
            "match original workbook count."
        )

    verify_effective_identity_sequence(
        result,
        assignments_by_row,
    )


# ==========================================================
# 16. INHERITANCE SEQUENCE VERIFICATION
# ==========================================================

def verify_effective_identity_sequence(
    result: WorkbookGroupingResult,
    assignments_by_row: dict[int, GroupedRecord],
) -> None:
    """
    Check effective primary identities against the
    original physical row sequence.

    No inheritance is permitted across blank rows,
    invalid parent identities or physical row gaps.
    """

    position_index = build_position_index(
        result.workbook
    )

    active_parent_identity = None

    active_parent_row = None

    previous_row = None

    for original in result.workbook.records:

        assignment = assignments_by_row[
            original.excel_row
        ]

        if (
            previous_row is not None
            and original.excel_row != previous_row + 1
        ):

            active_parent_identity = None

            active_parent_row = None

        previous_row = original.excel_row

        if original.is_blank:

            active_parent_identity = None

            active_parent_row = None

            if not assignment.is_blank_row:

                raise GroupingIntegrityError(
                    "Original blank row has an "
                    "incorrect assignment status."
                )

            continue

        primary_cell = get_identity_cell(
            original,
            result.primary_key,
            result.role,
            position_index,
        )

        if (
            primary_cell.is_blank
            and not primary_cell.is_protected
        ):

            should_inherit = (
                result.inheritance_enabled
                and active_parent_identity is not None
                and active_parent_row is not None
            )

            if should_inherit:

                if (
                    not assignment.is_inherited
                    or assignment.primary_identity
                    != active_parent_identity
                    or assignment.inherited_from_excel_row
                    != active_parent_row
                    or assignment.original_primary_identity
                    is not None
                ):

                    raise GroupingIntegrityError(
                        "Inherited primary identity or "
                        "parent row reference is incorrect."
                    )

            elif (
                assignment.assignment_status
                != AssignmentStatus.MISSING_PRIMARY_ID
            ):

                raise GroupingIntegrityError(
                    "Blank primary identity has an "
                    "incorrect assignment status."
                )

            continue

        if is_missing_identity_cell(primary_cell):

            active_parent_identity = None

            active_parent_row = None

            if (
                assignment.assignment_status
                != AssignmentStatus.MISSING_PRIMARY_ID
            ):

                raise GroupingIntegrityError(
                    "Empty primary text has an "
                    "incorrect assignment status."
                )

            continue

        try:

            expected_identity = (
                build_identity_component(
                    primary_cell,
                    result.primary_key.comparison_type,
                ),
            )

        except IdentityValueError:

            active_parent_identity = None

            active_parent_row = None

            if (
                assignment.assignment_status
                != AssignmentStatus.INVALID_PRIMARY_ID
            ):

                raise GroupingIntegrityError(
                    "Invalid primary identity has an "
                    "incorrect assignment status."
                )

        else:

            if (
                assignment.assignment_status
                != AssignmentStatus.ASSIGNED
                or assignment.primary_identity
                != expected_identity
                or assignment.original_primary_identity
                != expected_identity
                or assignment.inherited_from_excel_row
                is not None
            ):

                raise GroupingIntegrityError(
                    "Original primary identity "
                    "does not match its assignment."
                )

            active_parent_identity = expected_identity

            active_parent_row = original.excel_row


# ==========================================================
# 17. COMBINE OLD AND NEW TRANSACTION GROUPS
# ==========================================================

def build_transaction_pairs(
    old_result: WorkbookGroupingResult,
    new_result: WorkbookGroupingResult,
) -> tuple[TransactionGroupPair, ...]:
    """
    Build the union of old and new transaction identities.

    Common, old-only and new-only groups are retained.

    Ordering:
        1. Old transaction order.
        2. Additional new-only transaction order.
    """

    if old_result.role != WorkbookRole.OLD:

        raise RecordGroupingError(
            "Old grouping result has incorrect role."
        )

    if new_result.role != WorkbookRole.NEW:

        raise RecordGroupingError(
            "New grouping result has incorrect role."
        )

    if (
        old_result.primary_key != new_result.primary_key
        or old_result.item_key != new_result.item_key
        or old_result.line_identity_columns
        != new_result.line_identity_columns
    ):

        raise RecordGroupingError(
            "Old and new grouping configurations differ."
        )

    old_index = {
        group.identity: group
        for group in old_result.groups
    }

    new_index = {
        group.identity: group
        for group in new_result.groups
    }

    identities = list(old_index)

    identities.extend(
        identity

        for identity in new_index

        if identity not in old_index
    )

    return tuple(
        TransactionGroupPair(
            identity=identity,
            old_group=old_index.get(identity),
            new_group=new_index.get(identity),
        )

        for identity in identities
    )


# ==========================================================
# 18. COMPLETE RECORD GROUPING ENTRY POINT
# ==========================================================

def build_record_grouping(
    old_data: WorkbookData,
    new_data: WorkbookData,
    config: ComparisonConfig,
    options: RecordGroupingOptions | None = None,
) -> RecordGroupingResult:
    """
    Build all transaction groups for both workbooks.

    Sheet and Voucher modes use the same grouping result.

    Voucher selection is applied separately so uploaded
    workbooks and grouped records can be reused.
    """

    if not isinstance(old_data, WorkbookData):

        raise RecordGroupingError(
            "Invalid old workbook data."
        )

    if not isinstance(new_data, WorkbookData):

        raise RecordGroupingError(
            "Invalid new workbook data."
        )

    if old_data.reference.role != WorkbookRole.OLD:

        raise RecordGroupingError(
            "Old workbook has incorrect role."
        )

    if new_data.reference.role != WorkbookRole.NEW:

        raise RecordGroupingError(
            "New workbook has incorrect role."
        )

    if options is None:

        options = RecordGroupingOptions()

    if not isinstance(
        options,
        RecordGroupingOptions,
    ):

        raise RecordGroupingError(
            "Invalid record grouping options."
        )

    old_result = group_workbook_records(
        old_data,
        config,
        inheritance_enabled=(
            options.inherit_old_primary_id
        ),
    )

    new_result = group_workbook_records(
        new_data,
        config,
        inheritance_enabled=(
            options.inherit_new_primary_id
        ),
    )

    transaction_pairs = build_transaction_pairs(
        old_result,
        new_result,
    )

    result = RecordGroupingResult(
        old_result=old_result,
        new_result=new_result,
        transaction_pairs=transaction_pairs,
        options=options,
    )

    verify_complete_grouping_coverage(
        result,
        verify_workbooks=False,
    )

    return result


# ==========================================================
# 19. COMPLETE GROUPING COVERAGE VERIFICATION
# ==========================================================

def verify_complete_grouping_coverage(
    result: RecordGroupingResult,
    verify_workbooks: bool = True,
) -> None:

    if not isinstance(
        result,
        RecordGroupingResult,
    ):

        raise GroupingIntegrityError(
            "Invalid complete grouping result."
        )

    if type(verify_workbooks) is not bool:

        raise GroupingIntegrityError(
            "Workbook verification flag must be Boolean."
        )

    if (
        result.old_result.inheritance_enabled
        != result.options.inherit_old_primary_id
        or result.new_result.inheritance_enabled
        != result.options.inherit_new_primary_id
    ):

        raise GroupingIntegrityError(
            "Grouping result does not agree "
            "with inheritance options."
        )

    if verify_workbooks:

        verify_workbook_grouping_coverage(
            result.old_result
        )

        verify_workbook_grouping_coverage(
            result.new_result
        )

    expected = build_transaction_pairs(
        result.old_result,
        result.new_result,
    )

    if result.transaction_pairs != expected:

        raise GroupingIntegrityError(
            "Combined transaction group coverage "
            "or ordering is inconsistent."
        )

    old_assigned = sum(
        pair.old_record_count
        for pair in result.transaction_pairs
    )

    new_assigned = sum(
        pair.new_record_count
        for pair in result.transaction_pairs
    )

    if (
        old_assigned
        != result.old_result.assigned_record_count
        or new_assigned
        != result.new_result.assigned_record_count
    ):

        raise GroupingIntegrityError(
            "Combined transaction record counts "
            "do not match assigned source records."
        )

    if (
        result.common_transaction_count
        + result.old_only_transaction_count
        + result.new_only_transaction_count
        != result.transaction_count
    ):

        raise GroupingIntegrityError(
            "Transaction presence counts are inconsistent."
        )


# ==========================================================
# 20. MODE-SPECIFIC TRANSACTION SELECTION
# ==========================================================

def select_transaction_pairs(
    result: RecordGroupingResult,
    config: ComparisonConfig,
) -> tuple[TransactionGroupPair, ...]:
    """
    Sheet Comparison:
        Return every transaction identity.

    Voucher Comparison:
        Return only the explicitly selected identity.

    Grouping results remain unchanged.

    Unassigned records remain accessible through the
    complete grouping result in both modes.
    """

    if not isinstance(
        result,
        RecordGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid record grouping result."
        )

    if not isinstance(
        config,
        ComparisonConfig,
    ):

        raise RecordGroupingError(
            "Invalid comparison configuration."
        )

    if (
        result.old_result.primary_key != config.primary_key
        or result.old_result.item_key != config.item_key
        or result.old_result.line_identity_columns
        != config.line_identity_columns
        or result.new_result.primary_key != config.primary_key
        or result.new_result.item_key != config.item_key
        or result.new_result.line_identity_columns
        != config.line_identity_columns
    ):

        raise RecordGroupingError(
            "Grouping is stale because identity "
            "configuration has changed."
        )

    if config.is_sheet_comparison:

        return result.transaction_pairs

    if config.is_voucher_comparison:

        selected = config.selected_identity

        if not selected:

            raise RecordGroupingError(
                "Voucher comparison requires "
                "a selected transaction identity."
            )

        for pair in result.transaction_pairs:

            if pair.identity == selected:

                return (pair,)

        raise RecordGroupingError(
            "Selected transaction does not exist "
            "in either original workbook."
        )

    raise RecordGroupingError(
        "Unsupported comparison mode."
    )


# ==========================================================
# 21. TRANSACTION SELECTOR OPTIONS
# ==========================================================

def get_identity_display_text(
    identity: RecordIdentity,
) -> str:
    """
    Display canonical identity components without
    converting numbers to floats.

    Display labels do not replace typed identity keys.
    """

    labels = []

    for component_type, value in identity:

        if component_type == "numeric":

            labels.append(
                f"{value} [Number]"
            )

        elif component_type == "text":

            labels.append(
                f"{value} [Text]"
            )

        else:

            labels.append(
                f"{value} [{component_type}]"
            )

    return " | ".join(labels)


def get_transaction_options(
    result: RecordGroupingResult,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        result,
        RecordGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid record grouping result."
        )

    return tuple(
        {
            "identity":
                pair.identity,

            "label":
                get_identity_display_text(
                    pair.identity
                ),

            "presence":
                pair.presence.value,

            "old_record_count":
                pair.old_record_count,

            "new_record_count":
                pair.new_record_count,
        }

        for pair in result.transaction_pairs
    )


# ==========================================================
# 22. GROUPING SUMMARIES
# ==========================================================

def get_workbook_grouping_summary(
    result: WorkbookGroupingResult,
) -> dict[str, object]:

    if not isinstance(
        result,
        WorkbookGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid workbook grouping result."
        )

    return {
        "role":
            result.role.value,

        "original_records":
            result.original_record_count,

        "transaction_groups":
            result.group_count,

        "assigned_records":
            result.assigned_record_count,

        "inherited_records":
            result.inherited_record_count,

        "unassigned_records":
            result.unassigned_record_count,

        "blank_rows":
            result.blank_row_count,

        "missing_primary_ids":
            result.missing_primary_count,

        "invalid_primary_ids":
            result.invalid_primary_count,

        "identity_review_records":
            result.identity_review_count,

        "accounted_records":
            result.total_accounted_records,

        "inheritance_enabled":
            result.inheritance_enabled,
    }


def get_grouping_summary(
    result: RecordGroupingResult,
) -> dict[str, object]:

    if not isinstance(
        result,
        RecordGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid record grouping result."
        )

    return {
        "record_grouping_version":
            RECORD_GROUPING_VERSION,

        "transaction_count":
            result.transaction_count,

        "common_transactions":
            result.common_transaction_count,

        "old_only_transactions":
            result.old_only_transaction_count,

        "new_only_transactions":
            result.new_only_transaction_count,

        "old":
            get_workbook_grouping_summary(
                result.old_result
            ),

        "new":
            get_workbook_grouping_summary(
                result.new_result
            ),
    }


# ==========================================================
# 23. TRANSACTION GROUP PREVIEW
# ==========================================================

def get_transaction_group_preview(
    result: RecordGroupingResult,
    config: ComparisonConfig | None = None,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        result,
        RecordGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid record grouping result."
        )

    pairs = (
        result.transaction_pairs

        if config is None

        else select_transaction_pairs(
            result,
            config,
        )
    )

    return tuple(
        {
            "Transaction Identity":
                pair.identity,

            "Display Identity":
                get_identity_display_text(
                    pair.identity
                ),

            "Presence":
                pair.presence.value,

            "Old Records":
                pair.old_record_count,

            "New Records":
                pair.new_record_count,

            "Old Excel Rows":
                (
                    pair.old_group.excel_rows

                    if pair.old_group is not None

                    else ()
                ),

            "New Excel Rows":
                (
                    pair.new_group.excel_rows

                    if pair.new_group is not None

                    else ()
                ),
        }

        for pair in pairs
    )


# ==========================================================
# 24. UNASSIGNED ORIGINAL RECORD PREVIEW
# ==========================================================

def get_unassigned_record_preview(
    result: WorkbookGroupingResult,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        result,
        WorkbookGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid workbook grouping result."
        )

    return tuple(
        {
            "Workbook Role":
                record.role.value,

            "Excel Row":
                record.excel_row,

            "Assignment Status":
                record.assignment_status.value,

            "Item Identity":
                record.item_identity,

            "Item Identity Status":
                record.item_identity_status.value,

            "Line Identity":
                record.line_identity,

            "Line Identity Status":
                record.line_identity_status.value,

            "Details":
                record.details,

            "Original Record":
                record.record,
        }

        for record in result.unassigned_records
    )


# ==========================================================
# 25. INHERITED RECORD PREVIEW
# ==========================================================

def get_inherited_record_preview(
    result: WorkbookGroupingResult,
) -> tuple[dict[str, object], ...]:

    if not isinstance(
        result,
        WorkbookGroupingResult,
    ):

        raise RecordGroupingError(
            "Invalid workbook grouping result."
        )

    inherited = [
        record

        for group in result.groups

        for record in group.records

        if record.is_inherited
    ]

    inherited.sort(
        key=lambda record: record.excel_row
    )

    return tuple(
        {
            "Workbook Role":
                record.role.value,

            "Excel Row":
                record.excel_row,

            "Inherited From Excel Row":
                record.inherited_from_excel_row,

            "Effective Primary Identity":
                record.primary_identity,

            "Original Primary Identity":
                record.original_primary_identity,

            "Original Record":
                record.record,
        }

        for record in inherited
    )


# ==========================================================
# 26. PUBLIC MODULE INTERFACE
# ==========================================================

__all__ = [
    "RECORD_GROUPING_VERSION",
    "MAX_GROUPING_RECORDS",
    "RecordGroupingError",
    "GroupingIntegrityError",
    "AssignmentStatus",
    "ItemIdentityStatus",
    "TransactionPresence",
    "RecordGroupingOptions",
    "GroupedRecord",
    "TransactionGroup",
    "WorkbookGroupingResult",
    "TransactionGroupPair",
    "RecordGroupingResult",
    "classify_original_records",
    "group_workbook_records",
    "build_transaction_pairs",
    "build_record_grouping",
    "verify_workbook_grouping_coverage",
    "verify_complete_grouping_coverage",
    "select_transaction_pairs",
    "get_identity_display_text",
    "get_transaction_options",
    "get_workbook_grouping_summary",
    "get_grouping_summary",
    "get_transaction_group_preview",
    "get_unassigned_record_preview",
    "get_inherited_record_preview",
]
