
"""
Independent Data Comparison Integrity Validator.

Version: 1.0.0

Responsibilities:
    - Verify original three-workbook provenance.
    - Reconstruct mapping authorization.
    - Independently reconstruct transaction assignments.
    - Verify complete physical source record accounting.
    - Independently verify duplicate matching correspondence.
    - Recalculate mapped field differences from original cells.
    - Independently calculate exact aggregate arithmetic.
    - Verify aggregate source contribution classifications.
    - Verify pipeline metadata using supplementary fresh replay.
    - Construct immutable integrity verification reports.
    - Reject premature or fabricated integrity reports.
    - Revalidate before authorizing future report export.

The original Excel bytes are supplied explicitly by the caller.
They are not written to disk or retained in a permanent history.

Integrity verification establishes comparison correctness.
It does not establish the business correctness of ERP data.

Shared dependencies:
    The established Excel reader and typed cell interpretation
    primitives are reused. Consequently, this module is not an
    independent implementation of Excel parsing itself.

Security:
    Python objects are not tamper-proof security credentials.
    Export authorization requires fresh verification against
    original input provenance.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, replace
from decimal import Decimal
from typing import Callable

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookRole,
    CellKind,
    ValueComparisonType,
    AggregationMethod,
    FieldStatus,
    MatchStatus,
    ComparisonStatus,
    IntegrityCheck,
    IntegrityReport,
    ValidationFinding,
    ValidationSeverity,
    ComparisonResult,
)

from core.data_comparison.excel_reader import (
    calculate_fingerprint,
)

from core.data_comparison.column_mapper import (
    authorize_mapping_plan,
)

from core.data_comparison.value_comparator import (
    build_identity_component,
    get_comparison_component,
    get_decimal_value,
    compare_cells,
)

from core.data_comparison.comparison_engine import (
    ComparisonExecution,
    load_comparison_workbooks,
    execute_comparison,
    verify_pipeline_coverage,
)

from core.data_comparison import aggregation_engine


# ==========================================================
# 1. CONSTANTS AND EXCEPTIONS
# ==========================================================

VALIDATOR_VERSION = "1.0.0"

ZERO = Decimal("0")

MAX_VERIFICATION_RECORDS = 500_000

MAX_VERIFICATION_ARITHMETIC_DIGITS = 100_000


class ComparisonValidationError(DataComparisonError):
    """Invalid verification request."""


class IndependentVerificationError(ComparisonValidationError):
    """An independently reconstructed invariant failed."""


class ExportAuthorizationError(ComparisonValidationError):
    """The comparison is not authorized for report export."""


def require(condition, message):

    if not condition:

        raise IndependentVerificationError(message)


# ==========================================================
# 2. ORIGINAL SOURCE PROVENANCE
# ==========================================================

@dataclass(frozen=True, slots=True)
class VerificationSource:
    """
    Original uploaded Excel content and extraction settings.

    Header and data-start rows refer to physical Excel rows.
    """

    content: bytes

    filename: str

    sheet_name: str

    header_row: int = 1

    data_start_row: int | None = None

    def __post_init__(self):

        if not isinstance(self.content, bytes):

            raise ComparisonValidationError(
                "Original workbook content must be bytes."
            )

        if not self.content:

            raise ComparisonValidationError(
                "Original workbook content is empty."
            )

        for value in (self.filename, self.sheet_name):

            if not isinstance(value, str) or not value.strip():

                raise ComparisonValidationError(
                    "Workbook filename and worksheet are required."
                )

        if type(self.header_row) is not int:

            raise ComparisonValidationError(
                "Header row must be an integer."
            )

        if not 1 <= self.header_row < 1_048_576:

            raise ComparisonValidationError(
                "Header row is outside the supported Excel range."
            )

        if self.data_start_row is not None:

            if (
                type(self.data_start_row) is not int
                or self.data_start_row <= self.header_row
                or self.data_start_row > 1_048_576
            ):

                raise ComparisonValidationError(
                    "Invalid original data starting row."
                )

    @property
    def fingerprint(self):

        return calculate_fingerprint(self.content)


@dataclass(frozen=True, slots=True)
class ComparisonProvenance:

    old: VerificationSource

    new: VerificationSource

    mapping: VerificationSource

    mapping_old_column: int = 1

    mapping_new_column: int = 2

    def __post_init__(self):

        for source in (self.old, self.new, self.mapping):

            if not isinstance(source, VerificationSource):

                raise ComparisonValidationError(
                    "Invalid original workbook provenance."
                )

        for column in (
            self.mapping_old_column,
            self.mapping_new_column,
        ):

            if (
                type(column) is not int
                or not 1 <= column <= 16_384
            ):

                raise ComparisonValidationError(
                    "Invalid physical mapping column."
                )

        if self.mapping_old_column == self.mapping_new_column:

            raise ComparisonValidationError(
                "Old and new mapping columns must be distinct."
            )


# ==========================================================
# 3. VERIFICATION RESULT WRAPPER
# ==========================================================

@dataclass(frozen=True, slots=True)
class VerificationOutcome:
    """
    A verification outcome is an inspection result.

    It is not a transferable authorization credential.
    """

    report: IntegrityReport

    result: ComparisonResult

    @property
    def integrity_verified(self):

        return self.report.integrity_verified

    @property
    def status(self):

        return self.result.status

    @property
    def can_export_report(self):

        return (
            self.integrity_verified
            and self.result.can_export_report
        )


# ==========================================================
# 4. INPUT VALIDATION
# ==========================================================

def validate_request(execution, provenance):

    if not isinstance(execution, ComparisonExecution):

        raise ComparisonValidationError(
            "A complete comparison execution is required."
        )

    if not isinstance(provenance, ComparisonProvenance):

        raise ComparisonValidationError(
            "Complete original workbook provenance is required."
        )

    if (
        execution.workbooks.total_original_records
        > MAX_VERIFICATION_RECORDS
    ):

        raise ComparisonValidationError(
            "Original record count exceeds verification limit."
        )


# ==========================================================
# 5. SOURCE RECONSTRUCTION
# ==========================================================

def reconstruct_original_workbooks(execution, provenance):

    config = execution.config

    require(
        provenance.mapping_old_column
        == config.mapping_old_column,

        "Original old mapping column differs from configuration.",
    )

    require(
        provenance.mapping_new_column
        == config.mapping_new_column,

        "Original new mapping column differs from configuration.",
    )

    for source, original in (
        (provenance.old, execution.workbooks.old_data),
        (provenance.new, execution.workbooks.new_data),
        (provenance.mapping, execution.workbooks.mapping_data),
    ):

        reference = original.reference

        require(
            bool(reference.fingerprint),

            "Original workbook fingerprint is unavailable.",
        )

        require(
            source.fingerprint == reference.fingerprint,

            "Original workbook fingerprint differs.",
        )

        require(
            source.filename == reference.filename,

            "Original workbook filename differs.",
        )

        require(
            source.sheet_name == reference.sheet_name,

            "Original worksheet differs.",
        )

        require(
            source.header_row == reference.header_row,

            "Original header row differs.",
        )

        start = (
            source.data_start_row
            if source.data_start_row is not None
            else source.header_row + 1
        )

        require(
            start == reference.data_start_row,

            "Original data starting row differs.",
        )

    reconstructed = load_comparison_workbooks(
        provenance.old.content,
        provenance.old.filename,
        provenance.old.sheet_name,

        provenance.new.content,
        provenance.new.filename,
        provenance.new.sheet_name,

        provenance.mapping.content,
        provenance.mapping.filename,
        provenance.mapping.sheet_name,

        old_header_row=provenance.old.header_row,

        old_data_start_row=provenance.old.data_start_row,

        new_header_row=provenance.new.header_row,

        new_data_start_row=provenance.new.data_start_row,

        mapping_header_row=provenance.mapping.header_row,

        mapping_data_start_row=(
            provenance.mapping.data_start_row
        ),

        mapping_old_column=provenance.mapping_old_column,

        mapping_new_column=provenance.mapping_new_column,
    )

    require(
        reconstructed == execution.workbooks,

        "Reconstructed original workbook data differs.",
    )

    return reconstructed


# ==========================================================
# 6. INDEPENDENT MAPPING COLUMN RESOLUTION
# ==========================================================

def normalize_header(value, config):

    if not isinstance(value, str):

        return ""

    if config.trim_header_whitespace:

        value = value.strip()

    if not config.case_sensitive_headers:

        value = value.casefold()

    return value


def resolve_original_mapping_column(
    workbook,
    name,
    physical_position,
    config,
):
    """
    Independently resolve an original mapping reference.

    An explicitly configured physical position must agree
    with any supplied header name.
    """

    normalized = normalize_header(name, config)

    if physical_position is not None:

        candidates = [
            column
            for column in workbook.columns
            if column.excel_column == physical_position
        ]

        if len(candidates) != 1:

            return None

        candidate = candidates[0]

        if normalized:

            if normalize_header(candidate.name, config) != normalized:

                return None

        return candidate

    if not normalized:

        return None

    candidates = [
        column
        for column in workbook.columns
        if normalize_header(column.name, config) == normalized
    ]

    if len(candidates) != 1:

        return None

    return candidates[0]


def verify_mapping_authorization(execution, reconstructed):

    config = execution.config

    plan = execution.mapping_plan

    # Supplementary authorization checks existing detailed
    # mapping conflict, rule and finding policies.

    authorized = authorize_mapping_plan(
        reconstructed.old_data,
        reconstructed.new_data,
        reconstructed.mapping_data,
        config,
        plan=plan,
        require_all_mappings=(
            execution.preparation.require_all_mappings
        ),
    )

    require(
        authorized == plan,

        "Fresh mapping authorization differs.",
    )

    independently_resolved = set()

    for mapping in reconstructed.mapping_data.mappings:

        old_column = resolve_original_mapping_column(
            reconstructed.old_data,
            mapping.old_column_name,
            mapping.old_excel_column,
            config,
        )

        new_column = resolve_original_mapping_column(
            reconstructed.new_data,
            mapping.new_column_name,
            mapping.new_excel_column,
            config,
        )

        if old_column is None or new_column is None:

            continue

        independently_resolved.add(
            (
                old_column.excel_column,
                new_column.excel_column,
            )
        )

    actual_pairs = {
        (
            mapped.old_column.excel_column,
            mapped.new_column.excel_column,
        )

        for mapped in plan.mappings

        if mapped.is_resolved
    }

    require(
        actual_pairs == independently_resolved,

        "Independently resolved mapping pairs differ.",
    )

    require(
        len(actual_pairs) == plan.resolved_count,

        "Duplicate resolved field mapping detected.",
    )

    identity_pairs = (
        config.primary_key,
        *((config.item_key,) if config.item_key else ()),
        *config.line_identity_columns,
    )

    explicit_rules = {
        (
            rule.column_pair.old_excel_column,
            rule.column_pair.new_excel_column,
        ): rule

        for rule in config.field_rules
    }

    identity_types = {
        (
            pair.old_excel_column,
            pair.new_excel_column,
        ): pair.comparison_type

        for pair in identity_pairs
    }

    for mapped in plan.mappings:

        if not mapped.is_resolved:

            continue

        pair = (
            mapped.old_column.excel_column,
            mapped.new_column.excel_column,
        )

        if pair in explicit_rules:

            require(
                mapped.rule == explicit_rules[pair],

                "Authorized field comparison rule differs.",
            )

        else:

            require(
                mapped.rule.comparison_type
                == identity_types.get(
                    pair,
                    ValueComparisonType.EXACT,
                ),

                "Default field comparison type differs.",
            )

            require(
                mapped.rule.numeric_tolerance == ZERO,

                "Unexpected implicit numerical tolerance.",
            )

            require(
                mapped.rule.aggregation_method
                == AggregationMethod.NONE,

                "Unexpected implicit aggregation rule.",
            )


# ==========================================================
# 7. INDEPENDENT TYPED IDENTITY EXTRACTION
# ==========================================================

def physical_column(pair, role):

    if role == WorkbookRole.OLD:

        return pair.old_excel_column

    return pair.new_excel_column


def original_cell(workbook, record, column):

    return record.cells[
        workbook.get_column_index(column)
    ]


def missing_cell(cell):

    if cell.is_protected:

        return False

    return (
        cell.is_blank

        or (
            isinstance(cell.value, str)
            and not cell.value.strip()
        )
    )


def extract_identity(workbook, record, pairs):

    if not pairs:

        return (), "Not Configured"

    components = []

    has_missing = False

    has_invalid = False

    for pair in pairs:

        cell = original_cell(
            workbook,
            record,
            physical_column(
                pair,
                workbook.reference.role,
            ),
        )

        if missing_cell(cell):

            has_missing = True

            continue

        try:

            component = build_identity_component(
                cell,
                pair.comparison_type,
            )

        except DataComparisonError:

            has_invalid = True

            continue

        components.append(component)

    if has_invalid:

        return None, "Invalid"

    if has_missing:

        return None, "Missing"

    return tuple(components), "Valid"


@dataclass(frozen=True, slots=True)
class ExpectedAssignment:

    record: object

    primary_identity: tuple | None

    original_primary_identity: tuple | None

    assignment_status: str

    inherited_parent_row: int | None

    item_identity: tuple | None

    item_status: str

    line_identity: tuple | None

    line_status: str

    @property
    def matching_key(self):

        if self.primary_identity is None:

            return None

        if self.item_status in ("Missing", "Invalid"):

            return None

        if self.line_status in ("Missing", "Invalid"):

            return None

        return (
            self.item_identity or (),
            self.line_identity or (),
        )


# ==========================================================
# 8. INDEPENDENT GROUPING AND INHERITANCE
# ==========================================================

def reconstruct_assignments(workbook, config):

    role = workbook.reference.role

    inheritance_enabled = (
        config.inherit_old_parent_id

        if role == WorkbookRole.OLD

        else config.inherit_new_parent_id
    )

    parent_identity = None

    parent_row = None

    previous_row = None

    assignments = {}

    for record in workbook.records:

        if (
            previous_row is not None
            and record.excel_row != previous_row + 1
        ):

            parent_identity = None

            parent_row = None

        previous_row = record.excel_row

        if record.is_blank:

            parent_identity = None

            parent_row = None

            assignments[record.excel_row] = ExpectedAssignment(
                record,

                None,
                None,

                "Blank Row",

                None,

                None,
                "Not Configured",

                None,
                "Not Configured",
            )

            continue

        primary_cell = original_cell(
            workbook,
            record,
            physical_column(config.primary_key, role),
        )

        original_primary, primary_status = extract_identity(
            workbook,
            record,
            (config.primary_key,),
        )

        effective = None

        inherited_row = None

        if primary_status == "Valid":

            effective = original_primary

            parent_identity = effective

            parent_row = record.excel_row

            assignment_status = "Assigned"

        elif (
            primary_cell.is_blank

            and inheritance_enabled

            and parent_identity is not None
        ):

            effective = parent_identity

            inherited_row = parent_row

            assignment_status = "Inherited"

        else:

            assignment_status = (
                "Missing Primary ID"

                if primary_status == "Missing"

                else "Invalid Primary ID"
            )

            parent_identity = None

            parent_row = None

        item_identity, item_status = extract_identity(
            workbook,
            record,

            (config.item_key,)

            if config.item_key is not None

            else (),
        )

        line_identity, line_status = extract_identity(
            workbook,
            record,
            config.line_identity_columns,
        )

        assignments[record.excel_row] = ExpectedAssignment(
            record=record,

            primary_identity=effective,

            original_primary_identity=original_primary,

            assignment_status=assignment_status,

            inherited_parent_row=inherited_row,

            item_identity=item_identity or None,

            item_status=item_status,

            line_identity=line_identity or None,

            line_status=line_status,
        )

    return assignments


def verify_grouping_side(
    workbook,
    grouping,
    expected,
    config,
):

    role = workbook.reference.role

    expected_inheritance = (
        config.inherit_old_parent_id

        if role == WorkbookRole.OLD

        else config.inherit_new_parent_id
    )

    require(
        grouping.inheritance_enabled == expected_inheritance,

        "Grouping inheritance option differs.",
    )

    require(
        grouping.primary_key == config.primary_key

        and grouping.item_key == config.item_key

        and (
            grouping.line_identity_columns
            == config.line_identity_columns
        ),

        "Grouping identity configuration differs.",
    )

    expected_groups = {}

    expected_unassigned = []

    for row, assignment in expected.items():

        if assignment.primary_identity is None:

            expected_unassigned.append(row)

        else:

            expected_groups.setdefault(
                assignment.primary_identity,
                [],
            ).append(row)

    actual_groups = {
        group.identity: tuple(
            record.excel_row
            for record in group.records
        )

        for group in grouping.groups
    }

    require(
        len(actual_groups) == len(grouping.groups),

        "Duplicate transaction grouping detected.",
    )

    require(
        tuple(actual_groups) == tuple(expected_groups),

        "Original transaction identity sequence differs.",
    )

    require(
        actual_groups == {
            identity: tuple(rows)

            for identity, rows in expected_groups.items()
        },

        "Original transaction group membership differs.",
    )

    require(
        tuple(
            record.excel_row

            for record in grouping.unassigned_records
        ) == tuple(expected_unassigned),

        "Original unassigned row sequence differs.",
    )

    all_records = [
        record

        for group in grouping.groups

        for record in group.records
    ]

    all_records.extend(grouping.unassigned_records)

    require(
        len(all_records) == len(expected),

        "Grouping record coverage differs.",
    )

    for record in all_records:

        assignment = expected[record.excel_row]

        require(
            record.record is assignment.record,

            "Grouping does not retain the original source object.",
        )

        require(
            record.role == role,

            "Grouping source role differs.",
        )

        require(
            record.primary_identity
            == assignment.primary_identity,

            "Effective primary identity differs.",
        )

        require(
            record.original_primary_identity
            == assignment.original_primary_identity,

            "Original primary identity differs.",
        )

        require(
            record.assignment_status.value
            == assignment.assignment_status,

            "Original record assignment status differs.",
        )

        require(
            record.inherited_from_excel_row
            == assignment.inherited_parent_row,

            "Inherited original parent row differs.",
        )

        require(
            record.item_identity == assignment.item_identity

            and record.item_identity_status.value
            == assignment.item_status,

            "Original item identity classification differs.",
        )

        require(
            record.line_identity == assignment.line_identity

            and record.line_identity_status.value
            == assignment.line_status,

            "Original line identity classification differs.",
        )

    return expected_groups


# ==========================================================
# 9. INDEPENDENT ORIGINAL RECORD ACCOUNTING
# ==========================================================

def selected_transaction_identities(execution, old, new):

    union = tuple(
        dict.fromkeys(
            assignment.primary_identity

            for assignments in (old, new)

            for assignment in assignments.values()

            if assignment.primary_identity is not None
        )
    )

    if execution.config.is_sheet_comparison:

        return union

    selected = execution.config.selected_identity

    require(
        selected in union,

        "Selected original transaction does not exist.",
    )

    return (selected,)


def verify_original_record_model(
    model,
    expected,
    role,
):

    assignment = expected[model.excel_row]

    require(
        model.record is assignment.record,

        "Comparison does not retain the original source object.",
    )

    require(
        model.role == role,

        "Comparison original source role differs.",
    )

    require(
        model.transaction_identity
        == assignment.primary_identity,

        "Comparison effective primary identity differs.",
    )

    require(
        model.item_identity
        == (assignment.item_identity or ()),

        "Comparison item identity differs.",
    )

    require(
        model.line_identity
        == (assignment.line_identity or ()),

        "Comparison line identity differs.",
    )

    require(
        model.inherited_parent_row
        == assignment.inherited_parent_row,

        "Comparison inherited parent reference differs.",
    )


def verify_source_accounting(
    execution,
    old_expected,
    new_expected,
):

    selected = selected_transaction_identities(
        execution,
        old_expected,
        new_expected,
    )

    require(
        tuple(
            transaction.identity

            for transaction in execution.result.transactions
        ) == selected,

        "Comparison transaction scope differs.",
    )

    for role, expected, unassigned, unselected in (
        (
            WorkbookRole.OLD,
            old_expected,
            execution.result.old_unassigned_records,
            execution.old_unselected_records,
        ),
        (
            WorkbookRole.NEW,
            new_expected,
            execution.result.new_unassigned_records,
            execution.new_unselected_records,
        ),
    ):

        actual = {}

        def register(model, category):

            row = model.excel_row

            require(
                row in expected,

                "Unknown original physical row detected.",
            )

            require(
                row not in actual,

                "Original physical row was reused.",
            )

            verify_original_record_model(
                model,
                expected,
                role,
            )

            actual[row] = category

        for transaction in execution.result.transactions:

            for match in transaction.record_matches:

                record = (
                    match.old_record

                    if role == WorkbookRole.OLD

                    else match.new_record
                )

                if record is None:

                    continue

                require(
                    record.transaction_identity
                    == transaction.identity,

                    "Record assigned to incorrect transaction.",
                )

                register(record, "Compared")

        for record in unassigned:

            register(record, "Unassigned")

        for record in unselected:

            register(record, "Unselected")

        independently_expected = {}

        for row, assignment in expected.items():

            if assignment.primary_identity is None:

                category = "Unassigned"

            elif assignment.primary_identity in selected:

                category = "Compared"

            else:

                category = "Unselected"

            independently_expected[row] = category

        require(
            actual == independently_expected,

            "Independent source row accounting differs.",
        )


# ==========================================================
# 10. ORIGINAL MAPPED VALUE SIGNATURES
# ==========================================================

def resolved_mappings(execution):

    return tuple(
        mapping

        for mapping in execution.mapping_plan.mappings

        if mapping.is_resolved
    )


def mapped_identity_flag(config, pair):

    identities = (
        config.primary_key,
        *((config.item_key,) if config.item_key else ()),
        *config.line_identity_columns,
    )

    return any(
        identity.old_excel_column == pair.old_excel_column

        and identity.new_excel_column == pair.new_excel_column

        for identity in identities
    )


def independent_signature(
    workbook,
    record,
    mappings,
    config,
):

    components = []

    for mapping in mappings:

        pair = mapping.rule.column_pair

        cell = original_cell(
            workbook,
            record,
            physical_column(
                pair,
                workbook.reference.role,
            ),
        )

        try:

            component = get_comparison_component(
                cell,

                mapping.rule.comparison_type,

                identifier=mapped_identity_flag(
                    config,
                    pair,
                ),
            )

        except DataComparisonError:

            return None

        components.append(component)

    return tuple(components)


# ==========================================================
# 11. INDEPENDENT DUPLICATE MATCHING VERIFICATION
# ==========================================================

def verify_matching_decisions(
    execution,
    old_expected,
    new_expected,
):
    """
    Verify correspondence independently of existing pairing.

    For complete identity buckets:
        - Reconstruct the maximum exact-signature multiplicity.
        - Remove exact occurrences.
        - Allow only a unique one-to-one residual pair.
        - Keep unresolved multiple candidates ambiguous.

    Equal mapped duplicates are interchangeable for
    correspondence purposes; original row objects still
    require exact physical accounting.

    Incomplete identity policies receive additional fresh
    replay verification.
    """

    mappings = resolved_mappings(execution)

    config = execution.config

    old_workbook = execution.workbooks.old_data

    new_workbook = execution.workbooks.new_data

    for transaction in execution.result.transactions:

        transaction_id = transaction.identity

        old_rows = {
            row: assignment

            for row, assignment in old_expected.items()

            if assignment.primary_identity == transaction_id
        }

        new_rows = {
            row: assignment

            for row, assignment in new_expected.items()

            if assignment.primary_identity == transaction_id
        }

        old_buckets = defaultdict(dict)

        new_buckets = defaultdict(dict)

        old_incomplete = False

        new_incomplete = False

        for row, assignment in old_rows.items():

            if assignment.matching_key is None:

                old_incomplete = True

                continue

            old_buckets[assignment.matching_key][row] = (
                independent_signature(
                    old_workbook,
                    assignment.record,
                    mappings,
                    config,
                )
            )

        for row, assignment in new_rows.items():

            if assignment.matching_key is None:

                new_incomplete = True

                continue

            new_buckets[assignment.matching_key][row] = (
                independent_signature(
                    new_workbook,
                    assignment.record,
                    mappings,
                    config,
                )
            )

        actual_pairs = defaultdict(list)

        actual_old_single = {}

        actual_new_single = {}

        for match in transaction.record_matches:

            old = match.old_record

            new = match.new_record

            if old is not None and new is not None:

                old_key = old_rows[old.excel_row].matching_key

                new_key = new_rows[new.excel_row].matching_key

                require(
                    old_key is not None

                    and new_key is not None

                    and old_key == new_key,

                    "Paired records have incompatible identities.",
                )

                actual_pairs[old_key].append(
                    (
                        old.excel_row,
                        new.excel_row,
                        match,
                    )
                )

            elif old is not None:

                actual_old_single[old.excel_row] = match.status

            elif new is not None:

                actual_new_single[new.excel_row] = match.status

            else:

                raise IndependentVerificationError(
                    "Empty comparison record detected."
                )

        keys = set(old_buckets) | set(new_buckets)

        for key in keys:

            old_signatures = old_buckets.get(key, {})

            new_signatures = new_buckets.get(key, {})

            old_counter = Counter(
                value

                for value in old_signatures.values()

                if value is not None
            )

            new_counter = Counter(
                value

                for value in new_signatures.values()

                if value is not None
            )

            expected_exact = old_counter & new_counter

            actual_exact = Counter()

            residual_pairs = []

            paired_old = set()

            paired_new = set()

            for old_row, new_row, match in actual_pairs[key]:

                old_signature = old_signatures[old_row]

                new_signature = new_signatures[new_row]

                if (
                    old_signature is not None

                    and old_signature == new_signature

                    and match.status == MatchStatus.MATCHED
                ):

                    actual_exact[old_signature] += 1

                    paired_old.add(old_row)

                    paired_new.add(new_row)

                else:

                    residual_pairs.append(
                        (old_row, new_row, match)
                    )

            require(
                actual_exact == expected_exact,

                "Exact duplicate signature multiplicity differs.",
            )

            old_remaining = set(old_signatures) - paired_old

            new_remaining = set(new_signatures) - paired_new

            if residual_pairs:

                require(
                    len(residual_pairs) == 1

                    and len(old_remaining) == 1

                    and len(new_remaining) == 1,

                    "Arbitrary residual duplicate pairing detected.",
                )

                old_row, new_row, _ = residual_pairs[0]

                require(
                    old_row in old_remaining

                    and new_row in new_remaining,

                    "Residual pair uses incorrect original rows.",
                )

                old_remaining.remove(old_row)

                new_remaining.remove(new_row)

            elif (
                len(old_remaining) == 1

                and len(new_remaining) == 1

                and not old_incomplete

                and not new_incomplete
            ):

                raise IndependentVerificationError(
                    "Unique residual correspondence was omitted."
                )

            for row in old_remaining:

                actual_status = actual_old_single.get(row)

                if new_remaining:

                    require(
                        actual_status == MatchStatus.AMBIGUOUS,

                        "Unresolved old candidates were not ambiguous.",
                    )

                elif not new_incomplete:

                    require(
                        actual_status == MatchStatus.MISSING_IN_NEW,

                        "Missing original record classification differs.",
                    )

                else:

                    require(
                        actual_status in (
                            MatchStatus.AMBIGUOUS,
                            MatchStatus.MISSING_IN_NEW,
                            MatchStatus.NOT_COMPARABLE,
                        ),

                        "Invalid incomplete-identity classification.",
                    )

            for row in new_remaining:

                actual_status = actual_new_single.get(row)

                if old_remaining:

                    require(
                        actual_status == MatchStatus.AMBIGUOUS,

                        "Unresolved new candidates were not ambiguous.",
                    )

                elif not old_incomplete:

                    require(
                        actual_status == MatchStatus.EXTRA_IN_NEW,

                        "Additional original record classification differs.",
                    )

                else:

                    require(
                        actual_status in (
                            MatchStatus.AMBIGUOUS,
                            MatchStatus.EXTRA_IN_NEW,
                            MatchStatus.NOT_COMPARABLE,
                        ),

                        "Invalid incomplete-identity classification.",
                    )

        for row, assignment in old_rows.items():

            if assignment.matching_key is None:

                require(
                    actual_old_single.get(row) in (
                        MatchStatus.AMBIGUOUS,
                        MatchStatus.NOT_COMPARABLE,
                    ),

                    "Incomplete old identity was not retained for review.",
                )

        for row, assignment in new_rows.items():

            if assignment.matching_key is None:

                require(
                    actual_new_single.get(row) in (
                        MatchStatus.AMBIGUOUS,
                        MatchStatus.NOT_COMPARABLE,
                    ),

                    "Incomplete new identity was not retained for review.",
                )


# ==========================================================
# 12. INDEPENDENT FIELD DIFFERENCE VERIFICATION
# ==========================================================

def verify_mapped_field_values(execution):

    mappings = resolved_mappings(execution)

    config = execution.config

    old_workbook = execution.workbooks.old_data

    new_workbook = execution.workbooks.new_data

    for transaction in execution.result.transactions:

        for match in transaction.record_matches:

            if (
                match.old_record is None

                or match.new_record is None
            ):

                require(
                    match.fields == (),

                    "Unpaired record contains fabricated field results.",
                )

                continue

            expected_pairs = {
                (
                    mapping.old_column.excel_column,
                    mapping.new_column.excel_column,
                ): mapping

                for mapping in mappings
            }

            actual_pairs = {}

            for field in match.fields:

                pair = (
                    field.old_column.excel_column,
                    field.new_column.excel_column,
                )

                require(
                    pair in expected_pairs

                    and pair not in actual_pairs,

                    "Unauthorized or duplicate field comparison.",
                )

                actual_pairs[pair] = field

            require(
                set(actual_pairs) == set(expected_pairs),

                "Mapped field comparison coverage differs.",
            )

            statuses = []

            for pair, mapping in expected_pairs.items():

                field = actual_pairs[pair]

                old_cell = original_cell(
                    old_workbook,

                    match.old_record.record,

                    pair[0],
                )

                new_cell = original_cell(
                    new_workbook,

                    match.new_record.record,

                    pair[1],
                )

                require(
                    field.old_cell is old_cell

                    and field.new_cell is new_cell,

                    "Field result does not reference original source cells.",
                )

                require(
                    field.old_column == mapping.old_column

                    and field.new_column == mapping.new_column,

                    "Field column metadata differs.",
                )

                # Recalculate using the shared low-level
                # typed comparison policy. No stored field
                # result is used to determine the expected
                # status or difference.

                expected = compare_cells(
                    old_cell,
                    new_cell,

                    comparison_type=(
                        mapping.rule.comparison_type
                    ),

                    numeric_tolerance=(
                        mapping.rule.numeric_tolerance
                    ),

                    identifier=mapped_identity_flag(
                        config,
                        mapping.rule.column_pair,
                    ),
                )

                require(
                    field.status == expected.status,

                    "Recalculated mapped field status differs.",
                )

                require(
                    field.numeric_difference
                    == expected.numeric_difference,

                    "Recalculated mapped numerical difference differs.",
                )

                # Independently check arithmetic whenever
                # the shared comparison policy provides a
                # numerical difference.

                if expected.numeric_difference is not None:

                    old_decimal = get_decimal_value(
                        old_cell,

                        allow_numeric_text=(
                            mapping.rule.comparison_type
                            == ValueComparisonType.NUMERIC
                        ),
                    )

                    new_decimal = get_decimal_value(
                        new_cell,

                        allow_numeric_text=(
                            mapping.rule.comparison_type
                            == ValueComparisonType.NUMERIC
                        ),
                    )

                    independently_calculated = (
                        independent_decimal_difference(
                            old_decimal,
                            new_decimal,
                        )
                    )

                    require(
                        field.numeric_difference
                        == independently_calculated,

                        "Independent numerical field arithmetic differs.",
                    )

                statuses.append(expected.status)

            if not statuses or FieldStatus.NOT_COMPARABLE in statuses:

                expected_status = MatchStatus.NOT_COMPARABLE

            elif FieldStatus.MISMATCHED in statuses:

                expected_status = MatchStatus.MISMATCHED

            elif FieldStatus.WITHIN_TOLERANCE in statuses:

                expected_status = MatchStatus.WITHIN_TOLERANCE

            else:

                expected_status = MatchStatus.MATCHED

            require(
                match.status == expected_status,

                "Independent paired record status differs.",
            )


# ==========================================================
# 13. INDEPENDENT EXACT DECIMAL ARITHMETIC
# ==========================================================

def decimal_coefficient(value):
    """
    Represent a Decimal as a signed integer coefficient
    and base-10 exponent.

    No Decimal context arithmetic is used.
    """

    require(
        isinstance(value, Decimal)

        and value.is_finite(),

        "Invalid independent arithmetic operand.",
    )

    parts = value.as_tuple()

    require(
        len(parts.digits)
        <= MAX_VERIFICATION_ARITHMETIC_DIGITS,

        "Independent coefficient safety limit exceeded.",
    )

    require(
        abs(parts.exponent)
        <= MAX_VERIFICATION_ARITHMETIC_DIGITS,

        "Independent exponent safety limit exceeded.",
    )

    coefficient = 0

    for digit in parts.digits:

        coefficient = coefficient * 10 + digit

    if parts.sign:

        coefficient = -coefficient

    return coefficient, parts.exponent


def decimal_from_coefficient(coefficient, exponent):
    """
    Convert an integer coefficient back into Decimal.

    Decimal(int) is exact and avoids Python's integer
    string conversion digit limit.
    """

    parts = Decimal(abs(coefficient)).as_tuple()

    require(
        len(parts.digits)
        <= MAX_VERIFICATION_ARITHMETIC_DIGITS,

        "Independent result coefficient limit exceeded.",
    )

    return Decimal(
        (
            int(coefficient < 0),

            parts.digits,

            exponent,
        )
    )


def independent_decimal_sum(values):

    if not isinstance(values, tuple) or not values:

        raise IndependentVerificationError(
            "Independent sum requires a nonempty tuple."
        )

    parts = tuple(
        decimal_coefficient(value)

        for value in values
    )

    exponent = min(
        part[1]

        for part in parts
    )

    total = 0

    for coefficient, original_exponent in parts:

        shift = original_exponent - exponent

        require(
            shift <= MAX_VERIFICATION_ARITHMETIC_DIGITS,

            "Independent exponent alignment limit exceeded.",
        )

        if coefficient:

            coefficient_digits = len(
                Decimal(abs(coefficient)).as_tuple().digits
            )

            require(
                coefficient_digits + shift
                <= MAX_VERIFICATION_ARITHMETIC_DIGITS,

                "Independent arithmetic precision limit exceeded.",
            )

        total += coefficient * (10 ** shift)

    return decimal_from_coefficient(
        total,
        exponent,
    )


def independent_decimal_difference(old_value, new_value):

    old_coefficient, old_exponent = decimal_coefficient(
        old_value
    )

    negative_old = decimal_from_coefficient(
        -old_coefficient,

        old_exponent,
    )

    return independent_decimal_sum(
        (
            new_value,

            negative_old,
        )
    )


# ==========================================================
# 14. INDEPENDENT AGGREGATE SIDE RECONSTRUCTION
# ==========================================================

@dataclass(frozen=True, slots=True)
class ExpectedAggregateSide:

    status: str

    value: object

    examined_rows: tuple

    contributing_rows: tuple

    missing_rows: tuple

    invalid_rows: tuple

    comparison_key: object = None


def aggregate_side(
    workbook,
    assignments,
    identity,
    mapping,
):
    """
    Reconstruct aggregate values from original transaction
    rows, regardless of individual matching outcomes.

    Does not call the production aggregate calculation
    or production exact-sum functions.
    """

    rule = mapping.rule

    method = rule.aggregation_method

    comparison_type = rule.comparison_type

    rows = [
        assignment.record

        for assignment in assignments.values()

        if assignment.primary_identity == identity
    ]

    if not rows:

        return ExpectedAggregateSide(
            "ABSENT_TRANSACTION",
            None,
            (),
            (),
            (),
            (),
        )

    examined = []

    contributing = []

    missing = []

    invalid = []

    values = []

    keys = []

    column = physical_column(
        rule.column_pair,

        workbook.reference.role,
    )

    for record in rows:

        row = record.excel_row

        examined.append(row)

        cell = original_cell(
            workbook,
            record,
            column,
        )

        if missing_cell(cell):

            missing.append(row)

            continue

        if cell.is_protected:

            invalid.append(row)

            continue

        try:

            if method == AggregationMethod.COUNT:

                # COUNT means present ordinary values.
                # It does not coerce text to a number.

                if cell.is_numeric:

                    get_decimal_value(
                        cell,
                        allow_numeric_text=False,
                    )

                value = Decimal("1")

                key = None

            elif (
                method == AggregationMethod.SUM

                or comparison_type == ValueComparisonType.NUMERIC
            ):

                value = get_decimal_value(
                    cell,

                    allow_numeric_text=True,
                )

                # Reuse production operand safety limits,
                # not production aggregation calculations.

                aggregation_engine.validate_decimal_value(
                    value
                )

                key = value

            else:

                key = get_comparison_component(
                    cell,

                    comparison_type,

                    identifier=False,
                )

                if cell.is_numeric:

                    value = get_decimal_value(
                        cell,

                        allow_numeric_text=False,
                    )

                    aggregation_engine.validate_decimal_value(
                        value
                    )

                else:

                    value = cell.value

        except DataComparisonError:

            invalid.append(row)

            continue

        contributing.append(row)

        values.append(value)

        keys.append(key)

    status = "VALID"

    value = None

    comparison_key = None

    if invalid:

        status = "INVALID_VALUE"

    elif method == AggregationMethod.COUNT:

        value = Decimal(len(contributing))

        comparison_key = value

    elif method == AggregationMethod.SUM:

        if missing or not values:

            status = "MISSING_VALUE"

        else:

            try:

                value = independent_decimal_sum(
                    tuple(values)
                )

                aggregation_engine.validate_decimal_value(
                    value
                )

                comparison_key = value

            except DataComparisonError:

                status = "ARITHMETIC_ERROR"

                value = None

    elif method == AggregationMethod.CONSISTENT_VALUE:

        if not values:

            status = "MISSING_VALUE"

        elif any(
            key != keys[0]

            for key in keys[1:]
        ):

            status = "INCONSISTENT_VALUE"

        else:

            value = values[0]

            comparison_key = keys[0]

    else:

        raise IndependentVerificationError(
            "Unsupported active aggregation method."
        )

    return ExpectedAggregateSide(
        status=status,

        value=value,

        examined_rows=tuple(examined),

        contributing_rows=tuple(contributing),

        missing_rows=tuple(missing),

        invalid_rows=tuple(invalid),

        comparison_key=comparison_key,
    )


# ==========================================================
# 15. EXACT TYPED AGGREGATE VALUE EQUALITY
# ==========================================================

def equal_aggregate_values(actual, expected):

    if isinstance(expected, Decimal):

        return (
            isinstance(actual, Decimal)

            and actual == expected
        )

    return (
        type(actual) is type(expected)

        and actual == expected
    )


def verify_aggregate_side_audit(
    actual,
    expected,
    role,
):

    require(
        actual.role == role,

        "Aggregate source audit workbook role differs.",
    )

    require(
        actual.status.name == expected.status,

        "Independent aggregate side status differs.",
    )

    require(
        equal_aggregate_values(
            actual.value,
            expected.value,
        ),

        "Independently reconstructed aggregate side value differs.",
    )

    for field in (
        "examined_rows",
        "contributing_rows",
        "missing_rows",
        "invalid_rows",
    ):

        require(
            getattr(actual, field) == getattr(expected, field),

            "Independent aggregate physical row classification differs.",
        )

    require(
        actual.examined_count == len(expected.examined_rows)

        and actual.contributing_count
        == len(expected.contributing_rows)

        and actual.missing_count
        == len(expected.missing_rows)

        and actual.invalid_count
        == len(expected.invalid_rows),

        "Aggregate audit occurrence counts differ.",
    )


# ==========================================================
# 16. INDEPENDENT AGGREGATE COMPARISON
# ==========================================================

def expected_aggregate_comparison(old, new, rule):

    if old.status != "VALID" or new.status != "VALID":

        return FieldStatus.NOT_COMPARABLE, None

    if (
        isinstance(old.value, Decimal)

        and isinstance(new.value, Decimal)
    ):

        difference = independent_decimal_difference(
            old.value,
            new.value,
        )

        if difference.is_zero():

            return FieldStatus.MATCHED, difference

        tolerance = (
            ZERO

            if rule.aggregation_method == AggregationMethod.COUNT

            else rule.numeric_tolerance
        )

        # copy_abs() does not round using ambient context.

        if difference.copy_abs() <= tolerance:

            return FieldStatus.WITHIN_TOLERANCE, difference

        return FieldStatus.MISMATCHED, difference

    if old.comparison_key == new.comparison_key:

        return FieldStatus.MATCHED, None

    return FieldStatus.MISMATCHED, None


# ==========================================================
# 17. COMPLETE INDEPENDENT AGGREGATE VERIFICATION
# ==========================================================

def verify_aggregate_values(
    execution,
    old_expected,
    new_expected,
):

    aggregation = execution.aggregation_result

    active = tuple(
        mapping

        for mapping in resolved_mappings(execution)

        if (
            execution.config.is_voucher_comparison

            and mapping.rule.aggregation_method
            != AggregationMethod.NONE
        )
    )

    require(
        len(aggregation.transaction_audits)
        == len(execution.result.transactions),

        "Aggregate transaction audit coverage differs.",
    )

    for transaction, audit in zip(
        execution.result.transactions,

        aggregation.transaction_audits,

        strict=True,
    ):

        require(
            transaction.identity == audit.identity,

            "Aggregate audit transaction identity differs.",
        )

        require(
            len(transaction.aggregates) == len(active)

            and len(audit.fields) == len(active),

            "Configured aggregate field coverage differs.",
        )

        for mapping, result, field_audit in zip(
            active,

            transaction.aggregates,

            audit.fields,

            strict=True,
        ):

            require(
                result.old_column == mapping.old_column

                and result.new_column == mapping.new_column

                and result.method
                == mapping.rule.aggregation_method,

                "Aggregate field authorization differs.",
            )

            old = aggregate_side(
                execution.workbooks.old_data,

                old_expected,

                transaction.identity,

                mapping,
            )

            new = aggregate_side(
                execution.workbooks.new_data,

                new_expected,

                transaction.identity,

                mapping,
            )

            verify_aggregate_side_audit(
                field_audit.old_audit,

                old,

                WorkbookRole.OLD,
            )

            verify_aggregate_side_audit(
                field_audit.new_audit,

                new,

                WorkbookRole.NEW,
            )

            require(
                equal_aggregate_values(
                    result.old_value,

                    old.value,
                )

                and equal_aggregate_values(
                    result.new_value,

                    new.value,
                ),

                "Independently reconstructed aggregate totals differ.",
            )

            status, difference = expected_aggregate_comparison(
                old,
                new,
                mapping.rule,
            )

            require(
                result.status == status,

                "Independent aggregate comparison status differs.",
            )

            require(
                result.difference == difference,

                "Independent aggregate difference differs.",
            )

            require(
                result.old_contributing_records
                == len(old.contributing_rows)

                and result.new_contributing_records
                == len(new.contributing_rows),

                "Aggregate contributor counts differ.",
            )


# ==========================================================
# 18. SUPPLEMENTARY FRESH PIPELINE REPLAY
# ==========================================================

def verify_fresh_replay(execution, reconstructed):
    """
    Replay the established pipeline from original inputs.

    This is supplementary verification of detailed
    policies and metadata, not the sole verification method.
    """

    replay = execute_comparison(
        reconstructed,

        execution.config,

        require_all_mappings=(
            execution.preparation.require_all_mappings
        ),
    )

    require(
        replay.result == execution.result,

        "Fresh comparison result differs from supplied result.",
    )

    require(
        replay.grouping == execution.grouping,

        "Fresh grouping metadata differs.",
    )

    require(
        replay.old_unselected_records
        == execution.old_unselected_records,

        "Fresh unselected old source metadata differs.",
    )

    require(
        replay.new_unselected_records
        == execution.new_unselected_records,

        "Fresh unselected new source metadata differs.",
    )

    require(
        replay.aggregation_result.transaction_audits
        == execution.aggregation_result.transaction_audits,

        "Fresh aggregate audit metadata differs.",
    )

    require(
        replay.item_matching_result.transactions
        == execution.item_matching_result.transactions,

        "Fresh matching decisions differ.",
    )


# ==========================================================
# 19. INTEGRITY CHECK COLLECTION
# ==========================================================

def perform_check(
    checks,

    code,

    description,

    operation: Callable,
):

    try:

        operation()

    except Exception as error:

        # Fail closed. Unexpected verification exceptions
        # cannot be interpreted as successful verification.
        #
        # Avoid copying arbitrary exception messages into
        # reports because they may contain original values.

        details = (
            str(error)

            if isinstance(error, IndependentVerificationError)

            else f"Verification raised {type(error).__name__}."
        )

        checks.append(
            IntegrityCheck(
                code=code,

                description=description,

                passed=False,

                critical=True,

                details=details,
            )
        )

        return False

    checks.append(
        IntegrityCheck(
            code=code,

            description=description,

            passed=True,

            critical=True,

            details="Verification passed.",
        )
    )

    return True


# ==========================================================
# 20. PREMATURE CERTIFICATION PROTECTION
# ==========================================================

def verify_pending_integrity(execution):

    report = execution.result.integrity_report

    require(
        not report.verification_completed

        and not report.checks

        and not report.findings

        and not execution.result.integrity_verified

        and not execution.result.can_export_report,

        "Supplied execution contains premature integrity certification.",
    )


# ==========================================================
# 21. COMPLETE INDEPENDENT VERIFICATION
# ==========================================================

def verify_comparison(
    execution: ComparisonExecution,

    provenance: ComparisonProvenance,
) -> IntegrityReport:
    """
    Independently verify the supplied pending execution.

    Does not mutate the execution or its original models.
    """

    validate_request(
        execution,
        provenance,
    )

    checks = []

    reconstructed = None

    old_expected = None

    new_expected = None

    def verify_provenance():

        nonlocal reconstructed

        reconstructed = reconstruct_original_workbooks(
            execution,
            provenance,
        )

    def verify_mapping():

        require(
            reconstructed is not None,

            "Original provenance verification is unavailable.",
        )

        verify_mapping_authorization(
            execution,
            reconstructed,
        )

    def verify_grouping():

        nonlocal old_expected, new_expected

        require(
            reconstructed is not None,

            "Original provenance verification is unavailable.",
        )

        # The processing objects are independently checked
        # against the reconstructed original workbook models.
        # Use their original record objects for identity checks.

        old_expected = reconstruct_assignments(
            execution.workbooks.old_data,
            execution.config,
        )

        new_expected = reconstruct_assignments(
            execution.workbooks.new_data,
            execution.config,
        )

        verify_grouping_side(
            execution.workbooks.old_data,

            execution.grouping.old_result,

            old_expected,

            execution.config,
        )

        verify_grouping_side(
            execution.workbooks.new_data,

            execution.grouping.new_result,

            new_expected,

            execution.config,
        )

    def require_assignments():

        require(
            old_expected is not None

            and new_expected is not None,

            "Independent grouping reconstruction is unavailable.",
        )

    def verify_accounting():

        require_assignments()

        verify_source_accounting(
            execution,

            old_expected,

            new_expected,
        )

    def verify_matching():

        require_assignments()

        verify_matching_decisions(
            execution,

            old_expected,

            new_expected,
        )

    def verify_aggregates():

        require_assignments()

        verify_aggregate_values(
            execution,

            old_expected,

            new_expected,
        )

    def verify_replay():

        require(
            reconstructed is not None,

            "Original provenance verification is unavailable.",
        )

        verify_fresh_replay(
            execution,
            reconstructed,
        )

    operations = (
        (
            "PENDING_INTEGRITY",

            "No premature integrity certification",

            lambda: verify_pending_integrity(execution),
        ),
        (
            "SOURCE_PROVENANCE",

            "Original three-workbook provenance",

            verify_provenance,
        ),
        (
            "MAPPING_AUTHORIZATION",

            "Independent mapping column authorization",

            verify_mapping,
        ),
        (
            "GROUPING_AND_INHERITANCE",

            "Independent transaction and inheritance reconstruction",

            verify_grouping,
        ),
        (
            "ORIGINAL_SOURCE_ACCOUNTING",

            "Complete physical original record accounting",

            verify_accounting,
        ),
        (
            "MATCHING_CORRESPONDENCE",

            "Independent duplicate and residual correspondence",

            verify_matching,
        ),
        (
            "MAPPED_FIELD_VALUES",

            "Original mapped cell comparison and arithmetic",

            lambda: verify_mapped_field_values(execution),
        ),
        (
            "VOUCHER_AGGREGATION",

            "Independent aggregate values and source contributions",

            verify_aggregates,
        ),
        (
            "STRUCTURAL_CONSISTENCY",

            "Existing structural pipeline consistency",

            lambda: verify_pipeline_coverage(execution),
        ),
        (
            "FRESH_REPLAY",

            "Supplementary original-input pipeline replay",

            verify_replay,
        ),
    )

    for code, description, operation in operations:

        perform_check(
            checks,

            code,

            description,

            operation,
        )

    findings = tuple(
        ValidationFinding(
            severity=ValidationSeverity.ERROR,

            code=f"INTEGRITY_{check.code}",

            message=(
                "Independent verification failed: "
                + check.description
            ),

            recommendation=(
                "Do not authorize report export. "
                "Inspect the failed integrity check."
            ),
        )

        for check in checks

        if not check.passed
    )

    return IntegrityReport(
        checks=tuple(checks),

        findings=findings,

        verification_completed=True,
    )


# ==========================================================
# 22. CONSTRUCT VERIFIED OR BLOCKED RESULT
# ==========================================================

def certify_comparison(
    execution: ComparisonExecution,

    provenance: ComparisonProvenance,
) -> VerificationOutcome:
    """
    Build a new ComparisonResult with the actual report.

    The original Phase 10 execution remains pending and
    unchanged.

    A failed verification produces a blocked result.
    """

    report = verify_comparison(
        execution,

        provenance,
    )

    findings = tuple(
        finding

        for finding in execution.result.findings

        if finding.code != "INDEPENDENT_VERIFICATION_PENDING"
    )

    result = replace(
        execution.result,

        findings=findings,

        integrity_report=report,
    )

    return VerificationOutcome(
        report=report,

        result=result,
    )


# ==========================================================
# 23. FRESH EXPORT AUTHORIZATION BOUNDARY
# ==========================================================

def authorize_verified_export(
    execution: ComparisonExecution,

    provenance: ComparisonProvenance,

    certified_result: ComparisonResult,
) -> ComparisonResult:
    """
    Verify again immediately before future report export.

    Never authorize using an isolated Boolean flag or
    an externally supplied IntegrityReport alone.

    Phase 12 must export only the newly authorized result
    returned by this function.
    """

    if not isinstance(certified_result, ComparisonResult):

        raise ExportAuthorizationError(
            "Invalid certified comparison result."
        )

    fresh = certify_comparison(
        execution,

        provenance,
    )

    if not fresh.integrity_verified:

        raise ExportAuthorizationError(
            "Fresh independent verification failed."
        )

    if not fresh.can_export_report:

        raise ExportAuthorizationError(
            "Verified result is not eligible for report export."
        )

    if certified_result != fresh.result:

        raise ExportAuthorizationError(
            "Supplied certified result differs from fresh verification."
        )

    return fresh.result


# ==========================================================
# 24. VERIFICATION SUMMARY AND CHECK PREVIEW
# ==========================================================

def get_verification_summary(outcome):

    if not isinstance(outcome, VerificationOutcome):

        raise ComparisonValidationError(
            "Invalid verification outcome."
        )

    report = outcome.report

    return {
        "validator_version": VALIDATOR_VERSION,

        "verification_completed": report.verification_completed,

        "total_checks": report.total_checks,

        "passed_checks": report.passed_checks,

        "failed_checks": report.failed_checks,

        "integrity_verified": outcome.integrity_verified,

        "comparison_status": outcome.status.value,

        "can_export_report": outcome.can_export_report,
    }


def get_integrity_check_preview(report):

    if not isinstance(report, IntegrityReport):

        raise ComparisonValidationError(
            "Invalid integrity report."
        )

    return tuple(
        {
            "Check Code": check.code,

            "Description": check.description,

            "Passed": check.passed,

            "Critical": check.critical,

            "Details": check.details,
        }

        for check in report.checks
    )


# ==========================================================
# 25. PUBLIC INTERFACE
# ==========================================================

__all__ = [
    "VALIDATOR_VERSION",

    "ComparisonValidationError",

    "IndependentVerificationError",

    "ExportAuthorizationError",

    "VerificationSource",

    "ComparisonProvenance",

    "VerificationOutcome",

    "independent_decimal_sum",

    "independent_decimal_difference",

    "verify_comparison",

    "certify_comparison",

    "authorize_verified_export",

    "get_verification_summary",

    "get_integrity_check_preview",
]
