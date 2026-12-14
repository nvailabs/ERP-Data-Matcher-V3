
"""
Permanent automated tests for the Independent Integrity Validator.

Version: 1.0.0

All workbook fixtures are synthetic.
No confidential ERP data or permanent workbook storage is required.

Verification success is intentionally distinguished from
equality of the underlying ERP records.
"""

from collections import Counter
from dataclasses import replace
from decimal import Decimal, localcontext
from io import BytesIO
from time import perf_counter
from types import SimpleNamespace

import pytest

from openpyxl import Workbook

import core.data_comparison.validator as validator
import core.data_comparison.aggregation_engine as aggregation_engine

from core.data_comparison.models import (
    DataComparisonError,
    WorkbookRole,
    ColumnPair,
    ColumnMappingPlan,
    ComparisonConfig,
    ComparisonMode,
    ComparisonStatus,
    FieldComparisonRule,
    ValueComparisonType,
    AggregationMethod,
    FieldStatus,
    MatchStatus,
    MatchMethod,
    RecordMatch,
    IntegrityCheck,
    IntegrityReport,
    ValidationFinding,
    ValidationSeverity,
)

from core.data_comparison.value_comparator import (
    compare_record_fields,
)

from core.data_comparison.comparison_engine import (
    ComparisonExecution,
    load_comparison_workbooks,
    execute_comparison,
    change_comparison_scope,
    get_comparison_summary,
)

from core.data_comparison.validator import (
    VALIDATOR_VERSION,
    ComparisonValidationError,
    IndependentVerificationError,
    ExportAuthorizationError,
    VerificationSource,
    ComparisonProvenance,
    VerificationOutcome,
    independent_decimal_sum,
    independent_decimal_difference,
    verify_comparison,
    certify_comparison,
    authorize_verified_export,
    get_verification_summary,
    get_integrity_check_preview,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

D = Decimal

ZERO = D("0")

SHEET = ComparisonMode.SHEET
VOUCHER = ComparisonMode.VOUCHER

NUMERIC = ValueComparisonType.NUMERIC
EXACT = ValueComparisonType.EXACT
TEXT = ValueComparisonType.TEXT

SUM = AggregationMethod.SUM
COUNT = AggregationMethod.COUNT
CONSISTENT = AggregationMethod.CONSISTENT_VALUE
NONE = AggregationMethod.NONE

FULLY_MATCHED = ComparisonStatus.FULLY_MATCHED
DIFFERENCES_FOUND = ComparisonStatus.DIFFERENCES_FOUND
REVIEW_REQUIRED = ComparisonStatus.REVIEW_REQUIRED
NOT_STARTED = ComparisonStatus.NOT_STARTED
BLOCKED = ComparisonStatus.BLOCKED

CHECK_CODES = (
    "PENDING_INTEGRITY",
    "SOURCE_PROVENANCE",
    "MAPPING_AUTHORIZATION",
    "GROUPING_AND_INHERITANCE",
    "ORIGINAL_SOURCE_ACCOUNTING",
    "MATCHING_CORRESPONDENCE",
    "MAPPED_FIELD_VALUES",
    "VOUCHER_AGGREGATION",
    "STRUCTURAL_CONSISTENCY",
    "FRESH_REPLAY",
)


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def workbook_bytes(rows, sheet_name="Data"):

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name

    stream = BytesIO()

    try:

        for row in rows:
            worksheet.append(row)

        workbook.save(stream)

        return stream.getvalue()

    finally:

        workbook.close()
        stream.close()


def identity(value):

    return (("text", value),)


def make_provenance(
    old_rows,
    new_rows,
    mapping_rows,
):

    return ComparisonProvenance(
        old=VerificationSource(
            workbook_bytes(old_rows),
            "old.xlsx",
            "Data",
        ),

        new=VerificationSource(
            workbook_bytes(new_rows),
            "new.xlsx",
            "Data",
        ),

        mapping=VerificationSource(
            workbook_bytes(mapping_rows),
            "mapping.xlsx",
            "Data",
        ),
    )


def load_original(provenance):

    return load_comparison_workbooks(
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


def make_case(
    old_values=(),
    new_values=(),
    *,
    mode=SHEET,
    method=SUM,
    comparison_type=NUMERIC,
    tolerance=ZERO,
    partial_mapping=False,
    old_rows=None,
    new_rows=None,
    inherit_old=False,
    inherit_new=False,
    selected="PO-1",
    strict=False,
):

    headers = [
        "ID",
        "Item",
        "Value",
        "Remarks",
    ]

    if old_rows is None:

        old_rows = [
            ["PO-1", f"ITEM-{i}", value, "Old"]

            for i, value in enumerate(old_values)
        ]

    if new_rows is None:

        new_rows = [
            ["PO-1", f"ITEM-{i}", value, "New"]

            for i, value in enumerate(new_values)
        ]

    mapping_rows = [
        ["Old", "New"],
        ["Value", "Value"],
    ]

    if partial_mapping:

        mapping_rows.append(
            ["Remarks", "Missing New Header"]
        )

    provenance = make_provenance(
        [headers, *old_rows],
        [headers, *new_rows],
        mapping_rows,
    )

    workbooks = load_original(provenance)

    config = ComparisonConfig(
        mode=mode,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        selected_identity=(
            identity(selected)
            if mode == VOUCHER
            else None
        ),

        inherit_old_parent_id=inherit_old,

        inherit_new_parent_id=inherit_new,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(
                    3,
                    3,
                    comparison_type,
                ),

                numeric_tolerance=tolerance,

                aggregation_method=method,
            ),
        ),
    )

    execution = execute_comparison(
        workbooks,

        config,

        require_all_mappings=strict,
    )

    return SimpleNamespace(
        provenance=provenance,
        workbooks=workbooks,
        config=config,
        execution=execution,
    )


def failed_codes(report):

    return {
        check.code

        for check in report.checks

        if not check.passed
    }


def assert_pending(execution):

    assert not execution.integrity_verified

    assert not execution.can_export_report

    assert not (
        execution.result.integrity_report
        .verification_completed
    )

    assert execution.result.integrity_report.checks == ()

    assert execution.result.integrity_report.findings == ()


def assert_verified(case, expected_status=None):

    original_result = case.execution.result

    outcome = certify_comparison(
        case.execution,
        case.provenance,
    )

    failures = [
        row

        for row in get_integrity_check_preview(
            outcome.report
        )

        if not row["Passed"]
    ]

    assert outcome.integrity_verified, failures

    assert outcome.report.verification_completed

    assert outcome.report.total_checks == 10

    assert outcome.report.passed_checks == 10

    assert outcome.report.failed_checks == 0

    assert tuple(
        check.code
        for check in outcome.report.checks
    ) == CHECK_CODES

    assert all(
        check.critical
        for check in outcome.report.checks
    )

    assert outcome.result.integrity_report == outcome.report

    assert case.execution.result is original_result

    assert_pending(case.execution)

    if expected_status is not None:

        assert outcome.status == expected_status

    return outcome


def assert_blocked(
    case,
    expected_code,
    *,
    execution=None,
    provenance=None,
):

    if execution is None:
        execution = case.execution

    if provenance is None:
        provenance = case.provenance

    outcome = certify_comparison(
        execution,
        provenance,
    )

    assert not outcome.integrity_verified

    assert outcome.report.verification_completed

    assert expected_code in failed_codes(outcome.report)

    assert outcome.status == BLOCKED

    assert not outcome.can_export_report

    assert not outcome.result.can_export_report

    assert any(
        finding.code == f"INTEGRITY_{expected_code}"

        for finding in outcome.report.findings
    )

    return outcome


def first_aggregate(case):

    return case.execution.result.transactions[0].aggregates[0]


def replace_first_transaction(execution, transaction):

    transactions = (
        transaction,
        *execution.result.transactions[1:],
    )

    return replace(
        execution,

        result=replace(
            execution.result,

            transactions=transactions,
        ),
    )


def replace_first_field(execution, field):

    transaction = execution.result.transactions[0]

    match = transaction.record_matches[0]

    changed_match = replace(
        match,

        fields=(
            field,
            *match.fields[1:],
        ),
    )

    changed_transaction = replace(
        transaction,

        record_matches=(
            changed_match,
            *transaction.record_matches[1:],
        ),
    )

    return replace_first_transaction(
        execution,

        changed_transaction,
    )


# ==========================================================
# 3. SHARED SYNTHETIC FIXTURES
# ==========================================================

@pytest.fixture(scope="module")
def exact_case():

    return make_case(
        [100, 200],
        [100, 200],
    )


@pytest.fixture(scope="module")
def different_case():

    return make_case(
        [100],
        [110],
    )


@pytest.fixture(scope="module")
def voucher_case():

    return make_case(
        ["100"],
        ["100.00000000000000000001"],

        mode=VOUCHER,
    )


@pytest.fixture(scope="module")
def ambiguous_case():

    return make_case(
        mode=VOUCHER,

        old_rows=[
            ["PO-1", "A", 10, "Old 1"],
            ["PO-1", "A", 20, "Old 2"],
        ],

        new_rows=[
            ["PO-1", "A", 12, "New 1"],
            ["PO-1", "A", 18, "New 2"],
        ],
    )


@pytest.fixture(scope="module")
def inherited_case():

    return make_case(
        mode=VOUCHER,

        old_rows=[
            ["PO-1", "A", 100, "Parent"],
            [None, "B", 200, "Child"],
            ["PO-2", "C", 900, "Unselected"],
            [None, None, None, None],
            [None, "D", 700, "Orphan"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Parent"],
            [None, "B", 200, "Child"],
            ["PO-2", "C", 999, "Unselected"],
        ],

        inherit_old=True,
        inherit_new=True,
    )


# ==========================================================
# 4. MODULE AND ORIGINAL PROVENANCE MODELS
# ==========================================================

def test_validator_version():

    assert VALIDATOR_VERSION == "1.0.0"


def test_original_provenance_model(exact_case):

    assert isinstance(
        exact_case.provenance,

        ComparisonProvenance,
    )

    assert isinstance(
        exact_case.provenance.old,

        VerificationSource,
    )


def test_original_fingerprints_match_loaded_references(
    exact_case,
):

    for source, workbook in (
        (
            exact_case.provenance.old,
            exact_case.workbooks.old_data,
        ),
        (
            exact_case.provenance.new,
            exact_case.workbooks.new_data,
        ),
        (
            exact_case.provenance.mapping,
            exact_case.workbooks.mapping_data,
        ),
    ):

        assert source.fingerprint == (
            workbook.reference.fingerprint
        )


@pytest.mark.parametrize(
    "value",
    [
        None,
        "",
        "Not bytes",
        bytearray(b"abc"),
        b"",
        100,
    ],
)
def test_invalid_original_content_rejected(value):

    with pytest.raises(ComparisonValidationError):

        VerificationSource(
            value,
            "old.xlsx",
            "Data",
        )


@pytest.mark.parametrize(
    "field",
    ["filename", "sheet_name"],
)
@pytest.mark.parametrize(
    "value",
    [None, "", " ", 100],
)
def test_invalid_original_reference_rejected(
    exact_case,
    field,
    value,
):

    with pytest.raises(ComparisonValidationError):

        replace(
            exact_case.provenance.old,

            **{field: value},
        )


@pytest.mark.parametrize(
    "value",
    [
        None,
        True,
        False,
        0,
        -1,
        1.5,
        "1",
        1_048_576,
        1_048_577,
    ],
)
def test_invalid_source_header_row_rejected(
    exact_case,
    value,
):

    with pytest.raises(ComparisonValidationError):

        replace(
            exact_case.provenance.old,

            header_row=value,
        )


@pytest.mark.parametrize(
    "value",
    [
        True,
        False,
        0,
        1,
        -1,
        "2",
        2.5,
        1_048_577,
    ],
)
def test_invalid_source_data_start_rejected(
    exact_case,
    value,
):

    with pytest.raises(ComparisonValidationError):

        replace(
            exact_case.provenance.old,

            data_start_row=value,
        )


@pytest.mark.parametrize(
    "field",
    ["mapping_old_column", "mapping_new_column"],
)
@pytest.mark.parametrize(
    "value",
    [
        None,
        True,
        False,
        0,
        -1,
        "3",
        3.5,
        16_385,
    ],
)
def test_invalid_mapping_column_rejected(
    exact_case,
    field,
    value,
):

    with pytest.raises(ComparisonValidationError):

        replace(
            exact_case.provenance,

            **{field: value},
        )


def test_identical_mapping_columns_rejected(exact_case):

    with pytest.raises(ComparisonValidationError):

        replace(
            exact_case.provenance,

            mapping_new_column=1,
        )


@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_invalid_source_object_rejected(
    exact_case,
    side,
):

    with pytest.raises(ComparisonValidationError):

        replace(
            exact_case.provenance,

            **{side: None},
        )


# ==========================================================
# 5. INDEPENDENT EXACT DECIMAL ARITHMETIC
# ==========================================================

@pytest.mark.parametrize(
    "values,expected",
    [
        (("0.1", "0.2"), "0.3"),

        (("1", "-1"), "0"),

        (("100.00", "200.000"), "300"),

        (("-100", "-200"), "-300"),

        (("0", "-0", "0.00"), "0"),

        (("1E-20", "2E-20"), "3E-20"),

        (
            ("1E+30", "1E-20", "-1E+30"),
            "1E-20",
        ),

        (
            ("-1E+30", "-1E-20", "1E+30"),
            "-1E-20",
        ),

        (
            ("99999999999999999999", "1"),
            "100000000000000000000",
        ),

        (
            ("100000000000000000000", "1E-20"),
            "100000000000000000000.00000000000000000001",
        ),

        (("1E+10", "1E+10"), "2E+10"),

        (("0.00001", "-0.00002"), "-0.00001"),
    ],
)
@pytest.mark.parametrize(
    "precision",
    [1, 3, 10, 28, 50],
)
def test_independent_sum_exact_under_low_precision(
    values,
    expected,
    precision,
):

    with localcontext() as context:

        context.prec = precision

        original_flags = dict(context.flags)
        original_traps = dict(context.traps)

        result = independent_decimal_sum(
            tuple(D(value) for value in values)
        )

        assert result == D(expected)

        assert context.prec == precision

        assert dict(context.flags) == original_flags

        assert dict(context.traps) == original_traps


@pytest.mark.parametrize(
    "old,new,expected",
    [
        ("100", "110", "10"),
        ("110", "100", "-10"),
        ("100", "100.000", "0"),
        ("0", "-0", "0"),
        ("-100", "100", "200"),
        ("100", "-100", "-200"),
        ("1E-20", "0", "-1E-20"),
        ("0", "1E-20", "1E-20"),

        (
            "100.00000000000000000001",
            "100.00000000000000000002",
            "1E-20",
        ),

        (
            "12345678901234567890.12345678901234567890",
            "12345678901234567890.12345678901234567891",
            "1E-20",
        ),
    ],
)
@pytest.mark.parametrize(
    "precision",
    [1, 3, 28],
)
def test_independent_difference_exact(
    old,
    new,
    expected,
    precision,
):

    with localcontext() as context:

        context.prec = precision

        original_flags = dict(context.flags)

        result = independent_decimal_difference(
            D(old),
            D(new),
        )

        assert result == D(expected)

        assert dict(context.flags) == original_flags


@pytest.mark.parametrize(
    "values",
    [
        (),
        [],
        None,
        "123",
        (1, 2),
        ("1", "2"),
        (D("NaN"),),
        (D("sNaN"),),
        (D("Infinity"),),
        (D("-Infinity"),),
    ],
)
def test_invalid_independent_sum_operands_rejected(values):

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(values)


@pytest.mark.parametrize(
    "old,new",
    [
        (D("NaN"), D("1")),
        (D("1"), D("NaN")),
        (D("Infinity"), D("1")),
        (D("1"), D("-Infinity")),
        (1, D("1")),
        (D("1"), "1"),
        (None, D("1")),
    ],
)
def test_invalid_independent_difference_operands_rejected(
    old,
    new,
):

    with pytest.raises(IndependentVerificationError):

        independent_decimal_difference(
            old,
            new,
        )


# ==========================================================
# 6. INDEPENDENT ARITHMETIC SAFETY LIMITS
# ==========================================================

def test_coefficient_limit_rejects_oversized_operand(
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(
            (D("123456"),)
        )


def test_coefficient_limit_boundary_accepted(
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    assert independent_decimal_sum(
        (D("12345"),)
    ) == D("12345")


@pytest.mark.parametrize(
    "value",
    ["1E+6", "1E-6"],
)
def test_exponent_safety_limit(
    monkeypatch,
    value,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(
            (D(value),)
        )


@pytest.mark.parametrize(
    "value",
    ["1E+5", "1E-5"],
)
def test_exponent_boundary_accepted(
    monkeypatch,
    value,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    assert independent_decimal_sum(
        (D(value),)
    ) == D(value)


def test_exponent_alignment_limit(
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(
            (D("1E+5"), D("1E-5"))
        )


def test_aligned_coefficient_limit(
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(
            (D("12345"), D("0.1"))
        )


def test_result_coefficient_growth_limit(
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(
            (D("99999"), D("1"))
        )


def test_actual_default_coefficient_boundary():

    limit = validator.MAX_VERIFICATION_ARITHMETIC_DIGITS

    assert limit == 100_000

    # Single-digit coefficient with an exponent at the
    # actual safety limit. No enormous aligned sum needed.

    value = D((0, (1,), limit))

    assert independent_decimal_sum(
        (value,)
    ) == value


def test_actual_default_exponent_overflow():

    limit = validator.MAX_VERIFICATION_ARITHMETIC_DIGITS

    value = D((0, (1,), limit + 1))

    with pytest.raises(IndependentVerificationError):

        independent_decimal_sum(
            (value,)
        )


def test_arithmetic_limit_failure_blocks_certification(
    voucher_case,
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_ARITHMETIC_DIGITS",

        5,
    )

    assert_blocked(
        voucher_case,

        "MAPPED_FIELD_VALUES",
    )


# ==========================================================
# 7. SUCCESSFUL VERIFICATION AND CERTIFICATION
# ==========================================================

def test_exact_comparison_verified(exact_case):

    outcome = assert_verified(
        exact_case,

        FULLY_MATCHED,
    )

    assert isinstance(
        outcome,
        VerificationOutcome,
    )

    assert outcome.result.is_fully_matched

    assert outcome.can_export_report


def test_correctly_reported_difference_verified(
    different_case,
):

    outcome = assert_verified(
        different_case,

        DIFFERENCES_FOUND,
    )

    assert not outcome.result.is_fully_matched

    assert outcome.can_export_report


def test_verification_report_without_certification(
    exact_case,
):

    report = verify_comparison(
        exact_case.execution,

        exact_case.provenance,
    )

    assert report.integrity_verified

    assert report.total_checks == 10

    assert_pending(
        exact_case.execution
    )


def test_pending_finding_removed_only_from_certified_result(
    exact_case,
):

    outcome = assert_verified(exact_case)

    assert any(
        finding.code == "INDEPENDENT_VERIFICATION_PENDING"

        for finding in exact_case.execution.result.findings
    )

    assert all(
        finding.code != "INDEPENDENT_VERIFICATION_PENDING"

        for finding in outcome.result.findings
    )


def test_repeated_certification_is_deterministic(
    exact_case,
):

    first = assert_verified(exact_case)

    second = assert_verified(exact_case)

    assert first.report == second.report

    assert first.result == second.result

    assert first.result is not second.result


@pytest.mark.parametrize(
    "mode",
    [SHEET, VOUCHER],
)
@pytest.mark.parametrize(
    "old,new,expected",
    [
        ([100], [100], FULLY_MATCHED),

        ([100], [110], DIFFERENCES_FOUND),

        (["100.00"], ["100"], FULLY_MATCHED),

        (["100"], ["100.00000000000000000001"],
         DIFFERENCES_FOUND),

        (["=1+1"], [2], REVIEW_REQUIRED),
    ],
)
def test_verified_comparison_statuses(
    old,
    new,
    expected,
    mode,
):

    case = make_case(
        old,
        new,

        mode=mode,
    )

    assert_verified(
        case,
        expected,
    )


def test_empty_sheet_verification_not_exportable():

    case = make_case([], [])

    outcome = assert_verified(
        case,

        NOT_STARTED,
    )

    assert not outcome.can_export_report

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            case.execution,

            case.provenance,

            outcome.result,
        )


@pytest.mark.parametrize(
    "old,new,missing,extra",
    [
        ([100, 200], [100], 1, 0),

        ([100], [100, 200], 0, 1),

        ([100], [], 1, 0),

        ([], [100], 0, 1),
    ],
)
def test_missing_and_extra_classifications(
    old,
    new,
    missing,
    extra,
):

    case = make_case(old, new)

    assert_verified(
        case,

        DIFFERENCES_FOUND,
    )

    matching = case.execution.item_matching_result

    assert matching.missing_count == missing

    assert matching.extra_count == extra


def test_partial_mapping_remains_review_required():

    case = make_case(
        [100],
        [100],

        partial_mapping=True,
    )

    outcome = assert_verified(
        case,

        REVIEW_REQUIRED,
    )

    assert outcome.result.mapping_plan.unresolved_count == 1

    assert any(
        finding.code == "PARTIAL_MAPPING_COMPARISON"

        for finding in outcome.result.findings
    )


def test_numeric_tolerance_not_promoted_to_exact_match():

    case = make_case(
        ["100"],
        ["100.001"],

        tolerance=D("0.01"),
    )

    outcome = assert_verified(case)

    assert (
        case.execution.item_matching_result
        .within_tolerance_count == 1
    )

    assert not outcome.result.is_fully_matched


# ==========================================================
# 8. ORIGINAL SOURCE PROVENANCE TAMPERING
# ==========================================================

@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_changed_original_workbook_bytes_detected(
    exact_case,
    side,
):

    original = getattr(
        exact_case.provenance,

        side,
    )

    changed = replace(
        original,

        content=workbook_bytes(
            [
                ["Altered", "Content"],
                ["Fake", "Data"],
            ]
        ),
    )

    provenance = replace(
        exact_case.provenance,

        **{side: changed},
    )

    assert_blocked(
        exact_case,

        "SOURCE_PROVENANCE",

        provenance=provenance,
    )


@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
@pytest.mark.parametrize(
    "field,value",
    [
        ("filename", "altered.xlsx"),

        ("sheet_name", "Other Sheet"),

        ("header_row", 2),

        ("data_start_row", 3),
    ],
)
def test_changed_extraction_provenance_detected(
    exact_case,
    side,
    field,
    value,
):

    source = getattr(
        exact_case.provenance,

        side,
    )

    changed = replace(
        source,

        **{field: value},
    )

    provenance = replace(
        exact_case.provenance,

        **{side: changed},
    )

    assert_blocked(
        exact_case,

        "SOURCE_PROVENANCE",

        provenance=provenance,
    )


@pytest.mark.parametrize(
    "field,value",
    [
        ("mapping_old_column", 3),

        ("mapping_new_column", 4),
    ],
)
def test_changed_mapping_extraction_column_detected(
    exact_case,
    field,
    value,
):

    provenance = replace(
        exact_case.provenance,

        **{field: value},
    )

    assert_blocked(
        exact_case,

        "SOURCE_PROVENANCE",

        provenance=provenance,
    )


def test_missing_original_fingerprint_detected(exact_case):

    original = exact_case.workbooks.old_data

    changed = replace(
        original,

        reference=replace(
            original.reference,

            fingerprint="",
        ),
    )

    workbooks = replace(
        exact_case.workbooks,

        old_data=changed,
    )

    execution = replace(
        exact_case.execution,

        preparation=replace(
            exact_case.execution.preparation,

            workbooks=workbooks,
        ),
    )

    assert_blocked(
        exact_case,

        "SOURCE_PROVENANCE",

        execution=execution,
    )


def test_altered_loaded_cell_with_original_fingerprint(
    exact_case,
):

    original = exact_case.workbooks.old_data

    record = original.records[0]

    changed_cell = replace(
        record.cells[2],

        value=999,

        raw_numeric_text="999",
    )

    changed_record = replace(
        record,

        cells=(
            record.cells[0],
            record.cells[1],
            changed_cell,
            record.cells[3],
        ),
    )

    changed_workbook = replace(
        original,

        records=(
            changed_record,
            *original.records[1:],
        ),
    )

    workbooks = replace(
        exact_case.workbooks,

        old_data=changed_workbook,
    )

    execution = replace(
        exact_case.execution,

        preparation=replace(
            exact_case.execution.preparation,

            workbooks=workbooks,
        ),
    )

    # Fingerprints alone must not be sufficient.

    assert (
        changed_workbook.reference.fingerprint

        == original.reference.fingerprint
    )

    assert_blocked(
        exact_case,

        "SOURCE_PROVENANCE",

        execution=execution,
    )


def test_provenance_requires_original_bytes(exact_case):

    with pytest.raises(ComparisonValidationError):

        verify_comparison(
            exact_case.execution,

            None,
        )


# ==========================================================
# 9. DYNAMIC MAPPING PROVENANCE
# ==========================================================

def test_nondefault_mapping_columns_and_headers_verified():

    provenance = ComparisonProvenance(
        old=VerificationSource(
            workbook_bytes(
                [
                    ["Old export"],
                    ["ID", "Item", "Amount"],
                    ["Metadata"],
                    ["00110", "A", 100],
                ]
            ),

            "old.xlsx",
            "Data",

            header_row=2,
            data_start_row=4,
        ),

        new=VerificationSource(
            workbook_bytes(
                [
                    ["New export"],
                    ["Additional metadata"],
                    ["Value", "Item", "Voucher"],
                    ["Metadata"],
                    [110, "A", "00110"],
                ]
            ),

            "new.xlsx",
            "Data",

            header_row=3,
            data_start_row=5,
        ),

        mapping=VerificationSource(
            workbook_bytes(
                [
                    ["Instructions"],
                    ["Notes", "New", "Unused", "Old"],
                    ["Map amount", "Value", None, "Amount"],
                ]
            ),

            "mapping.xlsx",
            "Data",

            header_row=2,
            data_start_row=3,
        ),

        mapping_old_column=4,

        mapping_new_column=2,
    )

    workbooks = load_original(provenance)

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 3),

        item_key=ColumnPair(2, 2),

        mapping_old_column=4,

        mapping_new_column=2,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 1, NUMERIC)
            ),
        ),
    )

    execution = execute_comparison(
        workbooks,

        config,

        require_all_mappings=True,
    )

    case = SimpleNamespace(
        provenance=provenance,
        execution=execution,
        workbooks=workbooks,
    )

    assert_verified(
        case,

        DIFFERENCES_FOUND,
    )

    field = execution.result.record_matches[0].fields[0]

    assert field.numeric_difference == D("10")

    assert field.old_column.excel_column == 3

    assert field.new_column.excel_column == 1

    assert workbooks.old_data.excel_rows == (4,)

    assert workbooks.new_data.excel_rows == (5,)


def test_unauthorized_mapping_plan_detected(exact_case):

    execution = replace(
        exact_case.execution,

        preparation=replace(
            exact_case.execution.preparation,

            mapping_plan=ColumnMappingPlan(()),
        ),
    )

    assert_blocked(
        exact_case,

        "MAPPING_AUTHORIZATION",

        execution=execution,
    )


def test_changed_mapping_rule_detected(exact_case):

    config = replace(
        exact_case.config,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 3, NUMERIC),

                numeric_tolerance=D("10"),

                aggregation_method=SUM,
            ),
        ),
    )

    execution = replace(
        exact_case.execution,

        preparation=replace(
            exact_case.execution.preparation,

            config=config,
        ),
    )

    assert_blocked(
        exact_case,

        "MAPPING_AUTHORIZATION",

        execution=execution,
    )



def test_independent_mapping_resolution_not_only_replay(
    exact_case,
    monkeypatch,
):

    monkeypatch.setattr(
        validator,
        "authorize_mapping_plan",
        lambda *args, **kwargs: kwargs["plan"],
    )

    altered = replace(
        exact_case.execution,

        preparation=replace(
            exact_case.execution.preparation,

            mapping_plan=ColumnMappingPlan(()),
        ),
    )

    assert_blocked(
        exact_case,

        "MAPPING_AUTHORIZATION",

        execution=altered,
    )


# ==========================================================
# 10. INDEPENDENT GROUPING AND INHERITANCE
# ==========================================================

def test_verified_inheritance_and_original_scope(
    inherited_case,
):

    outcome = assert_verified(
        inherited_case,

        REVIEW_REQUIRED,
    )

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D("300")

    assert aggregate.new_value == D("300")

    assert len(
        inherited_case.execution.old_unselected_records
    ) == 1

    assert len(
        inherited_case.execution.new_unselected_records
    ) == 1

    assert len(
        inherited_case.execution.result.old_unassigned_records
    ) == 2


@pytest.mark.parametrize(
    "old_enabled,new_enabled",
    [
        (False, False),
        (False, True),
        (True, False),
        (True, True),
    ],
)
def test_independent_inheritance_settings(
    old_enabled,
    new_enabled,
):

    rows = [
        ["PO-1", "A", 100, "Parent"],

        [None, "B", 200, "Child"],
    ]

    case = make_case(
        mode=VOUCHER,

        old_rows=rows,

        new_rows=rows,

        inherit_old=old_enabled,

        inherit_new=new_enabled,
    )

    outcome = assert_verified(case)

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D(
        "300" if old_enabled else "100"
    )

    assert aggregate.new_value == D(
        "300" if new_enabled else "100"
    )


def test_inheritance_does_not_change_original_cell(
    inherited_case,
):

    assert inherited_case.workbooks.old_data.records[
        1
    ].cells[0].is_blank

    original = validator.reconstruct_assignments(
        inherited_case.workbooks.old_data,

        inherited_case.config,
    )

    child = original[3]

    assert child.primary_identity == identity("PO-1")

    assert child.original_primary_identity is None

    assert child.inherited_parent_row == 2

    assert child.assignment_status == "Inherited"


def test_blank_separator_resets_original_parent(
    inherited_case,
):

    original = validator.reconstruct_assignments(
        inherited_case.workbooks.old_data,

        inherited_case.config,
    )

    assert original[5].assignment_status == "Blank Row"

    assert original[6].primary_identity is None

    assert original[6].inherited_parent_row is None


@pytest.mark.parametrize(
    "field",
    [
        "inherit_old_parent_id",
        "inherit_new_parent_id",
    ],
)
def test_altered_inheritance_configuration_detected(
    inherited_case,
    field,
):

    config = replace(
        inherited_case.config,

        **{field: False},
    )

    execution = replace(
        inherited_case.execution,

        preparation=replace(
            inherited_case.execution.preparation,

            config=config,
        ),
    )

    assert_blocked(
        inherited_case,

        "GROUPING_AND_INHERITANCE",

        execution=execution,
    )


def test_altered_inherited_parent_reference_detected(
    inherited_case,
):

    execution = inherited_case.execution

    transaction = execution.result.transactions[0]

    matches = list(transaction.record_matches)

    index = next(
        index

        for index, match in enumerate(matches)

        if match.old_record is not None

        and match.old_record.is_inherited
    )

    original = matches[index]

    altered_record = replace(
        original.old_record,

        inherited_parent_row=None,
    )

    matches[index] = replace(
        original,

        old_record=altered_record,
    )

    altered = replace_first_transaction(
        execution,

        replace(
            transaction,

            record_matches=tuple(matches),
        ),
    )

    assert_blocked(
        inherited_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=altered,
    )


# ==========================================================
# 11. COMPLETE ORIGINAL SOURCE ACCOUNTING
# ==========================================================

@pytest.mark.parametrize(
    "category",
    [
        "old_unselected_records",
        "new_unselected_records",
    ],
)
def test_omitted_unselected_original_records_detected(
    inherited_case,
    category,
):

    execution = replace(
        inherited_case.execution,

        **{category: ()},
    )

    assert_blocked(
        inherited_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=execution,
    )


@pytest.mark.parametrize(
    "category",
    [
        "old_unselected_records",
        "new_unselected_records",
    ],
)
def test_repeated_unselected_original_record_detected(
    inherited_case,
    category,
):

    records = getattr(
        inherited_case.execution,

        category,
    )

    execution = replace(
        inherited_case.execution,

        **{
            category: (
                *records,

                records[0],
            )
        },
    )

    assert_blocked(
        inherited_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=execution,
    )


def test_omitted_unassigned_original_record_detected(
    inherited_case,
):

    execution = replace(
        inherited_case.execution,

        result=replace(
            inherited_case.execution.result,

            old_unassigned_records=(),
        ),
    )

    assert_blocked(
        inherited_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=execution,
    )


def test_copied_original_record_object_detected(
    inherited_case,
):

    execution = inherited_case.execution

    original = execution.old_unselected_records[0]

    copied = replace(
        original,

        record=replace(original.record),
    )

    assert copied == original

    assert copied.record is not original.record

    altered = replace(
        execution,

        old_unselected_records=(copied,),
    )

    assert_blocked(
        inherited_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=altered,
    )


def test_original_record_moved_outside_correct_scope(
    inherited_case,
):

    execution = inherited_case.execution

    original = execution.old_unselected_records[0]

    changed = replace(
        original,

        transaction_identity=identity("PO-1"),
    )

    altered = replace(
        execution,

        old_unselected_records=(changed,),
    )

    assert_blocked(
        inherited_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=altered,
    )


def test_omitted_compared_record_pair_detected(exact_case):

    execution = exact_case.execution

    transaction = execution.result.transactions[0]

    altered = replace_first_transaction(
        execution,

        replace(
            transaction,

            record_matches=transaction.record_matches[:1],
        ),
    )

    assert_blocked(
        exact_case,

        "ORIGINAL_SOURCE_ACCOUNTING",

        execution=altered,
    )


def test_original_rows_independently_accounted(
    inherited_case,
):

    execution = inherited_case.execution

    for role, workbook, unassigned, unselected in (
        (
            WorkbookRole.OLD,

            execution.workbooks.old_data,

            execution.result.old_unassigned_records,

            execution.old_unselected_records,
        ),
        (
            WorkbookRole.NEW,

            execution.workbooks.new_data,

            execution.result.new_unassigned_records,

            execution.new_unselected_records,
        ),
    ):

        records = list(unassigned) + list(unselected)

        for match in execution.result.record_matches:

            source = (
                match.old_record

                if role == WorkbookRole.OLD

                else match.new_record
            )

            if source is not None:

                records.append(source)

        assert Counter(
            record.excel_row

            for record in records
        ) == Counter(workbook.excel_rows)

        original_index = {
            record.excel_row: record

            for record in workbook.records
        }

        for record in records:

            assert record.record is (
                original_index[record.excel_row]
            )


# ==========================================================
# 12. EXACT DUPLICATE CORRESPONDENCE
# ==========================================================

@pytest.mark.parametrize(
    "old_count,new_count",
    [
        (old_count, new_count)

        for old_count in range(1, 5)

        for new_count in range(1, 5)
    ],
)
def test_verified_duplicate_multiplicity(
    old_count,
    new_count,
):

    case = make_case(
        old_rows=[
            ["PO-1", "A", 100, "Old duplicate"]

            for _ in range(old_count)
        ],

        new_rows=[
            ["PO-1", "A", 100, "New duplicate"]

            for _ in range(new_count)
        ],
    )

    expected_status = (
        FULLY_MATCHED

        if old_count == new_count

        else DIFFERENCES_FOUND
    )

    assert_verified(
        case,

        expected_status,
    )

    matching = case.execution.item_matching_result

    assert matching.matched_count == min(
        old_count,
        new_count,
    )

    assert matching.missing_count == max(
        old_count - new_count,
        0,
    )

    assert matching.extra_count == max(
        new_count - old_count,
        0,
    )

    assert matching.ambiguous_count == 0


def test_unique_residual_after_exact_duplicates():

    case = make_case(
        old_rows=[
            ["PO-1", "A", 100, "Old 1"],
            ["PO-1", "A", 100, "Old 2"],
            ["PO-1", "A", 200, "Old 3"],
        ],

        new_rows=[
            ["PO-1", "A", 210, "New 3"],
            ["PO-1", "A", 100, "New 1"],
            ["PO-1", "A", 100, "New 2"],
        ],
    )

    assert_verified(
        case,

        DIFFERENCES_FOUND,
    )

    matching = case.execution.item_matching_result

    assert matching.matched_count == 2

    assert matching.mismatched_count == 1

    assert matching.ambiguous_count == 0


def test_correctly_reported_ambiguity_verified(
    ambiguous_case,
):

    outcome = assert_verified(
        ambiguous_case,

        REVIEW_REQUIRED,
    )

    assert (
        ambiguous_case.execution.item_matching_result
        .ambiguous_count == 4
    )

    assert not outcome.result.is_fully_matched

    assert outcome.result.transactions[0].aggregates[
        0
    ].difference == ZERO


def test_multiple_changed_duplicate_candidates_not_paired(
    ambiguous_case,
):

    transaction = ambiguous_case.execution.result.transactions[0]

    assert len(transaction.record_matches) == 4

    for match in transaction.record_matches:

        assert match.status == MatchStatus.AMBIGUOUS

        assert (
            (match.old_record is None)

            != (match.new_record is None)
        )

        assert match.fields == ()


# ==========================================================
# 13. ARBITRARY DUPLICATE PAIRING TAMPERING
# ==========================================================

def make_arbitrarily_paired_transaction(case):

    execution = case.execution

    transaction = execution.result.transactions[0]

    old_records = [
        match.old_record

        for match in transaction.record_matches

        if match.old_record is not None
    ]

    new_records = [
        match.new_record

        for match in transaction.record_matches

        if match.new_record is not None
    ]

    old_records.sort(
        key=lambda record: record.excel_row
    )

    new_records.sort(
        key=lambda record: record.excel_row
    )

    forged_matches = []

    for old, new in zip(
        old_records,

        new_records,

        strict=True,
    ):

        fields = compare_record_fields(
            execution.workbooks.old_data,

            execution.workbooks.new_data,

            old.record,

            new.record,

            execution.mapping_plan,

            execution.config,
        )

        # Each individual field calculation is correct.
        # The defect is the unsupported correspondence.

        forged_matches.append(
            RecordMatch(
                status=MatchStatus.MISMATCHED,

                method=MatchMethod.UNIQUE_REMAINING_RECORD,

                old_record=old,

                new_record=new,

                fields=fields,

                details="Synthetic arbitrary pairing.",
            )
        )

    return replace(
        transaction,

        record_matches=tuple(forged_matches),
    )


def test_arbitrary_pairing_detected_even_with_correct_fields(
    ambiguous_case,
):

    altered = replace_first_transaction(
        ambiguous_case.execution,

        make_arbitrarily_paired_transaction(
            ambiguous_case
        ),
    )

    # Verify that the actual individual differences
    # are numerically correct before checking pairing.

    validator.verify_mapped_field_values(altered)

    assert_blocked(
        ambiguous_case,

        "MATCHING_CORRESPONDENCE",

        execution=altered,
    )


def test_independent_matching_not_dependent_on_fresh_replay(
    ambiguous_case,
    monkeypatch,
):

    altered = replace_first_transaction(
        ambiguous_case.execution,

        make_arbitrarily_paired_transaction(
            ambiguous_case
        ),
    )

    # Deliberately neutralize supplementary replay.
    # Independent correspondence must still reject
    # the unauthorized duplicate pairing.

    monkeypatch.setattr(
        validator,

        "verify_fresh_replay",

        lambda *args, **kwargs: None,
    )

    outcome = assert_blocked(
        ambiguous_case,

        "MATCHING_CORRESPONDENCE",

        execution=altered,
    )

    assert "FRESH_REPLAY" not in failed_codes(
        outcome.report
    )


def test_independent_matching_not_dependent_on_structural_check(
    ambiguous_case,
    monkeypatch,
):

    altered = replace_first_transaction(
        ambiguous_case.execution,

        make_arbitrarily_paired_transaction(
            ambiguous_case
        ),
    )

    monkeypatch.setattr(
        validator,

        "verify_pipeline_coverage",

        lambda *args, **kwargs: None,
    )

    monkeypatch.setattr(
        validator,

        "verify_fresh_replay",

        lambda *args, **kwargs: None,
    )

    assert_blocked(
        ambiguous_case,

        "MATCHING_CORRESPONDENCE",

        execution=altered,
    )


# ==========================================================
# 14. INCOMPLETE ITEM AND LINE IDENTITIES
# ==========================================================

@pytest.mark.parametrize(
    "invalid_item",
    [None, " ", "=1+1", "#N/A"],
)
@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_incomplete_item_identity_never_arbitrarily_paired(
    invalid_item,
    side,
):

    old_item = (
        invalid_item

        if side == "old"

        else "A"
    )

    new_item = (
        invalid_item

        if side == "new"

        else "A"
    )

    case = make_case(
        old_rows=[
            ["PO-1", old_item, 100, "Old"],
        ],

        new_rows=[
            ["PO-1", new_item, 100, "New"],
        ],
    )

    assert case.execution.item_matching_result.paired_count == 0

    assert_verified(
        case,

        REVIEW_REQUIRED,
    )


def make_line_identity_case(old_line, new_line):

    provenance = make_provenance(
        [
            ["ID", "Item", "Line", "Value"],

            ["PO-1", "A", old_line, 100],
        ],

        [
            ["ID", "Item", "Line", "Value"],

            ["PO-1", "A", new_line, 100],
        ],

        [
            ["Old", "New"],

            ["Value", "Value"],
        ],
    )

    workbooks = load_original(provenance)

    config = ComparisonConfig(
        mode=SHEET,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        line_identity_columns=(
            ColumnPair(3, 3),
        ),

        field_rules=(
            FieldComparisonRule(
                ColumnPair(4, 4, NUMERIC)
            ),
        ),
    )

    execution = execute_comparison(
        workbooks,

        config,
    )

    return SimpleNamespace(
        provenance=provenance,
        workbooks=workbooks,
        config=config,
        execution=execution,
    )


@pytest.mark.parametrize(
    "invalid_line",
    [None, " ", "=1+1", "#N/A"],
)
@pytest.mark.parametrize(
    "side",
    ["old", "new"],
)
def test_incomplete_line_identity_requires_review(
    invalid_line,
    side,
):

    case = make_line_identity_case(
        invalid_line if side == "old" else "L1",

        invalid_line if side == "new" else "L1",
    )

    assert case.execution.item_matching_result.paired_count == 0

    assert_verified(
        case,

        REVIEW_REQUIRED,
    )


def test_valid_line_identity_verified():

    case = make_line_identity_case(
        "L1",

        "L1",
    )

    assert_verified(
        case,

        FULLY_MATCHED,
    )


def test_different_line_identity_not_paired():

    case = make_line_identity_case(
        "L1",

        "L2",
    )

    assert case.execution.item_matching_result.paired_count == 0

    assert_verified(
        case,

        DIFFERENCES_FOUND,
    )


def test_valid_and_incomplete_candidates_preserve_all_rows():

    case = make_case(
        old_rows=[
            ["PO-1", "A", 100, "Valid exact"],

            ["PO-1", None, 200, "Missing key"],
        ],

        new_rows=[
            ["PO-1", "A", 100, "Valid exact"],

            ["PO-1", "B", 200, "Other candidate"],
        ],
    )

    outcome = assert_verified(
        case,

        REVIEW_REQUIRED,
    )

    assert outcome.result.old_compared_records == 2

    assert outcome.result.new_compared_records == 2

    assert case.execution.item_matching_result.matched_count == 1

    for match in outcome.result.record_matches:

        if match.old_record is not None:

            if match.old_record.record.cells[1].is_blank:

                assert match.new_record is None


# ==========================================================
# 15. FIELD COMPARISON TAMPERING
# ==========================================================

@pytest.mark.parametrize(
    "wrong_difference",
    [
        "0",
        "-10",
        "9",
        "11",
        "999999",
        "0.00000000000000000001",
    ],
)
def test_fabricated_numeric_field_difference_detected(
    different_case,
    wrong_difference,
):

    original = (
        different_case.execution.result
        .record_matches[0].fields[0]
    )

    field = replace(
        original,

        numeric_difference=D(wrong_difference),
    )

    altered = replace_first_field(
        different_case.execution,

        field,
    )

    assert_blocked(
        different_case,

        "MAPPED_FIELD_VALUES",

        execution=altered,
    )


def test_copied_original_field_cell_detected(
    different_case,
):

    original = (
        different_case.execution.result
        .record_matches[0].fields[0]
    )

    field = replace(
        original,

        old_cell=replace(original.old_cell),
    )

    assert field.old_cell == original.old_cell

    assert field.old_cell is not original.old_cell

    altered = replace_first_field(
        different_case.execution,

        field,
    )

    assert_blocked(
        different_case,

        "MAPPED_FIELD_VALUES",

        execution=altered,
    )


def test_fabricated_field_status_detected(
    different_case,
):

    execution = different_case.execution

    transaction = execution.result.transactions[0]

    original_match = transaction.record_matches[0]

    field = replace(
        original_match.fields[0],

        status=FieldStatus.MATCHED,

        numeric_difference=ZERO,
    )

    changed_match = replace(
        original_match,

        status=MatchStatus.MATCHED,

        fields=(field,),
    )

    altered = replace_first_transaction(
        execution,

        replace(
            transaction,

            record_matches=(changed_match,),
        ),
    )

    assert_blocked(
        different_case,

        "MAPPED_FIELD_VALUES",

        execution=altered,
    )


# ==========================================================
# 16. SHARED COMPARISON PRIMITIVE FAULT INJECTION
# ==========================================================

def test_independent_arithmetic_detects_shared_wrong_difference(
    different_case,
    monkeypatch,
):

    execution = different_case.execution

    original = execution.result.record_matches[0].fields[0]

    fake_difference = D("999")

    altered_field = replace(
        original,

        numeric_difference=fake_difference,
    )

    altered = replace_first_field(
        execution,

        altered_field,
    )

    # Simulate the shared low-level comparison primitive
    # returning the same incorrect numerical difference.

    monkeypatch.setattr(
        validator,

        "compare_cells",

        lambda *args, **kwargs: SimpleNamespace(
            status=FieldStatus.MISMATCHED,

            numeric_difference=fake_difference,
        ),
    )

    # Neutralize replay and structural checks.
    # Only the independent arithmetic layer is now
    # responsible for identifying the incorrect difference.

    monkeypatch.setattr(
        validator,

        "verify_fresh_replay",

        lambda *args, **kwargs: None,
    )

    monkeypatch.setattr(
        validator,

        "verify_pipeline_coverage",

        lambda *args, **kwargs: None,
    )

    outcome = assert_blocked(
        different_case,

        "MAPPED_FIELD_VALUES",

        execution=altered,
    )

    check = next(
        check

        for check in outcome.report.checks

        if check.code == "MAPPED_FIELD_VALUES"
    )

    assert "Independent numerical field arithmetic" in (
        check.details
    )


def test_shared_comparison_exception_fails_closed(
    different_case,
    monkeypatch,
):

    def broken(*args, **kwargs):

        raise RuntimeError(
            "Synthetic private diagnostic value"
        )

    monkeypatch.setattr(
        validator,

        "compare_cells",

        broken,
    )

    outcome = assert_blocked(
        different_case,

        "MAPPED_FIELD_VALUES",
    )

    check = next(
        check

        for check in outcome.report.checks

        if check.code == "MAPPED_FIELD_VALUES"
    )

    assert "RuntimeError" in check.details

    assert "Synthetic private diagnostic value" not in (
        check.details
    )


# ==========================================================
# 17. INDEPENDENT SUM AGGREGATION
# ==========================================================

@pytest.mark.parametrize(
    "old,new,old_total,new_total,difference",
    [
        ([100, 200], [110, 200], "300", "310", "10"),

        (["0.1", "0.2"], ["0.3"], "0.3", "0.3", "0"),

        ([0], [0], "0", "0", "0"),

        ([-100, 200], [-110, 200], "100", "90", "-10"),

        (
            ["1E+20", "1E-20", "-1E+20"],

            ["1E+20", "2E-20", "-1E+20"],

            "1E-20",
            "2E-20",
            "1E-20",
        ),
    ],
)
def test_independent_sum_values(
    old,
    new,
    old_total,
    new_total,
    difference,
):

    case = make_case(
        old,
        new,

        mode=VOUCHER,
    )

    outcome = assert_verified(case)

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D(old_total)

    assert aggregate.new_value == D(new_total)

    assert aggregate.difference == D(difference)


@pytest.mark.parametrize(
    "precision",
    [1, 3, 10, 28],
)
def test_independent_high_precision_voucher(
    voucher_case,
    precision,
):

    with localcontext() as context:

        context.prec = precision

        flags = dict(context.flags)

        traps = dict(context.traps)

        outcome = assert_verified(
            voucher_case,

            DIFFERENCES_FOUND,
        )

        aggregate = (
            outcome.result.transactions[0]
            .aggregates[0]
        )

        assert aggregate.old_value == D("100")

        assert aggregate.new_value == D(
            "100.00000000000000000001"
        )

        assert aggregate.difference == D("1E-20")

        assert context.prec == precision

        assert dict(context.flags) == flags

        assert dict(context.traps) == traps


@pytest.mark.parametrize(
    "missing_value",
    [None],
)
def test_missing_sum_value_is_not_zero(missing_value):

    case = make_case(
        [100, missing_value],

        [100, 0],

        mode=VOUCHER,
    )

    outcome = assert_verified(
        case,

        REVIEW_REQUIRED,
    )

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value is None

    assert aggregate.new_value == D("100")

    assert aggregate.difference is None

    assert aggregate.status == FieldStatus.NOT_COMPARABLE


@pytest.mark.parametrize(
    "old,new,absent_side",
    [
        ([0], [], "new_value"),

        ([], [0], "old_value"),
    ],
)
def test_absent_voucher_is_distinct_from_actual_zero(
    old,
    new,
    absent_side,
):

    case = make_case(
        old,
        new,

        mode=VOUCHER,
    )

    outcome = assert_verified(case)

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert getattr(
        aggregate,
        absent_side,
    ) is None

    assert aggregate.status == FieldStatus.NOT_COMPARABLE

    assert aggregate.difference is None


def test_ambiguous_records_still_contribute_to_sum(
    ambiguous_case,
):

    outcome = assert_verified(
        ambiguous_case,

        REVIEW_REQUIRED,
    )

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D("30")

    assert aggregate.new_value == D("30")

    assert aggregate.old_contributing_records == 2

    assert aggregate.new_contributing_records == 2


# ==========================================================
# 18. COUNT AND CONSISTENT_VALUE
# ==========================================================

@pytest.mark.parametrize(
    "old,new,old_count,new_count",
    [
        ([100, 100, None, 0], [100, 0], 3, 2),

        ([0, 0, 0], [0], 3, 1),

        ([1, None, 2], [1, 2], 2, 2),

        ([100], [100, 100], 1, 2),
    ],
)
def test_independent_count_occurrence_policy(
    old,
    new,
    old_count,
    new_count,
):

    case = make_case(
        old,
        new,

        mode=VOUCHER,

        method=COUNT,
    )

    outcome = assert_verified(case)

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D(old_count)

    assert aggregate.new_value == D(new_count)

    assert aggregate.difference == D(
        new_count - old_count
    )


@pytest.mark.parametrize(
    "old,new,old_value,new_value",
    [
        ([100, 100, 100], [100], "100", "100"),

        ([100, None, 100], [110, 110, None],
         "100", "110"),

        ([0, 0], [0], "0", "0"),

        (["100.00", "100"], ["100.000"], "100", "100"),
    ],
)
def test_independent_consistent_document_value(
    old,
    new,
    old_value,
    new_value,
):

    case = make_case(
        old,
        new,

        mode=VOUCHER,

        method=CONSISTENT,
    )

    outcome = assert_verified(case)

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D(old_value)

    assert aggregate.new_value == D(new_value)


def test_inconsistent_document_total_not_certified_as_total():

    case = make_case(
        [100, 101],

        [100],

        mode=VOUCHER,

        method=CONSISTENT,
    )

    outcome = assert_verified(
        case,

        REVIEW_REQUIRED,
    )

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value is None

    assert aggregate.status == FieldStatus.NOT_COMPARABLE


# ==========================================================
# 19. SHEET AND VOUCHER AGGREGATION SCOPE
# ==========================================================

def test_sheet_verification_performs_no_aggregation(
    exact_case,
    monkeypatch,
):

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Sheet verification attempted financial aggregation."
        )

    monkeypatch.setattr(
        aggregation_engine,

        "calculate_aggregate_side",

        forbidden,
    )

    monkeypatch.setattr(
        validator,

        "aggregate_side",

        forbidden,
    )

    assert_verified(
        exact_case,

        FULLY_MATCHED,
    )


def test_voucher_without_active_aggregation():

    case = make_case(
        [100],
        [100],

        mode=VOUCHER,

        method=NONE,
    )

    outcome = assert_verified(
        case,

        FULLY_MATCHED,
    )

    assert outcome.result.transactions[0].aggregates == ()


def test_unselected_voucher_values_not_in_selected_total(
    inherited_case,
):

    outcome = assert_verified(inherited_case)

    aggregate = outcome.result.transactions[0].aggregates[0]

    assert aggregate.old_value == D("300")

    assert aggregate.new_value == D("300")

    assert aggregate.old_contributing_records == 2

    assert aggregate.new_contributing_records == 2


# ==========================================================
# 20. AGGREGATE RESULT TAMPERING
# ==========================================================

@pytest.mark.parametrize(
    "wrong_total",
    ["999", "100", "0", "-100"],
)
def test_fabricated_aggregate_values_detected(
    voucher_case,
    wrong_total,
):

    execution = voucher_case.execution

    transaction = execution.result.transactions[0]

    original = transaction.aggregates[0]

    changed = replace(
        original,

        new_value=D(wrong_total),

        difference=independent_decimal_difference(
            original.old_value,

            D(wrong_total),
        ),
    )

    altered = replace_first_transaction(
        execution,

        replace(
            transaction,

            aggregates=(changed,),
        ),
    )

    assert_blocked(
        voucher_case,

        "VOUCHER_AGGREGATION",

        execution=altered,
    )


def test_fabricated_aggregate_difference_detected(
    voucher_case,
):

    execution = voucher_case.execution

    transaction = execution.result.transactions[0]

    changed = replace(
        transaction.aggregates[0],

        difference=D("999"),
    )

    altered = replace_first_transaction(
        execution,

        replace(
            transaction,

            aggregates=(changed,),
        ),
    )

    assert_blocked(
        voucher_case,

        "VOUCHER_AGGREGATION",

        execution=altered,
    )


def test_fabricated_contributor_count_detected(
    voucher_case,
):

    execution = voucher_case.execution

    transaction = execution.result.transactions[0]

    changed = replace(
        transaction.aggregates[0],

        old_contributing_records=0,
    )

    altered = replace_first_transaction(
        execution,

        replace(
            transaction,

            aggregates=(changed,),
        ),
    )

    assert_blocked(
        voucher_case,

        "VOUCHER_AGGREGATION",

        execution=altered,
    )


# ==========================================================
# 21. INDEPENDENT AGGREGATE AUDIT VERIFICATION
# ==========================================================

def get_audit_context(case):

    execution = case.execution

    transaction = execution.result.transactions[0]

    mapping = next(
        mapping

        for mapping in execution.mapping_plan.mappings

        if mapping.is_resolved
    )

    field_audit = (
        execution.aggregation_result
        .transaction_audits[0]
        .fields[0]
    )

    old_assignments = validator.reconstruct_assignments(
        execution.workbooks.old_data,

        execution.config,
    )

    new_assignments = validator.reconstruct_assignments(
        execution.workbooks.new_data,

        execution.config,
    )

    return SimpleNamespace(
        execution=execution,
        transaction=transaction,
        mapping=mapping,
        field_audit=field_audit,
        old_assignments=old_assignments,
        new_assignments=new_assignments,
    )


def test_independent_aggregate_audit_rows(
    inherited_case,
):

    context = get_audit_context(
        inherited_case
    )

    old = validator.aggregate_side(
        context.execution.workbooks.old_data,

        context.old_assignments,

        context.transaction.identity,

        context.mapping,
    )

    new = validator.aggregate_side(
        context.execution.workbooks.new_data,

        context.new_assignments,

        context.transaction.identity,

        context.mapping,
    )

    assert old.examined_rows == (2, 3)

    assert new.examined_rows == (2, 3)

    assert old.contributing_rows == (2, 3)

    assert new.contributing_rows == (2, 3)

    assert old.missing_rows == ()

    assert new.invalid_rows == ()

    validator.verify_aggregate_side_audit(
        context.field_audit.old_audit,

        old,

        WorkbookRole.OLD,
    )

    validator.verify_aggregate_side_audit(
        context.field_audit.new_audit,

        new,

        WorkbookRole.NEW,
    )


def make_audit_view(original, **changes):
    """
    Build a deliberately untrusted audit view.

    This is used to test the independent audit boundary
    without depending on which forged combinations the
    production immutable audit constructor already rejects.
    """

    names = (
        "role",

        "status",

        "value",

        "examined_rows",

        "contributing_rows",

        "missing_rows",

        "invalid_rows",

        "examined_count",

        "contributing_count",

        "missing_count",

        "invalid_count",
    )

    values = {
        name: getattr(original, name)

        for name in names
    }

    values.update(changes)

    return SimpleNamespace(**values)


@pytest.mark.parametrize(
    "changes",
    [
        {"value": D("999")},

        {"examined_rows": ()},

        {"contributing_rows": ()},

        {"missing_rows": (2,)},

        {"invalid_rows": (2,)},

        {"examined_count": 999},

        {"contributing_count": 999},

        {"missing_count": 999},

        {"invalid_count": 999},

        {"role": WorkbookRole.NEW},
    ],
)
def test_altered_aggregate_audit_detected(
    voucher_case,
    changes,
):

    context = get_audit_context(
        voucher_case
    )

    expected = validator.aggregate_side(
        context.execution.workbooks.old_data,

        context.old_assignments,

        context.transaction.identity,

        context.mapping,
    )

    forged = make_audit_view(
        context.field_audit.old_audit,

        **changes,
    )

    with pytest.raises(IndependentVerificationError):

        validator.verify_aggregate_side_audit(
            forged,

            expected,

            WorkbookRole.OLD,
        )


def test_coordinated_wrong_total_and_audit_detected(
    voucher_case,
):
    """
    Deliberately make both the reported total and its
    source audit agree on the same incorrect value.

    Test the independent aggregate verifier directly,
    without relying on immutable constructor safeguards.
    """

    context = get_audit_context(voucher_case)

    execution = context.execution

    original_aggregate = (
        context.transaction.aggregates[0]
    )

    fake_total = D("999")

    wrong_aggregate = replace(
        original_aggregate,

        new_value=fake_total,

        difference=independent_decimal_difference(
            original_aggregate.old_value,

            fake_total,
        ),
    )

    wrong_transaction = replace(
        context.transaction,

        aggregates=(wrong_aggregate,),
    )

    wrong_new_audit = make_audit_view(
        context.field_audit.new_audit,

        value=fake_total,
    )

    wrong_field_audit = SimpleNamespace(
        old_audit=context.field_audit.old_audit,

        new_audit=wrong_new_audit,
    )

    wrong_transaction_audit = SimpleNamespace(
        identity=context.transaction.identity,

        fields=(wrong_field_audit,),
    )

    # This intentionally untrusted view ensures the
    # independent verifier receives coordinated false
    # outputs rather than rejecting them beforehand.

    untrusted_execution = SimpleNamespace(
        config=execution.config,

        workbooks=execution.workbooks,

        mapping_plan=execution.mapping_plan,

        result=replace(
            execution.result,

            transactions=(wrong_transaction,),
        ),

        aggregation_result=SimpleNamespace(
            transaction_audits=(
                wrong_transaction_audit,
            ),
        ),
    )

    with pytest.raises(
        IndependentVerificationError,

        match="aggregate side value",
    ):

        validator.verify_aggregate_values(
            untrusted_execution,

            context.old_assignments,

            context.new_assignments,
        )


def test_missing_aggregate_audit_coverage_detected(
    voucher_case,
):

    context = get_audit_context(voucher_case)

    execution = context.execution

    untrusted_execution = SimpleNamespace(
        config=execution.config,

        workbooks=execution.workbooks,

        mapping_plan=execution.mapping_plan,

        result=execution.result,

        aggregation_result=SimpleNamespace(
            transaction_audits=(),
        ),
    )

    with pytest.raises(IndependentVerificationError):

        validator.verify_aggregate_values(
            untrusted_execution,

            context.old_assignments,

            context.new_assignments,
        )


# ==========================================================
# 22. FABRICATED CERTIFICATION AND FINDINGS
# ==========================================================

def fabricated_report():

    return IntegrityReport(
        checks=(
            IntegrityCheck(
                code="FABRICATED_CHECK",

                description="Synthetic unauthorized check.",

                passed=True,

                critical=True,
            ),
        ),

        verification_completed=True,
    )


def test_premature_integrity_report_detected(exact_case):

    execution = replace(
        exact_case.execution,

        result=replace(
            exact_case.execution.result,

            integrity_report=fabricated_report(),
        ),
    )

    assert_blocked(
        exact_case,

        "PENDING_INTEGRITY",

        execution=execution,
    )


def test_injected_pending_integrity_checks_detected(
    exact_case,
):

    report = IntegrityReport(
        checks=(
            IntegrityCheck(
                code="INJECTED_CHECK",

                description="Synthetic injected check.",

                passed=True,
            ),
        ),

        verification_completed=False,
    )

    execution = replace(
        exact_case.execution,

        result=replace(
            exact_case.execution.result,

            integrity_report=report,
        ),
    )

    assert_blocked(
        exact_case,

        "PENDING_INTEGRITY",

        execution=execution,
    )


def test_injected_pending_integrity_findings_detected(
    exact_case,
):

    report = IntegrityReport(
        findings=(
            ValidationFinding(
                severity=ValidationSeverity.INFO,

                code="INJECTED_FINDING",

                message="Synthetic injected finding.",
            ),
        ),

        verification_completed=False,
    )

    execution = replace(
        exact_case.execution,

        result=replace(
            exact_case.execution.result,

            integrity_report=report,
        ),
    )

    assert_blocked(
        exact_case,

        "PENDING_INTEGRITY",

        execution=execution,
    )


def test_removed_processing_findings_detected(
    inherited_case,
):

    execution = replace(
        inherited_case.execution,

        result=replace(
            inherited_case.execution.result,

            findings=(),
        ),
    )

    assert_blocked(
        inherited_case,

        "FRESH_REPLAY",

        execution=execution,
    )


def test_fabricated_processing_finding_detected(
    exact_case,
):

    execution = replace(
        exact_case.execution,

        result=replace(
            exact_case.execution.result,

            findings=(
                *exact_case.execution.result.findings,

                ValidationFinding(
                    severity=ValidationSeverity.INFO,

                    code="UNAUTHORIZED_FINDING",

                    message="Synthetic extra finding.",
                ),
            ),
        ),
    )

    assert_blocked(
        exact_case,

        "FRESH_REPLAY",

        execution=execution,
    )


# ==========================================================
# 23. FRESH EXPORT AUTHORIZATION
# ==========================================================

def test_verified_export_authorization(exact_case):

    outcome = assert_verified(exact_case)

    authorized = authorize_verified_export(
        exact_case.execution,

        exact_case.provenance,

        outcome.result,
    )

    assert authorized == outcome.result

    assert authorized.can_export_report


def test_verified_difference_report_authorized(
    different_case,
):

    outcome = assert_verified(
        different_case,

        DIFFERENCES_FOUND,
    )

    authorized = authorize_verified_export(
        different_case.execution,

        different_case.provenance,

        outcome.result,
    )

    assert authorized.status == DIFFERENCES_FOUND


def test_verified_review_report_authorized(
    ambiguous_case,
):

    outcome = assert_verified(
        ambiguous_case,

        REVIEW_REQUIRED,
    )

    # Review reports may be eligible for export, but they
    # must retain ambiguity and Review Required status.

    authorized = authorize_verified_export(
        ambiguous_case.execution,

        ambiguous_case.provenance,

        outcome.result,
    )

    assert authorized.status == REVIEW_REQUIRED

    assert authorized.ambiguous_records == 4


def test_unverified_result_rejected_at_export(
    exact_case,
):

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            exact_case.execution,

            exact_case.provenance,

            exact_case.execution.result,
        )


def test_fabricated_success_report_rejected_at_export(
    exact_case,
):

    forged = replace(
        exact_case.execution.result,

        integrity_report=fabricated_report(),
    )

    # An isolated model flag is not authorization.

    assert forged.integrity_verified

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            exact_case.execution,

            exact_case.provenance,

            forged,
        )


def test_certificate_from_different_inputs_rejected(
    exact_case,
    different_case,
):

    other = assert_verified(
        different_case
    )

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            exact_case.execution,

            exact_case.provenance,

            other.result,
        )


def test_changed_provenance_invalidates_previous_certificate(
    exact_case,
):

    outcome = assert_verified(exact_case)

    changed = replace(
        exact_case.provenance,

        old=replace(
            exact_case.provenance.old,

            filename="altered.xlsx",
        ),
    )

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            exact_case.execution,

            changed,

            outcome.result,
        )


def test_export_rechecks_actual_verification(
    exact_case,
    monkeypatch,
):

    outcome = assert_verified(exact_case)

    original = validator.verify_comparison

    calls = []

    def tracked(*args, **kwargs):

        calls.append(True)

        return original(*args, **kwargs)

    monkeypatch.setattr(
        validator,

        "verify_comparison",

        tracked,
    )

    authorize_verified_export(
        exact_case.execution,

        exact_case.provenance,

        outcome.result,
    )

    assert len(calls) == 1


def test_new_verification_failure_blocks_previous_export(
    exact_case,
    monkeypatch,
):

    outcome = assert_verified(exact_case)

    def broken(*args, **kwargs):

        raise IndependentVerificationError(
            "Synthetic verification failure."
        )

    monkeypatch.setattr(
        validator,

        "verify_mapped_field_values",

        broken,
    )

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            exact_case.execution,

            exact_case.provenance,

            outcome.result,
        )


# ==========================================================
# 24. FAIL-CLOSED CHECK EXECUTION
# ==========================================================

@pytest.mark.parametrize(
    "exception_type",
    [
        ValueError,

        RuntimeError,

        TypeError,

        AttributeError,

        IndependentVerificationError,
    ],
)
def test_failed_integrity_operation_never_passes(
    exception_type,
):

    checks = []

    def broken():

        raise exception_type(
            "Synthetic failure."
        )

    passed = validator.perform_check(
        checks,

        "SYNTHETIC_TEST",

        "Synthetic integrity operation",

        broken,
    )

    assert passed is False

    assert len(checks) == 1

    assert checks[0].passed is False

    assert checks[0].critical is True


def test_successful_integrity_operation_recorded():

    checks = []

    passed = validator.perform_check(
        checks,

        "SYNTHETIC_SUCCESS",

        "Synthetic successful operation",

        lambda: None,
    )

    assert passed is True

    assert checks[0].passed is True

    assert checks[0].critical is True


@pytest.mark.parametrize(
    "function,code",
    [
        (
            "verify_pending_integrity",

            "PENDING_INTEGRITY",
        ),
        (
            "reconstruct_original_workbooks",

            "SOURCE_PROVENANCE",
        ),
        (
            "verify_mapping_authorization",

            "MAPPING_AUTHORIZATION",
        ),
        (
            "reconstruct_assignments",

            "GROUPING_AND_INHERITANCE",
        ),
        (
            "verify_source_accounting",

            "ORIGINAL_SOURCE_ACCOUNTING",
        ),
        (
            "verify_matching_decisions",

            "MATCHING_CORRESPONDENCE",
        ),
        (
            "verify_mapped_field_values",

            "MAPPED_FIELD_VALUES",
        ),
        (
            "verify_aggregate_values",

            "VOUCHER_AGGREGATION",
        ),
        (
            "verify_pipeline_coverage",

            "STRUCTURAL_CONSISTENCY",
        ),
        (
            "verify_fresh_replay",

            "FRESH_REPLAY",
        ),
    ],
)
def test_each_critical_check_failure_blocks_certification(
    exact_case,
    monkeypatch,
    function,
    code,
):

    def broken(*args, **kwargs):

        raise IndependentVerificationError(
            "Synthetic failed critical check."
        )

    monkeypatch.setattr(
        validator,

        function,

        broken,
    )

    assert_blocked(
        exact_case,

        code,
    )


# ==========================================================
# 25. VERIFICATION SUMMARY AND PREVIEWS
# ==========================================================

@pytest.mark.parametrize(
    "key,expected",
    [
        ("validator_version", "1.0.0"),

        ("verification_completed", True),

        ("total_checks", 10),

        ("passed_checks", 10),

        ("failed_checks", 0),

        ("integrity_verified", True),

        ("comparison_status", "Fully Matched"),

        ("can_export_report", True),
    ],
)
def test_successful_verification_summary(
    exact_case,
    key,
    expected,
):

    outcome = assert_verified(exact_case)

    summary = get_verification_summary(outcome)

    assert summary[key] == expected


def test_integrity_check_preview_contains_all_codes(
    exact_case,
):

    outcome = assert_verified(exact_case)

    rows = get_integrity_check_preview(
        outcome.report
    )

    assert tuple(
        row["Check Code"]

        for row in rows
    ) == CHECK_CODES

    assert all(
        row["Passed"] is True

        for row in rows
    )

    assert all(
        row["Critical"] is True

        for row in rows
    )


def test_failed_verification_summary_reports_blocked(
    exact_case,
):

    provenance = replace(
        exact_case.provenance,

        mapping_old_column=3,
    )

    outcome = assert_blocked(
        exact_case,

        "SOURCE_PROVENANCE",

        provenance=provenance,
    )

    summary = get_verification_summary(outcome)

    assert summary["integrity_verified"] is False

    assert summary["comparison_status"] == "Blocked"

    assert summary["failed_checks"] > 0

    assert summary["can_export_report"] is False


# ==========================================================
# 26. INVALID VERIFICATION REQUESTS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [None, {}, [], "invalid", 100],
)
def test_invalid_execution_rejected(exact_case, value):

    with pytest.raises(ComparisonValidationError):

        verify_comparison(
            value,

            exact_case.provenance,
        )


@pytest.mark.parametrize(
    "value",
    [None, {}, [], "invalid", 100],
)
def test_invalid_provenance_rejected(exact_case, value):

    with pytest.raises(ComparisonValidationError):

        verify_comparison(
            exact_case.execution,

            value,
        )


@pytest.mark.parametrize(
    "value",
    [None, {}, [], True, "verified"],
)
def test_invalid_export_result_rejected(
    exact_case,
    value,
):

    with pytest.raises(ExportAuthorizationError):

        authorize_verified_export(
            exact_case.execution,

            exact_case.provenance,

            value,
        )


@pytest.mark.parametrize(
    "value",
    [None, {}, [], True, 100],
)
def test_invalid_verification_summary_input(value):

    with pytest.raises(ComparisonValidationError):

        get_verification_summary(value)


@pytest.mark.parametrize(
    "value",
    [None, {}, [], True, 100],
)
def test_invalid_integrity_preview_input(value):

    with pytest.raises(ComparisonValidationError):

        get_integrity_check_preview(value)


def test_verification_original_record_limit(
    exact_case,
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_RECORDS",

        3,
    )

    with pytest.raises(ComparisonValidationError):

        verify_comparison(
            exact_case.execution,

            exact_case.provenance,
        )


def test_verification_original_record_limit_boundary(
    exact_case,
    monkeypatch,
):

    monkeypatch.setattr(
        validator,

        "MAX_VERIFICATION_RECORDS",

        4,
    )

    assert_verified(exact_case)


# ==========================================================
# 27. ORIGINAL WORKBOOK PROTECTION
# ==========================================================

def test_verification_preserves_original_source_collections(
    inherited_case,
):

    execution = inherited_case.execution

    original_old = execution.workbooks.old_data.records

    original_new = execution.workbooks.new_data.records

    original_mapping = execution.workbooks.mapping_data.mappings

    original_result = execution.result

    assert_verified(inherited_case)

    assert execution.workbooks.old_data.records is original_old

    assert execution.workbooks.new_data.records is original_new

    assert execution.workbooks.mapping_data.mappings is (
        original_mapping
    )

    assert execution.result is original_result

    assert_pending(execution)


def test_verification_preserves_original_fingerprints(
    inherited_case,
):

    provenance = inherited_case.provenance

    before = (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )

    assert_verified(inherited_case)

    after = (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )

    assert before == after


def test_verification_does_not_create_permanent_files(
    exact_case,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(tmp_path.rglob("*"))

    outcome = assert_verified(exact_case)

    authorize_verified_export(
        exact_case.execution,

        exact_case.provenance,

        outcome.result,
    )

    after = set(tmp_path.rglob("*"))

    assert before == after


# ==========================================================
# 28. PERMANENT 20,000-ORIGINAL-RECORD WORKLOAD
# ==========================================================

def test_large_independent_verification_workload():
    """
    Verify a complete 20,000-original-record workload.

    The single high-precision mismatch must survive
    comparison processing and independent verification.

    No hardware-dependent time threshold is imposed.
    """

    record_count = 10_000

    old_rows = [
        ["PO-1", "A", "0.01", f"Original {index}"]

        for index in range(record_count)
    ]

    new_rows = [
        ["PO-1", "A", "0.01", f"Updated {index}"]

        for index in range(record_count - 1)
    ]

    new_rows.append(
        [
            "PO-1",

            "A",

            "0.01000000000000000001",

            "One high-precision change",
        ]
    )

    new_rows.reverse()

    started = perf_counter()

    case = make_case(
        old_rows=old_rows,

        new_rows=new_rows,

        strict=True,
    )

    provenance = case.provenance

    workbooks = case.workbooks

    original_fingerprints = (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )

    original_old_records = workbooks.old_data.records

    original_new_records = workbooks.new_data.records

    with localcontext() as context:

        context.prec = 3

        flags = dict(context.flags)

        traps = dict(context.traps)

        sheet_started = perf_counter()

        sheet_outcome = assert_verified(
            case,

            DIFFERENCES_FOUND,
        )

        sheet_elapsed = (
            perf_counter() - sheet_started
        )

        sheet = case.execution

        assert sheet.item_matching_result.matched_count == 9999

        assert sheet.item_matching_result.mismatched_count == 1

        assert sheet.item_matching_result.ambiguous_count == 0

        assert sheet.item_matching_result.missing_count == 0

        assert sheet.item_matching_result.extra_count == 0

        assert sheet.aggregation_result.aggregate_count == 0

        assert sheet.old_original_accounted_records == 10_000

        assert sheet.new_original_accounted_records == 10_000

        voucher = change_comparison_scope(
            sheet,

            VOUCHER,

            selected_identity=identity("PO-1"),
        )

        voucher_case = SimpleNamespace(
            provenance=provenance,

            workbooks=workbooks,

            execution=voucher,
        )

        voucher_started = perf_counter()

        voucher_outcome = assert_verified(
            voucher_case,

            DIFFERENCES_FOUND,
        )

        voucher_elapsed = (
            perf_counter() - voucher_started
        )

        assert voucher.workbooks is workbooks

        assert voucher.preparation.require_all_mappings is True

        assert voucher.item_matching_result.matched_count == 9999

        assert voucher.item_matching_result.mismatched_count == 1

        assert voucher.item_matching_result.ambiguous_count == 0

        assert voucher.item_matching_result.missing_count == 0

        assert voucher.item_matching_result.extra_count == 0

        assert voucher.old_original_accounted_records == 10_000

        assert voucher.new_original_accounted_records == 10_000

        aggregate = (
            voucher_outcome.result.transactions[0]
            .aggregates[0]
        )

        assert aggregate.old_value == D("100")

        assert aggregate.new_value == D(
            "100.00000000000000000001"
        )

        assert aggregate.difference == D("1E-20")

        assert aggregate.status == FieldStatus.MISMATCHED

        assert aggregate.old_contributing_records == 10_000

        assert aggregate.new_contributing_records == 10_000

        audit = (
            voucher.aggregation_result
            .transaction_audits[0]
            .fields[0]
        )

        assert audit.old_audit.examined_rows == (
            workbooks.old_data.excel_rows
        )

        assert audit.new_audit.examined_rows == (
            workbooks.new_data.excel_rows
        )

        assert audit.old_audit.contributing_rows == (
            workbooks.old_data.excel_rows
        )

        assert audit.new_audit.contributing_rows == (
            workbooks.new_data.excel_rows
        )

        assert sheet_outcome.integrity_verified

        assert voucher_outcome.integrity_verified

        assert sheet_outcome.can_export_report

        assert voucher_outcome.can_export_report

        assert_pending(sheet)

        assert_pending(voucher)

        assert context.prec == 3

        assert dict(context.flags) == flags

        assert dict(context.traps) == traps

    assert workbooks.old_data.records is original_old_records

    assert workbooks.new_data.records is original_new_records

    assert (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,

    ) == original_fingerprints

    elapsed = perf_counter() - started

    print()

    print("=" * 70)

    print(
        "20,000-ORIGINAL-RECORD INDEPENDENT "
        "VERIFICATION WORKLOAD PASSED"
    )

    print("=" * 70)

    print("Old original records:", record_count)

    print("New original records:", record_count)

    print("Matched pairs:", 9999)

    print("Mismatched pairs:", 1)

    print("Ambiguous records:", 0)

    print("Exact old total:", aggregate.old_value)

    print("Exact new total:", aggregate.new_value)

    print("Exact difference:", aggregate.difference)

    print(
        "Sheet integrity checks:",

        sheet_outcome.report.passed_checks,
    )

    print(
        "Voucher integrity checks:",

        voucher_outcome.report.passed_checks,
    )

    print(
        "Sheet verification duration:",

        f"{sheet_elapsed:.3f} seconds",
    )

    print(
        "Voucher verification duration:",

        f"{voucher_elapsed:.3f} seconds",
    )

    print(
        "Total workload duration:",

        f"{elapsed:.3f} seconds",
    )

    print("Original source records removed: 0")

    print("Original pending results unchanged.")

    print("Original workbook fingerprints unchanged.")

def test_multiple_transaction_sheet_independent_verification():

    case = make_case(
        old_rows=[
            ["PO-1", "A", 100, "Exact match"],
            ["PO-2", "B", 200, "Changed amount"],
            ["PO-3", "C", 300, "Missing transaction"],
        ],

        new_rows=[
            ["PO-4", "D", 400, "Additional transaction"],
            ["PO-2", "B", 210, "Changed amount"],
            ["PO-1", "A", 100, "Exact match"],
        ],
    )

    outcome = assert_verified(
        case,
        DIFFERENCES_FOUND,
    )

    assert len(outcome.result.transactions) == 4

    matching = case.execution.item_matching_result

    assert matching.matched_count == 1

    assert matching.mismatched_count == 1

    assert matching.missing_count == 1

    assert matching.extra_count == 1

    assert matching.ambiguous_count == 0

    assert case.execution.old_original_accounted_records == 3

    assert case.execution.new_original_accounted_records == 3

    assert case.execution.aggregation_result.aggregate_count == 0
