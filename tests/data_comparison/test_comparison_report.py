
"""
Permanent automated tests for the Excel Comparison Report.

All source workbooks and report artifacts are synthetic.

Tests cover:
- Fresh independent export authorization.
- Separate Sheet and Voucher report structures.
- Complete original physical source accounting.
- Exact numerical representation.
- Duplicate and ambiguous records.
- Original cell highlighting.
- Protected formulas and Excel errors.
- Mapping and integrity verification.
- Report tampering detection.
- Worksheet and resource limits.
- Temporary file cleanup.
- Permanent 20,000-original-record workload.
"""

from collections import Counter
from dataclasses import replace
from datetime import date, datetime, time, timedelta
from decimal import Decimal, localcontext
from hashlib import sha256
from io import BytesIO
from time import perf_counter
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import pytest

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from openpyxl.worksheet import _writer

import core.data_comparison.comparison_report as report

from core.data_comparison.models import (
    DataComparisonError,
    ColumnPair,
    ComparisonConfig,
    ComparisonMode,
    ComparisonStatus,
    FieldComparisonRule,
    ValueComparisonType,
    AggregationMethod,
    IntegrityCheck,
    IntegrityReport,
)

from core.data_comparison.comparison_engine import (
    load_comparison_workbooks,
    execute_comparison,
    change_comparison_scope,
)

from core.data_comparison.validator import (
    VerificationSource,
    ComparisonProvenance,
    certify_comparison,
    ExportAuthorizationError,
)

from core.data_comparison.comparison_report import (
    COMPARISON_REPORT_VERSION,
    REPORT_MIME_TYPE,
    ComparisonReportError,
    ReportLimitError,
    ReportVerificationError,
    ComparisonReportOptions,
    ComparisonReportArtifact,
    generate_comparison_report,
    verify_comparison_report,
    get_report_summary,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

D = Decimal

SHEET = ComparisonMode.SHEET
VOUCHER = ComparisonMode.VOUCHER

NUMERIC = ValueComparisonType.NUMERIC
SUM = AggregationMethod.SUM
COUNT = AggregationMethod.COUNT
CONSISTENT = AggregationMethod.CONSISTENT_VALUE
NONE = AggregationMethod.NONE

EXPECTED_SHEET_NAMES = (
    "Summary",
    "Transaction Status",
    "Matched Records",
    "Mismatched Records",
    "Old Mismatched Rows",
    "New Mismatched Rows",
    "Missing Records",
    "Extra Records",
    "Ambiguous Records",
    "Unassigned Records",
    "Field Differences",
    "Old Original Data",
    "New Original Data",
    "Column Mapping",
    "Validation Findings",
    "Integrity Verification",
    "Cell Representation",
)

EXPECTED_VOUCHER_NAMES = (
    "Summary",
    "Transaction Status",
    "Old Voucher Data",
    "New Voucher Data",
    "Matched Records",
    "Mismatched Records",
    "Old Mismatched Rows",
    "New Mismatched Rows",
    "Field Differences",
    "Total Comparison",
    "Aggregate Audit",
    "Missing Items",
    "Extra Items",
    "Ambiguous Records",
    "Unassigned Records",
    "Unselected Records",
    "Old Original Data",
    "New Original Data",
    "Column Mapping",
    "Validation Findings",
    "Integrity Verification",
    "Cell Representation",
)

HEADERS = [
    "ID",
    "Item",
    "Amount",
    "Remarks",
]


# ==========================================================
# 2. SYNTHETIC WORKBOOK HELPERS
# ==========================================================

def workbook_bytes(rows, configure=None):

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"

    stream = BytesIO()

    try:

        for row in rows:
            worksheet.append(row)

        if configure is not None:
            configure(worksheet)

        workbook.save(stream)

        return stream.getvalue()

    finally:

        workbook.close()
        stream.close()


def identity(value):

    return (("text", value),)


def make_case(
    old_rows,
    new_rows,
    *,
    mode=SHEET,
    method=SUM,
    tolerance=D("0"),
    inherit_old=False,
    inherit_new=False,
    mapping_rows=None,
    old_configure=None,
    new_configure=None,
    old_content=None,
    new_content=None,
):

    if mapping_rows is None:

        mapping_rows = [
            ["Old", "New"],
            ["Amount", "Amount"],
        ]

    if old_content is None:

        old_content = workbook_bytes(
            [HEADERS, *old_rows],
            old_configure,
        )

    if new_content is None:

        new_content = workbook_bytes(
            [HEADERS, *new_rows],
            new_configure,
        )

    provenance = ComparisonProvenance(
        old=VerificationSource(
            old_content,
            "old.xlsx",
            "Data",
        ),

        new=VerificationSource(
            new_content,
            "new.xlsx",
            "Data",
        ),

        mapping=VerificationSource(
            workbook_bytes(mapping_rows),
            "mapping.xlsx",
            "Data",
        ),
    )

    workbooks = load_comparison_workbooks(
        provenance.old.content,
        provenance.old.filename,
        provenance.old.sheet_name,

        provenance.new.content,
        provenance.new.filename,
        provenance.new.sheet_name,

        provenance.mapping.content,
        provenance.mapping.filename,
        provenance.mapping.sheet_name,
    )

    config = ComparisonConfig(
        mode=mode,

        primary_key=ColumnPair(1, 1),

        item_key=ColumnPair(2, 2),

        selected_identity=(
            identity("PO-1")
            if mode == VOUCHER
            else None
        ),

        inherit_old_parent_id=inherit_old,

        inherit_new_parent_id=inherit_new,

        field_rules=(
            FieldComparisonRule(
                ColumnPair(3, 3, NUMERIC),

                numeric_tolerance=tolerance,

                aggregation_method=method,
            ),
        ),
    )

    execution = execute_comparison(
        workbooks,
        config,
    )

    outcome = certify_comparison(
        execution,
        provenance,
    )

    assert outcome.integrity_verified, [
        (check.code, check.details)

        for check in outcome.report.checks

        if not check.passed
    ]

    return execution, provenance, outcome.result


def change_scope(case, mode):

    execution, provenance, _ = case

    changed = change_comparison_scope(
        execution,
        mode,
        selected_identity=(
            identity("PO-1")
            if mode == VOUCHER
            else None
        ),
    )

    outcome = certify_comparison(
        changed,
        provenance,
    )

    assert outcome.integrity_verified

    return changed, provenance, outcome.result


def generate(case, options=None):

    return generate_comparison_report(
        *case,
        options=options,
    )


def reopen(artifact):

    return load_workbook(
        BytesIO(artifact.content),

        read_only=False,

        data_only=False,

        keep_links=False,
    )


def records(worksheet):

    return list(
        worksheet.iter_rows(
            min_row=2,
            values_only=True,
        )
    )


def summary_dict(workbook):

    return dict(
        workbook["Summary"].iter_rows(
            min_row=2,
            max_col=2,
            values_only=True,
        )
    )


def row_count(workbook, name):

    return workbook[name].max_row - 1


def mutate_report(artifact, operation):

    workbook = reopen(artifact)

    stream = BytesIO()

    try:

        operation(workbook)

        workbook.save(stream)

        return stream.getvalue()

    finally:

        workbook.close()
        stream.close()


def fill_color(cell):

    if cell.fill.patternType != "solid":
        return None

    return cell.fill.fgColor.rgb[-6:].upper()


def assert_no_active_formula(workbook):

    for worksheet in workbook.worksheets:

        for row in worksheet.iter_rows():

            for cell in row:

                assert cell.data_type not in ("f", "e")


def patch_raw_numeric(content, coordinate, numeric_text):
    """
    Insert exact numeric XML directly.

    openpyxl's normal writer can round long numeric
    values before the reader ever receives them.
    """

    source = BytesIO(content)
    target = BytesIO()

    namespace = {
        "x": (
            "http://schemas.openxmlformats.org/"
            "spreadsheetml/2006/main"
        )
    }

    with ZipFile(source, "r") as original:

        with ZipFile(target, "w") as changed:

            for entry in original.infolist():

                value = original.read(entry.filename)

                if entry.filename == "xl/worksheets/sheet1.xml":

                    root = ET.fromstring(value)

                    cell = root.find(
                        f".//x:c[@r='{coordinate}']",
                        namespace,
                    )

                    assert cell is not None

                    numeric = cell.find(
                        "x:v",
                        namespace,
                    )

                    assert numeric is not None

                    numeric.text = numeric_text

                    value = ET.tostring(
                        root,
                        encoding="utf-8",
                        xml_declaration=True,
                    )

                changed.writestr(entry, value)

    return target.getvalue()


# ==========================================================
# 3. SHARED FIXTURES
# ==========================================================

@pytest.fixture(scope="module")
def sheet_case():

    return make_case(
        [
            ["PO-1", "A", 100, "Old A"],
            ["PO-1", "B", 200, "Old B"],
            ["PO-1", "C", 0, "Missing"],
            ["PO-1", "D", 50, "Duplicate 1"],
            ["PO-1", "D", 50, "Duplicate 2"],
            ["PO-2", "X", 900, "Outside voucher"],
            [None, "ORPHAN", 800, "Unassigned"],
        ],
        [
            ["PO-1", "B", 210, "New B"],
            ["PO-1", "A", 100, "New A"],
            ["PO-1", "E", 0, "Extra"],
            ["PO-1", "D", 50, "Duplicate 1"],
            ["PO-1", "D", 50, "Duplicate 2"],
            ["PO-2", "X", 900, "Outside voucher"],
            [None, "ORPHAN", 700, "Unassigned"],
        ],
    )


@pytest.fixture(scope="module")
def voucher_case(sheet_case):

    return change_scope(
        sheet_case,
        VOUCHER,
    )


@pytest.fixture(scope="module")
def sheet_artifact(sheet_case):

    return generate(sheet_case)


@pytest.fixture(scope="module")
def voucher_artifact(voucher_case):

    return generate(voucher_case)


@pytest.fixture(scope="module")
def precision_case():

    return make_case(
        [
            ["PO-1", "A", "100", "=1+1"],
        ],
        [
            [
                "PO-1",
                "A",
                "100.00000000000000000001",
                "=2+2",
            ],
        ],
        mode=VOUCHER,
    )


@pytest.fixture(scope="module")
def precision_artifact(precision_case):

    return generate(precision_case)


# ==========================================================
# 4. PUBLIC ARTIFACT AND REPORT STRUCTURE
# ==========================================================

def test_report_version():

    assert COMPARISON_REPORT_VERSION == "1.0.0"


def test_sheet_report_artifact(sheet_artifact):

    assert isinstance(
        sheet_artifact,
        ComparisonReportArtifact,
    )

    assert type(sheet_artifact.content) is bytes

    assert sheet_artifact.content.startswith(b"PK")

    assert sheet_artifact.reopen_verified is True

    assert sheet_artifact.mime_type == REPORT_MIME_TYPE

    assert sheet_artifact.size_bytes == len(
        sheet_artifact.content
    )

    assert sheet_artifact.fingerprint == sha256(
        sheet_artifact.content
    ).hexdigest()


def test_sheet_report_filename(sheet_artifact):

    assert sheet_artifact.filename == (
        "ERP_Sheet_Comparison_Verified.xlsx"
    )


def test_voucher_report_filename(voucher_artifact):

    assert voucher_artifact.filename == (
        "ERP_Voucher_PO-1_Verified.xlsx"
    )


@pytest.mark.parametrize(
    "fixture_name,expected",
    [
        ("sheet_artifact", EXPECTED_SHEET_NAMES),
        ("voucher_artifact", EXPECTED_VOUCHER_NAMES),
    ],
)
def test_exact_worksheet_structure(
    request,
    fixture_name,
    expected,
):

    artifact = request.getfixturevalue(
        fixture_name
    )

    assert artifact.worksheet_names == expected

    workbook = reopen(artifact)

    try:

        assert tuple(workbook.sheetnames) == expected

        assert len(workbook.sheetnames) == len(expected)

    finally:

        workbook.close()


def test_sheet_contains_no_aggregate_reports(
    sheet_artifact,
):

    assert "Total Comparison" not in (
        sheet_artifact.worksheet_names
    )

    assert "Aggregate Audit" not in (
        sheet_artifact.worksheet_names
    )

    workbook = reopen(sheet_artifact)

    try:

        assert summary_dict(workbook)[
            "Aggregate Fields Calculated"
        ] == 0

    finally:

        workbook.close()


@pytest.mark.parametrize(
    "fixture_name",
    ["sheet_artifact", "voucher_artifact"],
)
def test_artifact_row_counts_match_excel(
    request,
    fixture_name,
):

    artifact = request.getfixturevalue(
        fixture_name
    )

    workbook = reopen(artifact)

    try:

        assert artifact.worksheet_row_counts == tuple(
            (
                worksheet.title,
                worksheet.max_row,
            )

            for worksheet in workbook.worksheets
        )

    finally:

        workbook.close()


# ==========================================================
# 5. COMPLETE ORIGINAL RECORD COVERAGE
# ==========================================================

@pytest.mark.parametrize(
    "fixture_name",
    ["sheet_artifact", "voucher_artifact"],
)
@pytest.mark.parametrize(
    "sheet_name,role",
    [
        ("Old Original Data", "Old"),
        ("New Original Data", "New"),
    ],
)
def test_all_original_physical_rows_retained(
    request,
    fixture_name,
    sheet_name,
    role,
):

    artifact = request.getfixturevalue(
        fixture_name
    )

    workbook = reopen(artifact)

    try:

        rows = records(workbook[sheet_name])

        assert len(rows) == 7

        assert tuple(
            row[1] for row in rows
        ) == tuple(range(2, 9))

        assert Counter(
            row[1] for row in rows
        ) == Counter(range(2, 9))

        assert all(
            row[0] == role
            for row in rows
        )

    finally:

        workbook.close()


def test_original_unmapped_values_retained(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        old = workbook["Old Original Data"]

        assert old["M2"].value == "Old A"

        assert old["M3"].value == "Old B"

        assert old["M5"].value == "Duplicate 1"

        assert old["M6"].value == "Duplicate 2"

        assert old["M8"].value == "Unassigned"

    finally:

        workbook.close()


@pytest.mark.parametrize(
    "name,expected",
    [
        ("Matched Records", 4),
        ("Mismatched Records", 1),
        ("Missing Records", 1),
        ("Extra Records", 1),
        ("Ambiguous Records", 0),
        ("Unassigned Records", 2),
        ("Old Mismatched Rows", 1),
        ("New Mismatched Rows", 1),
        ("Field Differences", 1),
        ("Transaction Status", 2),
    ],
)
def test_sheet_classification_counts(
    sheet_artifact,
    name,
    expected,
):

    workbook = reopen(sheet_artifact)

    try:

        assert row_count(
            workbook,
            name,
        ) == expected

    finally:

        workbook.close()


@pytest.mark.parametrize(
    "name,expected",
    [
        ("Old Voucher Data", 5),
        ("New Voucher Data", 5),
        ("Matched Records", 3),
        ("Mismatched Records", 1),
        ("Missing Items", 1),
        ("Extra Items", 1),
        ("Unselected Records", 2),
        ("Unassigned Records", 2),
        ("Transaction Status", 1),
        ("Total Comparison", 1),
        ("Aggregate Audit", 12),
    ],
)
def test_voucher_classification_counts(
    voucher_artifact,
    name,
    expected,
):

    workbook = reopen(voucher_artifact)

    try:

        assert row_count(
            workbook,
            name,
        ) == expected

    finally:

        workbook.close()


def test_unselected_records_not_reported_as_missing(
    voucher_artifact,
):

    workbook = reopen(voucher_artifact)

    try:

        rows = records(
            workbook["Unselected Records"]
        )

        assert {
            row[0] for row in rows
        } == {"Old", "New"}

        assert all(
            row[1] == 7
            for row in rows
        )

        assert all(
            row[6] == "Unselected"
            for row in rows
        )

        missing = records(
            workbook["Missing Items"]
        )

        assert len(missing) == 1

        assert missing[0][3] == 4

    finally:

        workbook.close()


def test_original_source_accounting_summary(
    voucher_artifact,
):

    workbook = reopen(voucher_artifact)

    try:

        summary = summary_dict(workbook)

        for role in ("Old", "New"):

            assert summary[
                f"{role} Original Records"
            ] == 7

            assert summary[
                f"{role} Compared Records"
            ] == 5

            assert summary[
                f"{role} Unassigned Records"
            ] == 1

            assert summary[
                f"{role} Unselected Records"
            ] == 1

            assert summary[
                f"{role} Accounted Records"
            ] == 7

    finally:

        workbook.close()


# ==========================================================
# 6. EXACT MISMATCH HIGHLIGHTING
# ==========================================================

def test_only_old_differing_source_cell_highlighted(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        worksheet = workbook["Old Original Data"]

        highlighted = {
            cell.coordinate

            for row in worksheet.iter_rows(
                min_row=2
            )

            for cell in row

            if fill_color(cell) == "FECACA"
        }

        assert highlighted == {"L3"}

        assert worksheet["L3"].value == 200

    finally:

        workbook.close()


def test_only_new_differing_source_cell_highlighted(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        worksheet = workbook["New Original Data"]

        highlighted = {
            cell.coordinate

            for row in worksheet.iter_rows(
                min_row=2
            )

            for cell in row

            if fill_color(cell) == "FECACA"
        }

        assert highlighted == {"L2"}

        assert worksheet["L2"].value == 210

    finally:

        workbook.close()


def test_field_difference_physical_coordinates(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        row = records(
            workbook["Field Differences"]
        )[0]

        assert row[1] == 3

        assert row[2] == 2

        assert row[3] == "Amount"

        assert row[4] == "Amount"

        assert row[5] == 3

        assert row[6] == 3

        assert D(str(row[7])) == D("200")

        assert D(str(row[8])) == D("210")

        assert row[9] == "Mismatched"

        assert D(str(row[10])) == D("10")

    finally:

        workbook.close()


def test_unmapped_remarks_not_highlighted(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        assert fill_color(
            workbook["Old Original Data"]["M3"]
        ) is None

        assert fill_color(
            workbook["New Original Data"]["M2"]
        ) is None

    finally:

        workbook.close()


def test_tolerance_has_distinct_highlight():

    case = make_case(
        [["PO-1", "A", "100", "Old"]],

        [["PO-1", "A", "100.001", "New"]],

        tolerance=D("0.01"),
    )

    artifact = generate(case)

    workbook = reopen(artifact)

    try:

        assert fill_color(
            workbook["Old Original Data"]["L2"]
        ) == "FEF3C7"

        assert fill_color(
            workbook["New Original Data"]["L2"]
        ) == "FEF3C7"

    finally:

        workbook.close()


def test_protected_mapped_value_has_review_highlight():

    case = make_case(
        [["PO-1", "A", "=1+1", "Formula"]],

        [["PO-1", "A", 2, "Number"]],
    )

    artifact = generate(case)

    workbook = reopen(artifact)

    try:

        cell = workbook[
            "Old Original Data"
        ]["L2"]

        assert cell.value == "=1+1"

        assert cell.data_type == "s"

        assert fill_color(cell) == "E0E7FF"

        assert artifact.comparison_status == (
            "Review Required"
        )

    finally:

        workbook.close()


# ==========================================================
# 7. DUPLICATES AND AMBIGUOUS CORRESPONDENCE
# ==========================================================

def test_duplicate_occurrences_not_collapsed(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        old = records(
            workbook["Old Original Data"]
        )

        duplicates = [
            row for row in old
            if row[10] == "D"
        ]

        assert len(duplicates) == 2

        assert {
            row[1] for row in duplicates
        } == {5, 6}

    finally:

        workbook.close()


def test_ambiguous_records_have_no_invented_pairing():

    case = make_case(
        [
            ["PO-1", "A", 10, "Old 1"],
            ["PO-1", "A", 20, "Old 2"],
        ],
        [
            ["PO-1", "A", 12, "New 1"],
            ["PO-1", "A", 18, "New 2"],
        ],
        mode=VOUCHER,
    )

    artifact = generate(case)

    workbook = reopen(artifact)

    try:

        rows = records(
            workbook["Ambiguous Records"]
        )

        assert len(rows) == 4

        assert all(
            (row[3] is None) != (row[4] is None)

            for row in rows
        )

        assert row_count(
            workbook,
            "Mismatched Records",
        ) == 0

        assert row_count(
            workbook,
            "Field Differences",
        ) == 0

        for name in (
            "Old Original Data",
            "New Original Data",
        ):

            for row in workbook[name].iter_rows(
                min_row=2
            ):

                assert all(
                    fill_color(cell) is None

                    for cell in row
                )

        total = records(
            workbook["Total Comparison"]
        )[0]

        assert D(str(total[6])) == D("30")

        assert D(str(total[7])) == D("30")

        assert D(str(total[9])) == D("0")

        assert artifact.comparison_status == (
            "Review Required"
        )

    finally:

        workbook.close()


# ==========================================================
# 8. VOUCHER AGGREGATE VALUES AND AUDIT
# ==========================================================

def test_exact_voucher_sum(voucher_artifact):

    workbook = reopen(voucher_artifact)

    try:

        row = records(
            workbook["Total Comparison"]
        )[0]

        assert row[1] == "Amount"

        assert row[5] == "Sum"

        assert D(str(row[6])) == D("400")

        assert D(str(row[7])) == D("410")

        assert D(str(row[9])) == D("10")

        assert row[10] == 5

        assert row[11] == 5

    finally:

        workbook.close()


def test_aggregate_audit_physical_source_rows(
    voucher_artifact,
):

    workbook = reopen(voucher_artifact)

    try:

        rows = records(
            workbook["Aggregate Audit"]
        )

        summaries = [
            row for row in rows
            if row[5] == "Side Summary"
        ]

        occurrences = [
            row for row in rows
            if row[5] == "Source Occurrence"
        ]

        assert len(summaries) == 2

        assert len(occurrences) == 10

        for role in ("Old", "New"):

            assert Counter(
                row[6]

                for row in occurrences

                if row[1] == role

            ) == Counter(range(2, 7))

        assert all(
            row[6] != 7

            for row in occurrences
        )

    finally:

        workbook.close()


@pytest.mark.parametrize(
    "method,old,new,expected",
    [
        (
            COUNT,
            [100, 100, None, 0],
            [100, 0],
            ("3", "2", "-1"),
        ),
        (
            CONSISTENT,
            [3500, 3500, None],
            [3700, None, 3700],
            ("3500", "3700", "200"),
        ),
        (
            SUM,
            [0],
            [0],
            ("0", "0", "0"),
        ),
    ],
)
def test_configured_aggregation_methods(
    method,
    old,
    new,
    expected,
):

    case = make_case(
        [
            ["PO-1", f"I-{index}", value, "Old"]

            for index, value in enumerate(old)
        ],
        [
            ["PO-1", f"I-{index}", value, "New"]

            for index, value in enumerate(new)
        ],
        mode=VOUCHER,
        method=method,
    )

    workbook = reopen(generate(case))

    try:

        total = records(
            workbook["Total Comparison"]
        )[0]

        assert tuple(
            D(str(total[index]))

            for index in (6, 7, 9)

        ) == tuple(
            D(value) for value in expected
        )

    finally:

        workbook.close()


def test_absent_voucher_total_not_replaced_with_zero():

    case = make_case(
        [["PO-1", "A", 0, "Old"]],

        [],

        mode=VOUCHER,
    )

    workbook = reopen(generate(case))

    try:

        row = records(
            workbook["Total Comparison"]
        )[0]

        assert D(str(row[6])) == D("0")

        assert row[7] is None

        assert row[9] is None

    finally:

        workbook.close()


def test_no_active_voucher_aggregation():

    case = make_case(
        [["PO-1", "A", 100, "Old"]],

        [["PO-1", "A", 100, "New"]],

        mode=VOUCHER,
        method=NONE,
    )

    workbook = reopen(generate(case))

    try:

        assert row_count(
            workbook,
            "Total Comparison",
        ) == 0

        assert row_count(
            workbook,
            "Aggregate Audit",
        ) == 0

    finally:

        workbook.close()


# ==========================================================
# 9. HIGH PRECISION NUMERIC REPRESENTATION
# ==========================================================

def test_exact_high_precision_aggregate(
    precision_artifact,
):

    workbook = reopen(precision_artifact)

    try:

        worksheet = workbook["Total Comparison"]

        assert worksheet["H2"].value == (
            "100.00000000000000000001"
        )

        assert worksheet["H2"].data_type == "s"

        assert worksheet["J2"].data_type == "s"

        assert D(
            worksheet["J2"].value
        ) == D("1E-20")

    finally:

        workbook.close()


def test_exact_high_precision_field_difference(
    precision_artifact,
):

    workbook = reopen(precision_artifact)

    try:

        worksheet = workbook["Field Differences"]

        assert D(
            worksheet["K2"].value
        ) == D("1E-20")

        assert worksheet["K2"].data_type == "s"

    finally:

        workbook.close()


def test_report_preserves_decimal_context(
    precision_case,
):

    with localcontext() as context:

        context.prec = 3

        flags = dict(context.flags)

        traps = dict(context.traps)

        artifact = generate(precision_case)

        assert artifact.reopen_verified

        assert context.prec == 3

        assert dict(context.flags) == flags

        assert dict(context.traps) == traps


@pytest.mark.parametrize(
    "value,expected",
    [
        (D("100"), 100),

        (D("123456789012345"), 123456789012345),

        (
            D("1234567890123456"),
            "1234567890123456",
        ),

        (
            D("100.00000000000000000001"),
            "100.00000000000000000001",
        ),

        (D("1E-20"), "1E-20"),

        (D("100.00"), "100.00"),

        (D("-0"), "-0"),

        (D("0.0000"), "0.0000"),
    ],
)
def test_independent_decimal_encoding_policy(
    value,
    expected,
):

    encoded = report.encode_cell(
        report.ReportCell(value)
    )

    assert type(encoded.value) is type(expected)

    assert encoded.value == expected


def test_raw_excel_numeric_xml_preserved():

    raw_old = "123456789012345.123456789"

    raw_new = "123456789012345.123456790"

    source = workbook_bytes(
        [
            HEADERS,
            ["PO-1", "A", 100, "Raw numeric"],
        ]
    )

    old = patch_raw_numeric(
        source,
        "C2",
        raw_old,
    )

    new = patch_raw_numeric(
        source,
        "C2",
        raw_new,
    )

    case = make_case(
        [],
        [],

        mode=VOUCHER,

        old_content=old,

        new_content=new,
    )

    workbook = reopen(generate(case))

    try:

        old_cell = workbook[
            "Old Original Data"
        ]["L2"]

        new_cell = workbook[
            "New Original Data"
        ]["L2"]

        assert old_cell.value == raw_old

        assert new_cell.value == raw_new

        assert old_cell.data_type == "s"

        assert new_cell.data_type == "s"

        total = workbook["Total Comparison"]

        assert D(str(
            total["J2"].value
        )) == D("0.000000001")

        representations = records(
            workbook["Cell Representation"]
        )

        assert any(
            row[8] == raw_old

            and row[9] == "ORIGINAL_NUMERIC_TEXT"

            for row in representations
        )

    finally:

        workbook.close()


def test_leading_zero_numeric_format_preserved():

    def configure(worksheet):

        worksheet["A2"].number_format = "00000"

    case = make_case(
        [[110, "A", 100, "Old"]],

        [[110, "A", 100, "New"]],

        old_configure=configure,

        new_configure=configure,
    )

    workbook = reopen(generate(case))

    try:

        cell = workbook[
            "Old Original Data"
        ]["J2"]

        assert cell.value == "00110"

        assert cell.data_type == "s"

        assert any(
            row[9] == "ZERO_PADDED_IDENTIFIER_TEXT"

            for row in records(
                workbook["Cell Representation"]
            )
        )

    finally:

        workbook.close()


# ==========================================================
# 10. BLANK, ZERO AND TEMPORAL VALUES
# ==========================================================

def test_blank_and_zero_remain_distinct():

    case = make_case(
        [["PO-1", "A", 0, None]],

        [["PO-1", "A", 0, None]],
    )

    workbook = reopen(generate(case))

    try:

        worksheet = workbook["Old Original Data"]

        assert worksheet["L2"].value == 0

        assert worksheet["L2"].data_type == "n"

        assert worksheet["M2"].value is None

    finally:

        workbook.close()


@pytest.mark.parametrize(
    "value,expected,representation",
    [
        (
            date(2026, 12, 14),
            "2026-12-14",
            "DATE_ISO_TEXT",
        ),
        (
            datetime(
                2026, 12, 14,
                13, 25, 10, 123456,
            ),
            "2026-12-14T13:25:10.123456",
            "DATETIME_ISO_TEXT",
        ),
        (
            time(13, 25, 10, 123456),
            "13:25:10.123456",
            "TIME_ISO_TEXT",
        ),
        (
            timedelta(
                days=2,
                seconds=30,
                microseconds=123456,
            ),
            (
                '{"days":2,"seconds":30,'
                '"microseconds":123456}'
            ),
            "DURATION_JSON",
        ),
    ],
)
def test_temporal_encoding(
    value,
    expected,
    representation,
):

    encoded = report.encode_cell(
        report.ReportCell(value)
    )

    assert encoded.value == expected

    assert encoded.representation == representation


@pytest.mark.parametrize(
    "value",
    [True, False],
)
def test_boolean_type_preserved(value):

    encoded = report.encode_cell(
        report.ReportCell(value)
    )

    assert type(encoded.value) is bool

    assert encoded.value is value


def test_empty_text_distinct_from_blank():

    empty = report.encode_cell(
        report.ReportCell("")
    )

    blank = report.encode_cell(
        report.ReportCell(None)
    )

    assert empty.value == '""'

    assert empty.representation == "EMPTY_TEXT_JSON"

    assert blank.value is None


# ==========================================================
# 11. FORMULA INJECTION AND SPECIAL TEXT
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [
        "=1+1",
        "=HYPERLINK(\"https://example.invalid\")",
        "+123",
        "-123",
        "@test",
        "  =1+1",
        "#N/A",
        "#DIV/0!",
        "00110",
        "Normal text",
        "Arabic: مرحبا",
        "中文",
        "Line 1\nLine 2",
        "Tabs\tretained",
    ],
)
def test_source_text_remains_inert(value):

    case = make_case(
        [["PO-1", "A", 100, value]],

        [["PO-1", "A", 100, value]],
    )

    workbook = reopen(generate(case))

    try:

        cell = workbook[
            "Old Original Data"
        ]["M2"]

        assert cell.value == value

        assert cell.data_type == "s"

        assert_no_active_formula(workbook)

    finally:

        workbook.close()


def test_all_report_worksheets_have_no_active_formulas(
    precision_artifact,
):

    workbook = reopen(precision_artifact)

    try:

        assert_no_active_formula(workbook)

    finally:

        workbook.close()


def test_illegal_xml_text_is_reversibly_escaped():

    import json

    original = "Text\x01with\x00controls"

    encoded = report.encode_cell(
        report.ReportCell(original)
    )

    assert encoded.representation == "JSON_ESCAPED_TEXT"

    assert json.loads(
        encoded.value
    ) == original


@pytest.mark.parametrize(
    "value",
    [
        "A" * 32768,

        "😀" * 16384,
    ],
)
def test_excel_text_overflow_rejected(value):

    with pytest.raises(ReportLimitError):

        report.encode_cell(
            report.ReportCell(value)
        )


def test_excel_text_boundary_accepted():

    text = "A" * 32767

    encoded = report.encode_cell(
        report.ReportCell(text)
    )

    assert encoded.value == text


# ==========================================================
# 12. ORIGINAL INHERITANCE AND PHYSICAL ROWS
# ==========================================================

def test_inherited_original_id_remains_blank():

    case = make_case(
        [
            ["PO-1", "A", 100, "Parent"],
            [None, "B", 200, "Child"],
        ],

        [
            ["PO-1", "A", 100, "Parent"],
            [None, "B", 200, "Child"],
        ],

        mode=VOUCHER,

        inherit_old=True,

        inherit_new=True,
    )

    workbook = reopen(generate(case))

    try:

        for name in (
            "Old Original Data",
            "New Original Data",
            "Old Voucher Data",
            "New Voucher Data",
        ):

            worksheet = workbook[name]

            assert worksheet["J3"].value is None

            assert worksheet["F3"].value == 2

            assert worksheet["B3"].value == 3

            assert worksheet["G3"].value == "Compared"

    finally:

        workbook.close()


def test_blank_separator_and_orphan_retained():

    rows = [
        ["PO-1", "A", 100, "Parent"],

        [None, None, None, None],

        [None, "B", 200, "Orphan"],
    ]

    case = make_case(
        rows,
        rows,

        inherit_old=True,

        inherit_new=True,
    )

    workbook = reopen(generate(case))

    try:

        assert row_count(
            workbook,
            "Old Original Data",
        ) == 3

        assert row_count(
            workbook,
            "New Original Data",
        ) == 3

        assert row_count(
            workbook,
            "Unassigned Records",
        ) == 4

        old = workbook["Old Original Data"]

        assert old["B3"].value == 3

        assert old["G3"].value == "Unassigned"

        assert all(
            old.cell(3, column).value is None

            for column in range(10, 14)
        )

    finally:

        workbook.close()


# ==========================================================
# 13. MAPPING PROVENANCE AND FINDINGS
# ==========================================================

def test_duplicate_mapping_entries_retained():

    case = make_case(
        [["PO-1", "A", 100, "Old"]],

        [["PO-1", "A", 100, "New"]],

        mapping_rows=[
            ["Old", "New"],
            ["Amount", "Amount"],
            ["Amount", "Amount"],
            ["Amount", "Amount"],
        ],
    )

    workbook = reopen(generate(case))

    try:

        rows = records(
            workbook["Column Mapping"]
        )

        assert Counter(
            row[0] for row in rows
        ) == Counter((2, 3, 4))

        assert all(
            row[1] == "Amount"

            and row[2] == "Amount"

            for row in rows
        )

    finally:

        workbook.close()


def test_partial_mapping_review_report():

    case = make_case(
        [["PO-1", "A", 100, "Old"]],

        [["PO-1", "A", 100, "New"]],

        mapping_rows=[
            ["Old", "New"],
            ["Amount", "Amount"],
            ["Remarks", "Missing Header"],
        ],
    )

    artifact = generate(case)

    workbook = reopen(artifact)

    try:

        assert artifact.comparison_status == (
            "Review Required"
        )

        assert summary_dict(workbook)[
            "Unresolved Mappings"
        ] == 1

        assert row_count(
            workbook,
            "Column Mapping",
        ) == 2

        findings = records(
            workbook["Validation Findings"]
        )

        assert any(
            row[1] == "PARTIAL_MAPPING_COMPARISON"

            for row in findings
        )

    finally:

        workbook.close()


def test_all_integrity_checks_exported(
    sheet_artifact,
):

    workbook = reopen(sheet_artifact)

    try:

        rows = records(
            workbook["Integrity Verification"]
        )

        expected_codes = {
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
        }

        assert len(rows) == 10

        assert {
            row[0] for row in rows
        } == expected_codes

        assert all(
            row[2] is True

            and row[3] is True

            for row in rows
        )

    finally:

        workbook.close()


# ==========================================================
# 14. FRESH EXPORT AUTHORIZATION
# ==========================================================

def test_unverified_result_rejected(sheet_case):

    execution, provenance, _ = sheet_case

    with pytest.raises(ExportAuthorizationError):

        generate_comparison_report(
            execution,

            provenance,

            execution.result,
        )


def test_fabricated_certificate_rejected(sheet_case):

    execution, provenance, _ = sheet_case

    forged = replace(
        execution.result,

        integrity_report=IntegrityReport(
            checks=(
                IntegrityCheck(
                    code="FAKE_CHECK",

                    description="Synthetic forged check",

                    passed=True,
                ),
            ),

            verification_completed=True,
        ),
    )

    with pytest.raises(ExportAuthorizationError):

        generate_comparison_report(
            execution,

            provenance,

            forged,
        )


@pytest.mark.parametrize(
    "side",
    ["old", "new", "mapping"],
)
def test_changed_source_provenance_rejected(
    sheet_case,
    side,
):

    execution, provenance, certified = sheet_case

    changed_source = replace(
        getattr(provenance, side),

        filename="changed.xlsx",
    )

    changed = replace(
        provenance,

        **{side: changed_source},
    )

    with pytest.raises(ExportAuthorizationError):

        generate_comparison_report(
            execution,

            changed,

            certified,
        )


def test_certificate_from_other_scope_rejected(
    sheet_case,
    voucher_case,
):

    execution, provenance, _ = voucher_case

    with pytest.raises(ExportAuthorizationError):

        generate_comparison_report(
            execution,

            provenance,

            sheet_case[2],
        )


def test_generation_calls_fresh_authorization(
    sheet_case,
    monkeypatch,
):

    original = report.authorize_verified_export

    calls = []

    def tracked(*args, **kwargs):

        calls.append(True)

        return original(*args, **kwargs)

    monkeypatch.setattr(
        report,
        "authorize_verified_export",
        tracked,
    )

    artifact = generate(sheet_case)

    assert artifact.reopen_verified

    assert len(calls) == 1


def test_reopen_also_requires_fresh_authorization(
    sheet_case,
    sheet_artifact,
    monkeypatch,
):

    original = report.authorize_verified_export

    calls = []

    def tracked(*args, **kwargs):

        calls.append(True)

        return original(*args, **kwargs)

    monkeypatch.setattr(
        report,
        "authorize_verified_export",
        tracked,
    )

    verify_comparison_report(
        sheet_artifact.content,
        *sheet_case,
    )

    assert len(calls) == 1


def test_failed_authorization_prevents_workbook_writer(
    sheet_case,
    monkeypatch,
):

    def forbidden(*args, **kwargs):

        pytest.fail(
            "Writer called without successful authorization"
        )

    monkeypatch.setattr(
        report,
        "write_workbook",
        forbidden,
    )

    execution, provenance, _ = sheet_case

    with pytest.raises(ExportAuthorizationError):

        generate_comparison_report(
            execution,

            provenance,

            execution.result,
        )


# ==========================================================
# 15. PUBLIC REPORT REOPEN VERIFICATION
# ==========================================================

@pytest.mark.parametrize(
    "case_name,artifact_name",
    [
        ("sheet_case", "sheet_artifact"),
        ("voucher_case", "voucher_artifact"),
        ("precision_case", "precision_artifact"),
    ],
)
def test_reopen_verifies_every_expected_cell(
    request,
    case_name,
    artifact_name,
):

    case = request.getfixturevalue(case_name)

    artifact = request.getfixturevalue(
        artifact_name
    )

    verified = verify_comparison_report(
        artifact.content,
        *case,
    )

    assert verified == artifact.verified_cell_count

    workbook = reopen(artifact)

    try:

        independent_count = sum(
            worksheet.max_row * worksheet.max_column

            for worksheet in workbook.worksheets
        )

        assert verified == independent_count

    finally:

        workbook.close()


def test_wrong_scope_report_rejected(
    sheet_case,
    voucher_artifact,
):

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            voucher_artifact.content,

            *sheet_case,
        )


# ==========================================================
# 16. REPORT TAMPERING
# ==========================================================

@pytest.mark.parametrize(
    "worksheet,coordinate,value",
    [
        ("Old Original Data", "L2", 999),

        ("New Original Data", "M2", "Altered remarks"),

        ("Old Original Data", "B2", 3),

        ("Old Original Data", "G2", "Unselected"),

        ("Summary", "B2", "9.9.9"),

        ("Field Differences", "K2", 999),

        ("Column Mapping", "C2", "Altered header"),

        ("Integrity Verification", "C2", False),

        ("Old Original Data", "M2", "=1+1"),
    ],
)
def test_altered_report_value_rejected(
    sheet_case,
    sheet_artifact,
    worksheet,
    coordinate,
    value,
):

    def operation(workbook):

        workbook[worksheet][coordinate] = value

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


@pytest.mark.parametrize(
    "sheet_name",
    [
        "Old Original Data",
        "New Original Data",
        "Field Differences",
        "Integrity Verification",
        "Column Mapping",
    ],
)
def test_deleted_report_row_rejected(
    sheet_case,
    sheet_artifact,
    sheet_name,
):

    def operation(workbook):

        workbook[sheet_name].delete_rows(2, 1)

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


def test_duplicate_report_row_rejected(
    sheet_case,
    sheet_artifact,
):

    def operation(workbook):

        worksheet = workbook["Old Original Data"]

        values = [
            cell.value

            for cell in worksheet[2]
        ]

        worksheet.append(values)

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


@pytest.mark.parametrize(
    "sheet_name",
    [
        "Old Original Data",
        "Integrity Verification",
        "Cell Representation",
    ],
)
def test_deleted_worksheet_rejected(
    sheet_case,
    sheet_artifact,
    sheet_name,
):

    def operation(workbook):

        del workbook[sheet_name]

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


def test_unexpected_worksheet_rejected(
    sheet_case,
    sheet_artifact,
):

    changed = mutate_report(
        sheet_artifact,

        lambda workbook: workbook.create_sheet(
            "Unauthorized Sheet"
        ),
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


def test_removed_mismatch_highlight_rejected(
    sheet_case,
    sheet_artifact,
):

    def operation(workbook):

        workbook[
            "Old Original Data"
        ]["L3"].fill = PatternFill()

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


def test_false_mismatch_highlight_rejected(
    sheet_case,
    sheet_artifact,
):

    def operation(workbook):

        workbook[
            "Old Original Data"
        ]["M3"].fill = PatternFill(
            fill_type="solid",
            fgColor="FECACA",
        )

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


def test_precision_text_converted_to_number_rejected(
    precision_case,
    precision_artifact,
):

    def operation(workbook):

        workbook[
            "Total Comparison"
        ]["H2"] = 100.0

    changed = mutate_report(
        precision_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *precision_case,
        )


def test_formula_with_identical_display_text_rejected(
    precision_case,
    precision_artifact,
):

    def operation(workbook):

        cell = workbook[
            "Old Original Data"
        ]["M2"]

        assert cell.value == "=1+1"

        cell.data_type = "f"

    changed = mutate_report(
        precision_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *precision_case,
        )


def test_coordinated_total_and_audit_tampering(
    voucher_case,
    voucher_artifact,
):

    def operation(workbook):

        total = workbook["Total Comparison"]

        total["H2"] = 999

        total["J2"] = 599

        audit = workbook["Aggregate Audit"]

        for row in audit.iter_rows(min_row=2):

            if (
                row[1].value == "New"

                and row[5].value == "Side Summary"
            ):

                row[8].value = 999

    changed = mutate_report(
        voucher_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *voucher_case,
        )


def test_formula_outside_expected_report_area_rejected(
    sheet_case,
    sheet_artifact,
):

    def operation(workbook):

        worksheet = workbook["Summary"]

        worksheet.cell(
            worksheet.max_row + 2,

            5,

            "=1+1",
        )

    changed = mutate_report(
        sheet_artifact,
        operation,
    )

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            changed,

            *sheet_case,
        )


# ==========================================================
# 17. REPORT RESOURCE LIMITS
# ==========================================================

@pytest.mark.parametrize(
    "field,value",
    [
        ("max_rows_per_sheet", 0),

        ("max_rows_per_sheet", 1048577),

        ("max_columns_per_sheet", 0),

        ("max_columns_per_sheet", 16385),

        ("max_total_cells", 0),

        ("max_total_cells", 5000001),

        ("max_output_bytes", 0),

        ("max_output_bytes", 104857601),
    ],
)
def test_invalid_resource_limit(field, value):

    with pytest.raises(ComparisonReportError):

        ComparisonReportOptions(
            **{field: value}
        )


@pytest.mark.parametrize(
    "field",
    [
        "max_rows_per_sheet",
        "max_columns_per_sheet",
        "max_total_cells",
        "max_output_bytes",
    ],
)
@pytest.mark.parametrize(
    "value",
    [True, False, None, "100", 1.5, -1],
)
def test_invalid_resource_limit_type(
    field,
    value,
):

    with pytest.raises(ComparisonReportError):

        ComparisonReportOptions(
            **{field: value}
        )


@pytest.mark.parametrize(
    "options",
    [
        ComparisonReportOptions(
            max_rows_per_sheet=2
        ),

        ComparisonReportOptions(
            max_columns_per_sheet=2
        ),

        ComparisonReportOptions(
            max_total_cells=10
        ),

        ComparisonReportOptions(
            max_output_bytes=100
        ),
    ],
)
def test_generation_rejects_report_overflow(
    sheet_case,
    options,
):

    with pytest.raises(ReportLimitError):

        generate(sheet_case, options)


def test_row_limit_boundary(
    sheet_case,
    sheet_artifact,
):

    largest_sheet = max(
        count

        for _, count in (
            sheet_artifact.worksheet_row_counts
        )
    )

    options = ComparisonReportOptions(
        max_rows_per_sheet=largest_sheet
    )

    artifact = generate(
        sheet_case,
        options,
    )

    assert artifact.reopen_verified


def test_report_cell_limit_boundary(
    sheet_case,
    sheet_artifact,
):

    options = ComparisonReportOptions(
        max_total_cells=(
            sheet_artifact.verified_cell_count
        ),
    )

    artifact = generate(
        sheet_case,
        options,
    )

    assert artifact.reopen_verified


def test_report_cell_limit_one_below_boundary(
    sheet_case,
    sheet_artifact,
):

    options = ComparisonReportOptions(
        max_total_cells=(
            sheet_artifact.verified_cell_count - 1
        ),
    )

    with pytest.raises(ReportLimitError):

        generate(sheet_case, options)


def test_reopen_enforces_output_byte_limit(
    sheet_case,
    sheet_artifact,
):

    options = ComparisonReportOptions(
        max_output_bytes=(
            len(sheet_artifact.content) - 1
        ),
    )

    with pytest.raises(ReportLimitError):

        verify_comparison_report(
            sheet_artifact.content,

            *sheet_case,

            options=options,
        )


# ==========================================================
# 18. INVALID PUBLIC REQUESTS
# ==========================================================

@pytest.mark.parametrize(
    "value",
    [None, {}, [], True, "invalid", 100],
)
def test_invalid_report_summary_input(value):

    with pytest.raises(ComparisonReportError):

        get_report_summary(value)


@pytest.mark.parametrize(
    "value",
    [{}, [], True, "invalid", 100],
)
def test_invalid_report_options(
    sheet_case,
    value,
):

    with pytest.raises(ComparisonReportError):

        generate(sheet_case, value)


@pytest.mark.parametrize(
    "index",
    [0, 1, 2],
)
def test_missing_required_report_argument(
    sheet_case,
    index,
):

    arguments = list(sheet_case)

    arguments[index] = None

    with pytest.raises(ComparisonReportError):

        generate_comparison_report(*arguments)


@pytest.mark.parametrize(
    "content",
    [None, b"", "", {}, bytearray(b"PK")],
)
def test_invalid_report_content_rejected(
    sheet_case,
    content,
):

    with pytest.raises(DataComparisonError):

        verify_comparison_report(
            content,

            *sheet_case,
        )


# ==========================================================
# 19. REPORT SUMMARY AND INPUT PROTECTION
# ==========================================================

def test_report_summary(sheet_artifact):

    summary = get_report_summary(
        sheet_artifact
    )

    assert summary["report_version"] == "1.0.0"

    assert summary["worksheet_count"] == 17

    assert summary["old_original_records"] == 7

    assert summary["new_original_records"] == 7

    assert summary["reopen_verified"] is True

    assert summary["verified_cells"] > 0

    assert summary["size_bytes"] == len(
        sheet_artifact.content
    )


def test_original_workbooks_remain_unchanged(
    sheet_case,
):

    execution, provenance, certified = sheet_case

    original_result = execution.result

    old_records = execution.workbooks.old_data.records

    new_records = execution.workbooks.new_data.records

    mapping = execution.workbooks.mapping_data.mappings

    fingerprints = (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )

    artifact = generate(sheet_case)

    verify_comparison_report(
        artifact.content,

        *sheet_case,
    )

    assert execution.result is original_result

    assert execution.workbooks.old_data.records is (
        old_records
    )

    assert execution.workbooks.new_data.records is (
        new_records
    )

    assert execution.workbooks.mapping_data.mappings is (
        mapping
    )

    assert not execution.integrity_verified

    assert certified.integrity_verified

    assert fingerprints == (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )


def test_successful_export_cleans_temporary_files(
    sheet_case,
    tmp_path,
    monkeypatch,
):

    monkeypatch.chdir(tmp_path)

    before = set(
        _writer.ALL_TEMP_FILES
    )

    artifact = generate(sheet_case)

    assert artifact.reopen_verified

    assert set(
        _writer.ALL_TEMP_FILES
    ) == before

    assert not list(tmp_path.iterdir())


def test_rejected_output_cleans_temporary_files(
    sheet_case,
):

    before = set(
        _writer.ALL_TEMP_FILES
    )

    with pytest.raises(ReportLimitError):

        generate(
            sheet_case,

            ComparisonReportOptions(
                max_output_bytes=100
            ),
        )

    assert set(
        _writer.ALL_TEMP_FILES
    ) == before


def test_reopen_failure_does_not_return_artifact(
    sheet_case,
    monkeypatch,
):

    def broken(*args, **kwargs):

        raise ReportVerificationError(
            "Synthetic reopen verification failure"
        )

    monkeypatch.setattr(
        report,
        "verify_reopened_workbook",
        broken,
    )

    with pytest.raises(ReportVerificationError):

        generate(sheet_case)


# ==========================================================
# 20. PERMANENT 20,000-RECORD REPORT WORKLOAD
# ==========================================================

def test_large_comparison_report_workload():

    record_count = 10_000

    old_rows = [
        [
            "PO-1",
            "A",
            "0.01",
            f"Old record {index}",
        ]

        for index in range(record_count)
    ]

    new_rows = [
        [
            "PO-1",
            "A",
            "0.01",
            f"New record {index}",
        ]

        for index in range(record_count - 1)
    ]

    new_rows.append(
        [
            "PO-1",
            "A",
            "0.01000000000000000001",
            "High precision change",
        ]
    )

    new_rows.reverse()

    started = perf_counter()

    sheet_case = make_case(
        old_rows,
        new_rows,
    )

    execution, provenance, _ = sheet_case

    original_old = execution.workbooks.old_data.records

    original_new = execution.workbooks.new_data.records

    fingerprints = (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )

    before_temp = set(
        _writer.ALL_TEMP_FILES
    )

    with localcontext() as context:

        context.prec = 3

        flags = dict(context.flags)

        traps = dict(context.traps)

        sheet_started = perf_counter()

        sheet_artifact = generate(
            sheet_case
        )

        sheet_elapsed = (
            perf_counter() - sheet_started
        )

        assert sheet_artifact.reopen_verified

        assert sheet_artifact.worksheet_names == (
            EXPECTED_SHEET_NAMES
        )

        counts = dict(
            sheet_artifact.worksheet_row_counts
        )

        assert counts["Matched Records"] == 10000

        assert counts["Mismatched Records"] == 2

        assert counts["Old Original Data"] == 10001

        assert counts["New Original Data"] == 10001

        assert counts["Field Differences"] == 2

        voucher_case = change_scope(
            sheet_case,
            VOUCHER,
        )

        voucher_started = perf_counter()

        voucher_artifact = generate(
            voucher_case
        )

        voucher_elapsed = (
            perf_counter() - voucher_started
        )

        assert voucher_artifact.reopen_verified

        assert voucher_artifact.worksheet_names == (
            EXPECTED_VOUCHER_NAMES
        )

        counts = dict(
            voucher_artifact.worksheet_row_counts
        )

        assert counts["Old Voucher Data"] == 10001

        assert counts["New Voucher Data"] == 10001

        assert counts["Matched Records"] == 10000

        assert counts["Mismatched Records"] == 2

        assert counts["Aggregate Audit"] == 20003

        workbook = load_workbook(
            BytesIO(voucher_artifact.content),

            read_only=True,

            data_only=False,

            keep_links=False,
        )

        try:

            rows = workbook[
                "Total Comparison"
            ].iter_rows(
                min_row=2,

                values_only=True,
            )

            total = next(rows)

            assert D(str(total[6])) == D("100")

            assert total[7] == (
                "100.00000000000000000001"
            )

            assert D(str(total[9])) == D("1E-20")

            assert total[10] == 10000

            assert total[11] == 10000

        finally:

            workbook.close()

        assert context.prec == 3

        assert dict(context.flags) == flags

        assert dict(context.traps) == traps

    assert execution.workbooks.old_data.records is (
        original_old
    )

    assert execution.workbooks.new_data.records is (
        original_new
    )

    assert fingerprints == (
        provenance.old.fingerprint,

        provenance.new.fingerprint,

        provenance.mapping.fingerprint,
    )

    assert set(
        _writer.ALL_TEMP_FILES
    ) == before_temp

    assert not execution.integrity_verified

    print()
    print("=" * 70)
    print("20,000-ORIGINAL-RECORD REPORT WORKLOAD PASSED")
    print("=" * 70)

    print("Old original records:", record_count)

    print("New original records:", record_count)

    print("Exact matched pairs:", 9999)

    print("Mismatched pairs:", 1)

    print("Exact aggregate difference:", total[9])

    print(
        "Sheet verified cells:",

        sheet_artifact.verified_cell_count,
    )

    print(
        "Voucher verified cells:",

        voucher_artifact.verified_cell_count,
    )

    print(
        "Sheet report bytes:",

        sheet_artifact.size_bytes,
    )

    print(
        "Voucher report bytes:",

        voucher_artifact.size_bytes,
    )

    print(
        "Sheet report duration:",

        f"{sheet_elapsed:.3f} seconds",
    )

    print(
        "Voucher report duration:",

        f"{voucher_elapsed:.3f} seconds",
    )

    print(
        "Total workload duration:",

        f"{perf_counter() - started:.3f} seconds",
    )

    print("Original workbooks unchanged.")

    print("Temporary worksheet files cleaned.")
