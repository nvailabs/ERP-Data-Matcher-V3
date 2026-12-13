"""
ERP Matcher - Matching Report Automated Tests.

50 automated tests covering:

1. Report models and helper functions
2. Migration summaries and dashboard KPIs
3. Detailed reports and matching classifications
4. Dynamic report filtering
5. Validation and mapping issue integration
6. Worksheet preparation and data integrity
7. Invalid inputs and large dataset reporting

All Excel workbooks are generated in memory.

No actual ERPNext workbook or confidential
company data is required.
"""

from __future__ import annotations

from dataclasses import replace

import pandas as pd
import pytest

from config.settings import (
    METHOD_EXACT,
    METHOD_MAPPING,
    METHOD_NONE,
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_EXISTING,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_PROTECTED_FORMULA,
)

from core.name_matcher import (
    is_missing_value,
)

from core.mapping_engine import (
    run_migration,
    MIGRATION_STATUSES,
)

from core.validator import (
    ValidationOptions,
    validate_migration,
)

from core.match_report import (
    MatchReport,
    MatchReportError,
    ReportFilter,
    REPORT_VERSION,
    REPORT_SHEET_ORDER,
    DETAIL_COLUMNS,
    SUMMARY_COLUMNS,
    VALIDATION_ISSUE_COLUMNS,
    MAPPING_ISSUE_COLUMNS,
    format_excel_rows,
    row_requires_review,
    row_has_duplicates,
    determine_update_action,
    validate_report_input,
    validate_report_filter,
    filter_report_dataframe,
    generate_match_report,
    get_report_kpis,
    get_status_distribution,
)

from tests.test_validator import (
    create_data,
    create_config,
)


# ==========================================================
# TEST HELPERS
# ==========================================================

def create_report_case(
    source_rows=None,
    destination_rows=None,
    mapping_rows=None,
    overwrite_existing=False,
    options=None,
    include_validation=True,
):
    """Create a complete migration and reporting case."""

    source, destination, mapping = create_data(
        source_rows=source_rows,
        destination_rows=destination_rows,
        mapping_rows=mapping_rows,
    )

    config = create_config(
        overwrite_existing=overwrite_existing,
    )

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    validation = None

    if include_validation:

        if options is None:

            options = ValidationOptions()

        validation = validate_migration(
            source,
            destination,
            mapping,
            config,
            result,
            options,
        )

    report = generate_match_report(
        result,
        validation,
    )

    return (
        source,
        destination,
        mapping,
        config,
        result,
        validation,
        report,
    )


@pytest.fixture
def report_case():
    """Standard six-record migration report."""

    return create_report_case(
        source_rows=[
            ["Old ABC LLC", "0005522"],
            ["XYZ LLC", "0005523"],
            ["Sunrise LLC", "0005524"],
            ["Conflict LLC", "0005525"],
            ["Conflict LLC", "0005526"],
            ["Al Noor LLC", "0005527"],
        ],
        destination_rows=[
            [
                "CUST-001",
                "ABC LLC",
                None,
                "UAE",
            ],
            [
                "CUST-002",
                "XYZ LLC",
                "EXISTING-002",
                "Dubai",
            ],
            [
                "CUST-003",
                "Sunrise LLC",
                "   ",
                "Abu Dhabi",
            ],
            [
                "CUST-004",
                "Unknown Trading",
                None,
                "UAE",
            ],
            [
                "CUST-005",
                "Conflict LLC",
                None,
                "UAE",
            ],
            [
                "CUST-006",
                "Al Noor LLC",
                None,
                "UAE",
            ],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )


@pytest.fixture
def report(report_case):
    """Return the standard MatchReport object."""

    return report_case[-1]


def get_detail_row(report, excel_row):
    """Locate a report row by its physical Excel row."""

    frame = report.get_detailed_report()

    matches = frame.loc[
        frame["Destination Excel Row"].eq(excel_row)
    ]

    assert len(matches) == 1

    return matches.iloc[0]


def get_summary_value(report, section, metric):
    """Locate a specific summary metric."""

    frame = report.summary_dataframe

    matches = frame.loc[
        frame["Section"].eq(section)
        & frame["Metric"].eq(metric)
    ]

    assert len(matches) == 1

    return matches.iloc[0]["Value"]


# ==========================================================
# CATEGORY 1 - REPORT MODELS AND HELPER FUNCTIONS
# 5 TESTS
# ==========================================================


# TEST 01
def test_report_model_and_version(report):

    assert isinstance(report, MatchReport)

    assert report.report_version == REPORT_VERSION

    assert report.summary["report_version"] == (
        REPORT_VERSION
    )

    assert isinstance(
        report.detailed_dataframe,
        pd.DataFrame,
    )

    assert isinstance(
        report.summary_dataframe,
        pd.DataFrame,
    )

    assert isinstance(
        report.validation_dataframe,
        pd.DataFrame,
    )

    assert isinstance(
        report.mapping_issues_dataframe,
        pd.DataFrame,
    )


# TEST 02
def test_report_filter_default_values():

    filters = ReportFilter()

    assert filters.statuses == ()
    assert filters.methods == ()

    assert filters.updated_only is False
    assert filters.unchanged_only is False
    assert filters.duplicates_only is False
    assert filters.review_only is False

    assert filters.search_text == ""

    validate_report_filter(filters)


# TEST 03
def test_format_excel_rows():

    assert format_excel_rows(()) == ""

    assert format_excel_rows((2,)) == "2"

    assert format_excel_rows(
        (2, 4, 10)
    ) == "2, 4, 10"

    assert format_excel_rows(
        (100, 1000, 20000)
    ) == "100, 1000, 20000"


# TEST 04
def test_review_and_duplicate_helpers(report_case):

    result = report_case[4]

    mapping_row = result.row_results[0]
    existing_row = result.row_results[1]
    exact_row = result.row_results[2]
    unmatched_row = result.row_results[3]
    ambiguous_row = result.row_results[4]

    assert row_requires_review(mapping_row) is False
    assert row_requires_review(existing_row) is False
    assert row_requires_review(exact_row) is False

    assert row_requires_review(unmatched_row) is True
    assert row_requires_review(ambiguous_row) is True

    assert row_has_duplicates(mapping_row) is False

    assert row_has_duplicates(ambiguous_row) is True


# TEST 05
def test_update_action_classification(report_case):

    result = report_case[4]

    assert determine_update_action(
        result.row_results[0]
    ) == "Fill Blank"

    assert determine_update_action(
        result.row_results[1]
    ) == "Preserve Existing"

    assert determine_update_action(
        result.row_results[3]
    ) == "No Update"

    overwritten = replace(
        result.row_results[0],
        original_destination_value="OLD-ID",
    )

    assert determine_update_action(
        overwritten
    ) == "Overwrite Existing"

    unchanged = replace(
        result.row_results[0],
        original_destination_value="0005522",
        write_required=False,
    )

    assert determine_update_action(
        unchanged
    ) == "Matched - No Change"


# ==========================================================
# CATEGORY 2 - MIGRATION SUMMARIES AND DASHBOARD KPIs
# 8 TESTS
# ==========================================================


# TEST 06
def test_report_summary_primary_counts(report):

    assert report.total_records == 6
    assert report.total_matched == 3
    assert report.total_updated == 3
    assert report.total_unmatched == 1
    assert report.total_ambiguous == 1

    summary = report.get_summary()

    assert summary["exact_matches"] == 2
    assert summary["mapping_matches"] == 1
    assert summary["existing_preserved"] == 1
    assert summary["requires_review"] == 2
    assert summary["resolved_records"] == 4


# TEST 07
def test_report_percentage_calculations(report):

    summary = report.summary

    assert report.success_rate == 50.0

    assert summary["success_rate"] == 50.0
    assert summary["update_rate"] == 50.0

    assert summary["preserved_rate"] == pytest.approx(
        16.67
    )

    assert summary["resolved_rate"] == pytest.approx(
        66.67
    )


# TEST 08
def test_summary_workbook_metadata(report):

    summary = report.summary

    assert summary["source_filename"] == "source.xlsx"

    assert summary["source_sheet_name"] == "Source"

    assert summary["destination_filename"] == (
        "ERPNext_Customers.xlsx"
    )

    assert summary["destination_sheet_name"] == (
        "Customer"
    )

    assert summary["mapping_filename"] == "mapping.xlsx"

    assert summary["mapping_sheet_name"] == "Mapping"

    assert summary["overwrite_existing"] is False


# TEST 09
def test_summary_dataframe_structure(report):

    frame = report.summary_dataframe

    assert tuple(frame.columns) == SUMMARY_COLUMNS

    assert not frame.empty

    sections = set(frame["Section"])

    expected_sections = {
        "Report Information",
        "Workbook Information",
        "Migration Configuration",
        "Migration Statistics",
        "Destination Updates",
        "Status Breakdown",
        "Duplicate Statistics",
        "Source Data Quality",
        "Mapping Data Quality",
        "Validation",
        "Important Notes",
    }

    assert expected_sections.issubset(sections)

    assert get_summary_value(
        report,
        "Migration Statistics",
        "Total Destination Records",
    ) == 6

    assert get_summary_value(
        report,
        "Migration Statistics",
        "Exact Matches",
    ) == 2

    assert get_summary_value(
        report,
        "Destination Updates",
        "Approved Cell Updates",
    ) == 3


# TEST 10
def test_summary_update_statistics():

    case = create_report_case(
        source_rows=[
            ["Company A", "001"],
            ["Company B", "002"],
            ["Company C", "003"],
        ],
        destination_rows=[
            ["CUST-001", "Company A", None, "UAE"],
            ["CUST-002", "Company B", "OLD-ID", "UAE"],
            ["CUST-003", "Company C", "003", "UAE"],
        ],
        mapping_rows=[
            ["Company A", "Renamed Company A"],
        ],
        overwrite_existing=True,
    )

    report = case[-1]

    summary = report.summary

    assert summary["total_matched"] == 3

    assert summary["updated_cells"] == 2

    assert summary["filled_blank_cells"] == 1
    assert summary["overwritten_cells"] == 1
    assert summary["matched_without_change"] == 1
    assert summary["unchanged_records"] == 1

    assert summary["success_rate"] == 100.0

    assert summary["update_rate"] == pytest.approx(
        66.67
    )


# TEST 11
def test_dashboard_kpis_reconcile_with_summary(report):

    kpis = get_report_kpis(report)

    assert kpis["total_records"] == 6
    assert kpis["exact_matches"] == 2
    assert kpis["mapping_matches"] == 1
    assert kpis["total_matched"] == 3

    assert kpis["updated_cells"] == 3
    assert kpis["existing_preserved"] == 1

    assert kpis["unmatched_records"] == 1
    assert kpis["ambiguous_records"] == 1
    assert kpis["unresolved_records"] == 2

    assert kpis["records_with_duplicates"] == 1

    assert kpis["success_rate"] == 50.0
    assert kpis["update_rate"] == 50.0
    assert kpis["resolved_rate"] == pytest.approx(
        66.67
    )

    assert kpis["validation_status"] == (
        "Review Required"
    )


# TEST 12
def test_status_distribution_without_zero_counts(report):

    frame = get_status_distribution(report)

    assert tuple(frame.columns) == (
        "Matching Status",
        "Records",
        "Percentage",
    )

    assert len(frame) == 5

    assert frame["Records"].sum() == 6

    assert all(frame["Records"] > 0)

    counts = dict(zip(
        frame["Matching Status"],
        frame["Records"],
    ))

    assert counts[STATUS_EXACT_MATCH] == 2
    assert counts[STATUS_MAPPING_MATCH] == 1
    assert counts[STATUS_EXISTING] == 1
    assert counts[STATUS_UNMATCHED] == 1
    assert counts[STATUS_AMBIGUOUS] == 1

    # Rounded percentages can differ slightly
    # from exactly 100 percent.

    assert frame["Percentage"].sum() == pytest.approx(
        100.0,
        abs=0.05,
    )


# TEST 13
def test_status_distribution_with_zero_counts(report):

    frame = get_status_distribution(
        report,
        include_zero_counts=True,
    )

    assert len(frame) == len(MIGRATION_STATUSES)

    assert list(
        frame["Matching Status"]
    ) == list(MIGRATION_STATUSES)

    assert frame["Records"].sum() == 6

    protected = frame.loc[
        frame["Matching Status"].eq(
            STATUS_PROTECTED_FORMULA
        )
    ].iloc[0]

    assert protected["Records"] == 0
    assert protected["Percentage"] == 0.0


# ==========================================================
# CATEGORY 3 - DETAILED REPORTS AND CLASSIFICATIONS
# 10 TESTS
# ==========================================================


# TEST 14
def test_detailed_report_column_structure(report):

    frame = report.get_detailed_report()

    assert frame.shape == (6, 35)

    assert tuple(frame.columns) == DETAIL_COLUMNS

    assert frame.columns.is_unique

    assert list(frame["Record No"]) == [
        1, 2, 3, 4, 5, 6,
    ]

    assert list(
        frame["Destination Excel Row"]
    ) == [
        2, 3, 4, 5, 6, 7,
    ]


# TEST 15
def test_exact_match_classification(report):

    frame = report.get_exact_matches()

    assert len(frame) == 2

    assert set(
        frame["Matching Status"]
    ) == {STATUS_EXACT_MATCH}

    assert set(
        frame["Matching Method"]
    ) == {METHOD_EXACT}

    assert list(
        frame["Destination Comparison Value"]
    ) == [
        "Sunrise LLC",
        "Al Noor LLC",
    ]

    assert list(
        frame["Final Destination Value"]
    ) == [
        "0005524",
        "0005527",
    ]


# TEST 16
def test_mapping_match_classification(report):

    frame = report.get_mapping_matches()

    assert len(frame) == 1

    row = frame.iloc[0]

    assert row["Matching Status"] == (
        STATUS_MAPPING_MATCH
    )

    assert row["Matching Method"] == METHOD_MAPPING

    assert row["Destination Comparison Value"] == (
        "ABC LLC"
    )

    assert row["Final Destination Value"] == "0005522"

    assert row["Retrieved Source Value"] == "0005522"


# TEST 17
def test_existing_destination_values_are_reported(report):

    frame = report.get_preserved_records()

    assert len(frame) == 1

    row = frame.iloc[0]

    assert row["Matching Status"] == STATUS_EXISTING

    assert row["Matching Method"] == METHOD_NONE

    assert row["Original Destination Value"] == (
        "EXISTING-002"
    )

    assert row["Final Destination Value"] == (
        "EXISTING-002"
    )

    assert row["Update Action"] == (
        "Preserve Existing"
    )

    assert row["Write Required"] == False

    assert row["Requires Review"] == False

    assert is_missing_value(
        row["Target Excel Column"]
    )


# TEST 18
def test_unmatched_record_reporting(report):

    frame = report.get_unmatched_records()

    assert len(frame) == 1

    row = frame.iloc[0]

    assert row["Destination Excel Row"] == 5

    assert row["Destination Comparison Value"] == (
        "Unknown Trading"
    )

    assert row["Matching Status"] == STATUS_UNMATCHED

    assert is_missing_value(
        row["Final Destination Value"]
    )

    assert row["Write Required"] == False

    assert row["Requires Review"] == True

    assert row["Source Excel Rows"] == ""

    assert row["Mapping Excel Rows"] == ""


# TEST 19
def test_ambiguous_record_reporting(report):

    frame = report.get_ambiguous_records()

    assert len(frame) == 1

    row = frame.iloc[0]

    assert row["Destination Excel Row"] == 6

    assert row["Destination Comparison Value"] == (
        "Conflict LLC"
    )

    assert row["Matching Status"] == STATUS_AMBIGUOUS

    assert row["Source Excel Rows"] == "5, 6"

    assert row["Source Duplicate Count"] == 1

    assert row["Has Duplicates"] == True

    assert row["Requires Review"] == True

    assert row["Write Required"] == False

    assert is_missing_value(
        row["Final Destination Value"]
    )


# TEST 20
def test_source_and_mapping_provenance_fields(report):

    row = get_detail_row(report, 2)

    assert row["Source Workbook"] == "source.xlsx"

    assert row["Source Worksheet"] == "Source"

    assert row["Source Comparison Column"] == (
        "Legacy Name"
    )

    assert row["Source Comparison Value"] == (
        "Old ABC LLC"
    )

    assert row["Source Retrieval Column"] == (
        "Legacy ID"
    )

    assert row["Source Excel Rows"] == "2"

    assert row["Mapping Workbook"] == "mapping.xlsx"

    assert row["Mapping Worksheet"] == "Mapping"

    assert row["Mapping Old Column"] == "Old Name"

    assert row["Mapping New Column"] == "New Name"

    assert row["Mapping Old Value"] == "Old ABC LLC"

    assert row["Mapping New Value"] == "ABC LLC"

    assert row["Mapping Excel Rows"] == "2"

    assert row["Target Excel Column"] == 3


# TEST 21
def test_duplicate_tracking_across_all_workbooks():

    case = create_report_case(
        source_rows=[
            ["Old ABC LLC", "0005522"],
            [" old abc llc ", "0005522"],
        ],
        destination_rows=[
            ["CUST-001", "ABC LLC", None, "UAE"],
            ["CUST-002", " abc llc ", None, "Dubai"],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    report = case[-1]

    duplicates = report.get_duplicate_records()

    assert len(duplicates) == 2

    assert all(
        duplicates["Source Duplicate Count"] == 1
    )

    assert all(
        duplicates["Mapping Duplicate Count"] == 1
    )

    assert all(
        duplicates["Destination Duplicate Count"] == 1
    )

    assert all(
        duplicates["Destination Duplicate Rows"]
        == "2, 3"
    )

    assert all(
        duplicates["Source Excel Rows"] == "2, 3"
    )

    assert all(
        duplicates["Mapping Excel Rows"] == "2, 3"
    )

    assert report.summary[
        "records_with_duplicates"
    ] == 2

    assert report.summary[
        "duplicate_destination_keys"
    ] == 1

    assert report.summary[
        "duplicate_destination_rows"
    ] == 2


# TEST 22
def test_native_values_and_leading_zeros_are_preserved():

    case = create_report_case(
        source_rows=[
            ["Company A", "000123"],
            ["Company B", 123],
            ["Company C", False],
            ["Company D", 0],
        ],
        destination_rows=[
            ["CUST-001", "Company A", None, "UAE"],
            ["CUST-002", "Company B", None, "UAE"],
            ["CUST-003", "Company C", None, "UAE"],
            ["CUST-004", "Company D", None, "UAE"],
        ],
        mapping_rows=[
            ["Company A", "Renamed Company A"],
        ],
    )

    report = case[-1]

    values = list(
        report.detailed_dataframe[
            "Final Destination Value"
        ]
    )

    assert values[0] == "000123"
    assert isinstance(values[0], str)

    assert values[1] == 123
    assert type(values[1]) is int

    assert values[2] is False

    assert values[3] == 0
    assert type(values[3]) is int

    assert report.total_updated == 4


# TEST 23
def test_protected_cells_are_included_in_review_report():

    case = create_report_case(
        destination_rows=[
            ["CUST-001", "ABC LLC", "=1+2", "UAE"],
        ],
    )

    report = case[-1]

    assert report.total_records == 1
    assert report.total_updated == 0

    review = report.get_review_required()

    assert len(review) == 1

    row = review.iloc[0]

    assert row["Matching Status"] == (
        STATUS_PROTECTED_FORMULA
    )

    assert row["Original Destination Value"] == "=1+2"

    assert row["Final Destination Value"] == "=1+2"

    assert row["Write Required"] == False

    assert row["Requires Review"] == True


# ==========================================================
# CATEGORY 4 - DYNAMIC REPORT FILTERING
# 9 TESTS
# ==========================================================


# TEST 24
def test_filter_by_single_and_multiple_statuses(report):

    exact = report.get_detailed_report(
        ReportFilter(
            statuses=(STATUS_EXACT_MATCH,),
        )
    )

    assert len(exact) == 2

    matches = report.get_detailed_report(
        ReportFilter(
            statuses=(
                STATUS_EXACT_MATCH,
                STATUS_MAPPING_MATCH,
            ),
        )
    )

    assert len(matches) == 3

    assert set(matches["Matching Status"]) == {
        STATUS_EXACT_MATCH,
        STATUS_MAPPING_MATCH,
    }


# TEST 25
def test_filter_by_matching_method(report):

    mapped = report.get_detailed_report(
        ReportFilter(
            methods=(METHOD_MAPPING,),
        )
    )

    assert len(mapped) == 1

    assert mapped.iloc[0][
        "Matching Method"
    ] == METHOD_MAPPING

    exact = report.get_detailed_report(
        ReportFilter(
            methods=(METHOD_EXACT,),
            statuses=(STATUS_EXACT_MATCH,),
        )
    )

    assert len(exact) == 2


# TEST 26
def test_filter_updated_and_unchanged_records(report):

    updated = report.get_detailed_report(
        ReportFilter(updated_only=True)
    )

    unchanged = report.get_detailed_report(
        ReportFilter(unchanged_only=True)
    )

    assert len(updated) == 3
    assert len(unchanged) == 3

    assert all(updated["Write Required"] == True)

    assert all(unchanged["Write Required"] == False)

    updated_rows = set(
        updated["Destination Excel Row"]
    )

    unchanged_rows = set(
        unchanged["Destination Excel Row"]
    )

    assert updated_rows.isdisjoint(unchanged_rows)

    assert updated_rows | unchanged_rows == {
        2, 3, 4, 5, 6, 7,
    }


# TEST 27
def test_filter_review_and_duplicate_records(report):

    review = report.get_detailed_report(
        ReportFilter(review_only=True)
    )

    duplicates = report.get_detailed_report(
        ReportFilter(duplicates_only=True)
    )

    assert len(review) == 2
    assert len(duplicates) == 1

    combined = report.get_detailed_report(
        ReportFilter(
            review_only=True,
            duplicates_only=True,
        )
    )

    assert len(combined) == 1

    assert combined.iloc[0][
        "Matching Status"
    ] == STATUS_AMBIGUOUS


# TEST 28
def test_case_insensitive_search_and_whitespace_trim(report):

    frame = report.get_detailed_report(
        ReportFilter(
            search_text="   SUNRISE   ",
        )
    )

    assert len(frame) == 1

    assert frame.iloc[0][
        "Destination Comparison Value"
    ] == "Sunrise LLC"

    unfiltered = report.get_detailed_report(
        ReportFilter(
            search_text="   ",
        )
    )

    assert len(unfiltered) == 6


# TEST 29
def test_search_source_mapping_and_retrieved_values(report):

    for text in (
        "Old ABC LLC",
        "0005522",
    ):

        frame = report.get_detailed_report(
            ReportFilter(search_text=text)
        )

        assert len(frame) == 1

        assert frame.iloc[0][
            "Destination Excel Row"
        ] == 2


# TEST 30
def test_search_treats_regex_characters_as_literal():

    case = create_report_case(
        source_rows=[
            ["Company [A]", "001"],
            ["Company A", "002"],
        ],
        destination_rows=[
            ["CUST-001", "Company [A]", None, "UAE"],
            ["CUST-002", "Company A", None, "UAE"],
        ],
        mapping_rows=[
            ["Company A", "Renamed Company A"],
        ],
    )

    report = case[-1]

    frame = report.get_detailed_report(
        ReportFilter(search_text="[A]")
    )

    assert len(frame) == 1

    assert frame.iloc[0][
        "Destination Comparison Value"
    ] == "Company [A]"

    empty = report.get_detailed_report(
        ReportFilter(search_text=".*")
    )

    assert empty.empty


# TEST 31
def test_combined_filters_and_empty_results(report):

    frame = report.get_detailed_report(
        ReportFilter(
            statuses=(
                STATUS_EXACT_MATCH,
                STATUS_MAPPING_MATCH,
            ),
            methods=(METHOD_MAPPING,),
            updated_only=True,
            search_text="ABC",
        )
    )

    assert len(frame) == 1

    assert frame.iloc[0][
        "Destination Excel Row"
    ] == 2

    empty = report.get_detailed_report(
        ReportFilter(
            statuses=(STATUS_UNMATCHED,),
            updated_only=True,
        )
    )

    assert empty.empty

    assert tuple(empty.columns) == DETAIL_COLUMNS

    assert len(report.get_detailed_report()) == 6


# TEST 32
def test_invalid_report_filters_are_rejected(report):

    invalid_filters = [
        ReportFilter(
            statuses=("UNKNOWN STATUS",),
        ),
        ReportFilter(
            methods=("Fuzzy",),
        ),
        ReportFilter(
            statuses=[STATUS_EXACT_MATCH],
        ),
        ReportFilter(
            methods=[METHOD_EXACT],
        ),
        ReportFilter(
            updated_only=True,
            unchanged_only=True,
        ),
        ReportFilter(
            updated_only=1,
        ),
        ReportFilter(
            review_only="yes",
        ),
        ReportFilter(
            search_text=None,
        ),
        None,
    ]

    for filters in invalid_filters:

        with pytest.raises(MatchReportError):

            report.get_detailed_report(filters)


# ==========================================================
# CATEGORY 5 - VALIDATION AND MAPPING ISSUE INTEGRATION
# 7 TESTS
# ==========================================================


# TEST 33
def test_validation_report_integration(report_case):

    validation = report_case[5]

    report = report_case[6]

    assert report.validation_available is True

    assert report.validation_can_export is True

    assert report.requires_review is True

    assert report.summary["validation_status"] == (
        "Review Required"
    )

    assert report.summary["validation_errors"] == (
        validation.error_count
    )

    assert report.summary["validation_warnings"] == (
        validation.warning_count
    )

    assert report.summary[
        "validation_information"
    ] == validation.info_count

    assert tuple(
        report.validation_dataframe.columns
    ) == VALIDATION_ISSUE_COLUMNS

    pd.testing.assert_frame_equal(
        report.validation_dataframe,
        validation.to_dataframe(),
    )


# TEST 34
def test_report_without_validation_is_marked_unvalidated(
    report_case,
):

    result = report_case[4]

    report = generate_match_report(result)

    assert report.validation_available is False

    assert report.validation_can_export is None

    assert report.summary["validation_status"] == (
        "Not Validated"
    )

    assert report.summary["validation_errors"] is None

    assert report.summary["validation_warnings"] is None

    assert report.requires_review is True

    assert report.validation_dataframe.empty

    assert tuple(
        report.validation_dataframe.columns
    ) == VALIDATION_ISSUE_COLUMNS


# TEST 35
def test_successful_validation_status():

    case = create_report_case(
        options=ValidationOptions(
            required_destination_columns=(
                "ID",
                "Customer Name",
                "Account Code",
                "Territory",
            ),
            unique_destination_columns=("ID",),
            block_unresolved_records=True,
        ),
    )

    validation = case[5]

    report = case[6]

    assert validation.can_export is True

    assert validation.warning_count == 0

    assert report.validation_available is True

    assert report.validation_can_export is True

    assert report.summary["validation_status"] == (
        "Passed"
    )

    assert report.requires_review is False


# TEST 36
def test_blocked_migration_can_still_generate_report(
    report_case,
):

    source, destination, mapping, config, result, _, _ = (
        report_case
    )

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
        ValidationOptions(
            block_unresolved_records=True,
        ),
    )

    assert validation.can_export is False

    report = generate_match_report(
        result,
        validation,
    )

    assert report.validation_can_export is False

    assert report.summary["validation_status"] == (
        "Blocked"
    )

    assert report.requires_review is True

    assert report.total_records == 6

    assert not report.validation_dataframe.empty

    assert "ERROR" in set(
        report.validation_dataframe["Severity"]
    )


# TEST 37
def test_empty_mapping_issues_report_structure(report):

    frame = report.mapping_issues_dataframe

    assert frame.empty

    assert tuple(frame.columns) == (
        MAPPING_ISSUE_COLUMNS
    )


# TEST 38
def test_duplicate_and_conflicting_mapping_issue_report():

    case = create_report_case(
        source_rows=[
            ["Old A", "001"],
            ["Old B", "002"],
        ],
        destination_rows=[
            ["CUST-001", "New A", None, "UAE"],
            ["CUST-002", "New B", None, "UAE"],
        ],
        mapping_rows=[
            ["Old A", "New A"],
            ["Old A", "New A"],
            ["Old A", "New B"],
            ["Old B", "New B"],
        ],
    )

    result = case[4]

    report = case[6]

    frame = report.mapping_issues_dataframe

    assert not frame.empty

    assert len(frame) == len(result.mapping_issues)

    issue_types = set(frame["Issue Type"])

    assert "Duplicate Mapping Relationship" in issue_types

    assert "Conflicting New Mapping Key" in issue_types

    assert "Conflicting Old Mapping Key" in issue_types

    for index, issue in enumerate(
        result.mapping_issues
    ):

        row = frame.iloc[index]

        assert row["Issue Type"] == issue.issue_type

        assert row["Mapping Excel Rows"] == (
            format_excel_rows(issue.excel_rows)
        )

        assert row["Affected Row Count"] == (
            len(set(issue.excel_rows))
        )

        assert row["Details"] == issue.details


# TEST 39
def test_invalid_mapping_issue_report():

    case = create_report_case(
        mapping_rows=[
            [None, "ABC LLC"],
            ["Old ABC LLC", None],
        ],
    )

    result = case[4]

    report = case[6]

    frame = report.mapping_issues_dataframe

    assert len(frame) == len(result.mapping_issues)

    assert not frame.empty

    assert "Invalid Mapping" in set(
        frame["Issue Type"]
    )

    assert report.requires_review is True

    assert report.summary[
        "validation_warnings"
    ] > 0


# ==========================================================
# CATEGORY 6 - WORKSHEET PREPARATION AND DATA INTEGRITY
# 7 TESTS
# ==========================================================


# TEST 40
def test_report_worksheet_order_and_names(report):

    tables = report.get_report_tables()

    assert len(tables) == 9

    assert tuple(tables.keys()) == REPORT_SHEET_ORDER

    assert all(
        isinstance(frame, pd.DataFrame)
        for frame in tables.values()
    )

    assert all(
        len(name) <= 31
        for name in tables
    )


# TEST 41
def test_report_worksheet_record_counts(report):

    tables = report.get_report_tables()

    assert len(tables["Matching Report"]) == 6

    assert len(tables["Exact Matches"]) == 2

    assert len(tables["Mapping Matches"]) == 1

    assert len(tables["Unmatched Records"]) == 1

    assert len(tables["Ambiguous Records"]) == 1

    assert len(tables["Review Required"]) == 2

    assert not tables["Summary"].empty

    assert not tables["Validation Issues"].empty

    assert tables["Mapping Issues"].empty


# TEST 42
def test_report_tables_preserve_detailed_column_structure(
    report,
):

    tables = report.get_report_tables()

    detail_sheets = (
        "Matching Report",
        "Exact Matches",
        "Mapping Matches",
        "Unmatched Records",
        "Ambiguous Records",
        "Review Required",
    )

    for name in detail_sheets:

        assert tuple(
            tables[name].columns
        ) == DETAIL_COLUMNS

    assert tuple(
        tables["Summary"].columns
    ) == SUMMARY_COLUMNS

    assert tuple(
        tables["Validation Issues"].columns
    ) == VALIDATION_ISSUE_COLUMNS

    assert tuple(
        tables["Mapping Issues"].columns
    ) == MAPPING_ISSUE_COLUMNS


# TEST 43
def test_report_preview_limits_and_validation(report):

    assert len(report.preview(2)) == 2

    assert len(report.preview(100)) == 6

    assert report.preview(0).empty

    frame = report.preview(
        limit=1,
        filters=ReportFilter(
            statuses=(STATUS_EXACT_MATCH,),
        ),
    )

    assert len(frame) == 1

    assert frame.iloc[0][
        "Matching Status"
    ] == STATUS_EXACT_MATCH

    for invalid_limit in (-1, 1.5, True, "5"):

        with pytest.raises(MatchReportError):

            report.preview(invalid_limit)


# TEST 44
def test_returned_report_copies_are_independent(report):

    details = report.get_detailed_report()

    details.at[
        0, "Final Destination Value"
    ] = "UNAUTHORIZED"

    assert report.detailed_dataframe.loc[
        0, "Final Destination Value"
    ] == "0005522"

    summary = report.get_summary()

    summary["total_records"] = 999

    assert report.total_records == 6

    assert report.summary["total_records"] == 6

    tables = report.get_report_tables()

    tables["Matching Report"].at[
        0, "Final Destination Value"
    ] = "CHANGED"

    assert report.detailed_dataframe.loc[
        0, "Final Destination Value"
    ] == "0005522"

    tables["Summary"].at[
        0, "Value"
    ] = "CHANGED"

    assert report.summary_dataframe.loc[
        0, "Value"
    ] == REPORT_VERSION


# TEST 45
def test_report_generation_preserves_all_input_data(
    report_case,
):

    source, destination, mapping, config, result, validation, _ = (
        report_case
    )

    source_before = source.dataframe.copy(deep=True)

    destination_before = (
        destination.dataframe.copy(deep=True)
    )

    mapping_before = mapping.dataframe.copy(deep=True)

    result_before = (
        result.updated_dataframe.copy(deep=True)
    )

    summary_before = dict(result.summary)

    original_updates = result.cell_updates

    report = generate_match_report(
        result,
        validation,
    )

    report.get_report_tables()

    report.get_detailed_report(
        ReportFilter(
            search_text="ABC",
        )
    )

    pd.testing.assert_frame_equal(
        source.dataframe,
        source_before,
    )

    pd.testing.assert_frame_equal(
        destination.dataframe,
        destination_before,
    )

    pd.testing.assert_frame_equal(
        mapping.dataframe,
        mapping_before,
    )

    pd.testing.assert_frame_equal(
        result.updated_dataframe,
        result_before,
    )

    assert dict(result.summary) == summary_before

    assert result.cell_updates == original_updates


# TEST 46
def test_erpnext_destination_structure_remains_separate(
    report_case,
):

    _, destination, _, _, result, _, report = (
        report_case
    )

    original = destination.dataframe

    updated = result.updated_dataframe

    assert original.shape == updated.shape

    assert list(original.columns) == list(updated.columns)

    assert list(original.index) == list(updated.index)

    assert list(updated.columns) == [
        "ID",
        "Customer Name",
        "Account Code",
        "Territory",
    ]

    assert "Matching Status" not in updated.columns

    assert "Source Excel Rows" not in updated.columns

    assert "Mapping Excel Rows" not in updated.columns

    assert "Matching Status" in (
        report.detailed_dataframe.columns
    )

    non_target_columns = [
        "ID",
        "Customer Name",
        "Territory",
    ]

    pd.testing.assert_frame_equal(
        original[non_target_columns],
        updated[non_target_columns],
    )

    assert updated.loc[
        2, "Account Code"
    ] == "0005522"

    assert updated.loc[
        3, "Account Code"
    ] == "EXISTING-002"


# ==========================================================
# CATEGORY 7 - INVALID INPUTS AND LARGE DATASETS
# 4 TESTS
# ==========================================================


# TEST 47
def test_invalid_report_input_objects(report_case):

    result = report_case[4]

    for invalid_result in (None, {}, [], "INVALID"):

        with pytest.raises(MatchReportError):

            generate_match_report(invalid_result)

    with pytest.raises(MatchReportError):

        generate_match_report(
            result,
            validation="INVALID",
        )

    with pytest.raises(MatchReportError):

        get_report_kpis(None)

    with pytest.raises(MatchReportError):

        get_status_distribution(None)

    with pytest.raises(MatchReportError):

        get_status_distribution(
            report_case[-1],
            include_zero_counts=1,
        )

    with pytest.raises(MatchReportError):

        filter_report_dataframe(
            pd.DataFrame({"Invalid Column": [1]})
        )


# TEST 48
def test_inconsistent_migration_summary_is_rejected(
    report_case,
):

    result = report_case[4]

    for key, invalid_value in (
        ("total_records", 999),
        ("exact_matches", 999),
        ("updated_cells", 999),
        ("requires_review", 999),
        ("filled_blank_cells", -1),
        ("mapping_matches", True),
    ):

        summary = dict(result.summary)

        summary[key] = invalid_value

        modified = replace(
            result,
            summary=summary,
        )

        with pytest.raises(MatchReportError):

            generate_match_report(modified)

    missing_summary = dict(result.summary)

    del missing_summary["total_records"]

    modified = replace(
        result,
        summary=missing_summary,
    )

    with pytest.raises(MatchReportError):

        generate_match_report(modified)


# TEST 49
def test_invalid_row_results_and_updates_are_rejected(
    report_case,
):

    result = report_case[4]

    missing_row = replace(
        result,
        row_results=result.row_results[1:],
    )

    reversed_rows = replace(
        result,
        row_results=result.row_results[::-1],
    )

    missing_update = replace(
        result,
        cell_updates=result.cell_updates[1:],
    )

    duplicate_update = replace(
        result,
        cell_updates=(
            *result.cell_updates,
            result.cell_updates[0],
        ),
    )

    invalid_status = replace(
        result.row_results[0],
        status="INVALID STATUS",
    )

    invalid_method = replace(
        result.row_results[0],
        method="Fuzzy",
    )

    invalid_status_result = replace(
        result,
        row_results=(
            invalid_status,
            *result.row_results[1:],
        ),
    )

    invalid_method_result = replace(
        result,
        row_results=(
            invalid_method,
            *result.row_results[1:],
        ),
    )

    invalid_results = (
        missing_row,
        reversed_rows,
        missing_update,
        duplicate_update,
        invalid_status_result,
        invalid_method_result,
    )

    for modified in invalid_results:

        with pytest.raises(MatchReportError):

            validate_report_input(modified)


# TEST 50
def test_large_dataset_matching_report():

    record_count = 5000

    source_rows = []
    destination_rows = []
    mapping_rows = []

    for number in range(1, record_count + 1):

        old_name = f"Legacy Company {number}"

        source_id = f"ID-{number:07d}"

        source_rows.append([
            old_name,
            source_id,
        ])

        if number % 2 == 0:

            new_name = old_name

        else:

            new_name = f"New Company {number}"

            mapping_rows.append([
                old_name,
                new_name,
            ])

        destination_rows.append([
            f"CUST-{number:07d}",
            new_name,
            None,
            "UAE",
        ])

    case = create_report_case(
        source_rows=source_rows,
        destination_rows=destination_rows,
        mapping_rows=mapping_rows,
        options=ValidationOptions(
            required_destination_columns=(
                "ID",
                "Customer Name",
                "Account Code",
            ),
            unique_destination_columns=("ID",),
            block_unresolved_records=True,
        ),
    )

    result = case[4]

    validation = case[5]

    report = case[6]

    assert validation.can_export is True

    assert validation.error_count == 0
    assert validation.warning_count == 0

    assert report.total_records == record_count

    assert report.total_updated == record_count

    assert report.total_matched == record_count

    assert report.success_rate == 100.0

    assert report.summary["resolved_rate"] == 100.0

    assert report.summary["update_rate"] == 100.0

    assert report.requires_review is False

    assert len(report.get_exact_matches()) == 2500

    assert len(report.get_mapping_matches()) == 2500

    assert report.get_unmatched_records().empty

    assert report.get_ambiguous_records().empty

    assert report.get_review_required().empty

    assert report.get_duplicate_records().empty

    assert report.detailed_dataframe.shape == (
        record_count,
        35,
    )

    expected_ids = [
        f"ID-{number:07d}"
        for number in range(1, record_count + 1)
    ]

    assert list(
        report.detailed_dataframe[
            "Final Destination Value"
        ]
    ) == expected_ids

    assert list(
        result.updated_dataframe["Account Code"]
    ) == expected_ids

    filtered = report.get_detailed_report(
        ReportFilter(
            search_text="ID-0005000",
        )
    )

    assert len(filtered) == 1

    assert filtered.iloc[0][
        "Final Destination Value"
    ] == "ID-0005000"

    tables = report.get_report_tables()

    assert len(tables) == 9

    assert len(
        tables["Matching Report"]
    ) == record_count

    assert len(
        tables["Exact Matches"]
    ) == 2500

    assert len(
        tables["Mapping Matches"]
    ) == 2500

    distribution = get_status_distribution(report)

    assert distribution["Records"].sum() == (
        record_count
    )

    assert len(distribution) == 2