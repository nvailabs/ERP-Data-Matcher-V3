"""
ERP Matcher - Validation Engine Automated Tests.

50 automated tests covering:

- Validation models and severity classifications
- Pre-migration configuration and data quality
- Post-migration data integrity
- Approved cell update verification
- Source and mapping provenance
- ERPNext mandatory and unique field validation
- Warning acknowledgement and export authorization
- Complete migration workflow
- Large dataset validation

All Excel workbooks are generated in memory.
No confidential ERP data is required.
"""

from __future__ import annotations

from dataclasses import replace

import pandas as pd
import pytest

from config.settings import (
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_EXISTING,
    STATUS_UNMATCHED,
)

from core.name_matcher import is_missing_value

from core.mapping_engine import (
    MigrationConfig,
    run_migration,
)

from core.validator import (
    ValidationError,
    ValidationSeverity,
    ValidationStage,
    ValidationIssue,
    ValidationOptions,
    ValidationReport,
    MigrationValidationResult,
    create_issue,
    values_equal,
    unchanged_values_equal,
    validate_options,
    validate_pre_migration,
    validate_post_migration,
    validate_import_readiness,
    validate_migration,
)

from tests.test_matching import create_sheet_data


# ==========================================================
# TEST HELPERS
# ==========================================================

def create_config(overwrite_existing=False):
    """Create a standard migration configuration."""

    return MigrationConfig(
        source_compare_column="Legacy Name",
        source_retrieve_column="Legacy ID",
        destination_compare_column="Customer Name",
        destination_target_column="Account Code",
        mapping_old_column="Old Name",
        mapping_new_column="New Name",
        overwrite_existing=overwrite_existing,
    )


def create_data(
    source_rows=None,
    destination_rows=None,
    mapping_rows=None,
):
    """Generate three in-memory Excel worksheets."""

    if source_rows is None:
        source_rows = [
            ["Old ABC LLC", "0005522"],
            ["XYZ LLC", "0005523"],
            ["Sunrise LLC", "0005524"],
        ]

    if destination_rows is None:
        destination_rows = [
            ["CUST-001", "ABC LLC", None, "UAE"],
            ["CUST-002", "XYZ LLC", "EXISTING-ID", "Dubai"],
            ["CUST-003", "Sunrise LLC", None, "Abu Dhabi"],
        ]

    if mapping_rows is None:
        mapping_rows = [
            ["Old ABC LLC", "ABC LLC"],
        ]

    source = create_sheet_data(
        rows=source_rows,
        headers=("Legacy Name", "Legacy ID"),
        filename="source.xlsx",
        sheet_name="Source",
    )

    destination = create_sheet_data(
        rows=destination_rows,
        headers=(
            "ID",
            "Customer Name",
            "Account Code",
            "Territory",
        ),
        filename="ERPNext_Customers.xlsx",
        sheet_name="Customer",
    )

    mapping = create_sheet_data(
        rows=mapping_rows,
        headers=("Old Name", "New Name"),
        filename="mapping.xlsx",
        sheet_name="Mapping",
    )

    return source, destination, mapping


def create_strict_options():
    """Configure mandatory and unique ERPNext fields."""

    return ValidationOptions(
        required_destination_columns=(
            "ID",
            "Customer Name",
            "Account Code",
            "Territory",
        ),
        unique_destination_columns=("ID",),
        block_unresolved_records=True,
    )


def find_issues(report, code):
    """Find validation findings by issue code."""

    return [
        issue
        for issue in report.issues
        if issue.code == code
    ]


def assert_issue(
    report,
    code,
    severity=None,
    expected_rows=None,
):
    """Verify that an expected validation issue exists."""

    matches = find_issues(report, code)

    assert matches, (
        f"Expected issue '{code}' was not found.\n"
        f"{report.to_dataframe().to_string()}"
    )

    if severity is not None:
        assert any(
            issue.severity == severity
            for issue in matches
        )

    if expected_rows is not None:
        assert any(
            issue.excel_rows == expected_rows
            for issue in matches
        )

    return matches[0]


def assert_blocked(report):
    """Verify that critical validation errors exist."""

    assert report.is_valid is False
    assert report.can_proceed is False
    assert report.error_count > 0


@pytest.fixture
def migration_case():
    """Create a valid reusable migration result."""

    source, destination, mapping = create_data()

    config = create_config()

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    return source, destination, mapping, config, result


def validate_modified_result(case, result):
    """Validate a deliberately modified migration result."""

    source, destination, mapping, config, _ = case

    return validate_post_migration(
        source,
        destination,
        mapping,
        config,
        result,
    )


# ==========================================================
# CATEGORY 1 - VALIDATION MODELS
# 5 TESTS
# ==========================================================


# TEST 01
def test_validation_severity_and_stage_values():

    assert ValidationSeverity.ERROR.value == "ERROR"
    assert ValidationSeverity.WARNING.value == "WARNING"
    assert ValidationSeverity.INFO.value == "INFO"

    assert (
        ValidationStage.PRE_MIGRATION.value
        == "Pre-Migration"
    )

    assert (
        ValidationStage.POST_MIGRATION.value
        == "Post-Migration"
    )

    assert (
        ValidationStage.IMPORT_READINESS.value
        == "Import Readiness"
    )


# TEST 02
def test_validation_issue_creation_and_row_tracking():

    _, destination, _ = create_data()

    issue = create_issue(
        code="TEST_ISSUE",
        severity=ValidationSeverity.WARNING,
        stage=ValidationStage.PRE_MIGRATION,
        message="Example validation issue.",
        sheet=destination,
        workbook_role="Destination",
        column_name="Account Code",
        excel_rows=(5, 2, 5, 3),
        recommendation="Review the affected records.",
    )

    assert isinstance(issue, ValidationIssue)

    assert issue.excel_rows == (2, 3, 5)
    assert issue.affected_row_count == 3

    assert issue.filename == "ERPNext_Customers.xlsx"
    assert issue.sheet_name == "Customer"
    assert issue.column_name == "Account Code"
    assert issue.workbook_role == "Destination"


# TEST 03
def test_validation_report_severity_counts():

    stage = ValidationStage.PRE_MIGRATION

    issues = tuple(
        create_issue(
            code=f"ISSUE_{number}",
            severity=severity,
            stage=stage,
            message="Test validation issue.",
        )
        for number, severity in enumerate([
            ValidationSeverity.ERROR,
            ValidationSeverity.WARNING,
            ValidationSeverity.WARNING,
            ValidationSeverity.INFO,
        ])
    )

    report = ValidationReport(stage, issues)

    assert report.error_count == 1
    assert report.warning_count == 2
    assert report.info_count == 1

    assert report.is_valid is False
    assert report.can_proceed is False
    assert report.requires_review is True

    assert len(report.errors) == 1
    assert len(report.warnings) == 2
    assert len(report.information) == 1

    summary = report.summary()

    assert summary["total_issues"] == 4
    assert summary["errors"] == 1
    assert summary["warnings"] == 2


# TEST 04
def test_validation_report_dataframe():

    stage = ValidationStage.PRE_MIGRATION

    issue = create_issue(
        code="MISSING_VALUE",
        severity=ValidationSeverity.WARNING,
        stage=stage,
        message="Missing value detected.",
        workbook_role="Source",
        column_name="Legacy ID",
        excel_rows=(2, 4),
    )

    report = ValidationReport(
        stage,
        (issue,),
    )

    frame = report.to_dataframe()

    assert isinstance(frame, pd.DataFrame)
    assert len(frame) == 1

    assert frame.loc[0, "Severity"] == "WARNING"
    assert frame.loc[0, "Issue Code"] == "MISSING_VALUE"
    assert frame.loc[0, "Excel Rows"] == "2, 4"
    assert frame.loc[0, "Affected Row Count"] == 2

    empty_report = ValidationReport(stage)

    empty_frame = empty_report.to_dataframe()

    assert empty_frame.empty
    assert list(empty_frame.columns) == list(frame.columns)


# TEST 05
def test_safe_value_comparison():

    assert values_equal(None, None)
    assert values_equal(None, "")
    assert values_equal(None, "   ")
    assert values_equal(None, float("nan"))

    assert values_equal(100, 100.0)

    assert not values_equal("001", "1")
    assert not values_equal("001", 1)
    assert not values_equal("ABC", "abc")
    assert not values_equal(False, 0)
    assert not values_equal(None, 0)

    assert unchanged_values_equal("001", "001")
    assert unchanged_values_equal(None, None)

    assert not unchanged_values_equal(None, "")
    assert not unchanged_values_equal(None, "   ")
    assert not unchanged_values_equal(100, 100.0)
    assert not unchanged_values_equal("ABC", "abc")
    assert not unchanged_values_equal(False, 0)


# ==========================================================
# CATEGORY 2 - PRE-MIGRATION VALIDATION
# 13 TESTS
# ==========================================================


# TEST 06
def test_valid_pre_migration_configuration():

    source, destination, mapping = create_data()

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
        create_strict_options(),
    )

    assert report.is_valid is True
    assert report.error_count == 0
    assert report.warning_count == 0

    assert_issue(
        report,
        "DESTINATION_EXISTING_VALUES",
        ValidationSeverity.INFO,
        (3,),
    )


# TEST 07
def test_invalid_selected_columns():

    source, destination, mapping = create_data()

    config = create_config()

    invalid_configs = [
        replace(
            config,
            source_compare_column="Missing Column",
        ),
        replace(
            config,
            source_retrieve_column="Missing Column",
        ),
        replace(
            config,
            destination_compare_column="Missing Column",
        ),
        replace(
            config,
            destination_target_column="Missing Column",
        ),
        replace(
            config,
            mapping_old_column="Missing Column",
        ),
        replace(
            config,
            mapping_new_column="Missing Column",
        ),
    ]

    for invalid_config in invalid_configs:

        report = validate_pre_migration(
            source,
            destination,
            mapping,
            invalid_config,
        )

        assert_blocked(report)

        assert_issue(
            report,
            "INVALID_CONFIGURATION",
            ValidationSeverity.ERROR,
        )


# TEST 08
def test_invalid_validation_options():

    source, destination, mapping = create_data()

    invalid_options = [
        ValidationOptions(
            required_destination_columns=("Missing Field",),
        ),
        ValidationOptions(
            unique_destination_columns=("Missing Field",),
        ),
        ValidationOptions(
            required_destination_columns=["ID"],
        ),
        ValidationOptions(
            required_destination_columns=("ID", "ID"),
        ),
        ValidationOptions(
            block_unresolved_records="yes",
        ),
        ValidationOptions(
            block_duplicate_destination_keys=1,
        ),
        ValidationOptions(
            required_destination_columns=("",),
        ),
    ]

    for options in invalid_options:

        with pytest.raises(ValidationError):

            validate_options(destination, options)

        report = validate_pre_migration(
            source,
            destination,
            mapping,
            create_config(),
            options,
        )

        assert_blocked(report)

        assert_issue(
            report,
            "INVALID_CONFIGURATION",
            ValidationSeverity.ERROR,
        )


# TEST 09
def test_missing_and_invalid_source_comparison_values():

    source, destination, mapping = create_data(
        source_rows=[
            ["Old ABC LLC", "001"],
            [None, "002"],
            ["=1+2", "003"],
            ["#N/A", "004"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "SOURCE_MISSING_COMPARISON",
        ValidationSeverity.WARNING,
        (3,),
    )

    assert_issue(
        report,
        "SOURCE_INVALID_COMPARISON",
        ValidationSeverity.WARNING,
        (4, 5),
    )


# TEST 10
def test_missing_and_invalid_source_retrieval_values():

    source, destination, mapping = create_data(
        source_rows=[
            ["Old ABC LLC", "001"],
            ["Missing Company", None],
            ["Formula Company", "=1+2"],
            ["Error Company", "#DIV/0!"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "SOURCE_MISSING_RETRIEVAL",
        ValidationSeverity.WARNING,
        (3,),
    )

    assert_issue(
        report,
        "SOURCE_INVALID_RETRIEVAL",
        ValidationSeverity.WARNING,
        (4, 5),
    )


# TEST 11
def test_no_usable_source_keys_blocks_migration():

    source, destination, mapping = create_data(
        source_rows=[
            [None, "001"],
            ["=1+2", "002"],
            ["#N/A", "003"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert_blocked(report)

    assert_issue(
        report,
        "NO_USABLE_SOURCE_KEYS",
        ValidationSeverity.ERROR,
    )


# TEST 12
def test_identical_source_duplicates_are_informational():

    source, destination, mapping = create_data(
        source_rows=[
            ["Old ABC LLC", "001"],
            [" old abc llc ", "001"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "SOURCE_IDENTICAL_DUPLICATES",
        ValidationSeverity.INFO,
        (2, 3),
    )

    assert not find_issues(
        report,
        "SOURCE_CONFLICTING_DUPLICATES",
    )


# TEST 13
def test_conflicting_source_duplicates_are_warnings():

    source, destination, mapping = create_data(
        source_rows=[
            ["Old ABC LLC", "001"],
            ["Old ABC LLC", "002"],
            ["Other Company", "003"],
            ["Other Company", None],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True
    assert report.requires_review is True

    assert_issue(
        report,
        "SOURCE_CONFLICTING_DUPLICATES",
        ValidationSeverity.WARNING,
        (2, 3, 4, 5),
    )


# TEST 14
def test_mapping_duplicate_and_conflicting_relationships():

    source, destination, mapping = create_data(
        source_rows=[
            ["Old A", "001"],
            ["Old B", "002"],
        ],
        mapping_rows=[
            ["Old A", "New A"],
            ["Old A", "New A"],
            ["Old A", "New B"],
            ["Old B", "New B"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "MAPPING_DUPLICATE_MAPPING_RELATIONSHIP",
        ValidationSeverity.INFO,
        (2, 3),
    )

    assert_issue(
        report,
        "MAPPING_CONFLICTING_NEW_MAPPING_KEY",
        ValidationSeverity.WARNING,
        (4, 5),
    )

    assert_issue(
        report,
        "MAPPING_CONFLICTING_OLD_MAPPING_KEY",
        ValidationSeverity.WARNING,
        (2, 3, 4),
    )


# TEST 15
def test_invalid_mapping_and_no_valid_relationships():

    source, destination, mapping = create_data(
        mapping_rows=[
            [None, "ABC LLC"],
            ["Old ABC LLC", None],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "MAPPING_INVALID_MAPPING",
        ValidationSeverity.WARNING,
        (2, 3),
    )

    assert_issue(
        report,
        "NO_VALID_MAPPING_RELATIONSHIPS",
        ValidationSeverity.WARNING,
    )


# TEST 16
def test_mapping_source_not_found():

    source, destination, mapping = create_data(
        mapping_rows=[
            ["Nonexistent Old Company", "ABC LLC"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "MAPPING_SOURCE_NOT_FOUND",
        ValidationSeverity.WARNING,
        (2,),
    )


# TEST 17
def test_destination_quality_and_protected_cells():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", None, None, "UAE"],
            ["CUST-002", "=1+2", None, "UAE"],
            ["CUST-003", "XYZ LLC", "=10+20", "UAE"],
            ["CUST-004", "Sunrise LLC", "#N/A", "UAE"],
            ["CUST-005", "ABC LLC", "KEEP-ID", "UAE"],
        ],
    )

    report = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert report.is_valid is True

    assert_issue(
        report,
        "DESTINATION_MISSING_COMPARISON",
        ValidationSeverity.WARNING,
        (2,),
    )

    assert_issue(
        report,
        "DESTINATION_INVALID_COMPARISON",
        ValidationSeverity.WARNING,
        (3,),
    )

    assert_issue(
        report,
        "DESTINATION_PROTECTED_TARGETS",
        ValidationSeverity.WARNING,
        (4, 5),
    )

    assert_issue(
        report,
        "DESTINATION_EXISTING_VALUES",
        ValidationSeverity.INFO,
        (6,),
    )


# TEST 18
def test_duplicate_destination_warning_and_strict_error():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "ABC LLC", None, "UAE"],
            ["CUST-002", " abc llc ", None, "Dubai"],
        ],
    )

    flexible = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert flexible.is_valid is True

    assert_issue(
        flexible,
        "DESTINATION_DUPLICATE_KEYS",
        ValidationSeverity.WARNING,
        (2, 3),
    )

    strict = validate_pre_migration(
        source,
        destination,
        mapping,
        create_config(),
        ValidationOptions(
            block_duplicate_destination_keys=True,
        ),
    )

    assert_blocked(strict)

    assert_issue(
        strict,
        "DESTINATION_DUPLICATE_KEYS",
        ValidationSeverity.ERROR,
        (2, 3),
    )


# ==========================================================
# CATEGORY 3 - POST-MIGRATION VALIDATION
# 17 TESTS
# ==========================================================


# TEST 19
def test_valid_post_migration_result(migration_case):

    report = validate_modified_result(
        migration_case,
        migration_case[-1],
    )

    assert report.is_valid is True
    assert report.error_count == 0
    assert report.warning_count == 0

    assert_issue(
        report,
        "POST_VALIDATION_PASSED",
        ValidationSeverity.INFO,
    )


# TEST 20
def test_removed_destination_row_is_blocked(migration_case):

    result = migration_case[-1]

    frame = result.updated_dataframe.drop(index=2)

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "DESTINATION_SHAPE_CHANGED",
        ValidationSeverity.ERROR,
    )


# TEST 21
def test_added_destination_column_is_blocked(migration_case):

    result = migration_case[-1]

    frame = result.updated_dataframe.copy(deep=True)

    frame["Matching Status"] = "Matched"

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "DESTINATION_COLUMNS_CHANGED",
        ValidationSeverity.ERROR,
    )


# TEST 22
def test_destination_column_order_is_protected(migration_case):

    result = migration_case[-1]

    frame = result.updated_dataframe.iloc[:, ::-1].copy()

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "DESTINATION_COLUMNS_CHANGED",
        ValidationSeverity.ERROR,
    )


# TEST 23
def test_destination_row_order_is_protected(migration_case):

    result = migration_case[-1]

    frame = result.updated_dataframe.iloc[::-1].copy()

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "DESTINATION_ROWS_CHANGED",
        ValidationSeverity.ERROR,
    )


# TEST 24
def test_destination_filename_and_sheet_protection(
    migration_case,
):

    result = migration_case[-1]

    modified = replace(
        result,
        destination_filename="wrong_file.xlsx",
        destination_sheet_name="Wrong Sheet",
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "DESTINATION_FILENAME_MISMATCH",
        ValidationSeverity.ERROR,
    )

    assert_issue(
        report,
        "DESTINATION_SHEET_MISMATCH",
        ValidationSeverity.ERROR,
    )


# TEST 25
def test_unrelated_destination_column_change_is_blocked(
    migration_case,
):

    result = migration_case[-1]

    frame = result.updated_dataframe.copy(deep=True)

    frame.at[2, "Territory"] = "Unauthorized Territory"

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    issue = assert_issue(
        report,
        "UNAUTHORIZED_COLUMN_CHANGE",
        ValidationSeverity.ERROR,
        (2,),
    )

    assert issue.column_name == "Territory"


# TEST 26
def test_existing_destination_value_modification_is_blocked(
    migration_case,
):

    result = migration_case[-1]

    frame = result.updated_dataframe.copy(deep=True)

    frame.at[3, "Account Code"] = "UNAUTHORIZED-ID"

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "INCONSISTENT_ROW_RESULTS",
        ValidationSeverity.ERROR,
        (3,),
    )


# TEST 27
def test_incorrect_cell_coordinates_are_blocked(
    migration_case,
):

    result = migration_case[-1]

    wrong_update = replace(
        result.cell_updates[0],
        excel_column=4,
    )

    modified = replace(
        result,
        cell_updates=(
            wrong_update,
            *result.cell_updates[1:],
        ),
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "UNAUTHORIZED_UPDATE_COORDINATE",
        ValidationSeverity.ERROR,
        (2,),
    )


# TEST 28
def test_invalid_excel_row_reference_is_blocked(
    migration_case,
):

    result = migration_case[-1]

    wrong_update = replace(
        result.cell_updates[0],
        excel_row=99999,
    )

    modified = replace(
        result,
        cell_updates=(
            wrong_update,
            *result.cell_updates[1:],
        ),
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "INVALID_UPDATE_ROW",
        ValidationSeverity.ERROR,
    )


# TEST 29
def test_duplicate_approved_cell_update_is_blocked(
    migration_case,
):

    result = migration_case[-1]

    modified = replace(
        result,
        cell_updates=(
            *result.cell_updates,
            result.cell_updates[0],
        ),
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "DUPLICATE_CELL_UPDATE",
        ValidationSeverity.ERROR,
        (2,),
    )


# TEST 30
def test_missing_approved_update_is_blocked(migration_case):

    result = migration_case[-1]

    modified = replace(
        result,
        cell_updates=result.cell_updates[1:],
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "UNAPPROVED_TARGET_CHANGES",
        ValidationSeverity.ERROR,
        (2,),
    )

    assert_issue(
        report,
        "UPDATE_ROW_RECONCILIATION_FAILED",
        ValidationSeverity.ERROR,
        (2,),
    )


# TEST 31
def test_original_and_new_value_mismatches_are_blocked(
    migration_case,
):

    result = migration_case[-1]

    wrong_update = replace(
        result.cell_updates[0],
        original_value="WRONG-ORIGINAL",
        new_value="WRONG-NEW",
    )

    modified = replace(
        result,
        cell_updates=(
            wrong_update,
            *result.cell_updates[1:],
        ),
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "ORIGINAL_VALUE_MISMATCH",
        ValidationSeverity.ERROR,
        (2,),
    )

    assert_issue(
        report,
        "UPDATED_VALUE_MISMATCH",
        ValidationSeverity.ERROR,
        (2,),
    )

    assert_issue(
        report,
        "RETRIEVED_VALUE_MISMATCH",
        ValidationSeverity.ERROR,
        (2,),
    )


# TEST 32
def test_protected_formula_and_error_updates_are_blocked():

    for protected_value in ("=1+2", "#N/A"):

        source, destination, mapping = create_data(
            destination_rows=[
                ["CUST-001", "ABC LLC", protected_value, "UAE"],
                ["CUST-002", "Sunrise LLC", None, "UAE"],
            ],
        )

        config = create_config(
            overwrite_existing=True,
        )

        result = run_migration(
            source,
            destination,
            mapping,
            config,
        )

        # Deliberately create an unauthorized update
        # targeting the protected first row.

        forced_update = replace(
            result.cell_updates[0],
            excel_row=2,
            original_value=protected_value,
            new_value="0005522",
        )

        frame = result.updated_dataframe.copy(deep=True)

        frame.at[2, "Account Code"] = "0005522"

        forced_row = replace(
            result.row_results[0],
            status=STATUS_MAPPING_MATCH,
            method="Mapping",
            retrieved_value="0005522",
            final_destination_value="0005522",
            write_required=True,
            source_rows=(2,),
            mapping_rows=(2,),
        )

        modified = replace(
            result,
            updated_dataframe=frame,
            row_results=(
                forced_row,
                *result.row_results[1:],
            ),
            cell_updates=(
                forced_update,
                *result.cell_updates,
            ),
        )

        report = validate_post_migration(
            source,
            destination,
            mapping,
            config,
            modified,
        )

        assert_blocked(report)

        assert_issue(
            report,
            "PROTECTED_CELL_UPDATE",
            ValidationSeverity.ERROR,
            (2,),
        )


# TEST 33
def test_migration_summary_reconciliation(migration_case):

    result = migration_case[-1]

    summary = dict(result.summary)

    summary["exact_matches"] = 999

    modified = replace(
        result,
        summary=summary,
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "SUMMARY_RECONCILIATION_FAILED",
        ValidationSeverity.ERROR,
    )


# TEST 34
def test_source_and_mapping_provenance_verification(
    migration_case,
):

    result = migration_case[-1]

    # Modify both the row result and update together,
    # so they remain internally consistent.
    # The fresh migration calculation must still
    # detect the incorrect source and mapping references.

    wrong_row = replace(
        result.row_results[0],
        source_rows=(999,),
        mapping_rows=(999,),
    )

    wrong_update = replace(
        result.cell_updates[0],
        source_rows=(999,),
        mapping_rows=(999,),
    )

    modified = replace(
        result,
        row_results=(
            wrong_row,
            *result.row_results[1:],
        ),
        cell_updates=(
            wrong_update,
            *result.cell_updates[1:],
        ),
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert_issue(
        report,
        "MATCH_PROVENANCE_MISMATCH",
        ValidationSeverity.ERROR,
        (2,),
    )

    assert_issue(
        report,
        "APPROVED_UPDATES_MISMATCH",
        ValidationSeverity.ERROR,
    )


# TEST 35
def test_index_summaries_and_mapping_issues_are_verified(
    migration_case,
):

    result = migration_case[-1]

    source_summary = dict(
        result.source_index_summary
    )

    source_summary["total_source_rows"] = 999

    mapping_summary = dict(
        result.mapping_index_summary
    )

    mapping_summary["valid_mapping_rows"] = 999

    modified = replace(
        result,
        source_index_summary=source_summary,
        mapping_index_summary=mapping_summary,
        mapping_issues=("INVALID ISSUE",),
    )

    report = validate_modified_result(
        migration_case,
        modified,
    )

    assert_blocked(report)

    assert len(
        find_issues(report, "INDEX_SUMMARY_MISMATCH")
    ) == 2

    assert_issue(
        report,
        "MAPPING_ISSUES_MISMATCH",
        ValidationSeverity.ERROR,
    )


# ==========================================================
# CATEGORY 4 - ERPNext IMPORT READINESS
# 8 TESTS
# ==========================================================


# TEST 36
def test_valid_erpnext_import_readiness(migration_case):

    _, destination, _, _, result = migration_case

    report = validate_import_readiness(
        destination,
        result,
        create_strict_options(),
    )

    assert report.is_valid is True
    assert report.error_count == 0
    assert report.warning_count == 0

    assert_issue(
        report,
        "ERPNext_SERVER_VALIDATION_REQUIRED",
        ValidationSeverity.INFO,
    )


# TEST 37
def test_missing_mandatory_field_blocks_export():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "ABC LLC", None, None],
        ],
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    report = validate_import_readiness(
        destination,
        result,
        ValidationOptions(
            required_destination_columns=(
                "Territory",
            ),
        ),
    )

    assert_blocked(report)

    issue = assert_issue(
        report,
        "REQUIRED_FIELD_MISSING",
        ValidationSeverity.ERROR,
        (2,),
    )

    assert issue.column_name == "Territory"


# TEST 38
def test_invalid_mandatory_field_blocks_export():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "ABC LLC", None, "=1+2"],
            ["CUST-002", "XYZ LLC", None, "#N/A"],
        ],
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    report = validate_import_readiness(
        destination,
        result,
        ValidationOptions(
            required_destination_columns=("Territory",),
        ),
    )

    assert_blocked(report)

    assert_issue(
        report,
        "REQUIRED_FIELD_INVALID",
        ValidationSeverity.ERROR,
        (2, 3),
    )


# TEST 39
def test_duplicate_unique_field_blocks_export():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "ABC LLC", None, "UAE"],
            [" cust-001 ", "XYZ LLC", None, "Dubai"],
        ],
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    report = validate_import_readiness(
        destination,
        result,
        ValidationOptions(
            unique_destination_columns=("ID",),
        ),
    )

    assert_blocked(report)

    issue = assert_issue(
        report,
        "UNIQUE_FIELD_DUPLICATE",
        ValidationSeverity.ERROR,
        (2, 3),
    )

    assert issue.column_name == "ID"


# TEST 40
def test_invalid_unique_field_blocks_export():

    source, destination, mapping = create_data(
        destination_rows=[
            ["=1+2", "ABC LLC", None, "UAE"],
            ["#N/A", "XYZ LLC", None, "Dubai"],
        ],
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    report = validate_import_readiness(
        destination,
        result,
        ValidationOptions(
            unique_destination_columns=("ID",),
        ),
    )

    assert_blocked(report)

    assert_issue(
        report,
        "UNIQUE_FIELD_INVALID",
        ValidationSeverity.ERROR,
        (2, 3),
    )


# TEST 41
def test_unresolved_records_warning_and_strict_error():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "Unknown Company", None, "UAE"],
        ],
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert result.row_results[0].status == STATUS_UNMATCHED

    flexible = validate_import_readiness(
        destination,
        result,
    )

    assert flexible.is_valid is True

    assert_issue(
        flexible,
        "UNRESOLVED_UNMATCHED",
        ValidationSeverity.WARNING,
        (2,),
    )

    strict = validate_import_readiness(
        destination,
        result,
        ValidationOptions(
            block_unresolved_records=True,
        ),
    )

    assert_blocked(strict)

    assert_issue(
        strict,
        "UNRESOLVED_UNMATCHED",
        ValidationSeverity.ERROR,
        (2,),
    )


# TEST 42
def test_unique_identifiers_preserve_leading_zeros_and_types():

    source, destination, mapping = create_data(
        destination_rows=[
            ["001", "ABC LLC", None, "UAE"],
            ["1", "XYZ LLC", None, "UAE"],
            [1, "Sunrise LLC", None, "UAE"],
        ],
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    report = validate_import_readiness(
        destination,
        result,
        ValidationOptions(
            unique_destination_columns=("ID",),
        ),
    )

    assert report.is_valid is True

    assert not find_issues(
        report,
        "UNIQUE_FIELD_DUPLICATE",
    )

    frame = result.updated_dataframe

    assert frame.loc[2, "ID"] == "001"
    assert frame.loc[3, "ID"] == "1"
    assert type(frame.loc[4, "ID"]) is int


# TEST 43
def test_whitespace_target_is_filled_and_validated():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "ABC LLC", "   ", "UAE"],
        ],
    )

    config = create_config()

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    row = result.row_results[0]

    # Accept None, empty strings or whitespace.
    # Test the business rule rather than depending
    # on a particular blank-cell representation.

    assert is_missing_value(
        row.original_destination_value
    )

    assert row.final_destination_value == "0005522"
    assert row.write_required is True

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
        create_strict_options(),
    )

    assert validation.can_export is True, (
        validation.to_dataframe().to_string()
    )

    assert validation.error_count == 0
    assert validation.warning_count == 0


# ==========================================================
# CATEGORY 5 - EXPORT AUTHORIZATION
# 4 TESTS
# ==========================================================


# TEST 44
def test_valid_result_authorizes_export(migration_case):

    source, destination, mapping, config, result = (
        migration_case
    )

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
        create_strict_options(),
    )

    assert isinstance(
        validation,
        MigrationValidationResult,
    )

    assert validation.can_export is True
    assert validation.error_count == 0
    assert validation.requires_review is False

    # Successful authorization returns None.

    assert validation.authorize_export() is None


# TEST 45
def test_warnings_require_explicit_acknowledgement():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "Unknown Company", None, "UAE"],
        ],
    )

    config = create_config()

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
    )

    assert validation.can_export is True
    assert validation.requires_review is True
    assert validation.warning_count > 0

    with pytest.raises(ValidationError):

        validation.authorize_export()

    with pytest.raises(ValidationError):

        validation.authorize_export(
            warnings_acknowledged=False,
        )

    assert validation.authorize_export(
        warnings_acknowledged=True,
    ) is None


# TEST 46
def test_critical_errors_cannot_be_acknowledged_away():

    source, destination, mapping = create_data(
        destination_rows=[
            ["CUST-001", "Unknown Company", None, "UAE"],
        ],
    )

    config = create_config()

    result = run_migration(
        source,
        destination,
        mapping,
        config,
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
    assert validation.error_count > 0

    for acknowledged in (True, False):

        with pytest.raises(ValidationError):

            validation.authorize_export(
                warnings_acknowledged=acknowledged,
            )


# TEST 47
def test_warning_acknowledgement_requires_boolean(
    migration_case,
):

    source, destination, mapping, config, result = (
        migration_case
    )

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
    )

    for invalid_value in ("yes", 1, None, []):

        with pytest.raises(ValidationError):

            validation.authorize_export(
                warnings_acknowledged=invalid_value,
            )


# ==========================================================
# CATEGORY 6 - COMPLETE VALIDATION WORKFLOW
# 3 TESTS
# ==========================================================


# TEST 48
def test_complete_validation_preserves_original_data(
    migration_case,
):

    source, destination, mapping, config, result = (
        migration_case
    )

    original_source = source.dataframe.copy(deep=True)

    original_destination = (
        destination.dataframe.copy(deep=True)
    )

    original_mapping = mapping.dataframe.copy(deep=True)

    original_result = (
        result.updated_dataframe.copy(deep=True)
    )

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
        create_strict_options(),
    )

    assert validation.can_export is True

    assert validation.error_count == 0
    assert validation.warning_count == 0

    assert len(validation.reports) == 3

    assert validation.pre_migration.is_valid
    assert validation.post_migration.is_valid
    assert validation.import_readiness.is_valid

    pd.testing.assert_frame_equal(
        source.dataframe,
        original_source,
    )

    pd.testing.assert_frame_equal(
        destination.dataframe,
        original_destination,
    )

    pd.testing.assert_frame_equal(
        mapping.dataframe,
        original_mapping,
    )

    pd.testing.assert_frame_equal(
        result.updated_dataframe,
        original_result,
    )

    summary = validation.summary()

    assert summary["can_export"] is True
    assert summary["errors"] == 0
    assert summary["warnings"] == 0

    assert len(
        validation.to_dataframe()
    ) == summary["total_issues"]

    assert [
        row.status
        for row in result.row_results
    ] == [
        STATUS_MAPPING_MATCH,
        STATUS_EXISTING,
        STATUS_EXACT_MATCH,
    ]


# TEST 49
def test_invalid_validation_stages_block_remaining_workflow(
    migration_case,
):

    source, destination, mapping, config, result = (
        migration_case
    )

    # Invalid pre-migration configuration.

    invalid_options = ValidationOptions(
        required_destination_columns=("Missing Field",),
    )

    pre_blocked = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
        invalid_options,
    )

    assert pre_blocked.can_export is False

    assert_issue(
        pre_blocked.pre_migration,
        "INVALID_CONFIGURATION",
        ValidationSeverity.ERROR,
    )

    assert_issue(
        pre_blocked.post_migration,
        "VALIDATION_STAGE_SKIPPED",
        ValidationSeverity.ERROR,
    )

    assert_issue(
        pre_blocked.import_readiness,
        "VALIDATION_STAGE_SKIPPED",
        ValidationSeverity.ERROR,
    )

    # Valid inputs but an invalid migration result.

    frame = result.updated_dataframe.copy(deep=True)

    frame.at[2, "Territory"] = "Unauthorized Change"

    modified = replace(
        result,
        updated_dataframe=frame,
    )

    post_blocked = validate_migration(
        source,
        destination,
        mapping,
        config,
        modified,
    )

    assert post_blocked.pre_migration.is_valid is True

    assert post_blocked.can_export is False

    assert_issue(
        post_blocked.post_migration,
        "UNAUTHORIZED_COLUMN_CHANGE",
        ValidationSeverity.ERROR,
    )

    assert_issue(
        post_blocked.import_readiness,
        "VALIDATION_STAGE_SKIPPED",
        ValidationSeverity.ERROR,
    )


# TEST 50
def test_large_dataset_complete_validation():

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

    source, destination, mapping = create_data(
        source_rows=source_rows,
        destination_rows=destination_rows,
        mapping_rows=mapping_rows,
    )

    config = create_config()

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    validation = validate_migration(
        source,
        destination,
        mapping,
        config,
        result,
        create_strict_options(),
    )

    assert validation.can_export is True, (
        validation.to_dataframe().to_string()
    )

    assert validation.error_count == 0
    assert validation.warning_count == 0

    assert result.total_records == record_count
    assert result.total_updates == record_count

    assert result.summary["exact_matches"] == 2500
    assert result.summary["mapping_matches"] == 2500

    expected_ids = [
        f"ID-{number:07d}"
        for number in range(1, record_count + 1)
    ]

    assert list(
        result.updated_dataframe["Account Code"]
    ) == expected_ids

    assert list(
        destination.dataframe["Territory"]
    ) == list(
        result.updated_dataframe["Territory"]
    )

    assert all(
        is_missing_value(value)
        for value in destination.dataframe["Account Code"]
    )

    assert validation.authorize_export() is None