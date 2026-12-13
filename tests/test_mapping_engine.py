
"""
ERP Matcher - Automated Mapping Engine Tests.

Tests the complete three-workbook migration workflow.

Coverage:
- Mapping relationship validation
- Exact matching priority
- Conflicting mapping protection
- Missing and invalid source values
- Existing destination value preservation
- Overwrite policies
- Formula and Excel error protection
- Duplicate destination tracking
- Physical Excel cell references
- Structured migration results
- Progress callbacks
- ERPNext template data integrity
- Large dataset processing

All test workbooks are generated in memory.
No confidential ERP files are required.
"""

from __future__ import annotations

from dataclasses import replace

import pandas as pd
import pytest

from core.mapping_engine import (
    MigrationConfig,
    MigrationResult,
    MigrationRowResult,
    MappingIndex,
    MappingEngineError,
    CellUpdate,
    STATUS_INVALID_MAPPING,
    STATUS_INVALID_DESTINATION,
    STATUS_PROTECTED_ERROR,
    MIGRATION_STATUSES,
    validate_migration_config,
    build_mapping_index,
    get_mapping_index_summary,
    build_destination_duplicate_index,
    run_migration,
)

from core.name_matcher import (
    STATUS_INVALID_COMPARISON,
    STATUS_INVALID_SOURCE,
    normalize_value,
    NormalizationConfig,
)

from config.settings import (
    METHOD_EXACT,
    METHOD_MAPPING,
    METHOD_NONE,
    STATUS_EXACT_MATCH,
    STATUS_MAPPING_MATCH,
    STATUS_UNMATCHED,
    STATUS_AMBIGUOUS,
    STATUS_EXISTING,
    STATUS_MISSING_SOURCE,
    STATUS_MISSING_COMPARISON,
    STATUS_PROTECTED_FORMULA,
)

from tests.test_matching import create_sheet_data


# ==========================================================
# 1. TEST HELPERS
# ==========================================================

def create_config(
    overwrite_existing: bool = False,
) -> MigrationConfig:
    """Create a standard migration configuration."""

    return MigrationConfig(
        source_compare_column="Legacy Name",
        source_retrieve_column="Legacy ID",
        destination_compare_column="Customer Name",
        destination_target_column="Customer ID",
        mapping_old_column="Old Name",
        mapping_new_column="New Name",
        overwrite_existing=overwrite_existing,
    )


def create_migration_data(
    source_rows: list[list],
    destination_rows: list[list],
    mapping_rows: list[list],
):
    """Generate all three worksheet datasets."""

    source = create_sheet_data(
        rows=source_rows,
        headers=("Legacy Name", "Legacy ID"),
        filename="source.xlsx",
        sheet_name="Source",
    )

    destination = create_sheet_data(
        rows=destination_rows,
        headers=("Customer Name", "Customer ID"),
        filename="destination.xlsx",
        sheet_name="Customers",
    )

    mapping = create_sheet_data(
        rows=mapping_rows,
        headers=("Old Name", "New Name"),
        filename="mapping.xlsx",
        sheet_name="Mapping",
    )

    return source, destination, mapping


def execute_migration(
    source_rows: list[list],
    destination_rows: list[list],
    mapping_rows: list[list],
    overwrite_existing: bool = False,
    progress_callback=None,
) -> MigrationResult:
    """Generate test data and execute a migration."""

    source, destination, mapping = (
        create_migration_data(
            source_rows,
            destination_rows,
            mapping_rows,
        )
    )

    return run_migration(
        source=source,
        destination=destination,
        mapping=mapping,
        config=create_config(
            overwrite_existing
        ),
        progress_callback=progress_callback,
    )


def assert_no_updates(
    result: MigrationResult,
) -> None:
    """Verify that no destination updates were approved."""

    assert result.total_updates == 0

    assert result.cell_updates == ()

    assert result.summary["updated_cells"] == 0

    assert all(
        not row.write_required
        for row in result.row_results
    )


# ==========================================================
# CATEGORY 1 - BASIC MAPPING RELATIONSHIPS
# ==========================================================


# ==========================================================
# TEST 01 - VALID MAPPING MATCH
# ==========================================================

def test_valid_mapping_match():

    result = execute_migration(
        source_rows=[
            ["Old ABC LLC", "0005522"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert isinstance(
        result,
        MigrationResult,
    )

    assert isinstance(
        row,
        MigrationRowResult,
    )

    assert row.status == STATUS_MAPPING_MATCH

    assert row.method == METHOD_MAPPING

    assert row.is_matched is True

    assert row.retrieved_value == "0005522"

    assert row.final_destination_value == "0005522"

    assert row.original_destination_value is None

    assert row.mapping_old_value == "Old ABC LLC"

    assert row.mapping_new_value == "ABC LLC"

    assert row.source_comparison_value == "Old ABC LLC"

    assert row.source_rows == (2,)

    assert row.mapping_rows == (2,)

    assert row.write_required is True

    assert result.updated_dataframe.loc[
        2, "Customer ID"
    ] == "0005522"

    assert result.total_updates == 1


# ==========================================================
# TEST 02 - NORMALIZED MAPPING RELATIONSHIPS
# ==========================================================

def test_normalized_mapping_relationships():

    result = execute_migration(
        source_rows=[
            ["Old ABC Trading LLC", "001"],
        ],
        destination_rows=[
            ["  abc   trading llc  ", None],
        ],
        mapping_rows=[
            [
                " OLD   ABC TRADING LLC ",
                "ABC Trading LLC",
            ],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_MAPPING_MATCH

    assert row.retrieved_value == "001"

    assert row.destination_comparison_value == (
        "  abc   trading llc  "
    )


# ==========================================================
# TEST 03 - MAPPING INDEX STRUCTURE
# ==========================================================

def test_mapping_index_structure():

    mapping = create_sheet_data(
        rows=[
            ["Old Company A", "New Company A"],
            ["Old Company B", "New Company B"],
        ],
        headers=("Old Name", "New Name"),
    )

    index = build_mapping_index(
        mapping,
        "Old Name",
        "New Name",
    )

    assert isinstance(
        index,
        MappingIndex,
    )

    assert index.total_mapping_rows == 2

    assert index.valid_mapping_rows == 2

    assert index.unique_relationship_count == 2

    assert len(index.records_by_new) == 2

    assert len(index.records_by_old) == 2

    new_key = normalize_value(
        "New Company A"
    )

    old_key = normalize_value(
        "Old Company A"
    )

    record = index.records_by_new[
        new_key
    ][0]

    assert record.old_key == old_key

    assert record.new_key == new_key

    assert record.excel_row == 2

    assert index.records_by_old[
        old_key
    ][0] == record


# ==========================================================
# TEST 04 - NO EXACT OR MAPPING MATCH
# ==========================================================

def test_no_exact_or_mapping_match():

    result = execute_migration(
        source_rows=[
            ["Company A", "001"],
        ],
        destination_rows=[
            ["Unknown Company", None],
        ],
        mapping_rows=[
            ["Company A", "Company B"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_UNMATCHED

    assert row.method == METHOD_NONE

    assert row.retrieved_value is None

    assert row.final_destination_value is None

    assert result.summary[
        "unmatched_records"
    ] == 1

    assert_no_updates(result)


# ==========================================================
# TEST 05 - MAPPING POINTS TO MISSING SOURCE
# ==========================================================

def test_mapping_points_to_missing_source():

    result = execute_migration(
        source_rows=[
            ["Company A", "001"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Nonexistent Old Company", "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_UNMATCHED

    assert row.method == METHOD_MAPPING

    assert row.mapping_rows == (2,)

    assert row.source_rows == ()

    assert row.retrieved_value is None

    assert_no_updates(result)


# ==========================================================
# TEST 06 - MAPPING DOES NOT CHAIN RELATIONSHIPS
# ==========================================================

def test_mapping_does_not_chain_relationships():

    result = execute_migration(
        source_rows=[
            ["Company A", "001"],
        ],
        destination_rows=[
            ["Company C", None],
        ],
        mapping_rows=[
            ["Company A", "Company B"],
            ["Company B", "Company C"],
        ],
    )

    row = result.row_results[0]

    # Mapping must connect directly to the source.
    # Do not automatically follow mapping chains.

    assert row.status == STATUS_UNMATCHED

    assert row.method == METHOD_MAPPING

    assert row.mapping_old_value == "Company B"

    assert row.retrieved_value is None

    assert_no_updates(result)


# ==========================================================
# CATEGORY 2 - EXACT MATCH PRIORITY
# ==========================================================


# ==========================================================
# TEST 07 - EXACT MATCH OVERRIDES MAPPING
# ==========================================================

def test_exact_match_overrides_mapping():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "EXACT-001"],
            ["Old ABC LLC", "MAPPING-002"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_EXACT_MATCH

    assert row.method == METHOD_EXACT

    assert row.retrieved_value == "EXACT-001"

    assert row.mapping_rows == ()

    assert result.summary["exact_matches"] == 1

    assert result.summary["mapping_matches"] == 0


# ==========================================================
# TEST 08 - EXACT MATCH WITH CONFLICTING MAPPING
# ==========================================================

def test_exact_match_with_conflicting_mapping():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "001"],
            ["Old Company A", "002"],
            ["Old Company B", "003"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old Company A", "ABC LLC"],
            ["Old Company B", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_EXACT_MATCH

    assert row.retrieved_value == "001"

    assert result.mapping_index_summary[
        "conflicting_new_keys"
    ] == 1

    assert result.total_updates == 1


# ==========================================================
# TEST 09 - AMBIGUOUS EXACT MATCH BLOCKS FALLBACK
# ==========================================================

def test_ambiguous_exact_match_blocks_fallback():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "001"],
            ["ABC LLC", "002"],
            ["Old ABC LLC", "003"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_AMBIGUOUS

    assert row.method == METHOD_EXACT

    assert row.source_rows == (2, 3)

    assert row.mapping_rows == ()

    assert row.retrieved_value is None

    assert_no_updates(result)


# ==========================================================
# TEST 10 - MISSING EXACT VALUE BLOCKS FALLBACK
# ==========================================================

def test_missing_exact_value_blocks_fallback():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", None],
            ["Old ABC LLC", "001"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_MISSING_SOURCE

    assert row.method == METHOD_EXACT

    assert row.mapping_rows == ()

    assert_no_updates(result)


# ==========================================================
# CATEGORY 3 - DUPLICATE AND CONFLICTING MAPPINGS
# ==========================================================


# ==========================================================
# TEST 11 - IDENTICAL DUPLICATE RELATIONSHIPS
# ==========================================================

def test_identical_duplicate_relationships():

    result = execute_migration(
        source_rows=[
            ["Old ABC LLC", "001"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
            [" old abc llc ", "abc llc"],
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_MAPPING_MATCH

    assert row.retrieved_value == "001"

    assert row.mapping_rows == (2, 3, 4)

    assert row.mapping_duplicate_count == 2

    assert result.mapping_index_summary[
        "unique_relationships"
    ] == 1

    assert result.mapping_index_summary[
        "duplicate_relationship_rows"
    ] == 2

    assert result.summary[
        "matches_with_mapping_duplicates"
    ] == 1


# ==========================================================
# TEST 12 - MULTIPLE OLD KEYS TO ONE NEW KEY
# ==========================================================

def test_multiple_old_keys_to_one_new_key():

    result = execute_migration(
        source_rows=[
            ["Old Company A", "001"],
            ["Old Company B", "002"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company A", "New Company"],
            ["Old Company B", "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_AMBIGUOUS

    assert row.method == METHOD_MAPPING

    assert row.mapping_rows == (2, 3)

    assert result.mapping_index_summary[
        "conflicting_new_keys"
    ] == 1

    assert_no_updates(result)


# ==========================================================
# TEST 13 - ONE OLD KEY TO MULTIPLE NEW KEYS
# ==========================================================

def test_one_old_key_to_multiple_new_keys():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["New Company A", None],
            ["New Company B", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company A"],
            ["Old Company", "New Company B"],
        ],
    )

    assert all(
        row.status == STATUS_AMBIGUOUS
        for row in result.row_results
    )

    assert all(
        row.mapping_rows == (2, 3)
        for row in result.row_results
    )

    assert result.mapping_index_summary[
        "conflicting_old_keys"
    ] == 1

    assert result.summary[
        "ambiguous_records"
    ] == 2

    assert_no_updates(result)


# ==========================================================
# TEST 14 - CONFLICTING MAPPING WITH IDENTICAL IDS
# ==========================================================

def test_conflicting_mapping_with_identical_ids():

    result = execute_migration(
        source_rows=[
            ["Old Company A", "001"],
            ["Old Company B", "001"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company A", "New Company"],
            ["Old Company B", "New Company"],
        ],
    )

    # Different source identities remain ambiguous,
    # even if the retrieved IDs happen to be identical.

    assert result.row_results[
        0
    ].status == STATUS_AMBIGUOUS

    assert_no_updates(result)


# ==========================================================
# TEST 15 - MAPPING RESOLVES IDENTICAL SOURCE DUPLICATES
# ==========================================================

def test_mapping_resolves_identical_source_duplicates():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_MAPPING_MATCH

    assert row.retrieved_value == "001"

    assert row.source_rows == (2, 3)

    assert row.source_duplicate_count == 1

    assert result.summary[
        "matches_with_source_duplicates"
    ] == 1


# ==========================================================
# TEST 16 - MAPPING RESOLVES CONFLICTING SOURCE DUPLICATES
# ==========================================================

def test_mapping_resolves_conflicting_source_duplicates():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
            ["Old Company", "002"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_AMBIGUOUS

    assert row.method == METHOD_MAPPING

    assert row.source_rows == (2, 3)

    assert row.mapping_rows == (2,)

    assert row.source_duplicate_count == 1

    assert_no_updates(result)


# ==========================================================
# CATEGORY 4 - MISSING AND INVALID VALUES
# ==========================================================


# ==========================================================
# TEST 17 - MISSING OLD MAPPING VALUE
# ==========================================================

def test_missing_old_mapping_value():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            [None, "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_INVALID_MAPPING

    assert row.method == METHOD_MAPPING

    assert row.mapping_rows == (2,)

    assert result.mapping_index_summary[
        "invalid_mapping_rows"
    ] == 1

    assert result.summary[
        "invalid_mapping_records"
    ] == 1

    assert_no_updates(result)


# ==========================================================
# TEST 18 - MISSING NEW MAPPING VALUE
# ==========================================================

def test_missing_new_mapping_value():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company", None],
        ],
    )

    assert result.row_results[
        0
    ].status == STATUS_UNMATCHED

    assert result.mapping_index_summary[
        "invalid_mapping_rows"
    ] == 1

    assert len(result.mapping_issues) == 1

    assert result.mapping_issues[
        0
    ].excel_rows == (2,)

    assert_no_updates(result)


# ==========================================================
# TEST 19 - VALID AND INVALID MAPPING FOR SAME NEW KEY
# ==========================================================

def test_valid_and_invalid_mapping_for_same_new_key():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
            [None, "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_AMBIGUOUS

    assert row.method == METHOD_MAPPING

    assert row.mapping_rows == (2, 3)

    assert_no_updates(result)


# ==========================================================
# TEST 20 - MAPPING RESOLVES MISSING SOURCE VALUE
# ==========================================================

def test_mapping_resolves_missing_source_value():

    result = execute_migration(
        source_rows=[
            ["Old Company", None],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_MISSING_SOURCE

    assert row.method == METHOD_MAPPING

    assert row.source_rows == (2,)

    assert row.mapping_rows == (2,)

    assert_no_updates(result)


# ==========================================================
# TEST 21 - MAPPING RESOLVES INVALID SOURCE VALUE
# ==========================================================

def test_mapping_resolves_invalid_source_value():

    result = execute_migration(
        source_rows=[
            ["Old Company", "=100+200"],
        ],
        destination_rows=[
            ["New Company", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_INVALID_SOURCE

    assert row.method == METHOD_MAPPING

    assert row.retrieved_value is None

    assert result.summary[
        "invalid_source_values"
    ] == 1

    assert_no_updates(result)


# ==========================================================
# TEST 22 - MISSING DESTINATION COMPARISON VALUE
# ==========================================================

def test_missing_destination_comparison_value():

    source = create_sheet_data(
        rows=[
            ["Old Company", "001"],
        ],
        headers=("Legacy Name", "Legacy ID"),
    )

    # An unrelated field retains the physical row
    # even though both matching columns are blank.

    destination = create_sheet_data(
        rows=[
            [None, None, "UAE"],
        ],
        headers=(
            "Customer Name",
            "Customer ID",
            "Territory",
        ),
    )

    mapping = create_sheet_data(
        rows=[
            ["Old Company", "New Company"],
        ],
        headers=("Old Name", "New Name"),
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    row = result.row_results[0]

    assert row.status == STATUS_MISSING_COMPARISON

    assert row.method == METHOD_NONE

    assert result.updated_dataframe.loc[
        2, "Territory"
    ] == "UAE"

    assert_no_updates(result)


# ==========================================================
# CATEGORY 5 - DESTINATION VALUE PROTECTION
# ==========================================================


# ==========================================================
# TEST 23 - PRESERVE EXISTING DESTINATION VALUE
# ==========================================================

def test_preserve_existing_destination_value():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "NEW-001"],
        ],
        destination_rows=[
            ["ABC LLC", "EXISTING-001"],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_EXISTING

    assert row.method == METHOD_NONE

    assert row.final_destination_value == (
        "EXISTING-001"
    )

    assert result.updated_dataframe.loc[
        2, "Customer ID"
    ] == "EXISTING-001"

    assert result.summary[
        "existing_preserved"
    ] == 1

    assert_no_updates(result)


# ==========================================================
# TEST 24 - PRESERVE ZERO AND FALSE
# ==========================================================

def test_preserve_zero_and_false():

    result = execute_migration(
        source_rows=[
            ["Company A", "001"],
            ["Company B", "002"],
        ],
        destination_rows=[
            ["Company A", 0],
            ["Company B", False],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    assert all(
        row.status == STATUS_EXISTING
        for row in result.row_results
    )

    assert result.updated_dataframe.loc[
        2, "Customer ID"
    ] == 0

    assert type(
        result.updated_dataframe.loc[
            2, "Customer ID"
        ]
    ) is int

    assert result.updated_dataframe.loc[
        3, "Customer ID"
    ] is False

    assert_no_updates(result)


# ==========================================================
# TEST 25 - WHITESPACE DESTINATION TREATED AS BLANK
# ==========================================================

def test_whitespace_destination_treated_as_blank():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "001"],
        ],
        destination_rows=[
            ["ABC LLC", "   "],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    row = result.row_results[0]

    assert row.status == STATUS_EXACT_MATCH

    assert row.original_destination_value is None

    assert row.final_destination_value == "001"

    assert result.summary[
        "filled_blank_cells"
    ] == 1

    assert result.total_updates == 1


# ==========================================================
# TEST 26 - FORMULA TARGET PROTECTION
# ==========================================================

def test_formula_target_protection():

    for overwrite in (False, True):

        result = execute_migration(
            source_rows=[
                ["ABC LLC", "001"],
            ],
            destination_rows=[
                ["ABC LLC", "=1+2"],
            ],
            mapping_rows=[
                ["Old ABC LLC", "ABC LLC"],
            ],
            overwrite_existing=overwrite,
        )

        row = result.row_results[0]

        assert row.status == STATUS_PROTECTED_FORMULA

        assert row.final_destination_value == "=1+2"

        assert result.summary[
            "protected_formulas"
        ] == 1

        assert_no_updates(result)


# ==========================================================
# TEST 27 - EXCEL ERROR TARGET PROTECTION
# ==========================================================

def test_excel_error_target_protection():

    for overwrite in (False, True):

        result = execute_migration(
            source_rows=[
                ["ABC LLC", "001"],
            ],
            destination_rows=[
                ["ABC LLC", "#DIV/0!"],
            ],
            mapping_rows=[
                ["Old ABC LLC", "ABC LLC"],
            ],
            overwrite_existing=overwrite,
        )

        row = result.row_results[0]

        assert row.status == STATUS_PROTECTED_ERROR

        assert row.final_destination_value == (
            "#DIV/0!"
        )

        assert result.summary[
            "protected_errors"
        ] == 1

        assert_no_updates(result)


# ==========================================================
# TEST 28 - PROTECTED DESTINATION COMPARISON
# ==========================================================

def test_protected_destination_comparison():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["=1+2", None],
            ["#N/A", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    assert all(
        row.status == STATUS_INVALID_COMPARISON
        for row in result.row_results
    )

    assert result.summary[
        "invalid_comparison_values"
    ] == 2

    assert_no_updates(result)


# ==========================================================
# TEST 29 - PROTECTED MAPPING CELLS
# ==========================================================

def test_protected_mapping_cells():

    result = execute_migration(
        source_rows=[
            ["Old Company", "001"],
        ],
        destination_rows=[
            ["New Company A", None],
            ["New Company B", None],
        ],
        mapping_rows=[
            ["=1+2", "New Company A"],
            ["#N/A", "New Company B"],
            ["Old Company", "=10+20"],
        ],
    )

    assert all(
        row.status == STATUS_INVALID_MAPPING
        for row in result.row_results
    )

    assert result.mapping_index_summary[
        "invalid_mapping_rows"
    ] == 3

    assert result.summary[
        "invalid_mapping_records"
    ] == 2

    assert_no_updates(result)


# ==========================================================
# CATEGORY 6 - OVERWRITE POLICIES
# ==========================================================


# ==========================================================
# TEST 30 - EXPLICIT EXACT MATCH OVERWRITE
# ==========================================================

def test_explicit_exact_match_overwrite():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "NEW-001"],
        ],
        destination_rows=[
            ["ABC LLC", "OLD-001"],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
        overwrite_existing=True,
    )

    row = result.row_results[0]

    assert row.status == STATUS_EXACT_MATCH

    assert row.original_destination_value == (
        "OLD-001"
    )

    assert row.final_destination_value == (
        "NEW-001"
    )

    assert row.write_required is True

    assert result.summary[
        "overwritten_cells"
    ] == 1

    assert result.summary[
        "filled_blank_cells"
    ] == 0


# ==========================================================
# TEST 31 - EXPLICIT MAPPING MATCH OVERWRITE
# ==========================================================

def test_explicit_mapping_match_overwrite():

    result = execute_migration(
        source_rows=[
            ["Old ABC LLC", "NEW-001"],
        ],
        destination_rows=[
            ["ABC LLC", "OLD-001"],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
        overwrite_existing=True,
    )

    row = result.row_results[0]

    assert row.status == STATUS_MAPPING_MATCH

    assert row.final_destination_value == (
        "NEW-001"
    )

    assert result.summary[
        "overwritten_cells"
    ] == 1

    assert result.total_updates == 1


# ==========================================================
# TEST 32 - IDENTICAL VALUE DOES NOT REQUIRE OVERWRITE
# ==========================================================

def test_identical_value_does_not_require_overwrite():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "001"],
        ],
        destination_rows=[
            ["ABC LLC", "001"],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
        overwrite_existing=True,
    )

    row = result.row_results[0]

    assert row.status == STATUS_EXACT_MATCH

    assert row.is_matched is True

    assert row.write_required is False

    assert result.summary[
        "matched_without_change"
    ] == 1

    assert result.summary[
        "overwritten_cells"
    ] == 0

    assert_no_updates(result)


# ==========================================================
# TEST 33 - OVERWRITE NEVER CLEARS UNSAFE VALUES
# ==========================================================

def test_overwrite_never_clears_unsafe_values():

    result = execute_migration(
        source_rows=[
            ["Conflict Company", "001"],
            ["Conflict Company", "002"],
            ["Missing Company", None],
            ["Invalid Company", "=1+2"],
        ],
        destination_rows=[
            ["Unknown Company", "KEEP-001"],
            ["Conflict Company", "KEEP-002"],
            ["Missing Company", "KEEP-003"],
            ["Invalid Company", "KEEP-004"],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
        overwrite_existing=True,
    )

    expected_statuses = [
        STATUS_UNMATCHED,
        STATUS_AMBIGUOUS,
        STATUS_MISSING_SOURCE,
        STATUS_INVALID_SOURCE,
    ]

    assert [
        row.status
        for row in result.row_results
    ] == expected_statuses

    assert list(
        result.updated_dataframe[
            "Customer ID"
        ]
    ) == [
        "KEEP-001",
        "KEEP-002",
        "KEEP-003",
        "KEEP-004",
    ]

    assert_no_updates(result)


# ==========================================================
# TEST 34 - INVALID EXISTING DESTINATION VALUE
# ==========================================================

def test_invalid_existing_destination_value():

    source, destination, mapping = (
        create_migration_data(
            source_rows=[
                ["ABC LLC", "001"],
            ],
            destination_rows=[
                ["ABC LLC", "Existing Value"],
            ],
            mapping_rows=[
                ["Old ABC LLC", "ABC LLC"],
            ],
        )
    )

    # Simulate an unsupported DataFrame value.
    # Excel does not normally store dictionary objects.

    destination.dataframe.at[
        2, "Customer ID"
    ] = {
        "unsupported": True,
    }

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(
            overwrite_existing=True
        ),
    )

    assert result.row_results[
        0
    ].status == STATUS_INVALID_DESTINATION

    assert_no_updates(result)


# ==========================================================
# CATEGORY 7 - DATA INTEGRITY AND ROW REFERENCES
# ==========================================================


# ==========================================================
# TEST 35 - DUPLICATE DESTINATION TRACKING
# ==========================================================

def test_duplicate_destination_tracking():

    source, destination, mapping = (
        create_migration_data(
            source_rows=[
                ["ABC LLC", "001"],
            ],
            destination_rows=[
                ["ABC LLC", None],
                [" abc llc ", None],
                ["ABC LLC", "EXISTING-001"],
                ["Unknown Company", None],
            ],
            mapping_rows=[
                ["Old ABC LLC", "ABC LLC"],
            ],
        )
    )

    duplicate_index = (
        build_destination_duplicate_index(
            destination,
            "Customer Name",
        )
    )

    key = normalize_value("ABC LLC")

    assert duplicate_index[key] == (
        2, 3, 4
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert result.summary[
        "duplicate_destination_keys"
    ] == 1

    assert result.summary[
        "duplicate_destination_rows"
    ] == 3

    assert result.summary[
        "additional_duplicate_destination_rows"
    ] == 2

    for row in result.row_results[:3]:

        assert row.destination_duplicate_rows == (
            2, 3, 4
        )

        assert row.destination_duplicate_count == 2

    assert result.summary["exact_matches"] == 2

    assert result.summary["existing_preserved"] == 1

    assert result.total_updates == 2


# ==========================================================
# TEST 36 - PHYSICAL EXCEL CELL REFERENCES
# ==========================================================

def test_physical_excel_cell_references():

    source = create_sheet_data(
        rows=[
            ["Old Company A", "0001"],
            [None, None],
            ["Company B", "0002"],
        ],
        headers=("Legacy Name", "Legacy ID"),
        sheet_name="Source",
    )

    destination = create_sheet_data(
        rows=[
            ["New Company A", "UAE", None],
            [None, None, None],
            ["Company B", "Oman", None],
        ],
        headers=(
            "Customer Name",
            "Territory",
            "Customer ID",
        ),
        sheet_name="Customers",
    )

    mapping = create_sheet_data(
        rows=[
            [None, None],
            ["Old Company A", "New Company A"],
        ],
        headers=("Old Name", "New Name"),
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert list(
        result.updated_dataframe.index
    ) == [
        2, 4
    ]

    assert result.total_updates == 2

    first, second = result.cell_updates

    assert isinstance(first, CellUpdate)

    assert first.sheet_name == "Customers"

    assert first.excel_row == 2

    assert first.excel_column == 3

    assert first.column_name == "Customer ID"

    assert first.source_rows == (2,)

    assert first.mapping_rows == (3,)

    assert first.new_value == "0001"

    assert second.excel_row == 4

    assert second.excel_column == 3

    assert second.source_rows == (4,)

    assert second.mapping_rows == ()

    assert second.new_value == "0002"


# ==========================================================
# TEST 37 - DYNAMIC BUSINESS COLUMN CONFIGURATION
# ==========================================================

def test_dynamic_business_column_configuration():

    source = create_sheet_data(
        rows=[
            ["ITM-0001", "Old Steel"],
            ["ITM-0002", "Ready Mix Concrete"],
        ],
        headers=(
            "Legacy Item Code",
            "Legacy Description",
        ),
    )

    destination = create_sheet_data(
        rows=[
            ["Steel Reinforcement", None],
            ["Ready Mix Concrete", None],
        ],
        headers=(
            "Item Name",
            "Item Code",
        ),
    )

    mapping = create_sheet_data(
        rows=[
            ["Steel Reinforcement", "Old Steel"],
        ],
        headers=(
            "New Description",
            "Old Description",
        ),
    )

    config = MigrationConfig(
        source_compare_column="Legacy Description",
        source_retrieve_column="Legacy Item Code",
        destination_compare_column="Item Name",
        destination_target_column="Item Code",
        mapping_old_column="Old Description",
        mapping_new_column="New Description",
    )

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    assert list(
        result.updated_dataframe[
            "Item Code"
        ]
    ) == [
        "ITM-0001",
        "ITM-0002",
    ]

    assert result.row_results[
        0
    ].status == STATUS_MAPPING_MATCH

    assert result.row_results[
        1
    ].status == STATUS_EXACT_MATCH


# ==========================================================
# TEST 38 - ERPNext IMPORT TEMPLATE DATA INTEGRITY
# ==========================================================

def test_erpnext_import_template_data_integrity():

    source = create_sheet_data(
        rows=[
            ["Old ABC LLC", "0005522"],
            ["XYZ LLC", "0005523"],
            ["Sunrise LLC", "0005524"],
        ],
        headers=(
            "Legacy Name",
            "Legacy ID",
        ),
    )

    destination = create_sheet_data(
        rows=[
            [
                "CUST-0001",
                "ABC LLC",
                None,
                "Commercial",
                "UAE",
                "AED",
                12500.50,
            ],
            [
                "CUST-0002",
                "XYZ LLC",
                "EXISTING-ID",
                "Individual",
                "Dubai",
                "AED",
                0,
            ],
            [
                "CUST-0003",
                "Sunrise LLC",
                None,
                "Commercial",
                "Abu Dhabi",
                "AED",
                45000,
            ],
            [
                "CUST-0004",
                "Unknown Company",
                None,
                "Commercial",
                "UAE",
                "AED",
                1000,
            ],
        ],
        headers=(
            "ID",
            "Customer Name",
            "Customer ID",
            "Customer Group",
            "Territory",
            "Default Currency",
            "Credit Limit",
        ),
        filename="ERPNext_Customers.xlsx",
        sheet_name="Customer",
    )

    mapping = create_sheet_data(
        rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
        headers=(
            "Old Name",
            "New Name",
        ),
    )

    original_source = (
        source.dataframe.copy(deep=True)
    )

    original_destination = (
        destination.dataframe.copy(deep=True)
    )

    original_mapping = (
        mapping.dataframe.copy(deep=True)
    )

    result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    updated = result.updated_dataframe

    # Verify that the original destination
    # structure is preserved.

    assert updated.shape == (
        original_destination.shape
    )

    assert list(updated.columns) == list(
        original_destination.columns
    )

    assert updated.index.equals(
        original_destination.index
    )

    # Verify migrated values.

    assert updated.loc[
        2, "Customer ID"
    ] == "0005522"

    assert updated.loc[
        3, "Customer ID"
    ] == "EXISTING-ID"

    assert updated.loc[
        4, "Customer ID"
    ] == "0005524"

    assert updated.loc[
        5, "Customer ID"
    ] is None

    # Verify all unrelated ERPNext columns.

    unrelated_columns = [
        column
        for column in original_destination.columns
        if column != "Customer ID"
    ]

    pd.testing.assert_frame_equal(
        updated[unrelated_columns],
        original_destination[unrelated_columns],
    )

    # Verify that no extra reporting columns
    # were added to the destination.

    assert "Matching Status" not in updated.columns

    assert "Matching Method" not in updated.columns

    # Verify original input data is unchanged.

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

    # Only approved target cells may be exported.

    assert [
        (
            update.excel_row,
            update.excel_column,
        )
        for update in result.cell_updates
    ] == [
        (2, 3),
        (4, 3),
    ]

    assert result.destination_filename == (
        "ERPNext_Customers.xlsx"
    )

    assert result.destination_sheet_name == (
        "Customer"
    )


# ==========================================================
# TEST 39 - LEADING ZEROS AND NATIVE VALUE TYPES
# ==========================================================

def test_leading_zeros_and_native_value_types():

    result = execute_migration(
        source_rows=[
            ["Old Company A", "000001"],
            ["Old Company B", 5522],
            ["Old Company C", False],
            ["Old Company D", 0],
        ],
        destination_rows=[
            ["New Company A", None],
            ["New Company B", None],
            ["New Company C", None],
            ["New Company D", None],
        ],
        mapping_rows=[
            ["Old Company A", "New Company A"],
            ["Old Company B", "New Company B"],
            ["Old Company C", "New Company C"],
            ["Old Company D", "New Company D"],
        ],
    )

    frame = result.updated_dataframe

    assert frame.loc[
        2, "Customer ID"
    ] == "000001"

    assert type(
        frame.loc[2, "Customer ID"]
    ) is str

    assert frame.loc[
        3, "Customer ID"
    ] == 5522

    assert type(
        frame.loc[3, "Customer ID"]
    ) is int

    assert frame.loc[
        4, "Customer ID"
    ] is False

    assert frame.loc[
        5, "Customer ID"
    ] == 0

    assert type(
        frame.loc[5, "Customer ID"]
    ) is int

    assert result.summary[
        "mapping_matches"
    ] == 4


# ==========================================================
# TEST 40 - MAPPING KEY TYPE SAFETY
# ==========================================================

def test_mapping_key_type_safety():

    result = execute_migration(
        source_rows=[
            ["001", "TEXT-ID"],
            [1, "NUMBER-ID"],
        ],
        destination_rows=[
            ["0001", None],
            ["1", None],
            [1, None],
        ],
        mapping_rows=[
            ["001", "0001"],
            ["001", "1"],
        ],
    )

    # The two text mapping relationships conflict
    # because they share the same old key.

    assert result.row_results[
        0
    ].status == STATUS_AMBIGUOUS

    assert result.row_results[
        1
    ].status == STATUS_AMBIGUOUS

    # Numeric 1 must still receive its valid exact ID.

    assert result.row_results[
        2
    ].status == STATUS_EXACT_MATCH

    assert result.row_results[
        2
    ].retrieved_value == "NUMBER-ID"

    assert result.total_updates == 1


# ==========================================================
# CATEGORY 8 - VALIDATION AND STRUCTURED RESULTS
# ==========================================================


# ==========================================================
# TEST 41 - INVALID COLUMN CONFIGURATIONS
# ==========================================================

def test_invalid_column_configurations():

    source, destination, mapping = (
        create_migration_data(
            source_rows=[
                ["Old Company", "001"],
            ],
            destination_rows=[
                ["New Company", None],
            ],
            mapping_rows=[
                ["Old Company", "New Company"],
            ],
        )
    )

    config = create_config()

    # The valid configuration must pass.

    validate_migration_config(
        source,
        destination,
        mapping,
        config,
    )

    invalid_configurations = [

        replace(
            config,
            source_compare_column="Missing",
        ),

        replace(
            config,
            source_retrieve_column="Missing",
        ),

        replace(
            config,
            destination_compare_column="Missing",
        ),

        replace(
            config,
            destination_target_column="Missing",
        ),

        replace(
            config,
            mapping_old_column="Missing",
        ),

        replace(
            config,
            mapping_new_column="Missing",
        ),

        replace(
            config,
            destination_target_column=(
                "Customer Name"
            ),
        ),

        replace(
            config,
            mapping_new_column="Old Name",
        ),

        replace(
            config,
            overwrite_existing="yes",
        ),

        replace(
            config,
            normalization=None,
        ),

    ]

    for invalid_config in invalid_configurations:

        with pytest.raises(MappingEngineError):

            run_migration(
                source,
                destination,
                mapping,
                invalid_config,
            )


# ==========================================================
# TEST 42 - INVALID WORKSHEET STRUCTURE
# ==========================================================

def test_invalid_worksheet_structure():

    source, destination, mapping = (
        create_migration_data(
            source_rows=[
                ["Old Company", "001"],
            ],
            destination_rows=[
                ["New Company", None],
            ],
            mapping_rows=[
                ["Old Company", "New Company"],
            ],
        )
    )

    # Simulate duplicated physical row references.

    destination.dataframe = pd.concat(
        [
            destination.dataframe,
            destination.dataframe,
        ]
    )

    with pytest.raises(
        MappingEngineError,
        match="duplicate Excel row",
    ):

        run_migration(
            source,
            destination,
            mapping,
            create_config(),
        )


# ==========================================================
# TEST 43 - MAPPING INDEX SUMMARY
# ==========================================================

def test_mapping_index_summary():

    mapping = create_sheet_data(
        rows=[
            ["Old A", "New A"],
            ["Old A", "New A"],
            ["Old A", "New B"],
            ["Old B", "New B"],
            [None, "New C"],
            ["Old D", None],
        ],
        headers=("Old Name", "New Name"),
    )

    index = build_mapping_index(
        mapping,
        "Old Name",
        "New Name",
    )

    summary = get_mapping_index_summary(
        index
    )

    assert summary == {

        "total_mapping_rows": 6,

        "valid_mapping_rows": 4,

        "invalid_mapping_rows": 2,

        "unique_relationships": 3,

        "unique_old_keys": 2,

        "unique_new_keys": 2,

        "duplicate_relationship_rows": 1,

        "conflicting_new_keys": 1,

        "conflicting_old_keys": 1,

        "total_mapping_issues": 5,

    }

    assert index.invalid_mapping_rows == (
        6, 7
    )

    assert index.duplicate_relationship_rows == (
        3,
    )

    assert normalize_value(
        "New B"
    ) in index.conflicting_new_keys

    assert normalize_value(
        "Old A"
    ) in index.conflicting_old_keys


# ==========================================================
# TEST 44 - COMPLETE MIGRATION SUMMARY
# ==========================================================

def test_complete_migration_summary():

    result = execute_migration(
        source_rows=[
            ["Exact Company", "001"],
            ["Old Company", "002"],
            ["Existing Company", "003"],
            ["Conflict Company", "004"],
            ["Conflict Company", "005"],
            ["Missing Company", None],
            ["Invalid Company", "=1+2"],
        ],
        destination_rows=[
            ["Exact Company", None],
            ["New Company", None],
            ["Existing Company", "KEEP-001"],
            ["Unknown Company", None],
            ["Conflict Company", None],
            ["Missing Company", None],
            ["Invalid Company", None],
            ["Exact Company", "=1+2"],
            ["Exact Company", "#N/A"],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
    )

    summary = result.summary

    assert result.total_records == 9

    assert result.matched_records == 2

    assert result.total_updates == 2

    assert result.success_rate == 22.22

    assert summary["total_records"] == 9

    assert summary["exact_matches"] == 1

    assert summary["mapping_matches"] == 1

    assert summary["total_matched"] == 2

    assert summary["existing_preserved"] == 1

    assert summary["unmatched_records"] == 1

    assert summary["ambiguous_records"] == 1

    assert summary["missing_source_values"] == 1

    assert summary["invalid_source_values"] == 1

    assert summary["protected_formulas"] == 1

    assert summary["protected_errors"] == 1

    assert summary["total_protected"] == 2

    assert summary["updated_cells"] == 2

    assert summary["filled_blank_cells"] == 2

    assert summary["overwritten_cells"] == 0

    assert summary["unchanged_records"] == 7

    assert summary["requires_review"] == 6

    assert summary["duplicate_destination_keys"] == 1

    assert summary["duplicate_destination_rows"] == 3

    # Every row must have a recognized status.

    assert all(
        row.status in MIGRATION_STATUSES
        for row in result.row_results
    )

    # All mutually exclusive status groups
    # must reconcile to the total record count.

    status_total = sum(
        len(result.results_by_status(status))
        for status in MIGRATION_STATUSES
    )

    assert status_total == result.total_records

    assert (
        summary["updated_cells"]
        + summary["unchanged_records"]
        == summary["total_records"]
    )


# ==========================================================
# TEST 45 - RESULT PREVIEW AND STATUS FILTERING
# ==========================================================

def test_result_preview_and_status_filtering():

    result = execute_migration(
        source_rows=[
            ["ABC LLC", "001"],
            ["Old XYZ LLC", "002"],
        ],
        destination_rows=[
            ["ABC LLC", None],
            ["XYZ LLC", None],
            ["Unknown Company", None],
        ],
        mapping_rows=[
            ["Old XYZ LLC", "XYZ LLC"],
        ],
    )

    preview = result.preview(limit=2)

    assert len(preview) == 2

    assert len(result.preview(limit=0)) == 0

    assert len(result.preview()) == 3

    preview.loc[
        2, "Customer ID"
    ] = "MODIFIED"

    assert result.updated_dataframe.loc[
        2, "Customer ID"
    ] == "001"

    assert len(
        result.results_by_status(
            STATUS_EXACT_MATCH
        )
    ) == 1

    assert len(
        result.results_by_status(
            STATUS_MAPPING_MATCH
        )
    ) == 1

    assert len(
        result.results_by_status(
            STATUS_UNMATCHED
        )
    ) == 1

    assert result.results_by_status(
        STATUS_AMBIGUOUS
    ) == ()

    with pytest.raises(MappingEngineError):

        result.preview(limit=-1)


# ==========================================================
# TEST 46 - STRUCTURED CELL UPDATE AND IMMUTABILITY
# ==========================================================

def test_structured_cell_update_and_immutability():

    result = execute_migration(
        source_rows=[
            ["Old ABC LLC", "001"],
        ],
        destination_rows=[
            ["ABC LLC", None],
        ],
        mapping_rows=[
            ["Old ABC LLC", "ABC LLC"],
        ],
    )

    update = result.cell_updates[0]

    assert update.original_value is None

    assert update.new_value == "001"

    assert update.matching_method == METHOD_MAPPING

    assert update.sheet_name == "Customers"

    assert update.excel_column == 2

    assert update.excel_row == 2

    assert update.source_rows == (2,)

    assert update.mapping_rows == (2,)

    assert isinstance(
        result.cell_updates,
        tuple,
    )

    assert isinstance(
        result.row_results,
        tuple,
    )

    with pytest.raises(TypeError):

        result.summary["total_records"] = 999

    with pytest.raises(TypeError):

        result.source_index_summary[
            "total_source_rows"
        ] = 999


# ==========================================================
# TEST 47 - CUSTOM NORMALIZATION CONFIGURATION
# ==========================================================

def test_custom_normalization_configuration():

    source, destination, mapping = (
        create_migration_data(
            source_rows=[
                ["Old Company", "001"],
            ],
            destination_rows=[
                ["new company", None],
            ],
            mapping_rows=[
                ["Old Company", "New Company"],
            ],
        )
    )

    strict = NormalizationConfig(
        normalize_case=False,
        trim_whitespace=False,
        normalize_internal_spaces=False,
        normalize_unicode=False,
    )

    config = replace(
        create_config(),
        normalization=strict,
    )

    result = run_migration(
        source,
        destination,
        mapping,
        config,
    )

    assert result.row_results[
        0
    ].status == STATUS_UNMATCHED

    assert_no_updates(result)

    # Default normalization should match.

    normal_result = run_migration(
        source,
        destination,
        mapping,
        create_config(),
    )

    assert normal_result.row_results[
        0
    ].status == STATUS_MAPPING_MATCH


# ==========================================================
# CATEGORY 9 - PROGRESS AND SCALABILITY
# ==========================================================


# ==========================================================
# TEST 48 - PROGRESS CALLBACK
# ==========================================================

def test_progress_callback():

    notifications = []

    def on_progress(
        processed: int,
        total: int,
    ):

        notifications.append(
            (processed, total)
        )

    result = execute_migration(
        source_rows=[
            ["Company A", "001"],
            ["Company B", "002"],
            ["Company C", "003"],
        ],
        destination_rows=[
            ["Company A", None],
            ["Company B", None],
            ["Company C", None],
        ],
        mapping_rows=[
            ["Old Company", "New Company"],
        ],
        progress_callback=on_progress,
    )

    assert notifications == [
        (0, 3),
        (1, 3),
        (2, 3),
        (3, 3),
    ]

    assert result.total_records == 3

    assert result.total_updates == 3


# ==========================================================
# TEST 49 - INVALID PROGRESS CALLBACK
# ==========================================================

def test_invalid_progress_callback():

    source, destination, mapping = (
        create_migration_data(
            source_rows=[
                ["Old Company", "001"],
            ],
            destination_rows=[
                ["New Company", None],
            ],
            mapping_rows=[
                ["Old Company", "New Company"],
            ],
        )
    )

    with pytest.raises(
        MappingEngineError,
        match="callback must be callable",
    ):

        run_migration(
            source,
            destination,
            mapping,
            create_config(),
            progress_callback="not-a-function",
        )


# ==========================================================
# TEST 50 - LARGE MIGRATION DATASET
# ==========================================================

def test_large_migration_dataset():

    record_count = 5_000

    source_rows = []

    destination_rows = []

    mapping_rows = []

    for number in range(
        1,
        record_count + 1,
    ):

        legacy_name = (
            f"Legacy Company {number}"
        )

        legacy_id = (
            f"ID-{number:07d}"
        )

        source_rows.append(
            [
                legacy_name,
                legacy_id,
            ]
        )

        # Half of the records use direct names.
        # Half require mapping relationships.

        if number % 2 == 0:

            destination_name = legacy_name

        else:

            destination_name = (
                f"New Company {number}"
            )

            mapping_rows.append(
                [
                    legacy_name,
                    destination_name,
                ]
            )

        destination_rows.append(
            [
                destination_name,
                None,
            ]
        )

    notifications = []

    result = execute_migration(
        source_rows=source_rows,
        destination_rows=destination_rows,
        mapping_rows=mapping_rows,
        progress_callback=lambda processed, total: (
            notifications.append(
                (processed, total)
            )
        ),
    )

    assert result.total_records == record_count

    assert result.total_updates == record_count

    assert result.summary[
        "exact_matches"
    ] == 2_500

    assert result.summary[
        "mapping_matches"
    ] == 2_500

    assert result.summary[
        "unmatched_records"
    ] == 0

    assert result.summary[
        "ambiguous_records"
    ] == 0

    assert result.success_rate == 100.0

    # Verify every migrated identifier.

    expected_ids = [

        f"ID-{number:07d}"

        for number in range(
            1,
            record_count + 1,
        )

    ]

    assert list(
        result.updated_dataframe[
            "Customer ID"
        ]
    ) == expected_ids

    # Confirm progress starts at zero and
    # finishes at the full destination count.

    assert notifications[0] == (
        0,
        record_count,
    )

    assert notifications[-1] == (
        record_count,
        record_count,
    )

    assert len(notifications) <= 101

    assert all(

        previous[0] < current[0]

        for previous, current in zip(
            notifications,
            notifications[1:],
        )

    )

    # Ensure all approved cell coordinates
    # are unique and in the correct order.

    coordinates = [

        (
            update.excel_row,
            update.excel_column,
        )

        for update in result.cell_updates

    ]

    assert len(set(coordinates)) == (
        record_count
    )

    assert coordinates[0] == (2, 2)

    assert coordinates[-1] == (
        record_count + 1,
        2,
    )
