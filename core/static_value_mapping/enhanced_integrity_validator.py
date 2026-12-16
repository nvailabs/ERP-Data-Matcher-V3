"""Independent in-memory verification for enhanced migrations.

Reconstructs authorization from supplied input models, never invokes the
migration engine, and does not authorize workbook serialization. The future
exporter must reload and verify the original workbook bytes before writing.
"""
from __future__ import annotations

from core.general_migration.models import (
    CellData, SourceData, TemplateData, GeneralMigrationConfig,
    IntegrityReport, ValidationSeverity,
)
from core.general_migration.validator import (
    REQUIRED_INTEGRITY_CHECKS, ValidationCollector, FailureTracker,
    NumericPrecisionTracker, strict_values_equal, get_excel_cell_error,
    numeric_requires_lossless_text, verify_workbook_references,
    verify_template_structure, verify_template_data_protection,
    verify_output_size, verify_record_arrangement, rebuild_processing_findings,
)
from core.static_value_mapping.mapping_types import StaticValueMappingError
from core.static_value_mapping.models import EnhancedMappingData, EnhancedMappingConfig
from core.static_value_mapping.mapping_engine import build_enhanced_mapping_plan
from core.static_value_mapping.enhanced_migration_engine import EnhancedMigrationResult
from core.static_value_mapping.value_safety import inspect_static_value

VALIDATOR_VERSION = "1.0.0"
REQUIRED_ENHANCED_INTEGRITY_CHECKS = REQUIRED_INTEGRITY_CHECKS + ("STATIC_CELL_VALUES",)


class EnhancedIntegrityError(StaticValueMappingError):
    """Enhanced migration integrity could not be verified."""


def validate_enhanced_migration(
    source: SourceData, template: TemplateData, mapping: EnhancedMappingData,
    config: EnhancedMappingConfig, result: EnhancedMigrationResult,
) -> IntegrityReport:
    """Return a fresh report; failed checks never authorize export."""
    for obj, cls in ((source, SourceData), (template, TemplateData),
                     (mapping, EnhancedMappingData), (config, EnhancedMappingConfig),
                     (result, EnhancedMigrationResult)):
        if not isinstance(obj, cls):
            raise EnhancedIntegrityError("Invalid enhanced verification inputs.")

    collector = ValidationCollector()
    verify_workbook_references(source, template, mapping, result, collector)
    fresh = build_enhanced_mapping_plan(source, template, mapping, config)
    collector.add_check(
        "MAPPING_AUTHORIZATION", "Fresh mapping plan authorizes all assignments.",
        int(not fresh.can_process) + int(result.mapping_plan != fresh),
    )
    verify_template_structure(template, result, collector)
    standard_config = GeneralMigrationConfig(
        mapping_source_column=config.mapping_source_column,
        mapping_destination_column=config.mapping_destination_column,
        case_sensitive_headers=config.case_sensitive_headers,
        trim_header_whitespace=config.trim_header_whitespace,
        overwrite_existing_template_data=False,
        block_missing_source_columns=config.block_missing_source_columns,
    )
    verify_template_data_protection(template, standard_config, collector)
    verify_output_size(source, template, result, collector)
    verify_record_arrangement(source, template, result, collector)

    codes = REQUIRED_INTEGRITY_CHECKS[9:] + ("STATIC_CELL_VALUES",)
    trackers = {code: FailureTracker(code) for code in codes}
    precision = NumericPrecisionTracker()
    source_positions = {col.excel_column: i for i, col in enumerate(source.columns)}
    destination_positions = {col.destination_column.excel_column: i
                             for i, col in enumerate(result.mapping_plan.columns)}
    blank = CellData(value=None)
    assignments = []
    for assignment in fresh.columns:
        position = None
        if assignment.is_mapped:
            position = source_positions.get(assignment.source_column.excel_column)
            if position is None or source.columns[position] != assignment.source_column:
                raise EnhancedIntegrityError("Fresh plan contains an invalid source reference.")
        assignments.append((assignment, position, destination_positions.get(
            assignment.destination_column.excel_column)))

    # Fail closed on structural errors and oversized results, before cell traversal.
    if any(not check.passed for check in collector.checks):
        for tracker in trackers.values():
            tracker.record("Cell verification blocked by an earlier integrity failure.")
    else:
        for original, migrated in zip(source.records, result.records, strict=True):
            blank_row = all(cell.is_blank for cell in original.cells)
            for assignment, source_position, dest_position in assignments:
                coords = dict(source_excel_row=original.excel_row,
                              destination_excel_row=migrated.destination_excel_row,
                              destination_excel_column=assignment.destination_column.excel_column)
                if source_position is not None:
                    coords["source_excel_column"] = assignment.source_column.excel_column
                if dest_position is None or dest_position >= len(migrated.cells):
                    for tracker in trackers.values():
                        tracker.record("Expected destination cell is missing.", **coords)
                    continue
                actual = migrated.cells[dest_position]
                if assignment.is_mapped:
                    expected = original.cells[source_position]
                    value_code = "MAPPED_CELL_VALUES"
                elif assignment.is_static:
                    expected = blank if blank_row else assignment.static_cell
                    value_code = "STATIC_CELL_VALUES"
                else:
                    expected = blank
                    value_code = "UNMAPPED_CELL_VALUES"
                if not strict_values_equal(expected.value, actual.value):
                    trackers[value_code].record("Value differs from authorized input.", **coords)
                if expected.is_blank != actual.is_blank:
                    trackers["BLANK_CELL_POSITIONS"].record("Blank position changed.", **coords)
                if type(expected.value) is not type(actual.value) or expected.kind != actual.kind:
                    trackers["CELL_DATA_TYPES"].record("Cell type or kind changed.", **coords)
                if expected.number_format != actual.number_format:
                    trackers["CELL_NUMBER_FORMATS"].record("Cell number format changed.", **coords)
                error = get_excel_cell_error(actual) or get_excel_cell_error(expected)
                if assignment.is_static and not inspect_static_value(actual).is_valid:
                    error = "Static cell violates safety policy."
                if error is not None:
                    trackers["EXCEL_VALUE_SAFETY"].record(error, **coords)
                elif numeric_requires_lossless_text(actual.value):
                    precision.record(assignment.destination_column.excel_column)

    descriptions = {
        "MAPPED_CELL_VALUES": "Mapped values match original source cells.",
        "STATIC_CELL_VALUES": "Static values match fresh authorized constants and blank-row policy.",
        "UNMAPPED_CELL_VALUES": "Unmapped columns remain blank.",
        "BLANK_CELL_POSITIONS": "Expected blank positions are preserved.",
        "CELL_DATA_TYPES": "Original cell value types and kinds are preserved.",
        "CELL_NUMBER_FORMATS": "Expected number formats are preserved.",
        "EXCEL_VALUE_SAFETY": "Expected and actual cells satisfy Excel safety requirements.",
    }
    for code, tracker in trackers.items():
        tracker.publish(collector, descriptions[code])
    precision.publish(collector)
    collector.findings.extend(rebuild_processing_findings(source, result))
    # Retain original errors; never accept a result carrying blocking findings.
    collector.findings.extend(f for f in result.findings if f.severity is ValidationSeverity.ERROR)
    collector.findings.extend(f for f in fresh.findings if f.severity is not ValidationSeverity.INFO)
    report = collector.build_report()
    if tuple(check.code for check in report.checks) != REQUIRED_ENHANCED_INTEGRITY_CHECKS:
        raise EnhancedIntegrityError("Required integrity checks were not completed.")
    return report


def require_verified_enhanced_migration(
    source: SourceData, template: TemplateData, mapping: EnhancedMappingData,
    config: EnhancedMappingConfig, result: EnhancedMigrationResult,
    warnings_acknowledged: bool = False,
) -> IntegrityReport:
    """Revalidate and require explicit warning acknowledgement.

    Returns an in-memory verification report only, not an export permission.
    """
    if type(warnings_acknowledged) is not bool:
        raise EnhancedIntegrityError("Warning acknowledgement must be boolean.")
    report = validate_enhanced_migration(source, template, mapping, config, result)
    if not report.integrity_verified:
        raise EnhancedIntegrityError("Critical integrity verification failed.")
    if not warnings_acknowledged and any(
        f.severity is ValidationSeverity.WARNING for f in report.findings
    ):
        raise EnhancedIntegrityError("Review and acknowledge verification warnings.")
    return report
