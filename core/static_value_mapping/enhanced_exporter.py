"""Verified enhanced XLSX export; shares V1.0.4 workbook protections.

No synthetic source columns, no legacy authorization bypass, no file output
before fresh preflight and all workbook round-trip checks succeed.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from core.general_migration import exporter as legacy
from core.general_migration.models import SourceData, TemplateData, IntegrityReport
from core.static_value_mapping.models import EnhancedMappingData, EnhancedMappingConfig
from core.static_value_mapping.enhanced_migration_engine import EnhancedMigrationResult
from core.static_value_mapping.enhanced_export_authorization import preflight_enhanced_export

EXPORTER_VERSION = "1.0.0"
EXPORT_CHECKS = (
    "ORIGINAL_INPUT_FINGERPRINTS", "ORIGINAL_INPUT_RELOAD",
    "FRESH_INTEGRITY_VALIDATION", "WARNING_AUTHORIZATION",
    "TEMPLATE_FEATURE_SAFETY", "AUTHORIZED_WRITE_COUNT",
    "PROTECTED_WORKBOOK_CONTENT", "TEMPLATE_HEADER_PRESERVATION",
    "MAPPED_CELL_STYLE_PRESERVATION", "SERIALIZED_CELL_VERIFICATION",
    "OUTPUT_RECORD_BOUNDARY", "ORIGINAL_INPUTS_UNCHANGED",
)


@dataclass(frozen=True, slots=True)
class EnhancedExportResult:
    import_file: legacy.GeneralExportedFile
    verified_result: EnhancedMigrationResult
    integrity_report: IntegrityReport
    written_cells: int
    verified_cells: int
    verification_checks: tuple[str, ...]
    integrity_verified: bool

    def summary(self) -> dict[str, object]:
        return {
            "exporter_version": EXPORTER_VERSION,
            "filename": self.import_file.filename,
            "file_size_bytes": self.import_file.size_bytes,
            "checksum": self.import_file.checksum,
            "total_records": self.verified_result.total_records,
            "total_columns": self.verified_result.total_columns,
            "mapped_columns": self.verified_result.mapped_columns,
            "static_columns": self.verified_result.static_columns,
            "unmapped_columns": self.verified_result.unmapped_columns,
            "written_cells": self.written_cells,
            "verified_cells": self.verified_cells,
            "verification_checks": len(self.verification_checks),
            "integrity_verified": self.integrity_verified,
        }


def _authorized_coordinates(result):
    coordinates = set()
    count = 0
    for record in result.records:
        for cell, assignment in zip(record.cells, result.mapping_plan.columns, strict=True):
            if cell.is_blank:
                continue
            if not assignment.is_authorized:
                raise legacy.GeneralMigrationExportError("Unauthorized populated cell.")
            coordinate = (record.destination_excel_row, assignment.destination_column.excel_column)
            if coordinate in coordinates:
                raise legacy.GeneralMigrationExportError("Duplicate authorized coordinate.")
            coordinates.add(coordinate)
            count += 1
    if count != result.summary()["populated_cells"]:
        raise legacy.GeneralMigrationExportError("Authorized write count mismatch.")
    return coordinates


def _populate(worksheet, result, coordinates):
    written = 0
    for record in result.records:
        for cell, assignment in zip(record.cells, result.mapping_plan.columns, strict=True):
            if cell.is_blank:
                continue
            coordinate = (record.destination_excel_row, assignment.destination_column.excel_column)
            if not assignment.is_authorized or coordinate not in coordinates:
                raise legacy.GeneralMigrationExportError("Unauthorized write.")
            legacy.write_migrated_cell(worksheet.cell(*coordinate), cell)
            written += 1
    if written != len(coordinates):
        raise legacy.GeneralMigrationExportError("Unexpected number of written cells.")
    return written


def _verify_cells(worksheet, result):
    count = 0
    for record in result.records:
        for expected, assignment in zip(record.cells, result.mapping_plan.columns, strict=True):
            row = record.destination_excel_row
            column = assignment.destination_column.excel_column
            legacy.verify_serialized_cell(worksheet.cell(row, column), expected, row, column)
            count += 1
    if count != result.total_records * result.total_columns:
        raise legacy.GeneralMigrationExportError("Not all output cells were verified.")
    return count


def export_enhanced_migration(
    source_content: bytes, template_content: bytes, mapping_content: bytes,
    source: SourceData, template: TemplateData, mapping: EnhancedMappingData,
    config: EnhancedMappingConfig, result: EnhancedMigrationResult,
    options: legacy.GeneralExportOptions | None = None,
) -> EnhancedExportResult:
    """Generate and release XLSX bytes only after fresh end-to-end verification."""
    if options is None:
        options = legacy.GeneralExportOptions()
    if not isinstance(options, legacy.GeneralExportOptions):
        raise legacy.GeneralMigrationExportError("Invalid export options.")
    fresh = preflight_enhanced_export(source_content, template_content, mapping_content,
                                      source, template, mapping, config, result, options)
    if not fresh.report.integrity_verified:
        raise legacy.GeneralMigrationExportError("Fresh verification failed.")
    filename = legacy.validate_output_filename(
        options.output_filename if options.output_filename is not None
        else legacy.build_import_filename(fresh.template.reference.filename))
    if filename.casefold() in {Path(ref.filename).name.casefold() for ref in
                              (fresh.source.reference, fresh.template.reference, fresh.mapping.reference)}:
        raise legacy.GeneralMigrationExportError("Output filename must differ from original inputs.")
    target = fresh.template.reference.sheet_name
    coordinates = _authorized_coordinates(result)
    with legacy.open_input_workbook(template_content, fresh.template.reference.filename) as workbook:
        legacy.validate_template_features(workbook, target)
        worksheet = workbook[target]
        protected = legacy.snapshot_workbook(workbook, target, coordinates)
        styles = {}
        for row, column in coordinates:
            cell = worksheet.cell(row, column)
            if cell.value is not None:
                raise legacy.GeneralMigrationExportError("Authorized destination is not empty.")
            styles[(row, column)] = legacy.mapped_style_signature(cell)
        workbook.iso_dates = True
        written = _populate(worksheet, result, coordinates)
        legacy.verify_protected_content(protected, legacy.snapshot_workbook(workbook, target, coordinates))
        legacy.verify_mapped_cell_styles(worksheet, styles)
        legacy.verify_template_headers(worksheet, fresh.template)
        _verify_cells(worksheet, result)
        content = legacy.save_workbook_bytes(workbook)
        content = legacy.preserve_original_workbook_xml(template_content, content)
    with legacy.open_input_workbook(content, filename) as reopened:
        legacy.validate_template_features(reopened, target)
        if target not in reopened.sheetnames:
            raise legacy.GeneralMigrationExportError("Destination worksheet is missing.")
        worksheet = reopened[target]
        legacy.verify_protected_content(protected, legacy.snapshot_workbook(reopened, target, coordinates))
        legacy.verify_template_headers(worksheet, fresh.template)
        legacy.verify_mapped_cell_styles(worksheet, styles)
        verified = _verify_cells(worksheet, result)
        legacy.verify_output_record_boundary(worksheet, result)
    for content_in, reference in ((source_content, source.reference),
                                  (template_content, template.reference),
                                  (mapping_content, mapping.reference)):
        legacy.verify_original_content(content_in, reference)
    return EnhancedExportResult(legacy.GeneralExportedFile(filename, content), result,
                                fresh.report, written, verified, EXPORT_CHECKS, True)
