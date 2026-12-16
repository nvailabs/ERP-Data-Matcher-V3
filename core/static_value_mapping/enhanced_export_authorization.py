"""Enhanced export preflight. No workbook writing or download authorization."""
from __future__ import annotations

from dataclasses import dataclass, fields

from core.general_migration import exporter as legacy
from core.general_migration.models import SourceData, TemplateData, IntegrityReport
from core.general_migration.validator import strict_cells_equal
from core.static_value_mapping.models import EnhancedMappingData, EnhancedMappingConfig
from core.static_value_mapping.mapping_reader import read_enhanced_mapping_workbook
from core.static_value_mapping.enhanced_migration_engine import EnhancedMigrationResult
from core.static_value_mapping.enhanced_integrity_validator import require_verified_enhanced_migration

AUTHORIZATION_VERSION = "1.0.0"


@dataclass(frozen=True, slots=True)
class EnhancedExportPreflight:
    """Fresh input models and report; not permission to release a file."""
    source: SourceData
    template: TemplateData
    mapping: EnhancedMappingData
    report: IntegrityReport


def _same_mapping(old: EnhancedMappingData, fresh: EnhancedMappingData) -> bool:
    if old.reference != fresh.reference or len(old.mappings) != len(fresh.mappings):
        return False
    for a, b in zip(old.mappings, fresh.mappings, strict=True):
        for field in fields(a):
            if field.name != "static_cell" and getattr(a, field.name) != getattr(b, field.name):
                return False
        if a.static_cell is None or b.static_cell is None:
            if a.static_cell is not b.static_cell:
                return False
        elif not strict_cells_equal(a.static_cell, b.static_cell):
            return False
    return True


def preflight_enhanced_export(
    source_content: bytes, template_content: bytes, mapping_content: bytes,
    source: SourceData, template: TemplateData, mapping: EnhancedMappingData,
    config: EnhancedMappingConfig, result: EnhancedMigrationResult,
    options: legacy.GeneralExportOptions | None = None,
) -> EnhancedExportPreflight:
    """Reopen original bytes and independently verify the migration result.

    The future exporter must call this afresh for every export, then perform
    all workbook writing and round-trip checks. Never trust a cached preflight.
    """
    error = legacy.GeneralMigrationExportError
    if options is None:
        options = legacy.GeneralExportOptions()
    for obj, cls in ((source, SourceData), (template, TemplateData),
                     (mapping, EnhancedMappingData), (config, EnhancedMappingConfig),
                     (result, EnhancedMigrationResult), (options, legacy.GeneralExportOptions)):
        if not isinstance(obj, cls):
            raise error("Invalid enhanced export input.")
    if not source.columns or not template.columns:
        raise error("Source and template columns are required.")
    for content, reference in ((source_content, source.reference),
                               (template_content, template.reference),
                               (mapping_content, mapping.reference)):
        if type(content) is not bytes:
            raise error("Original workbook content must be immutable bytes.")
        legacy.verify_original_content(content, reference)
    legacy.validate_template_package(template_content, template.reference.filename)
    fresh_source = legacy.read_source_workbook(
        content=source_content, filename=source.reference.filename,
        sheet_name=source.reference.sheet_name, header_row=source.reference.header_row,
        data_start_row=source.reference.data_start_row,
        last_column=source.columns[-1].excel_column,
    )
    fresh_template = legacy.read_template_workbook(
        content=template_content, filename=template.reference.filename,
        sheet_name=template.reference.sheet_name, header_row=template.reference.header_row,
        data_start_row=template.reference.data_start_row,
        last_column=template.columns[-1].excel_column,
    )
    fresh_mapping = read_enhanced_mapping_workbook(
        content=mapping_content, filename=mapping.reference.filename,
        sheet_name=mapping.reference.sheet_name, config=config,
        header_row=mapping.reference.header_row,
        data_start_row=mapping.reference.data_start_row,
    )
    if (fresh_source.reference != source.reference or fresh_source.columns != source.columns
            or fresh_source.source_excel_rows != source.source_excel_rows):
        raise error("Original source configuration or record sequence changed.")
    if fresh_template != template:
        raise error("Template structure changed since processing.")
    if not _same_mapping(mapping, fresh_mapping):
        raise error("Enhanced mapping differs from original uploaded workbook.")
    for old, fresh in zip(source.records, fresh_source.records, strict=True):
        if len(old.cells) != len(fresh.cells) or not all(
            strict_cells_equal(a, b) for a, b in zip(old.cells, fresh.cells, strict=True)
        ):
            raise error("Source data differs from original uploaded workbook.")
    report = require_verified_enhanced_migration(
        fresh_source, fresh_template, fresh_mapping, config, result,
        warnings_acknowledged=options.warnings_acknowledged,
    )
    legacy.validate_output_record_boundary(result)
    with legacy.open_input_workbook(template_content, fresh_template.reference.filename) as workbook:
        legacy.validate_template_features(workbook, fresh_template.reference.sheet_name)
    return EnhancedExportPreflight(fresh_source, fresh_template, fresh_mapping, report)
