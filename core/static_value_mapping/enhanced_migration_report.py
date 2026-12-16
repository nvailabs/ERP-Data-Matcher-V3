"""Enhanced audit reporting using legacy verified report serialization.
No raw migrated business values or static constants are included in tables.
Requires original inputs and a verified export; never authorizes import export.
"""
from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
from core.general_migration import migration_report as legacy
from core.general_migration import exporter as excel
from core.general_migration.validator import numeric_requires_lossless_text, get_lossless_numeric_text, get_excel_numeric_precision_warning
from core.static_value_mapping.enhanced_exporter import EnhancedExportResult, EXPORT_CHECKS
from core.static_value_mapping.enhanced_export_authorization import preflight_enhanced_export
from core.static_value_mapping.enhanced_integrity_validator import REQUIRED_ENHANCED_INTEGRITY_CHECKS

REPORT_VERSION = '1.0.0'
ReportError = legacy.MigrationReportError
Table = legacy.ReportTable

@dataclass(frozen=True, slots=True)
class EnhancedReportExportResult:
    report_file: excel.GeneralExportedFile
    report: legacy.GeneralMigrationReport
    verified_cells: int
    integrity_verified: bool

    def summary(self):
        return {'report_version': REPORT_VERSION, 'filename': self.report_file.filename,
                'size_bytes': self.report_file.size_bytes, 'report_checksum': self.report_file.checksum,
                'import_checksum': self.report.import_checksum, 'worksheet_count': len(self.report.tables),
                'verified_cells': self.verified_cells, 'integrity_verified': self.integrity_verified}


def generate_enhanced_migration_report(export_result, source_content, template_content,
                                       mapping_content, source, template, mapping, config,
                                       options=None):
    """Revalidate original inputs and actual import cells before building tables.

    Export-stage checks are recorded from the exporter; report generation does
    not independently replay every workbook-preservation stage.
    """
    if not isinstance(export_result, EnhancedExportResult) or export_result.integrity_verified is not True:
        raise ReportError('Verified enhanced export required.')
    if export_result.verification_checks != EXPORT_CHECKS:
        raise ReportError('Required export checks missing.')
    if not isinstance(export_result.import_file, excel.GeneralExportedFile):
        raise ReportError('Invalid import file.')
    result = export_result.verified_result
    fresh = preflight_enhanced_export(source_content, template_content, mapping_content,
                                      source, template, mapping, config, result, options)
    report = fresh.report
    if (not report.integrity_verified or report != export_result.integrity_report or
            tuple(c.code for c in report.checks) != REQUIRED_ENHANCED_INTEGRITY_CHECKS):
        raise ReportError('Fresh integrity report does not match verified export.')
    stats = result.summary()
    if (type(export_result.written_cells) is not int or type(export_result.verified_cells) is not int
            or export_result.written_cells != stats['populated_cells']
            or export_result.verified_cells != result.total_records * result.total_columns):
        raise ReportError('Export counts do not match migration result.')
    columns = result.mapping_plan.columns
    mapping_rows = {m.mapping_excel_row: m for m in fresh.mapping.mappings}
    counts = [0] * len(columns)
    numeric_rows = []
    alignment = []
    with excel.open_input_workbook(export_result.import_file.content, export_result.import_file.filename) as wb:
        ws = wb[result.template_reference.sheet_name]
        excel.verify_template_headers(ws, fresh.template)
        excel.verify_output_record_boundary(ws, result)
        for index, record in enumerate(result.records, 1):
            mapped = static = 0
            for j, (cell, col) in enumerate(zip(record.cells, columns, strict=True)):
                row, pos = record.destination_excel_row, col.destination_column.excel_column
                actual = ws.cell(row, pos)
                excel.verify_serialized_cell(actual, cell, row, pos)
                if not cell.is_blank:
                    counts[j] += 1
                    mapped += int(col.is_mapped)
                    static += int(col.is_static)
                if not cell.is_blank and numeric_requires_lossless_text(cell.value):
                    if not col.is_authorized or type(actual.value) is not str or actual.data_type != 's' or actual.number_format != '@' or actual.value != get_lossless_numeric_text(cell.value):
                        raise ReportError('Numeric representation verification failed.')
                    src = col.source_column
                    if (len(numeric_rows) + 2) * 12 > legacy.MAX_REPORT_CELLS:
                        raise ReportError('Numeric representation report exceeds cell limit.')
                    numeric_rows.append((record.source_excel_row, src.excel_column if src else None,
                        src.name if src else None, row, pos, col.destination_column.name,
                        'Static' if col.is_static else 'Map', ', '.join(map(str,col.mapping_excel_rows)),
                        legacy.get_numeric_type_name(cell.value), 'Text',
                        get_excel_numeric_precision_warning(cell.value) or 'Lossless numeric representation', 'Verified'))
            alignment.append((index, record.source_excel_row, record.destination_excel_row, mapped, static,
                              result.total_columns-mapped-static, 'Verified'))
    if sum(counts) != export_result.written_cells:
        raise ReportError('Report populated cell count mismatch.')
    map_rows = []
    static_rows = []
    for col, count in zip(columns, counts, strict=True):
        src = col.source_column
        origin = ', '.join(map(str,col.mapping_excel_rows)) or None
        requested = '\n'.join(dict.fromkeys(mapping_rows[r].source_column_name for r in col.mapping_excel_rows)) or None
        kind = 'Static' if col.is_static else 'Map' if col.is_mapped else 'Unresolved'
        map_rows.append((col.destination_column.excel_column, col.destination_column.name, kind,
                         src.excel_column if src else None, src.name if src else None, requested,
                         'Static' if col.is_static else col.status.value, origin, count, col.details or None))
        if col.is_static:
            static_rows.append((col.destination_column.excel_column, col.destination_column.name, origin,
                                'Blank' if col.static_cell.is_blank else type(col.static_cell.value).__name__,
                                col.static_cell.number_format, count, result.total_records-count))
    issues = tuple((stage, f.severity.value, f.code, f.message, f.source_excel_row, f.source_excel_column,
                    f.destination_excel_row, f.destination_excel_column, f.recommendation or None)
                   for stage, findings in (('Column Mapping',result.mapping_plan.findings),
                        ('Migration Processing',result.findings),('Integrity Verification',report.findings)) for f in findings)
    summary = [('Mapping Mode','Enhanced'),('Report Version',REPORT_VERSION),('Import Filename',export_result.import_file.filename),
               ('Import SHA-256',export_result.import_file.checksum),('Integrity Verified',True),
               ('Source Workbook',source.reference.filename),('Template Workbook',template.reference.filename),
               ('Mapping Workbook',mapping.reference.filename)]
    summary.extend((key.replace('_',' ').title(),value) for key,value in stats.items() if key != 'can_export')
    summary.extend([('Written Cells',export_result.written_cells),('Verified Cells',export_result.verified_cells),
                    ('Integrity Checks',len(report.checks)),('Export Checks',len(EXPORT_CHECKS)),
                    ('Numeric Values Exported As Text',len(numeric_rows))])
    tables = (
        Table('Summary',('Metric','Value'),tuple(summary)),
        Table('Column Mapping',('Template Position','ERPNext Column','Assignment Type','Source Position','Resolved Source Column','Requested Source Column','Status','Mapping Excel Rows','Populated Cells','Details'),tuple(map_rows)),
        legacy.build_unmapped_table(result), legacy.build_missing_source_table(result,fresh.mapping),
        Table('Validation Issues',('Stage','Severity','Code','Message','Source Excel Row','Source Excel Column','Destination Excel Row','Destination Excel Column','Recommendation'),issues),
        Table('Integrity Verification',('No.','Check Code','Description','Critical','Status','Details'),tuple((i,c.code,c.description,c.critical,'Passed' if c.passed else 'Failed',c.details or None) for i,c in enumerate(report.checks,1))),
        legacy.build_export_verification_table(export_result),
        Table('Row Alignment',('Record No.','Source Excel Row','Destination Excel Row','Populated Map Cells','Populated Static Cells','Blank Cells','Integrity Status'),tuple(alignment)),
        Table('Static Assignments',('Template Position','ERPNext Column','Mapping Excel Rows','Constant Type','Number Format','Populated Cells','Blank Cells'),tuple(static_rows)),
        Table('Numeric Representation',('Source Excel Row','Source Excel Column','Source Column Name','Destination Excel Row','Destination Excel Column','ERPNext Column Name','Assignment Type','Mapping Excel Rows','Original Data Type','Exported Data Type','Reason','Verification Status'),tuple(numeric_rows)),
    )
    if sum(r[5] for r in static_rows) != stats['populated_static_cells'] or len(static_rows) != result.static_columns:
        raise ReportError('Static assignment report count mismatch.')
    legacy.validate_report_table_limits(tables)
    return legacy.GeneralMigrationReport(tables, export_result.import_file.checksum, REPORT_VERSION)


def export_enhanced_migration_report(export_result, source_content, template_content,
                                     mapping_content, source, template, mapping, config,
                                     options=None, filename=None):
    report = generate_enhanced_migration_report(export_result, source_content, template_content,
                                               mapping_content, source, template, mapping, config, options)
    filename = excel.validate_output_filename(filename if filename is not None else legacy.build_report_filename(export_result.import_file.filename))
    protected = {Path(ref.filename).name.casefold() for ref in (source.reference,template.reference,mapping.reference)}
    protected.add(export_result.import_file.filename.casefold())
    if filename.casefold() in protected:
        raise ReportError('Report filename conflicts with an original workbook or import file.')
    tables = legacy.prepare_report_export_tables(report)
    content = legacy.save_report_workbook(tables)
    verified = legacy.verify_exported_report(content, tables, report)
    if export_result.import_file.checksum != report.import_checksum:
        raise ReportError('Import file changed during report generation.')
    return EnhancedReportExportResult(excel.GeneralExportedFile(filename,content),
        legacy.GeneralMigrationReport(tables,report.import_checksum,REPORT_VERSION),verified,True)
