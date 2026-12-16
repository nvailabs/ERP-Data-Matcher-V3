"""Permanent enhanced report regression tests; synthetic workbooks only."""
import pytest
from hashlib import sha256
from dataclasses import replace
from io import BytesIO
from openpyxl import Workbook
from core.general_migration.models import CellData, GeneralMigrationError
from core.general_migration.exporter import GeneralExportOptions
from core.general_migration.excel_reader import read_source_workbook, read_template_workbook
from core.static_value_mapping.models import EnhancedMappingConfig
from core.static_value_mapping.mapping_reader import read_enhanced_mapping_workbook
from core.static_value_mapping.mapping_types import StaticValueMappingError
from core.static_value_mapping.enhanced_migration_engine import execute_enhanced_migration
from core.static_value_mapping.enhanced_exporter import export_enhanced_migration
from core.general_migration import exporter as legacy
from openpyxl import load_workbook
from zipfile import ZipFile
from unittest.mock import patch
from core.general_migration.models import GeneralMigrationConfig
from core.general_migration.excel_reader import read_mapping_workbook
from core.general_migration.migration_engine import execute_general_migration


def workbook(rows):
    wb = Workbook()
    try:
        wb.active.title = 'Data'
        for row in rows:
            wb.active.append(row)
        with BytesIO() as stream:
            wb.save(stream)
            return stream.getvalue()
    finally:
        wb.close()


def setup(rows=None, mapping_rows=None):
    sb = workbook(rows or [['id'], ['000123'], ['000124']])
    tb = workbook([['ID', 'Zero', 'Flag', 'Remarks']])
    mb = workbook(mapping_rows or [['Old', 'New', 'Type'], ['id', 'ID', 'Map'], [0, 'Zero', 'Static'], [False, 'Flag', 'Static']])
    cfg = EnhancedMappingConfig(1, 2, 3)
    s = read_source_workbook(sb, 'source.xlsx', 'Data')
    t = read_template_workbook(tb, 'template.xlsx', 'Data')
    m = read_enhanced_mapping_workbook(mb, 'mapping.xlsx', 'Data', cfg)
    r = execute_enhanced_migration(s, t, m, cfg)
    return dict(source_content=sb, template_content=tb, mapping_content=mb,
                source=s, template=t, mapping=m, config=cfg, result=r)


from core.static_value_mapping.enhanced_migration_report import export_enhanced_migration_report, generate_enhanced_migration_report
from core.general_migration import migration_report as report_helpers


def prepare(**kwargs):
    a = setup(**kwargs)
    options = GeneralExportOptions(warnings_acknowledged=True)
    out = export_enhanced_migration(**a, options=options)
    a.pop('result')
    return dict(a, export_result=out, options=options)


def reject(args):
    try:
        export_enhanced_migration_report(**args)
    except (GeneralMigrationError, StaticValueMappingError):
        return
    raise AssertionError('Unsafe report accepted')


def test_report_mixed():
    a = prepare()
    out = export_enhanced_migration_report(**a)
    assert out.integrity_verified and len(out.report.tables) == 10
    assert out.report.import_checksum == a['export_result'].import_file.checksum
    stats = dict(out.report.get_table('Summary').rows)
    assert stats['Populated Mapped Cells'] == 2 and stats['Populated Static Cells'] == 4
    assert stats['Written Cells'] == 6 and stats['Verified Cells'] == 8
    assert len(out.report.get_table('Integrity Verification').rows) == 16
    assert len(out.report.get_table('Export Verification').rows) == 12
    assert out.report.get_table('Static Assignments').rows[0][3:7] == ('int','General',2,0)
    assert out.verified_cells == sum((t.row_count+1)*t.column_count for t in out.report.tables)
    with BytesIO(out.report_file.content) as stream:
        wb = load_workbook(stream)
        try:
            assert tuple(wb.sheetnames) == out.report.sheet_names
            assert all(ws.freeze_panes == 'A2' for ws in wb)
            assert wb['Summary']['A2'].data_type == 's'
        finally:
            wb.close()


def test_report_blank_row():
    a = prepare(rows=[['id'],['000123'],[None],['000124']])
    report = generate_enhanced_migration_report(**a)
    assert report.get_table('Row Alignment').rows[1][3:6] == (0,0,4)
    assert dict(report.get_table('Summary').rows)['Populated Static Cells'] == 4


def test_report_map_only():
    a = prepare(mapping_rows=[['Old','New','Type'],['id','ID','Map']])
    report = generate_enhanced_migration_report(**a)
    assert not report.get_table('Static Assignments').rows
    assert dict(report.get_table('Summary').rows)['Populated Static Cells'] == 0


def test_report_static_only():
    a = prepare(mapping_rows=[['Old','New','Type'],[0,'Zero','Static'],[None,'Flag','Static']])
    report = generate_enhanced_migration_report(**a)
    assert dict(report.get_table('Summary').rows)['Populated Mapped Cells'] == 0
    assert report.get_table('Static Assignments').rows[1][3:7] == ('Blank','General',0,2)


def test_report_altered_count():
    a = prepare()
    reject(dict(a, export_result=replace(a['export_result'],written_cells=999)))


def test_report_missing_checks():
    a = prepare()
    reject(dict(a, export_result=replace(a['export_result'],verification_checks=())))


def test_report_failed_status():
    a = prepare()
    reject(dict(a, export_result=replace(a['export_result'],integrity_verified=False)))


def test_report_changed_input():
    a = prepare()
    reject(dict(a, mapping_content=workbook([['Changed']])))


def test_report_altered_import():
    a = prepare()
    out = a['export_result']
    wb = load_workbook(BytesIO(out.import_file.content))
    try:
        wb['Data']['B2'] = 99
        with BytesIO() as stream:
            wb.save(stream)
            content = stream.getvalue()
    finally:
        wb.close()
    reject(dict(a, export_result=replace(out,import_file=legacy.GeneralExportedFile(out.import_file.filename,content))))


def test_report_filename_collision():
    a = prepare()
    reject(dict(a, filename=a['export_result'].import_file.filename))


def test_report_serialization_failure():
    a = prepare()
    with patch.object(report_helpers,'save_report_workbook',return_value=b'corrupt'):
        reject(a)


def test_report_missing_source():
    a = prepare(mapping_rows=[['Old','New','Type'],['id','ID','Map'],['missing','Remarks','Map'],[0,'Zero','Static']])
    report = generate_enhanced_migration_report(**a)
    assert len(report.get_table('Missing Source Columns').rows) == 1
    assert dict(report.get_table('Summary').rows)['Populated Static Cells'] == 2




@pytest.mark.parametrize('assignment', ['Map', 'Static'])
def test_numeric_representation_origin_and_privacy(assignment):
    # Exactly representable in binary64, but exceeds Excel's 15-digit policy.
    value = 1234567890123456
    if assignment == 'Map':
        a = prepare(rows=[['id'], [value], [value]],
                    mapping_rows=[['Old','New','Type'], ['id','ID','Map']])
    else:
        a = prepare(mapping_rows=[['Old','New','Type'], [value,'Zero','Static']])
    out = export_enhanced_migration_report(**a)
    table = out.report.get_table('Numeric Representation')
    assert len(table.rows) == 2
    assert dict(out.report.get_table('Summary').rows)['Numeric Values Exported As Text'] == 2
    for row in table.rows:
        assert row[6] == assignment
        assert row[7] == '2'
        assert row[8:10] == ('Integer', 'Text')
        assert row[-1] == 'Verified'
        if assignment == 'Static':
            assert row[1:3] == (None, None)
        else:
            assert row[1:3] == (1, 'id')
    for table in out.report.tables:
        assert all(str(value) not in str(cell) for row in table.rows for cell in row)
    wb = load_workbook(BytesIO(a['export_result'].import_file.content))
    try:
        for r in (2, 3):
            cell = wb['Data'].cell(r, 1 if assignment == 'Map' else 2)
            assert cell.value == str(value)
            assert cell.data_type == 's' and cell.number_format == '@'
    finally:
        wb.close()


def test_report_does_not_reproduce_raw_business_values():
    secret_source = 'SYNTHETIC-PRIVATE-SOURCE-7238'
    secret_static = 'SYNTHETIC-PRIVATE-STATIC-9357'
    a = prepare(rows=[['id'], [secret_source]],
                mapping_rows=[['Old','New','Type'], ['id','ID','Map'],
                              [secret_static,'Zero','Static']])
    out = export_enhanced_migration_report(**a)
    wb = load_workbook(BytesIO(out.report_file.content))
    try:
        for ws in wb:
            for row in ws.iter_rows(values_only=True):
                for value in row:
                    assert secret_source not in str(value)
                    assert secret_static not in str(value)
    finally:
        wb.close()


@pytest.mark.parametrize('filename', ['SOURCE.xlsx','template.xlsx','mapping.xlsx'])
def test_report_original_filename_collision(filename):
    reject(dict(prepare(), filename=filename))


def test_report_cell_limit(monkeypatch):
    a = prepare()
    monkeypatch.setattr(report_helpers, 'MAX_REPORT_CELLS', 1)
    reject(a)


def test_report_overflow_round_trip(monkeypatch):
    # Exercise the real enhanced export/report serializer with controlled
    # oversized reporting metadata, not an oversized Excel input cell.
    from core.static_value_mapping import enhanced_migration_report as enhanced
    a = prepare()
    original = generate_enhanced_migration_report(**a)
    long_text = 'Synthetic audit metadata ' + ('A' * 32760) + ('\U0001f642' * 10)
    summary = original.get_table('Summary')
    extended = replace(summary, rows=summary.rows + (('Synthetic overflow probe', long_text),))
    report = replace(original, tables=tuple(extended if t.sheet_name == 'Summary' else t for t in original.tables))
    monkeypatch.setattr(enhanced, 'generate_enhanced_migration_report', lambda *args, **kwargs: report)
    out = enhanced.export_enhanced_migration_report(**a)
    overflow = out.report.get_table('Report Text Overflow')
    assert len(overflow.rows) >= 2
    chunks = sorted(overflow.rows, key=lambda row: row[4])
    assert all(row[1] == 'Summary' and row[3] == 2 for row in chunks)
    assert all(row[6] == sha256(long_text.encode('utf-8')).hexdigest() for row in chunks)
    assert ''.join(row[7] for row in chunks) == long_text
    assert out.integrity_verified
    wb = load_workbook(BytesIO(out.report_file.content))
    try:
        assert tuple(wb.sheetnames) == out.report.sheet_names
        assert ''.join(row[7] for row in wb['Report Text Overflow'].iter_rows(min_row=2, values_only=True)) == long_text
    finally:
        wb.close()
