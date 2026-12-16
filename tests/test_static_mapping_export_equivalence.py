"""Permanent synthetic authorization, export and workbook equivalence tests.

Retains the 12 verified export smoke scenarios and 12 preflight scenarios.
Additional parameterized equivalence and mixed-output tests use in-memory XLSX.
"""
from dataclasses import replace
from datetime import datetime
import pytest
from core.static_value_mapping.enhanced_export_authorization import preflight_enhanced_export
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


def make_inputs(rows=None, mapping_rows=None):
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


def reject(args):
    with pytest.raises((GeneralMigrationError, StaticValueMappingError)):
        export_enhanced_migration(**args)



def open_result(output):
    return load_workbook(BytesIO(output.import_file.content), data_only=False)


def test_mixed():
    a = make_inputs()
    out = export_enhanced_migration(**a)
    assert out.integrity_verified and out.integrity_report.integrity_verified
    assert len(out.verification_checks) == 12
    assert out.written_cells == 6 and out.verified_cells == 8
    assert not a['result'].can_export
    wb = open_result(out)
    try:
        s = wb['Data']
        assert s['A2'].value == '000123' and s['A2'].data_type == 's'
        assert s['A2'].number_format == '@'
        assert type(s['B2'].value) is int and s['B2'].value == 0
        assert s['C2'].value is False and s['C2'].data_type == 'b'
        assert s['D2'].value is None
        assert s['A3'].value == '000124' and s['B3'].value == 0 and s['C3'].value is False
    finally:
        wb.close()


def test_map_only_equivalence():
    a = make_inputs(mapping_rows=[['Old','New','Type'], ['id','ID','Map']])
    mb = workbook([['Old','New'], ['id','ID']])
    m = read_mapping_workbook(mb, 'standard.xlsx', 'Data', 1, 2)
    cfg = GeneralMigrationConfig(1, 2)
    r = execute_general_migration(a['source'], a['template'], m, cfg)
    opts = GeneralExportOptions(warnings_acknowledged=True)
    old = legacy.export_general_migration(a['source_content'], a['template_content'], mb,
                                         a['source'], a['template'], m, cfg, r, opts)
    new = export_enhanced_migration(**a, options=opts)
    assert old.written_cells == new.written_cells and old.verified_cells == new.verified_cells
    w1, w2 = open_result(old), open_result(new)
    try:
        assert w1.sheetnames == w2.sheetnames
        for name in w1.sheetnames:
            assert legacy.snapshot_worksheet_metadata(w1[name]) == legacy.snapshot_worksheet_metadata(w2[name])
            for row in w1[name].iter_rows():
                for cell in row:
                    other = w2[name][cell.coordinate]
                    assert type(cell.value) is type(other.value)
                    assert cell.value == other.value and cell.data_type == other.data_type
                    assert legacy.style_signature(cell) == legacy.style_signature(other)
    finally:
        w1.close(); w2.close()


def test_blank_row():
    a = make_inputs(rows=[['id'], ['000123'], [None], ['000124']])
    reject(a)
    out = export_enhanced_migration(**a, options=GeneralExportOptions(warnings_acknowledged=True))
    wb = open_result(out)
    try:
        assert all(c.value is None for c in wb['Data'][3])
        assert wb['Data']['A4'].value == '000124'
        assert wb['Data']['B4'].value == 0
    finally:
        wb.close()


def test_static_only():
    a = make_inputs(mapping_rows=[['Old','New','Type'], [0,'Zero','Static']])
    out = export_enhanced_migration(**a, options=GeneralExportOptions(warnings_acknowledged=True))
    wb = open_result(out)
    try:
        assert wb['Data']['A2'].value is None and wb['Data']['B2'].value == 0
        assert wb['Data']['B3'].value == 0
    finally:
        wb.close()


def test_protected_workbook():
    a = make_inputs()
    wb = load_workbook(BytesIO(a['template_content']))
    try:
        wb['Data'].freeze_panes = 'A2'
        wb['Data']['B2'].font = __import__('openpyxl').styles.Font(bold=True)
        wb.create_sheet('Protected').append(['Keep', 12])
        with BytesIO() as stream:
            wb.save(stream); tb = stream.getvalue()
    finally:
        wb.close()
    t = read_template_workbook(tb, 'template.xlsx', 'Data')
    a.update(template_content=tb, template=t, result=execute_enhanced_migration(a['source'],t,a['mapping'],a['config']))
    out = export_enhanced_migration(**a)
    wb = open_result(out)
    try:
        assert wb['Protected']['A1'].value == 'Keep' and wb['Protected']['B1'].value == 12
        assert wb['Data'].freeze_panes == 'A2' and wb['Data']['B2'].font.bold
    finally:
        wb.close()
    with ZipFile(BytesIO(tb)) as before, ZipFile(BytesIO(out.import_file.content)) as after:
        assert before.read('xl/workbook.xml') == after.read('xl/workbook.xml')


def test_changed_inputs():
    a = make_inputs()
    for key in ('source_content','template_content','mapping_content'):
        reject(dict(a, **{key: workbook([['Changed']])}))


def test_changed_output():
    a = make_inputs(); r = a['result']; records = list(r.records); cells = list(records[0].cells)
    cells[1] = CellData(value=False)
    records[0] = replace(records[0], cells=tuple(cells))
    reject(dict(a, result=replace(r, records=tuple(records)), options=GeneralExportOptions(warnings_acknowledged=True)))


def test_invalid_filename():
    a = make_inputs()
    for name in ('source.xlsx','template.xlsx','mapping.xlsx','bad.csv','CON.xlsx','../bad.xlsx'):
        reject(dict(a, options=GeneralExportOptions(output_filename=name)))


def test_serialization_tamper():
    a = make_inputs(); original_save = legacy.save_workbook_bytes
    def corrupt(wb):
        wb['Data']['B2'].value = 99
        return original_save(wb)
    with patch.object(legacy, 'save_workbook_bytes', corrupt):
        reject(a)


def test_relationship_failure():
    a = make_inputs()
    with patch.object(legacy, 'preserve_original_workbook_xml', side_effect=legacy.GeneralMigrationExportError('Synthetic relationship failure')):
        reject(a)


def test_no_writes_on_failed_preflight():
    a = make_inputs()
    with patch.object(legacy, 'write_migrated_cell') as writer:
        reject(dict(a, source_content=b'changed'))
        writer.assert_not_called()


def test_output_size():
    a = make_inputs()
    with patch.object(legacy, 'MAX_OUTPUT_SIZE_BYTES', 1):
        reject(a)



# Original 12 preflight scenarios, now individually collected by pytest.

def reject_preflight(args):
    with pytest.raises((GeneralMigrationError, StaticValueMappingError)):
        preflight_enhanced_export(**args)


def test_preflight_valid():
    a = make_inputs()
    report = preflight_enhanced_export(**a)
    assert report.report.integrity_verified and len(report.report.checks) == 16
    assert not a['result'].can_export


@pytest.mark.parametrize('key', ['source_content', 'template_content', 'mapping_content'])
def test_preflight_changed_bytes(key):
    a = make_inputs()
    reject_preflight(dict(a, **{key: workbook([['Changed']])}))


@pytest.mark.parametrize('value', [False, '0', 1], ids=['boolean', 'text', 'integer'])
def test_preflight_changed_static_model(value):
    a = make_inputs()
    m = a['mapping']
    assignments = list(m.mappings)
    assignments[1] = replace(assignments[1], static_cell=CellData(value=value))
    reject_preflight(dict(a, mapping=replace(m, mappings=tuple(assignments))))


def test_preflight_changed_source_model():
    a = make_inputs()
    s = a['source']
    records = list(s.records)
    records[0] = replace(records[0], cells=(CellData(value='altered'),))
    reject_preflight(dict(a, source=replace(s, records=tuple(records))))


def test_preflight_changed_output():
    a = make_inputs()
    r = a['result']
    records = list(r.records)
    cells = list(records[0].cells)
    cells[1] = CellData(value=False)
    records[0] = replace(records[0], cells=tuple(cells))
    reject_preflight(dict(a, result=replace(r, records=tuple(records)),
                          options=GeneralExportOptions(warnings_acknowledged=True)))


def test_preflight_changed_selections():
    a = make_inputs()
    reject_preflight(dict(a, config=EnhancedMappingConfig(3, 2, 1)))


def test_preflight_warning_acknowledgement():
    a = make_inputs(rows=[['id'], ['000123'], [None], ['000124']])
    reject_preflight(a)
    assert preflight_enhanced_export(**a, options=GeneralExportOptions(
        warnings_acknowledged=True)).report.integrity_verified


def test_preflight_invalid_options():
    reject_preflight(dict(make_inputs(), options='invalid'))


# Additional equivalence cases, all using the actual legacy export entry point.

def assert_equivalent(a, standard_mapping_content, *, mapping_columns=(1, 2),
                      header_row=1, data_start_row=None):
    m = read_mapping_workbook(standard_mapping_content, 'standard.xlsx', 'Data',
                              *mapping_columns, header_row=header_row,
                              data_start_row=data_start_row)
    cfg = GeneralMigrationConfig(*mapping_columns)
    r = execute_general_migration(a['source'], a['template'], m, cfg)
    opts = GeneralExportOptions(warnings_acknowledged=True)
    old = legacy.export_general_migration(a['source_content'], a['template_content'],
                                         standard_mapping_content, a['source'],
                                         a['template'], m, cfg, r, opts)
    new = export_enhanced_migration(**a, options=opts)
    assert old.written_cells == new.written_cells
    assert old.verified_cells == new.verified_cells
    assert new.integrity_verified
    w1, w2 = open_result(old), open_result(new)
    try:
        assert w1.sheetnames == w2.sheetnames
        for name in w1.sheetnames:
            x, y = w1[name], w2[name]
            assert (x.max_row, x.max_column) == (y.max_row, y.max_column)
            assert legacy.snapshot_worksheet_metadata(x) == legacy.snapshot_worksheet_metadata(y)
            for row in x.iter_rows():
                for cell in row:
                    other = y[cell.coordinate]
                    assert type(cell.value) is type(other.value)
                    assert cell.value == other.value
                    assert cell.data_type == other.data_type
                    assert legacy.style_signature(cell) == legacy.style_signature(other)
    finally:
        w1.close(); w2.close()
    with ZipFile(BytesIO(old.import_file.content)) as x, ZipFile(BytesIO(new.import_file.content)) as y:
        assert x.read('xl/workbook.xml') == y.read('xl/workbook.xml')


@pytest.mark.parametrize('values', [
    [0, 42, -8],
    [False, True, False],
    [25.75, -0.25, 10.125],
    ['000001', '0', '  Text  '],
    [datetime(2026, 1, 1, 10, 30), datetime(2026, 12, 15, 12, 0)],
    ['first', None, 'last'],
], ids=['integers', 'booleans', 'floats', 'text', 'dates', 'internal-blank'])
def test_equivalence_varied_source_values(values):
    a = make_inputs(rows=[['id']] + [[v] for v in values],
                    mapping_rows=[['Old', 'New', 'Type'], ['id', 'ID', 'Map']])
    assert_equivalent(a, workbook([['Old', 'New'], ['id', 'ID']]))


def test_equivalence_reordered_columns_custom_rows_and_protected_sheet():
    sb = workbook([['Source title'], ['id', 'amount'], ['Instructions'],
                   ['000123', 25.75], ['000124', 0]])
    tb = workbook([['Template title'], ['Amount', 'Unused', 'ID'], ['Instructions']])
    wb = load_workbook(BytesIO(tb))
    try:
        ws = wb['Data']
        ws.freeze_panes = 'A4'
        ws.column_dimensions['A'].width = 22
        ws['A4'].font = __import__('openpyxl').styles.Font(bold=True)
        wb.create_sheet('Protected').append(['Keep', 12])
        with BytesIO() as stream:
            wb.save(stream)
            tb = stream.getvalue()
    finally:
        wb.close()
    mb = workbook([['Mapping title'], ['Type', 'New', 'Old'], ['Instructions'],
                   ['Map', 'ID', 'id'], ['Map', 'Amount', 'amount']])
    standard = workbook([['Mapping title'], ['Unused', 'New', 'Old'], ['Instructions'],
                         [None, 'ID', 'id'], [None, 'Amount', 'amount']])
    cfg = EnhancedMappingConfig(3, 2, 1)
    s = read_source_workbook(sb, 'source.xlsx', 'Data', header_row=2, data_start_row=4)
    t = read_template_workbook(tb, 'template.xlsx', 'Data', header_row=2, data_start_row=4)
    m = read_enhanced_mapping_workbook(mb, 'mapping.xlsx', 'Data', cfg,
                                      header_row=2, data_start_row=4)
    r = execute_enhanced_migration(s, t, m, cfg)
    a = dict(source_content=sb, template_content=tb, mapping_content=mb,
             source=s, template=t, mapping=m, config=cfg, result=r)
    assert_equivalent(a, standard, mapping_columns=(3, 2), header_row=2, data_start_row=4)


@pytest.mark.parametrize('constant,expected_type', [(0, int), (False, bool), ('0', str),
                          ('000123', str), (25.75, float), ('AED', str)],
                         ids=['integer-zero', 'boolean-false', 'text-zero',
                              'leading-zero', 'float', 'currency'])
def test_mixed_export_preserves_constant_type(constant, expected_type):
    a = make_inputs(mapping_rows=[['Old', 'New', 'Type'], ['id', 'ID', 'Map'],
                                 [constant, 'Zero', 'Static']])
    out = export_enhanced_migration(**a, options=GeneralExportOptions(warnings_acknowledged=True))
    wb = open_result(out)
    try:
        for row in (2, 3):
            value = wb['Data'].cell(row, 2).value
            assert type(value) is expected_type
            assert value == constant
            assert wb['Data'].cell(row, 3).value is None
        assert out.written_cells == 4 and out.verified_cells == 8
    finally:
        wb.close()
