"""Permanent synthetic reader and mapping resolution regression tests.

Resolution cases retain the locally verified Phase 16.4.2 smoke checks.
No real ERP data, external files or network access required.
"""
from dataclasses import replace
from datetime import datetime
from hashlib import sha256
from io import BytesIO

import pytest
from openpyxl import Workbook
from core.general_migration.excel_reader import read_mapping_workbook
from core.static_value_mapping.mapping_reader import (
    EnhancedMappingReaderError, read_enhanced_mapping_workbook,
)
from core.general_migration.models import (
    CellData, ColumnDefinition, ColumnMapping, GeneralMigrationConfig, MappingData,
    MappingStatus, SourceData, SourceRecord, TemplateData, WorkbookReference,
    WorkbookRole, ValidationSeverity,
)
from core.general_migration.column_mapper import build_column_mapping_plan
from core.static_value_mapping.mapping_types import MappingType
from core.static_value_mapping.models import (
    EnhancedColumnMapping, EnhancedMappingConfig, EnhancedMappingData,
)
from core.static_value_mapping.mapping_engine import build_enhanced_mapping_plan
from core.static_value_mapping.value_safety import StaticValueSafetyError


def ref(role):
    return WorkbookReference('synthetic.xlsx', 'Sheet', role)


def columns(*names):
    return tuple(ColumnDefinition(name, i) for i, name in enumerate(names, 1))


source = SourceData(ref(WorkbookRole.SOURCE), columns('po_id', 'amount'),
                    (SourceRecord(2, (CellData(value='PO001'), CellData(value=25))),))
template = TemplateData(ref(WorkbookRole.TEMPLATE),
                        columns('Purchase ID', 'Supplier Item', 'Currency', 'Amount', 'Remarks'))
config = EnhancedMappingConfig(1, 2, 3)


def map_row(row, src, dst, **kwargs):
    return EnhancedColumnMapping(row, dst, source_column_name=src, **kwargs)


def static_row(row, value, dst, fmt='General', **kwargs):
    return EnhancedColumnMapping(row, dst, MappingType.STATIC,
                                 static_cell=CellData(value=value, number_format=fmt), **kwargs)


def plan(*rows, src=source, dst=template, cfg=config):
    return build_enhanced_mapping_plan(src, dst, EnhancedMappingData(ref(WorkbookRole.MAPPING), rows), cfg)


def has(p, code, severity=None):
    return any(f.code == code and (severity is None or f.severity is severity) for f in p.findings)


def test_mixed():
    p = plan(map_row(2, 'po_id', 'Purchase ID'), map_row(3, 'amount', 'Amount'),
             static_row(4, 0, 'Supplier Item'), static_row(5, 'AED', 'Currency'))
    assert p.can_process and (p.mapped_columns, p.static_columns, p.unmapped_columns) == (2, 2, 1)
    assert tuple(c.destination_column for c in p.columns) == template.columns
    assert p.columns[1].static_cell.value == 0 and p.columns[1].source_column is None
    assert p.columns[2].static_cell.value == 'AED'
    assert p.columns[3].source_column.excel_column == 2
    assert not has(p, 'NO_VALID_COLUMN_MAPPINGS')


def test_map_only_equivalence():
    rows = (map_row(2, 'po_id', 'Purchase ID'), map_row(3, 'po_id', 'Purchase ID'),
            map_row(4, 'missing', 'Amount'), map_row(5, '', 'Remarks'))
    p = plan(*rows)
    old = build_column_mapping_plan(source, template, MappingData(ref(WorkbookRole.MAPPING),
        tuple(ColumnMapping(r.mapping_excel_row, r.source_column_name, r.destination_column_name)
              for r in rows)), GeneralMigrationConfig(1, 2))
    assert p.findings == old.findings and p.can_process == old.can_process
    assert all((a.destination_column, a.source_column, a.status, a.mapping_excel_rows, a.details) ==
               (b.destination_column, b.source_column, b.status, b.mapping_excel_rows, b.details)
               for a, b in zip(p.columns, old.columns, strict=True))


def test_static_only():
    p = plan(static_row(2, 0, 'Supplier Item'))
    assert p.can_process and p.mapped_columns == 0 and p.authorized_columns == 1
    assert not has(p, 'NO_VALID_COLUMN_MAPPINGS')
    assert not any(f.code == 'UNMAPPED_TEMPLATE_COLUMN' and f.destination_excel_column == 2 for f in p.findings)


def test_blank_static():
    p = plan(static_row(2, None, 'Remarks'))
    assert p.can_process and p.columns[4].is_static and p.columns[4].static_cell.is_blank


def test_duplicate_static():
    p = plan(static_row(2, 0, 'Supplier Item'), static_row(3, 0, 'Supplier Item'))
    assert p.can_process and p.columns[1].mapping_excel_rows == (2, 3)
    assert has(p, 'DUPLICATE_IDENTICAL_STATIC_MAPPING')


def conflict(a, b):
    p = plan(a, b)
    assert not p.can_process and p.columns[1].status is MappingStatus.CONFLICTING
    assert not p.columns[1].is_authorized and has(p, 'CONFLICTING_COLUMN_MAPPING')


def test_distinct_constants():
    conflict(static_row(2, 0, 'Supplier Item'), static_row(3, 1, 'Supplier Item'))


def test_int_text_conflict():
    conflict(static_row(2, 0, 'Supplier Item'), static_row(3, '0', 'Supplier Item'))


def test_int_bool_conflict():
    conflict(static_row(2, 0, 'Supplier Item'), static_row(3, False, 'Supplier Item'))


def test_int_float_conflict():
    conflict(static_row(2, 0, 'Supplier Item'), static_row(3, 0.0, 'Supplier Item'))


def test_number_format_conflict():
    conflict(static_row(2, 0, 'Supplier Item'), static_row(3, 0, 'Supplier Item', '0.00'))


def test_map_static_conflict():
    conflict(map_row(2, 'po_id', 'Supplier Item'), static_row(3, 0, 'Supplier Item'))


def test_blank_map_static_conflict():
    conflict(map_row(2, '', 'Supplier Item'), static_row(3, 0, 'Supplier Item'))


def test_missing_map_static_conflict():
    conflict(map_row(2, 'missing', 'Supplier Item'), static_row(3, 0, 'Supplier Item'))


def test_missing_source_warning():
    p = plan(map_row(2, 'missing', 'Purchase ID'), static_row(3, 0, 'Supplier Item'))
    assert p.can_process and has(p, 'MISSING_SOURCE_COLUMN', ValidationSeverity.WARNING)
    assert p.columns[0].status is MappingStatus.MISSING_SOURCE


def test_missing_source_strict():
    p = plan(map_row(2, 'missing', 'Purchase ID'), static_row(3, 0, 'Supplier Item'),
             cfg=replace(config, block_missing_source_columns=True))
    assert not p.can_process and has(p, 'MISSING_SOURCE_COLUMN', ValidationSeverity.ERROR)


def test_missing_destination():
    p = plan(static_row(2, 0, 'Missing'), static_row(3, 'AED', 'Currency'))
    assert not p.can_process and has(p, 'MISSING_TEMPLATE_COLUMN')


def test_ambiguous_destination():
    dst = replace(template, columns=columns('Supplier Item', 'Supplier Item', 'Currency'))
    p = plan(static_row(2, 0, 'Supplier Item'), static_row(3, 'AED', 'Currency'), dst=dst)
    assert not p.can_process and has(p, 'AMBIGUOUS_TEMPLATE_COLUMN')
    assert all(c.status is MappingStatus.AMBIGUOUS_DESTINATION for c in p.columns[:2])


def test_ambiguous_source():
    src = replace(source, columns=columns('po_id', 'po_id'))
    p = plan(map_row(2, 'po_id', 'Purchase ID'), static_row(3, 0, 'Supplier Item'), src=src)
    assert not p.can_process and has(p, 'AMBIGUOUS_SOURCE_COLUMN')


def test_explicit_destination():
    dst = replace(template, columns=columns('Supplier Item', 'Supplier Item'))
    p = plan(static_row(2, 0, 'Supplier Item', destination_excel_column=2), dst=dst)
    assert p.can_process and not p.columns[0].is_authorized and p.columns[1].is_static


def test_invalid_position():
    p = plan(static_row(2, 0, 'Supplier Item', destination_excel_column=1))
    assert not p.can_process and has(p, 'INVALID_TEMPLATE_REFERENCE')


def test_header_settings():
    row = static_row(2, 0, ' supplier item ')
    assert not plan(row).can_process
    assert plan(row, cfg=replace(config, case_sensitive_headers=False,
                                 trim_header_whitespace=True)).can_process


def test_existing_template_data():
    p = plan(static_row(2, 0, 'Supplier Item'), dst=replace(template, existing_data_rows=(2,)))
    assert not p.can_process and has(p, 'EXISTING_TEMPLATE_DATA')


def test_empty_mapping():
    p = plan()
    assert not p.can_process and has(p, 'NO_VALID_COLUMN_MAPPINGS')


def test_unsafe_static():
    with pytest.raises(StaticValueSafetyError):
        plan(static_row(2, float('inf'), 'Supplier Item'))


def test_typed_plan_equality():
    a = plan(static_row(2, 0, 'Supplier Item'))
    b = plan(static_row(2, False, 'Supplier Item'))
    assert a != b and a == plan(static_row(2, 0, 'Supplier Item'))


def test_ambiguous_static_blocks_explicit_map():
    dst = replace(template, columns=columns('Supplier Item', 'Supplier Item'))
    p = plan(map_row(2, 'po_id', 'Supplier Item', destination_excel_column=1),
             static_row(3, 0, 'Supplier Item'), dst=dst)
    assert not p.can_process and not p.columns[0].is_authorized
    assert p.columns[0].mapping_excel_rows == (2, 3)


# ---------------------------------------------------------------
# Reader regression cases (in-memory Excel workbooks)
# ---------------------------------------------------------------
HEADERS = ['Old Column', 'New Column', 'Type']


def workbook_bytes(rows, formats=None, merged_range=None):
    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.title = 'Mapping'
        for row in rows:
            sheet.append(row)
        for address, fmt in (formats or {}).items():
            sheet[address].number_format = fmt
        if merged_range is not None:
            sheet.merge_cells(merged_range)
        with BytesIO() as stream:
            workbook.save(stream)
            return stream.getvalue()
    finally:
        workbook.close()


def read(content, cfg=config, **kwargs):
    options = dict(filename='mapping.xlsx', sheet_name='Mapping',
                   header_row=1, data_start_row=None)
    options.update(kwargs)
    return read_enhanced_mapping_workbook(content=content, config=cfg, **options)


def test_reader_mixed_workbook():
    content = workbook_bytes([
        HEADERS,
        ['po_id', 'Purchase ID', 'Map'],
        ['amount', 'Amount', 'Map'],
        [0, 'Supplier Item', 'Static'],
        ['AED', 'Currency', 'Static'],
        [1, 'Is Active', 'Static'],
        ['000123', 'Branch Code', 'Statics'],
        [None, 'Remarks', 'Static'],
    ])
    fingerprint = sha256(content).hexdigest()
    data = read(content)
    assert (data.mapping_count, data.source_mapping_count,
            data.static_mapping_count, data.blank_static_count) == (7, 2, 5, 1)
    assert data.has_static_mappings
    assert data.mappings[0].source_column_name == 'po_id'
    assert data.mappings[0].mapping_type is MappingType.MAP
    assert data.mappings[0].static_cell is None
    for row, expected in zip(data.mappings[2:], (0, 'AED', 1, '000123', None), strict=True):
        assert type(row.static_cell.value) is type(expected)
        assert row.static_cell.value == expected
    assert data.mappings[-1].is_blank_static
    assert data.reference.role is WorkbookRole.MAPPING
    assert data.reference.fingerprint == fingerprint
    assert sha256(content).hexdigest() == fingerprint


@pytest.mark.parametrize('value', [0, False, True, 25.75, '0', '000123',
                                  '  Text  ', None, datetime(2026, 12, 15, 10, 30)],
                         ids=['zero', 'false', 'true', 'float', 'text-zero',
                              'leading-zero', 'spaces', 'blank', 'datetime'])
def test_reader_preserves_static_type(value):
    data = read(workbook_bytes([HEADERS, [value, 'Field', 'Static']]))
    assert data.mapping_count == 1
    row = data.mappings[0]
    assert row.is_static_mapping
    assert type(row.static_cell.value) is type(value)
    assert row.static_cell.value == value
    assert row.is_blank_static == (value is None)


@pytest.mark.parametrize('value,expected', [
    (None, MappingType.MAP), ('', MappingType.MAP), ('  ', MappingType.MAP),
    ('Map', MappingType.MAP), (' map ', MappingType.MAP),
    ('Static', MappingType.STATIC), ('STATIC', MappingType.STATIC),
    (' Statics ', MappingType.STATIC),
])
def test_reader_type_normalization(value, expected):
    row = read(workbook_bytes([HEADERS, ['SourceValue', 'Destination', value]])).mappings[0]
    assert row.mapping_type is expected
    if expected is MappingType.MAP:
        assert row.source_column_name == 'SourceValue'
        assert row.static_cell is None
    else:
        assert row.static_cell.value == 'SourceValue'
        assert row.source_column_name == ''


def test_reader_zero_padding_and_formats():
    data = read(workbook_bytes([HEADERS, [123, 'Branch Code', 'Static'],
                               [0, 'Supplier Item', 'Static'], [25.75, 'Rate', 'Static']],
                              formats={'A2': '000000', 'A4': '0.00'}))
    a, b, c = (r.static_cell for r in data.mappings)
    assert type(a.value) is str and a.value == '000123'
    assert a.number_format == '000000'
    assert type(b.value) is int and b.value == 0
    assert c.number_format == '0.00' and c.value == 25.75


def test_reader_row_positions():
    data = read(workbook_bytes([HEADERS, ['po_id', 'Purchase ID', 'Map'],
                               [None, None, None], [0, 'Supplier Item', 'Static'],
                               [None, None, '   '], [False, 'Is Active', 'Static']]))
    assert data.mapping_count == 3
    assert tuple(row.mapping_excel_row for row in data.mappings) == (2, 4, 6)
    assert type(data.mappings[1].static_cell.value) is int
    assert data.mappings[1].static_cell.value == 0
    assert data.mappings[2].static_cell.value is False


def test_reader_custom_columns():
    data = read(workbook_bytes([['Mapping Type', 'Notes', 'Target', 'Input'],
                               ['Static', 'Unused', 'Currency', 'AED'],
                               ['Map', 'Unused', 'Purchase ID', 'po_id']]),
                cfg=EnhancedMappingConfig(4, 3, 1))
    assert data.mapping_count == 2
    assert data.mappings[0].static_cell.value == 'AED'
    assert data.mappings[0].destination_column_name == 'Currency'
    assert data.mappings[1].source_column_name == 'po_id'


def test_reader_custom_start_row():
    data = read(workbook_bytes([['Synthetic workbook'], ['Configuration'], HEADERS,
                               ['Instructions only'], [0, 'Supplier Item', 'Static']]),
                header_row=3, data_start_row=5)
    assert data.reference.header_row == 3
    assert data.reference.data_start_row == 5
    assert data.mapping_count == 1
    assert data.mappings[0].mapping_excel_row == 5


@pytest.mark.parametrize('row', [
    ['source', 'Destination', 'Unknown'], ['source', 'Destination', 0],
    ['source', 'Destination', False], ['source', 'Destination', '=1+1'],
    ['source', 'Destination', '#REF!'], [0, 'Destination', 'Map'],
    [False, 'Destination', 'Map'], ['=1+1', 'Destination', 'Map'],
    ['#REF!', 'Destination', 'Map'], ['source', 123, 'Map'],
    ['source', '=1+1', 'Map'], [0, None, 'Static'], [None, None, 'Static'],
    [None, None, 'Map'], ['=1+1', 'Destination', 'Static'],
    ['#REF!', 'Destination', 'Static'], ['  =1+1', 'Destination', 'Static'],
    [0, 123, 'Static'],
], ids=['unknown-type', 'numeric-type', 'boolean-type', 'formula-type', 'error-type',
        'numeric-source', 'boolean-source', 'formula-source', 'error-source',
        'numeric-destination', 'formula-destination', 'missing-static-destination',
        'type-only-static', 'type-only-map', 'static-formula', 'static-error',
        'static-formula-like-text', 'static-numeric-destination'])
def test_reader_invalid_row(row):
    with pytest.raises(EnhancedMappingReaderError, match='Mapping workbook row 2:'):
        read(workbook_bytes([HEADERS, row]))


@pytest.mark.parametrize('kwargs', [
    {'cfg': EnhancedMappingConfig(1, 2, 4)}, {'cfg': 'Invalid'},
    {'sheet_name': 'Missing'}, {'filename': 'mapping.csv'},
    {'header_row': 10}, {'header_row': 1, 'data_start_row': 1},
], ids=['absent-column', 'invalid-config', 'missing-sheet', 'extension',
        'absent-header-row', 'invalid-start-row'])
def test_reader_invalid_configuration(kwargs):
    with pytest.raises(EnhancedMappingReaderError):
        read(workbook_bytes([HEADERS, [0, 'Supplier Item', 'Static']]), **kwargs)


@pytest.mark.parametrize('content', [b'', b'Invalid Excel workbook'], ids=['empty', 'invalid'])
def test_reader_invalid_bytes(content):
    with pytest.raises(EnhancedMappingReaderError):
        read(content)


def test_reader_blank_header():
    with pytest.raises(EnhancedMappingReaderError):
        read(workbook_bytes([['Old Column', 'New Column', None], [0, 'Supplier Item', 'Static']]))


def test_reader_merged_data():
    with pytest.raises(EnhancedMappingReaderError):
        read(workbook_bytes([HEADERS, [0, 'Supplier Item', 'Static']], merged_range='A2:B2'))


def test_reader_retains_duplicates():
    data = read(workbook_bytes([HEADERS, [0, 'Supplier Item', 'Static'],
                               [0, 'Supplier Item', 'Static'], ['po_id', 'Supplier Item', 'Map']]))
    assert (data.mapping_count, data.static_mapping_count, data.source_mapping_count) == (3, 2, 1)
    assert tuple(r.mapping_excel_row for r in data.mappings) == (2, 3, 4)


def test_reader_legacy_two_column_workbook():
    content = workbook_bytes([['Old Column', 'New Column'], ['po_id', 'Purchase ID'],
                              ['supplier_name', 'Supplier']])
    legacy = read_mapping_workbook(content=content, filename='standard.xlsx',
                                   sheet_name='Mapping', mapping_source_column=1,
                                   mapping_destination_column=2)
    assert legacy.mapping_count == 2
    assert legacy.mappings[0].source_column_name == 'po_id'
    assert legacy.mappings[1].destination_column_name == 'Supplier'
    with pytest.raises(EnhancedMappingReaderError):
        read(content)


def test_reader_header_only():
    data = read(workbook_bytes([HEADERS]))
    assert data.mapping_count == 0
    assert not data.has_static_mappings


# ---------------------------------------------------------------
# Reader-to-resolution integration (additional synthetic cases)
# ---------------------------------------------------------------
def test_reader_to_resolver_mixed():
    data = read(workbook_bytes([HEADERS, ['amount', 'Amount', 'Map'],
                               ['AED', 'Currency', 'Static'], [0, 'Supplier Item', 'Static'],
                               ['po_id', 'Purchase ID', 'Map']]))
    p = build_enhanced_mapping_plan(source, template, data, config)
    assert p.can_process
    assert (p.mapped_columns, p.static_columns, p.unmapped_columns) == (2, 2, 1)
    assert tuple(c.destination_column for c in p.columns) == template.columns
    assert p.columns[0].source_column.excel_column == 1
    assert type(p.columns[1].static_cell.value) is int
    assert p.columns[1].static_cell.value == 0
    assert p.columns[2].static_cell.value == 'AED'
    assert p.columns[3].source_column.excel_column == 2
    assert not p.columns[4].is_authorized


@pytest.mark.parametrize('other', ['0', False, 1], ids=['text', 'boolean', 'distinct-int'])
def test_reader_to_resolver_conflicting_constants(other):
    data = read(workbook_bytes([HEADERS, [0, 'Supplier Item', 'Static'],
                               [other, 'Supplier Item', 'Static']]))
    p = build_enhanced_mapping_plan(source, template, data, config)
    assert not p.can_process
    assert p.columns[1].status is MappingStatus.CONFLICTING
    assert not p.columns[1].is_authorized
    assert has(p, 'CONFLICTING_COLUMN_MAPPING')


def test_reader_to_resolver_duplicate_constants():
    data = read(workbook_bytes([HEADERS, [0, 'Supplier Item', 'Static'],
                               [0, 'Supplier Item', 'Statics']]))
    p = build_enhanced_mapping_plan(source, template, data, config)
    assert p.can_process and p.static_columns == 1
    assert p.columns[1].mapping_excel_rows == (2, 3)
    assert has(p, 'DUPLICATE_IDENTICAL_STATIC_MAPPING')


def test_reader_to_resolver_map_static_conflict():
    data = read(workbook_bytes([HEADERS, ['po_id', 'Supplier Item', 'Map'],
                               [0, 'Supplier Item', 'Static']]))
    p = build_enhanced_mapping_plan(source, template, data, config)
    assert not p.can_process and p.columns[1].status is MappingStatus.CONFLICTING
    assert not p.columns[1].is_authorized


def test_reader_to_resolver_map_only_equivalence():
    rows = [['po_id', 'Purchase ID'], ['po_id', 'Purchase ID'], ['missing', 'Amount'], ['', 'Remarks']]
    standard = read_mapping_workbook(workbook_bytes([HEADERS[:2], *rows]),
                                     'standard.xlsx', 'Mapping', 1, 2)
    enhanced = read(workbook_bytes([HEADERS, *[r + ['Map'] for r in rows]]))
    old = build_column_mapping_plan(source, template, standard, GeneralMigrationConfig(1, 2))
    new = build_enhanced_mapping_plan(source, template, enhanced, config)
    assert new.can_process == old.can_process
    assert new.findings == old.findings
    assert new.mapped_columns == old.mapped_columns
    assert new.unmapped_columns == old.unmapped_columns
    for a, b in zip(new.columns, old.columns, strict=True):
        assert (a.destination_column, a.source_column, a.status, a.mapping_excel_rows, a.details) == (
            b.destination_column, b.source_column, b.status, b.mapping_excel_rows, b.details)
        assert a.static_cell is None
