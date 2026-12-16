"""Permanent synthetic execution and independent integrity regression tests.

Retains all 46 previously verified smoke scenarios and adds four
independent verification cases. No external workbooks or services.
"""
import pytest
from dataclasses import replace, FrozenInstanceError
from decimal import Decimal
from core.general_migration.models import (
    CellData, CellKind, ColumnDefinition, ColumnMapping, MappingData,
    GeneralMigrationConfig, GeneralMigrationError, SourceRecord, SourceData,
    TemplateData, WorkbookReference, WorkbookRole, MigratedRecord,
)
from core.general_migration.migration_engine import execute_general_migration
from core.general_migration.validator import strict_cells_equal
from core.static_value_mapping.models import EnhancedMappingConfig, EnhancedMappingData, EnhancedColumnMapping
from core.static_value_mapping.mapping_types import MappingType, StaticValueMappingError
from core.static_value_mapping.enhanced_migration_engine import execute_enhanced_migration


def ref(role):
    return WorkbookReference('synthetic.xlsx', 'Sheet', role)


def cols(*names):
    return tuple(ColumnDefinition(n, i) for i, n in enumerate(names, 1))


def rec(row, *values):
    return SourceRecord(row, tuple(CellData(value=v) for v in values))


source = SourceData(ref(WorkbookRole.SOURCE), cols('id', 'amount'),
                    (rec(2, '000123', 25), rec(3, None, None), rec(4, '000123', 25), rec(5, None, 0)))
template = TemplateData(ref(WorkbookRole.TEMPLATE), cols('ID', 'Zero', 'Amount', 'Currency', 'Remarks', 'Flag'))
config = EnhancedMappingConfig(1, 2, 3)


def m(row, src, dst):
    return EnhancedColumnMapping(row, dst, source_column_name=src)


def s(row, value, dst, fmt='General'):
    return EnhancedColumnMapping(row, dst, MappingType.STATIC,
                                 static_cell=CellData(value=value, number_format=fmt))


def data(*rows):
    return EnhancedMappingData(ref(WorkbookRole.MAPPING), rows)


mixed = data(m(2, 'id', 'ID'), m(3, 'amount', 'Amount'), s(4, 0, 'Zero'),
             s(5, 'AED', 'Currency'), s(6, False, 'Flag'))


def run(mapping=mixed, src=source, dst=template, cfg=config):
    return execute_enhanced_migration(src, dst, mapping, cfg)


def reject(fn):
    try:
        fn()
    except (GeneralMigrationError, StaticValueMappingError):
        return
    raise AssertionError('Unsafe migration accepted')


def test_execution_mixed():
    r = run()
    assert tuple(c.value for c in r.records[0].cells) == ('000123', 0, 25, 'AED', None, False)
    assert type(r.records[0].cells[1].value) is int
    assert type(r.records[0].cells[5].value) is bool
    assert (r.mapped_columns, r.static_columns, r.unmapped_columns) == (2, 3, 1)
    assert not r.can_export


def test_execution_blank_row():
    r = run()
    assert all(c.is_blank for c in r.records[1].cells)
    assert r.records[3].cells[1].value == 0 and r.records[3].cells[3].value == 'AED'


def test_execution_duplicate_and_order():
    r = run()
    assert r.records[0].cells == r.records[2].cells
    assert tuple(x.source_excel_row for x in r.records) == (2, 3, 4, 5)
    assert tuple(x.destination_excel_row for x in r.records) == (2, 3, 4, 5)


def test_execution_map_only_equivalence():
    mapping = data(m(2, 'id', 'ID'), m(3, 'amount', 'Amount'))
    legacy = MappingData(mapping.reference, tuple(ColumnMapping(x.mapping_excel_row, x.source_column_name, x.destination_column_name) for x in mapping.mappings))
    old = execute_general_migration(source, template, legacy, GeneralMigrationConfig(1, 2))
    new = run(mapping)
    assert old.findings == new.findings
    for a, b in zip(old.records, new.records, strict=True):
        assert (a.source_excel_row, a.destination_excel_row) == (b.source_excel_row, b.destination_excel_row)
        assert all(strict_cells_equal(x, y) for x, y in zip(a.cells, b.cells, strict=True))


def test_execution_static_only():
    r = run(data(s(2, '000007', 'ID')))
    assert r.mapped_columns == 0 and r.static_columns == 1
    assert r.records[0].cells[0].value == '000007'
    assert r.records[1].cells[0].is_blank


def test_execution_blank_static():
    r = run(data(s(2, None, 'Remarks', '@')))
    assert r.records[0].cells[4].is_blank and r.records[0].cells[4].number_format == '@'
    assert r.summary()['populated_static_cells'] == 0


def test_execution_format_and_precision():
    r = run(data(s(2, Decimal('12.500'), 'Amount', '0.000')))
    c = r.records[0].cells[2]
    assert c.value.as_tuple() == Decimal('12.500').as_tuple() and c.number_format == '0.000'


def test_execution_custom_rows():
    dst = replace(template, reference=replace(template.reference, data_start_row=8))
    assert tuple(r.destination_excel_row for r in run(dst=dst).records) == (8, 9, 10, 11)


def test_execution_physical_positions():
    src = replace(source, columns=(ColumnDefinition('id', 2), ColumnDefinition('amount', 5)))
    assert run(src=src).records[0].cells[2].value == 25


def test_execution_missing_source_warning():
    r = run(data(m(2, 'missing', 'ID'), s(3, 0, 'Zero')))
    assert r.records[0].cells[0].is_blank and r.records[0].cells[1].value == 0


def test_execution_missing_source_strict():
    reject(lambda: run(data(m(2, 'missing', 'ID'), s(3, 0, 'Zero')), cfg=replace(config, block_missing_source_columns=True)))


def test_execution_conflict():
    reject(lambda: run(data(m(2, 'id', 'ID'), s(3, 0, 'ID'))))


def test_execution_empty_source():
    reject(lambda: run(src=replace(source, records=())))


def test_execution_existing_data():
    reject(lambda: run(dst=replace(template, existing_data_rows=(2,))))


def test_execution_no_assignments():
    reject(lambda: run(data()))


def test_execution_protected_mapped():
    for kind, value in ((CellKind.FORMULA, '=1+1'), (CellKind.ERROR, '#REF!')):
        src = replace(source, records=(SourceRecord(2, (CellData(value, kind), CellData(25))),))
        reject(lambda: run(src=src))


def test_execution_nonfinite_mapped():
    reject(lambda: run(src=replace(source, records=(rec(2, 'ID', float('inf')),))))


def test_execution_unused_protected():
    src = replace(source, records=(SourceRecord(2, (CellData('=1+1', CellKind.FORMULA), CellData(25))),))
    assert run(data(m(2, 'amount', 'Amount')), src=src).records[0].cells[2].value == 25


def test_execution_summary():
    summary = run().summary()
    assert summary['populated_static_cells'] == 9
    assert summary['populated_mapped_cells'] == 5
    assert summary['blank_cells'] == 10


def test_execution_immutable():
    result = run()
    try:
        result.records = ()
    except FrozenInstanceError:
        pass
    else:
        raise AssertionError('Result mutable')


def test_execution_unauthorized_output():
    r = run()
    record = r.records[0]
    cells = list(record.cells)
    cells[4] = CellData('unauthorized')
    reject(lambda: replace(r, records=(replace(record, cells=tuple(cells)),) + r.records[1:]))


def test_execution_wrong_row():
    r = run()
    reject(lambda: replace(r, records=(replace(r.records[0], destination_excel_row=7),) + r.records[1:]))


def test_execution_output_limit():
    from core.general_migration import migration_engine as legacy
    original = legacy.MAX_MIGRATION_CELLS
    try:
        legacy.MAX_MIGRATION_CELLS = 1
        reject(run)
    finally:
        legacy.MAX_MIGRATION_CELLS = original


def test_execution_blank_mapped_format():
    src = replace(source, records=(SourceRecord(2, (CellData(None, number_format='@'), CellData())),))
    r = run(src=src)
    assert r.records[0].cells[0].number_format == '@'
    assert all(c.is_blank for c in r.records[0].cells)



from core.static_value_mapping.enhanced_integrity_validator import (
    validate_enhanced_migration, require_verified_enhanced_migration,
    REQUIRED_ENHANCED_INTEGRITY_CHECKS, EnhancedIntegrityError,
)


def report(result=None, mapping=mixed, src=source, dst=template, cfg=config):
    if result is None:
        result = run(mapping, src, dst, cfg)
    return validate_enhanced_migration(src, dst, mapping, cfg, result)


def altered(row, column, cell):
    result = run()
    records = list(result.records)
    cells = list(records[row].cells)
    cells[column] = cell
    records[row] = replace(records[row], cells=tuple(cells))
    return replace(result, records=tuple(records))


def fails(result, code, **kwargs):
    r = report(result, **kwargs)
    assert not r.integrity_verified
    assert any(c.code == code and not c.passed for c in r.checks), code


def test_integrity_valid():
    r = report()
    assert r.integrity_verified and r.total_checks == 16
    assert tuple(c.code for c in r.checks) == REQUIRED_ENHANCED_INTEGRITY_CHECKS
    assert not run().can_export


def test_integrity_map_only():
    assert report(mapping=data(m(2, 'id', 'ID'))).integrity_verified


def test_integrity_static_only():
    assert report(mapping=data(s(2, 0, 'Zero'))).integrity_verified


def test_integrity_blank_static():
    assert report(mapping=data(s(2, None, 'Remarks'))).integrity_verified


def test_integrity_changed_map():
    fails(altered(0, 0, CellData(value='WRONG')), 'MAPPED_CELL_VALUES')


def test_integrity_changed_static():
    fails(altered(0, 1, CellData(value=1)), 'STATIC_CELL_VALUES')


def test_integrity_static_boolean():
    r = altered(0, 1, CellData(value=False))
    fails(r, 'STATIC_CELL_VALUES')
    fails(r, 'CELL_DATA_TYPES')


def test_integrity_static_text_zero():
    fails(altered(0, 1, CellData(value='0')), 'CELL_DATA_TYPES')


def test_integrity_static_missing():
    r = altered(0, 1, CellData(value=None))
    fails(r, 'STATIC_CELL_VALUES')
    fails(r, 'BLANK_CELL_POSITIONS')


def test_integrity_static_blank_row():
    fails(altered(1, 1, CellData(value=0)), 'STATIC_CELL_VALUES')


def test_integrity_static_format():
    fails(altered(0, 1, CellData(value=0, number_format='@')), 'CELL_NUMBER_FORMATS')


def test_integrity_unsafe_value():
    fails(altered(0, 1, CellData(value=float('inf'))), 'EXCEL_VALUE_SAFETY')


def test_integrity_unmapped_format():
    fails(altered(0, 4, CellData(value=None, number_format='@')), 'CELL_NUMBER_FORMATS')


def test_integrity_changed_input_mapping():
    changed = replace(mixed, mappings=tuple(replace(x, static_cell=CellData(value=False))
                      if x.mapping_excel_row == 4 else x for x in mixed.mappings))
    fails(run(), 'MAPPING_AUTHORIZATION', mapping=changed)


def test_integrity_changed_plan():
    result = run()
    cols_ = list(result.mapping_plan.columns)
    cols_[1] = replace(cols_[1], static_cell=CellData(value=False))
    fails(replace(result, mapping_plan=replace(result.mapping_plan, columns=tuple(cols_))),
          'MAPPING_AUTHORIZATION')


def test_integrity_changed_reference():
    result = run()
    fails(replace(result, source_reference=replace(result.source_reference, filename='other.xlsx')),
          'WORKBOOK_REFERENCES')


def test_integrity_missing_record():
    result = run()
    fails(replace(result, records=result.records[:-1]), 'RECORD_COUNT')


def test_integrity_precision_warning():
    mapping = data(s(2, 12345678901234567, 'Zero'))
    r = report(mapping=mapping)
    assert r.integrity_verified
    assert any(f.code == 'EXCEL_NUMERIC_PRECISION_REVIEW' for f in r.findings)


def test_integrity_warning_gate():
    try:
        require_verified_enhanced_migration(source, template, mixed, config, run())
    except EnhancedIntegrityError:
        pass
    else:
        raise AssertionError('Warnings bypassed')
    assert require_verified_enhanced_migration(source, template, mixed, config, run(), True).integrity_verified


def test_integrity_acknowledgement_does_not_bypass_error():
    reject(lambda: require_verified_enhanced_migration(source, template, mixed, config,
           altered(0, 1, CellData(value=1)), True))


def test_integrity_invalid_acknowledgement():
    reject(lambda: require_verified_enhanced_migration(source, template, mixed, config, run(), 1))


def test_integrity_invalid_input():
    reject(lambda: validate_enhanced_migration(None, template, mixed, config, run()))




def test_integrity_does_not_rerun_migration(monkeypatch):
    from core.static_value_mapping import enhanced_migration_engine as engine
    result = run()

    def forbidden(*args, **kwargs):
        pytest.fail("Independent verification reran migration execution")

    monkeypatch.setattr(engine, "execute_enhanced_migration", forbidden)
    assert report(result).integrity_verified


def test_integrity_changed_original_source_value():
    result = run()
    changed = replace(source, records=(rec(2, "000999", 25),) + source.records[1:])
    fails(result, "MAPPED_CELL_VALUES", src=changed)


def test_integrity_changed_original_source_number_format():
    result = run()
    first = SourceRecord(2, (CellData(value="000123", number_format="@"), CellData(value=25)))
    changed = replace(source, records=(first,) + source.records[1:])
    fails(result, "CELL_NUMBER_FORMATS", src=changed)


def test_integrity_success_does_not_unlock_export():
    result = run()
    verified = require_verified_enhanced_migration(source, template, mixed, config, result, True)
    assert verified.integrity_verified
    assert result.can_export is False
