"""Permanent tests for the Phase 13 paired-row Streamlit interface.

Run from the repository root. All Excel fixtures are synthetic and in memory.
Browser file uploads and actual download transport remain manual checks.
"""
from dataclasses import replace
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace

import pytest
from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from pages import data_comparison as ui
from core.data_comparison.models import (
    AggregationMethod, CellData, ColumnPair, ComparisonConfig, ComparisonMode,
    FieldComparisonRule, FieldStatus, MatchStatus, ValueComparisonType,
)
from core.data_comparison.validator import VerificationSource, ComparisonProvenance


def workbook_bytes(rows):
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = 'Data'
        for row in rows:
            ws.append(row)
        with BytesIO() as stream:
            wb.save(stream)
            return stream.getvalue()
    finally:
        wb.close()


def source(name, rows):
    return VerificationSource(workbook_bytes(rows), name, 'Data', 1, 2)


@pytest.fixture(scope='module')
def sources():
    old = source('Old.xlsx', [
        ('vr_no', 'item_code', 'amount', 'remarks'),
        ('V001', '001', '10', 'old A'),
        ('V001', '002', '20', 'old B'),
        ('V001', '002', '20', 'old B duplicate'),
        ('V002', '003', '30', 'old C'),
        ('V003', '004', '40', 'old D'),
        ('V004', '005', '50', 'old E'),
        ('V006', '006', '100', 'old F'),
    ])
    new = source('New.xlsx', [
        ('Voucher ID', 'Item Code', 'Amount', 'Notes'),
        ('V001', '002', '20', 'new B'),
        ('V001', '001', '10', 'new A'),
        ('V001', '002', '20', 'new B duplicate'),
        ('V002', '003', '31', 'new C'),
        ('V005', '007', '60', 'new G'),
        ('V004', '005', '50', 'new E'),
        ('V006', '006', '100.00000000000000000001', 'new F'),
    ])
    mapping = source('Mapping.xlsx', [
        ('Old Header', 'New Header'), ('item_code', 'Item Code'), ('amount', 'Amount'),
    ])
    return old, new, mapping


def load(sources):
    old, new, mapping = sources
    return ui.load_comparison_workbooks(
        old.content, old.filename, old.sheet_name,
        new.content, new.filename, new.sheet_name,
        mapping.content, mapping.filename, mapping.sheet_name,
        old_header_row=1, old_data_start_row=2,
        new_header_row=1, new_data_start_row=2,
        mapping_header_row=1, mapping_data_start_row=2,
        mapping_old_column=1, mapping_new_column=2,
    )


def config(numeric=False):
    rules = (FieldComparisonRule(ColumnPair(3, 3, ValueComparisonType.NUMERIC)),) if numeric else ()
    return ComparisonConfig(mode=ComparisonMode.SHEET, primary_key=ColumnPair(1, 1), field_rules=rules)


def execute(sources, cfg):
    books = load(sources)
    prep = ui.prepare_comparison(books, cfg, require_all_mappings=True)
    execution = ui.execute_prepared_comparison(prep)
    outcome = ui.certify_comparison(execution, ComparisonProvenance(*sources))
    assert outcome.integrity_verified
    return execution, outcome


@pytest.fixture(scope='module')
def case(sources):
    return execute(sources, config(numeric=True))


@pytest.fixture
def session(monkeypatch):
    state = {ui.STATE_KEY: ui.create_initial_state(), ui.RESET_GENERATION_KEY: 0}
    monkeypatch.setattr(ui.st, 'session_state', state)
    return state


@pytest.mark.parametrize('key', ['input_key', 'workbooks', 'provenance', 'selection_key', 'selection', 'result_key', 'execution', 'outcome', 'artifact'])
def test_initial_state_empty(key):
    assert ui.create_initial_state()[key] is None


def test_initial_state_not_shared():
    a, b = ui.create_initial_state(), ui.create_initial_state()
    a['headers']['Old'] = object()
    a['inspections']['Old'] = object()
    assert b['headers'] == b['inspections'] == {}


@pytest.mark.parametrize('key', ['result_key', 'execution', 'outcome', 'artifact'])
def test_result_invalidation(session, key):
    state = session[ui.STATE_KEY]
    for name in state:
        state[name] = object()
    original = state['workbooks']
    ui.invalidate_results()
    assert state[key] is None
    assert state['workbooks'] is original


@pytest.mark.parametrize('key', ['input_key', 'workbooks', 'provenance', 'selection_key', 'selection', 'result_key', 'execution', 'outcome', 'artifact'])
def test_input_invalidation(session, key):
    state = session[ui.STATE_KEY]
    state[key] = object()
    ui.invalidate_inputs()
    assert state[key] is None


def test_clear_session_isolated(session):
    session['migration_state'] = object()
    other = session['migration_state']
    session[ui.widget_key('upload_Old')] = b'synthetic'
    session[ui.STATE_KEY]['artifact'] = object()
    ui.clear_comparison_session()
    assert session[ui.STATE_KEY] == ui.create_initial_state()
    assert session[ui.RESET_GENERATION_KEY] == 1
    assert session['migration_state'] is other
    assert not any(k.startswith(ui.PREFIX) for k in session)
    assert ui.widget_key('upload_Old').endswith('1_upload_Old')


@pytest.mark.parametrize('value,expected', [(None, '[blank]'), ('', '[empty text]'), ('001', '001'), (Decimal('1E-20'), '1E-20'), (Decimal('100.00000000000000000001'), '100.00000000000000000001'), (True, 'True'), ('=1+1', '=1+1')])
def test_display_exact_values(value, expected):
    assert ui.display_value(value) == expected


def test_raw_numeric_display():
    assert ui.cell_display(CellData(value=100, raw_numeric_text='100.00000000000000000001')) == '100.00000000000000000001'


@pytest.mark.parametrize('index,expected', [(0, ['vr_no','item_code','amount','remarks']), (1, ['Voucher ID','Item Code','Amount','Notes']), (2, ['Old Header','New Header'])])
def test_inspection_real_workbook(sources, index, expected):
    assert [c.name for c in ui.inspect_columns(sources[index])] == expected


def test_source_key_changes_with_content(sources):
    old = sources[0]
    changed = source(old.filename, [('ID',), ('different',)])
    assert ui.source_key(old) != ui.source_key(changed)


def test_mapping_only(case):
    execution, outcome = case
    assert ui.resolved_pairs(outcome.result.mapping_plan) == ((2,2),(3,3))
    assert outcome.result.matched_records == 4
    assert outcome.result.mismatched_records == 2
    assert outcome.result.missing_records == 1
    assert outcome.result.extra_records == 1
    assert execution.old_original_accounted_records == execution.new_original_accounted_records == 7


def test_unmapped_amount_not_compared(sources):
    mapping = source('Reduced.xlsx', [('Old Header','New Header'),('item_code','Item Code')])
    _, outcome = execute((*sources[:2], mapping), config())
    assert outcome.result.matched_records == 6
    assert outcome.result.mismatched_records == 0
    assert outcome.result.missing_records == outcome.result.extra_records == 1


def table(case, show_unmapped=False):
    execution, outcome = case
    result = outcome.result
    return ui.build_row_comparison(execution.workbooks, result.config, result.mapping_plan,
                                   list(enumerate(result.record_matches, 1)), show_unmapped)


def test_pair_order_and_physical_rows(case):
    headers, rows, _ = table(case)
    assert headers[:4] == ['Pair','Source','Excel row','Status']
    assert len(rows) == 16
    for old, new in zip(rows[::2], rows[1::2], strict=True):
        assert old[0] == new[0]
        assert (old[1], new[1]) == ('Old','New')
    for side in ('Old','New'):
        assert sorted(int(r[2]) for r in rows if r[1]==side and r[2]!='—') == list(range(2,9))


def test_only_mismatches_red(case):
    headers, rows, styles = table(case)
    amount = next(i for i,h in enumerate(headers) if 'amount /' in h)
    red = [(row, i) for row, colors in zip(rows,styles,strict=True) for i,color in enumerate(colors) if '#fecaca' in color]
    assert len(red) == 4
    assert all(i == amount for _,i in red)
    assert {row[amount] for row,_ in red} == {'30','31','100','100.00000000000000000001'}


def test_original_columns_not_highlighted(case):
    headers, rows, styles = table(case, True)
    extra = [i for i,h in enumerate(headers) if h.startswith(('Old only:', 'New only:'))]
    assert len(extra) == 2
    for row, colors in zip(rows,styles,strict=True):
        assert all('#fecaca' not in colors[i] for i in extra)
    assert any('old B duplicate' in r for r in rows)
    assert any('new B duplicate' in r for r in rows)


def test_missing_extra_counterparts(case):
    _, rows, styles = table(case)
    absent = [(r,s) for r,s in zip(rows,styles,strict=True) if r[2]=='—']
    assert len(absent) == 2
    assert {r[1] for r,_ in absent} == {'Old','New'}
    assert all(all(v=='—' for v in r[4:]) for r,_ in absent)
    assert all(all('#e5e7eb' in c for c in s) for _,s in absent)


def test_exact_precision_and_leading_zero(case):
    _, outcome = case
    diffs = [f.numeric_difference for m in outcome.result.record_matches for f in m.fields if f.status==FieldStatus.MISMATCHED]
    assert sorted(diffs) == [Decimal('1E-20'), Decimal('1')]
    _, rows, _ = table(case)
    assert any('001' in r for r in rows)


def test_tolerance_style(sources):
    cfg = replace(config(), field_rules=(FieldComparisonRule(ColumnPair(3,3,ValueComparisonType.NUMERIC), Decimal('1E-20')),))
    case = execute(sources,cfg)
    _, rows, styles = table(case)
    amber = [r for r,s in zip(rows,styles,strict=True) if any('#fef3c7' in x for x in s[4:])]
    assert len(amber) == 2
    assert all('V006' in r for r in amber)


def test_ambiguity_not_artificially_paired():
    old = source('Old.xlsx',[('ID','Amount'),('A','10'),('A','20')])
    new = source('New.xlsx',[('ID','Amount'),('A','11'),('A','21')])
    mapping = source('Mapping.xlsx',[('Old','New'),('Amount','Amount')])
    case = execute((old,new,mapping),config())
    _, outcome = case
    assert outcome.result.ambiguous_records == 4
    _, rows, _ = table(case)
    for a,b in zip(rows[::2],rows[1::2],strict=True):
        assert (a[2]=='—') != (b[2]=='—')


def test_report_real_backend(sources, case):
    execution,outcome = case
    artifact = ui.generate_comparison_report(execution, ComparisonProvenance(*sources),outcome.result)
    assert artifact.reopen_verified and len(artifact.worksheet_names)==17
    with BytesIO(artifact.content) as stream:
        wb=load_workbook(stream,read_only=True)
        try:
            assert len(list(wb['Old Original Data'].values))==8
            assert len(list(wb['New Original Data'].values))==8
        finally:
            wb.close()


# AppTest exercises real Streamlit reruns. Inject only the file-upload boundary
# for loaded-workbook tests; no mocking of comparison or certification there.
SCRIPT = 'from pages.data_comparison import render_data_comparison\nrender_data_comparison()'


def app():
    return AppTest.from_string(SCRIPT, default_timeout=90).run()


def widget(at, kind, label):
    found = [w for w in getattr(at,kind) if w.label==label]
    assert len(found)==1, (kind,label,len(found))
    return found[0]


def assert_clean(at):
    assert not at.exception
    assert not at.error, [e.value for e in at.error]


def test_app_initial():
    at=app()
    assert_clean(at)
    assert any('Upload all three workbooks' in e.value for e in at.info)
    assert not any(b.label=='Run Data Comparison' for b in at.button)
    assert at.session_state[ui.STATE_KEY]['artifact'] is None


@pytest.fixture
def loaded_app(monkeypatch,sources):
    by_role=dict(zip(('Old','New','Mapping'),sources,strict=True))
    def upload(role,state):
        src=by_role[role]
        return src,ui.inspect_columns(src)
    monkeypatch.setattr(ui,'upload_source',upload)
    at=app()
    assert_clean(at)
    widget(at,'selectbox','Old Excel matching field').set_value(1).run()
    assert_clean(at)
    widget(at,'selectbox','New Excel matching field').set_value(1).run()
    assert_clean(at)
    return at,by_role


def run_comparison(at):
    widget(at,'button','Run Data Comparison').click().run()
    assert_clean(at)
    assert at.session_state[ui.STATE_KEY]['outcome'].integrity_verified


def test_app_sheet_and_filters(loaded_app):
    at,_=loaded_app
    run_comparison(at)
    result=at.session_state[ui.STATE_KEY]['outcome'].result
    assert (result.matched_records,result.mismatched_records)==(4,2)
    assert widget(at,'selectbox','Detailed results').value=='Compare Old and New rows'
    widget(at,'selectbox','Show records').set_value('Mismatched').run()
    assert_clean(at)
    widget(at,'checkbox','Show all original columns').check().run()
    assert_clean(at)
    assert at.session_state[ui.STATE_KEY]['outcome'].result==result


def test_app_mapping_change_invalidates(loaded_app):
    at,by_role=loaded_app
    run_comparison(at)
    by_role['Mapping']=source('Reduced.xlsx',[('Old','New'),('item_code','Item Code')])
    at.run()
    assert_clean(at)
    assert at.session_state[ui.STATE_KEY]['outcome'] is None
    assert at.session_state[ui.STATE_KEY]['artifact'] is None


def test_app_verified_report_and_acknowledgement(loaded_app):
    at,_=loaded_app
    run_comparison(at)
    assert not any(b.label=='Generate verified Excel report' for b in at.button)
    widget(at,'checkbox','I understand the report contains complete original data.').check().run()
    widget(at,'button','Generate verified Excel report').click().run()
    assert_clean(at)
    artifact=at.session_state[ui.STATE_KEY]['artifact']
    assert artifact.reopen_verified
    widget(at,'checkbox','I understand the report contains complete original data.').uncheck().run()
    assert_clean(at)
    assert at.session_state[ui.STATE_KEY]['artifact'] is None


def test_app_voucher_scope(loaded_app):
    at,_=loaded_app
    run_comparison(at)
    widget(at,'radio','Comparison mode').set_value(ComparisonMode.VOUCHER).run()
    assert_clean(at)
    assert at.session_state[ui.STATE_KEY]['outcome'] is None
    widget(at,'text_input','Search voucher ID').set_value('V001').run()
    assert_clean(at)
    selection=at.session_state[ui.STATE_KEY]['selection']
    identities=ui.get_available_transactions(selection,search='V001')
    assert len(identities)==1
    widget(at,'selectbox','Voucher').set_value(identities[0]['Identity']).run()
    run_comparison(at)
    state=at.session_state[ui.STATE_KEY]
    assert state['outcome'].result.matched_records==3
    assert len(state['execution'].old_unselected_records)==4
    assert len(state['execution'].new_unselected_records)==4


def test_app_failed_report_no_artifact(loaded_app,monkeypatch):
    at,_=loaded_app
    run_comparison(at)
    def fail(*args,**kwargs):
        raise ValueError('PRIVATE_SYNTHETIC_SENTINEL')
    monkeypatch.setattr(ui,'generate_comparison_report',fail)
    widget(at,'checkbox','I understand the report contains complete original data.').check().run()
    widget(at,'button','Generate verified Excel report').click().run()
    assert not at.exception
    assert at.error
    assert all('PRIVATE_SYNTHETIC_SENTINEL' not in e.value for e in at.error)
    assert at.session_state[ui.STATE_KEY]['artifact'] is None
