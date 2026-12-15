"""Phase 14 integration tests. Run from repository root; synthetic data only.

Direct tests use a recording UI and real application functions. AppTest tests
exercise the actual app.py entry point; workbook upload transport is replaced
only in the loaded-comparison test. No browser download transport is tested.
"""
from contextlib import nullcontext
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace as NS
import importlib
import json

import pytest


@pytest.fixture
def main():
    return importlib.import_module('app')


@pytest.fixture
def comparison():
    return importlib.import_module('pages.data_comparison')


class RecordingUI:
    def __init__(self):
        self.session_state = {}
        self.calls = []

    def columns(self, count):
        return [nullcontext() for _ in range(count)]

    def __getattr__(self, name):
        def record(*args, **kwargs):
            self.calls.append((name, args, kwargs))
        return record

    def values(self, name):
        return [args for method, args, _ in self.calls if method == name]


@pytest.fixture
def isolated(main, comparison, monkeypatch):
    ui = RecordingUI()
    monkeypatch.setattr(main, 'st', ui)
    monkeypatch.setattr(main.general_ui, 'st', ui)
    monkeypatch.setattr(comparison, 'st', ui)
    return main, comparison, ui


ROUTES = {
    'Dashboard': 'render_dashboard',
    'VLOOKUP Migration': 'render_excel_matching',
    'General Migration': 'render_general_migration',
    'Data Comparison': 'render_data_comparison',
    'Data Validation': 'render_data_validation',
    'Session History': 'render_migration_history',
    'Settings': 'render_settings',
    'Help & Guide': 'render_help_guide',
}


@pytest.mark.parametrize('page', list(ROUTES) + ['unknown page'])
def test_route_dispatch(isolated, monkeypatch, page):
    main, _, _ = isolated
    calls = []
    for name, renderer in ROUTES.items():
        owner = main.general_ui if name == 'General Migration' else main
        monkeypatch.setattr(owner, renderer, lambda name=name: calls.append(name))
    main.render_selected_page(page)
    assert calls == [page if page in ROUTES else 'Dashboard']


def test_navigation_contract(isolated):
    main, _, ui = isolated
    assert tuple(main.NAVIGATION_ITEMS) == tuple(ROUTES)
    assert set(main.NAVIGATION_DESCRIPTIONS) == set(ROUTES)
    main.navigate_to('Data Comparison')
    main.navigate_to('invalid')
    assert ui.session_state[main.NAVIGATION_KEY] == 'Data Comparison'


def test_quick_actions_preserve_existing_keys(isolated):
    main, _, ui = isolated
    main.render_quick_actions()
    buttons = [(args[0], kw['key'], kw['args'][0]) for name, args, kw in ui.calls if name == 'button']
    assert buttons == [(label, f'dashboard_quick_action_{i}', page) for i, (label, page) in enumerate([
        ('Open VLOOKUP Migration', 'VLOOKUP Migration'),
        ('Open General Migration', 'General Migration'),
        ('Review validation', 'Data Validation'),
        ('View session history', 'Session History'),
        ('Open Data Comparison', 'Data Comparison')])]


def test_initialization_preserves_existing_comparison(isolated):
    main, comp, ui = isolated
    main.initialize_session_state()
    state = ui.session_state[comp.STATE_KEY]
    marker = object()
    state['execution'] = marker
    main.initialize_session_state()
    assert ui.session_state[comp.STATE_KEY] is state
    assert state['execution'] is marker


def test_empty_diagnostics(isolated):
    main, _, _ = isolated
    status = main.get_session_data_status()
    assert not status['working_data_detected']
    assert status['uploaded_workbooks'] == status['loaded_worksheets'] == 0
    assert status['uploaded_workbook_bytes'] == 0
    assert not status['data_comparison']['generated_export_available']


@pytest.mark.parametrize('boundary', ['live', 'inspection', 'provenance'])
def test_diagnostics_source_boundaries(isolated, boundary):
    main, comp, ui = isolated
    state = comp.create_initial_state()
    ui.session_state[comp.STATE_KEY] = state
    if boundary == 'live':
        ui.session_state[f'{comp.PREFIX}0_upload_Old'] = NS(size=12, name='PRIVATE_SENTINEL')
    elif boundary == 'inspection':
        state['inspections']['Old'] = ('PRIVATE_SENTINEL', NS(size_bytes=12))
    else:
        state['provenance'] = NS(old=NS(content=b'x'*12, filename='PRIVATE_SENTINEL'))
    result = main.get_session_data_status()
    assert result['uploaded_workbooks'] == 1
    assert result['uploaded_workbook_bytes'] == 12
    assert result['working_data_detected']
    assert 'PRIVATE_SENTINEL' not in json.dumps(result)


def test_diagnostics_dedup_and_priority(isolated):
    main, comp, ui = isolated
    state = comp.create_initial_state()
    ui.session_state[comp.STATE_KEY] = state
    state['provenance'] = NS(old=NS(content=b'123'), new=NS(content=b'12345'))
    state['inspections']['Old'] = ('PRIVATE_SENTINEL', NS(size_bytes=99))
    state['inspections']['Mapping'] = ('PRIVATE_SENTINEL', NS(size_bytes=7))
    ui.session_state[f'{comp.PREFIX}0_upload_Old'] = NS(size=100)
    state['workbooks'] = NS(old_data=object(), new_data=object(), mapping_data=object())
    state['artifact'] = NS(content=b'PRIVATE_SENTINEL')
    status = main.get_session_data_status()
    assert status['uploaded_workbooks'] == 3
    assert status['uploaded_workbook_bytes'] == 15
    assert status['loaded_worksheets'] == 3
    assert status['data_comparison']['generated_export_available']
    assert 'PRIVATE_SENTINEL' not in json.dumps(status)


def test_widget_keys_alone_not_working_data(isolated):
    main, comp, ui = isolated
    ui.session_state[f'{comp.PREFIX}0_filter'] = 'All records'
    result = main.get_comparison_session_status()
    assert result['widget_keys'] == 1
    assert not result['working_data_detected']


@pytest.mark.parametrize('confirmation', [None, False, 1, 'true'])
def test_reset_requires_explicit_true(isolated, confirmation):
    main, comp, ui = isolated
    state = comp.create_initial_state()
    state['artifact'] = object()
    ui.session_state[comp.STATE_KEY] = state
    ui.session_state[main.SESSION_RESET_CONFIRMATION_KEY] = confirmation
    assert main.confirm_session_cleanup() is False
    assert ui.session_state[comp.STATE_KEY] is state
    assert state['artifact'] is not None


def test_independent_comparison_reset(isolated):
    main, comp, ui = isolated
    migration, general = object(), object()
    ui.session_state.update({main.MATCHING_STATE_KEY: migration, main.general_ui.STATE_KEY: general,
                             comp.STATE_KEY: {'artifact': object()}, comp.RESET_GENERATION_KEY: 8,
                             f'{comp.PREFIX}8_upload_Old': object()})
    comp.clear_comparison_session()
    assert ui.session_state[main.MATCHING_STATE_KEY] is migration
    assert ui.session_state[main.general_ui.STATE_KEY] is general
    assert ui.session_state[comp.STATE_KEY] == comp.create_initial_state()
    assert ui.session_state[comp.RESET_GENERATION_KEY] == 9
    assert not any(k.startswith(comp.PREFIX) for k in ui.session_state)


@pytest.mark.parametrize('generations', [(1, 2, 3, 4, 12), (20, 2, 3, 4, 5), (1, 20, 3, 4, 5), (1, 2, 20, 4, 5), (1, 2, 3, 20, 5)])
def test_global_reset_generation_and_cleanup(isolated, generations):
    main, comp, ui = isolated
    g, match, general, general_reset, comparison = generations
    ss = ui.session_state
    ss.update({main.SESSION_RESET_GENERATION_KEY: g,
               main.MATCHING_STATE_KEY: {'upload_generation': match},
               main.general_ui.STATE_KEY: {'generation': general},
               main.general_ui.RESET_GENERATION_KEY: general_reset,
               comp.RESET_GENERATION_KEY: comparison,
               comp.STATE_KEY: {'artifact': object(), 'execution': object()},
               f'{comp.PREFIX}{comparison}_upload_Old': object(),
               'migration_history': ['synthetic'], 'migration_stats': {'total_jobs': 9},
               'extra_private_widget': object(), main.SESSION_RESET_CONFIRMATION_KEY: True})
    assert main.confirm_session_cleanup() is True
    expected = max(generations) + 1
    assert ss[main.SESSION_RESET_GENERATION_KEY] == expected
    assert ss[main.MATCHING_STATE_KEY]['upload_generation'] == expected
    assert ss[main.general_ui.STATE_KEY]['generation'] == expected
    assert ss[main.general_ui.RESET_GENERATION_KEY] == expected
    assert ss[comp.RESET_GENERATION_KEY] == expected
    assert ss[comp.STATE_KEY] == comp.create_initial_state()
    assert ss[main.NAVIGATION_KEY] == 'Dashboard'
    assert ss[main.SESSION_RESET_NOTICE_KEY] is True
    assert ss['migration_history'] == []
    assert ss['migration_stats'] == main.DEFAULT_MIGRATION_STATS
    assert 'extra_private_widget' not in ss
    assert not any(k.startswith(comp.PREFIX) for k in ss)
    assert not main.get_session_data_status()['working_data_detected']
    main.clear_all_session_data()
    assert ss[comp.RESET_GENERATION_KEY] == expected + 1


@pytest.fixture
def synthetic_sources(comparison):
    from openpyxl import Workbook
    def source(name, rows):
        workbook = Workbook()
        try:
            sheet = workbook.active
            sheet.title = 'Data'
            for row in rows:
                sheet.append(row)
            with BytesIO() as stream:
                workbook.save(stream)
                return comparison.VerificationSource(stream.getvalue(), name, 'Data', 1, 2)
        finally:
            workbook.close()
    return (source('Old.xlsx', [('ID','Amount','Ignore'),('001',10,'A'),('002',20,'B'),('003',30,'C')]),
            source('New.xlsx', [('Voucher','Value','Notes'),('001',10,'X'),('002',21,'Y'),('004',40,'Z')]),
            source('Mapping.xlsx', [('Old','New'),('Amount','Value')]))


@pytest.fixture
def verified_state(comparison, synthetic_sources):
    old, new, mapping = synthetic_sources
    books = comparison.load_comparison_workbooks(old.content, old.filename, old.sheet_name,
        new.content, new.filename, new.sheet_name, mapping.content, mapping.filename, mapping.sheet_name)
    provenance = comparison.ComparisonProvenance(old, new, mapping)
    config = comparison.ComparisonConfig(mode=comparison.ComparisonMode.SHEET, primary_key=comparison.ColumnPair(1,1))
    execution = comparison.execute_prepared_comparison(comparison.prepare_comparison(books, config, require_all_mappings=True))
    outcome = comparison.certify_comparison(execution, provenance)
    assert outcome.integrity_verified
    state = comparison.create_initial_state()
    state.update(workbooks=books, provenance=provenance, input_key=('synthetic',),
                 result_key=(('synthetic',), config, True), execution=execution, outcome=outcome)
    return state


def test_dashboard_real_verified_snapshot(isolated, verified_state):
    main, comp, ui = isolated
    ui.session_state[comp.STATE_KEY] = verified_state
    main.render_comparison_dashboard()
    metrics = dict(ui.values('metric'))
    assert metrics == {'Old original rows':'3','New original rows':'3','Matched':'1','Mismatched':'1',
                       'Missing in New':'1','Extra in New':'1','Ambiguous':'0','Not comparable':'0',
                       'Comparison integrity checks':'10/10'}
    assert ui.values('success')
    assert ui.session_state[comp.STATE_KEY] is verified_state


@pytest.mark.parametrize('damage', ['no_state','no_outcome','stale_key','wrong_books'])
def test_dashboard_rejects_incomplete_snapshot(isolated, verified_state, damage):
    main, comp, ui = isolated
    state = dict(verified_state)
    if damage == 'no_state':
        state = None
    elif damage == 'no_outcome':
        state['outcome'] = None
    elif damage == 'stale_key':
        state['input_key'] = ('other',)
    else:
        state['workbooks'] = object()
    ui.session_state[comp.STATE_KEY] = state
    main.render_comparison_dashboard()
    assert not ui.values('metric')
    assert ui.values('info') == [('No completed Data Comparison in this session.',)]


def actual_app():
    from streamlit.testing.v1 import AppTest
    path = Path(__file__).resolve().parents[1] / 'app.py'
    return AppTest.from_file(str(path), default_timeout=90).run()


def widget(at, kind, label):
    matches = [w for w in getattr(at, kind) if w.label == label]
    assert len(matches) == 1, (kind, label, len(matches))
    return matches[0]


def clean(at):
    assert not at.exception
    assert not at.error, [e.value for e in at.error]


def navigate(at, page):
    widget(at, 'radio', 'Navigation').set_value(page).run()
    clean(at)


def test_app_navigation_all_sections():
    at = actual_app()
    clean(at)
    assert list(widget(at, 'radio', 'Navigation').options) == list(ROUTES)
    for page in ROUTES:
        navigate(at, page)
    navigate(at, 'Data Comparison')
    assert any('Upload all three workbooks' in e.value for e in at.info)


def test_app_quick_action_and_reset_confirmation():
    at = actual_app()
    clean(at)
    widget(at, 'button', 'Open Data Comparison').click().run()
    clean(at)
    assert widget(at, 'radio', 'Navigation').value == 'Data Comparison'
    assert widget(at, 'button', 'Clear All Session Data').disabled
    widget(at, 'checkbox', 'I understand and want to clear all session data.').check().run()
    assert not widget(at, 'button', 'Clear All Session Data').disabled
    widget(at, 'button', 'Clear All Session Data').click().run()
    clean(at)
    assert widget(at, 'radio', 'Navigation').value == 'Dashboard'
    assert any('Current application session data cleared' in e.value for e in at.success)


def test_app_real_comparison_dashboard_and_global_reset(monkeypatch, comparison, synthetic_sources):
    by_role = dict(zip(('Old','New','Mapping'), synthetic_sources, strict=True))
    def upload(role, state):
        src = by_role.get(role)
        return (src, comparison.inspect_columns(src)) if src is not None else (None, ())
    monkeypatch.setattr(comparison, 'upload_source', upload)
    at = actual_app()
    clean(at)
    navigate(at, 'Data Comparison')
    widget(at, 'selectbox', 'Old Excel matching field').set_value(1).run()
    widget(at, 'selectbox', 'New Excel matching field').set_value(1).run()
    widget(at, 'button', 'Run Data Comparison').click().run()
    clean(at)
    state = at.session_state[comparison.STATE_KEY]
    assert state['outcome'].integrity_verified
    widget(at, 'checkbox', 'I understand the report contains complete original data.').check().run()
    widget(at, 'button', 'Generate verified Excel report').click().run()
    clean(at)
    assert at.session_state[comparison.STATE_KEY]['artifact'].reopen_verified
    navigate(at, 'Dashboard')
    metrics = {m.label:m.value for m in at.metric}
    assert metrics['Mismatched'] == '1'
    assert metrics['Comparison integrity checks'] == '10/10'
    navigate(at, 'Settings')
    metrics = {m.label:m.value for m in at.metric}
    assert metrics['Comparison report retained'] == 'Yes'
    # Simulate the browser no longer supplying the uploads after global reset.
    by_role.clear()
    widget(at, 'checkbox', 'I understand and want to clear all session data.').check().run()
    widget(at, 'button', 'Clear All Session Data').click().run()
    clean(at)
    assert at.session_state[comparison.STATE_KEY] == comparison.create_initial_state()
    navigate(at, 'Data Comparison')
    assert any('Upload all three workbooks' in e.value for e in at.info)
    assert not any(b.label == 'Generate verified Excel report' for b in at.button)
