"""Permanent UI orchestration tests using synthetic in-memory Excel inputs.

Real readers, migration and exporters are used; Streamlit rendering is isolated
with a recording double. No production data, network or persistent Excel files.
"""
from dataclasses import replace
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook
from pages import general_migration as ui


SECRET = 'SYNTHETIC_CONSTANT_8471'


def workbook(rows):
    wb = Workbook()
    try:
        for row in rows:
            wb.active.append(row)
        buffer = BytesIO()
        wb.save(buffer)
        return buffer.getvalue()
    finally:
        wb.close()


def make_state(mapping=None, enhanced=True):
    state = ui.create_initial_state()
    if mapping is None:
        mapping = [('code', 'Code', 'Map'), ('amount', 'Amount', 'Map'),
                   (SECRET, 'Company', 'Static'), (False, 'Active', 'Static')]
    files = {
        'source': [('code', 'amount'), ('0001', 0), ('0002', None), ('0003', 2.5)],
        'template': [('Code', 'Amount', 'Company', 'Active', 'Remarks')],
        'mapping': [('Source', 'Destination', 'Type'), *mapping],
    }
    for role, rows in files.items():
        ui.store_uploaded_workbook(state, role, role + '.xlsx', workbook(rows))
        assert ui.load_role_columns(state, role), state['roles'][role]['column_error']
    ui.update_configuration(state, dict(mapping_mode=ui.MAPPING_MODE_ENHANCED if enhanced else ui.MAPPING_MODE_STANDARD,
                                        mapping_source_column=1, mapping_destination_column=2,
                                        mapping_type_column=3 if enhanced else None))
    assert ui.all_workbooks_are_ready(state)
    return state


@pytest.fixture
def state():
    return make_state()


@pytest.fixture
def processed(state):
    assert ui.validate_enhanced_mapping_preview(state), state['enhanced_preview_error']
    assert ui.process_enhanced_migration(state), state['processing_error']
    assert ui.enhanced_context_is_current(state)
    return state


@pytest.fixture
def exported(processed):
    assert ui.generate_verified_enhanced_files(processed, warnings_acknowledged=True), processed['export_error']
    assert ui.exports_are_available(processed)
    return processed


def test_standard_default():
    assert ui.create_initial_state()['configuration']['mapping_mode'] == ui.MAPPING_MODE_STANDARD


@pytest.mark.parametrize('positions', [(1, 2, None), (1, 2, 2), (1, 2, 4), (True, 2, 3)])
def test_invalid_enhanced_configuration(state, positions):
    ui.update_configuration(state, dict(zip(('mapping_source_column', 'mapping_destination_column', 'mapping_type_column'), positions)))
    assert not ui.configuration_is_complete(state)
    assert not ui.validate_enhanced_mapping_preview(state)
    assert not ui.exports_are_available(state)


def test_standard_two_columns():
    s = make_state([('code', 'Code', 'Map')], enhanced=False)
    assert ui.configuration_is_complete(s)
    assert ui.process_general_migration(s), s['processing_error']
    assert ui.generate_verified_files(s, warnings_acknowledged=True), s['export_error']
    assert ui.exports_are_available(s)


@pytest.mark.parametrize('mapping,counts', [
    ([('code', 'Code', 'Map')], (1, 0, 4)),
    ([(SECRET, 'Company', 'Static')], (0, 1, 4)),
    ([('code', 'Code', None)], (1, 0, 4)),
    ([('code', 'Code', 'Map'), (None, 'Company', 'Static')], (1, 1, 3)),
])
def test_mapping_modes(mapping, counts):
    s = make_state(mapping)
    assert ui.validate_enhanced_mapping_preview(s), s['enhanced_preview_error']
    p = s['enhanced_preview_plan']
    assert (p.mapped_columns, p.static_columns, p.unmapped_columns) == counts
    assert ui.process_enhanced_migration(s), s['processing_error']
    assert ui.generate_verified_enhanced_files(s, warnings_acknowledged=True), s['export_error']
    assert ui.exports_are_available(s)


def test_blank_static_preserved_with_populated_records():
    s = make_state([('code', 'Code', 'Map'), (None, 'Company', 'Static')])
    assert ui.validate_enhanced_mapping_preview(s), s['enhanced_preview_error']
    assert ui.process_enhanced_migration(s), s['processing_error']
    summary = s['result'].summary()
    assert summary['populated_mapped_cells'] == 3
    assert summary['populated_static_cells'] == 0
    assert summary['blank_cells'] == 12
    assert ui.generate_verified_enhanced_files(s, warnings_acknowledged=True), s['export_error']
    assert ui.exports_are_available(s)
    imported, reported = s['import_export'], s['report_export']
    assert imported.written_cells == 3
    assert imported.verified_cells == 15
    assert reported.report.import_checksum == imported.import_file.checksum
    wb = load_workbook(BytesIO(imported.import_file.content))
    try:
        assert list(wb.active.values) == [
            ('Code', 'Amount', 'Company', 'Active', 'Remarks'),
            ('0001', None, None, None, None),
            ('0002', None, None, None, None),
            ('0003', None, None, None, None),
        ]
    finally:
        wb.close()


def test_all_blank_static_output_blocks_both_exports():
    s = make_state([(None, 'Company', 'Static')])
    assert ui.validate_enhanced_mapping_preview(s), s['enhanced_preview_error']
    p = s['enhanced_preview_plan']
    assert (p.mapped_columns, p.static_columns, p.unmapped_columns) == (0, 1, 4)
    assert ui.process_enhanced_migration(s), s['processing_error']
    summary = s['result'].summary()
    assert summary['total_records'] == 3
    assert summary['total_columns'] == 5
    assert summary['populated_cells'] == 0
    assert summary['blank_cells'] == 15
    assert ui.enhanced_report_is_verified(s['enhanced_integrity_report'])
    assert not ui.generate_verified_enhanced_files(s, warnings_acknowledged=True)
    assert s['import_export'] is None
    assert s['report_export'] is None
    assert s['export_error']
    assert not ui.exports_are_available(s)


@pytest.mark.parametrize('mapping', [[('code', 'Code', 'Unsupported')], [('code', 'Code', 'Map'), (SECRET, 'Code', 'Static')]])
def test_blocked_mapping(mapping):
    s = make_state(mapping)
    assert not ui.validate_enhanced_mapping_preview(s)
    assert not ui.process_enhanced_migration(s)
    assert not ui.exports_are_available(s)


def test_preview_does_not_execute(state):
    assert ui.validate_enhanced_mapping_preview(state)
    assert state['result'] is None
    assert state['enhanced_integrity_report'] is None
    assert not ui.exports_are_available(state)


def test_processing_requires_preview(state):
    assert not ui.process_enhanced_migration(state)
    assert state['result'] is None


def test_integrity_failure_blocks_publication(state, monkeypatch):
    assert ui.validate_enhanced_mapping_preview(state)
    monkeypatch.setattr(ui, 'validate_enhanced_migration', lambda *a: None)
    assert not ui.process_enhanced_migration(state)
    assert state['result'] is None
    assert state['enhanced_integrity_report'] is None


def test_mixed_result(processed):
    r = processed['result']
    assert (r.total_records, r.total_columns, r.mapped_columns, r.static_columns, r.unmapped_columns) == (3, 5, 2, 2, 1)
    assert r.summary()['populated_cells'] == 11
    assert r.summary()['blank_cells'] == 4
    assert r.can_export is False
    assert ui.enhanced_report_is_verified(processed['enhanced_integrity_report'])
    assert not ui.exports_are_available(processed)


def test_export_types_and_linkage(exported):
    imported, reported = exported['import_export'], exported['report_export']
    wb = load_workbook(BytesIO(imported.import_file.content))
    try:
        assert list(wb.active.values) == [('Code', 'Amount', 'Company', 'Active', 'Remarks'),
            ('0001', 0, SECRET, False, None), ('0002', None, SECRET, False, None), ('0003', 2.5, SECRET, False, None)]
        assert type(wb.active['B2'].value) is int
        assert type(wb.active['D2'].value) is bool
    finally:
        wb.close()
    assert imported.written_cells == 11
    assert imported.verified_cells == 15
    assert reported.report.import_checksum == imported.import_file.checksum
    audit = load_workbook(BytesIO(reported.report_file.content))
    try:
        assert len(audit.sheetnames) == 10
        assert all(SECRET not in str(c) for ws in audit for row in ws.values for c in row)
        assert all(c != '0001' for ws in audit for row in ws.values for c in row)
    finally:
        audit.close()


@pytest.mark.parametrize('name', ['source.xlsx', 'template.xlsx', 'mapping.xlsx', 'same.xlsx'])
def test_filename_conflicts(processed, name):
    processed['import_filename'] = name
    processed['report_filename'] = 'same.xlsx'
    assert not ui.generate_verified_enhanced_files(processed, warnings_acknowledged=True)
    assert processed['import_export'] is None and processed['report_export'] is None


def test_report_failure_releases_neither_file(processed, monkeypatch):
    def fail(**kwargs):
        raise RuntimeError(SECRET)
    monkeypatch.setattr(ui, 'export_enhanced_migration_report', fail)
    assert not ui.generate_verified_enhanced_files(processed, warnings_acknowledged=True)
    assert processed['import_export'] is None and processed['report_export'] is None
    assert SECRET not in processed['export_error']
    assert not ui.exports_are_available(processed)


@pytest.mark.parametrize('field', ['import_export', 'report_export'])
def test_missing_half_blocks_download(exported, field):
    exported[field] = None
    assert not ui.exports_are_available(exported)


def test_wrong_export_counts_block_download(exported):
    exported['import_export'] = replace(exported['import_export'], written_cells=999)
    assert not ui.exports_are_available(exported)


def test_filename_change_blocks_old_pair(exported):
    exported['import_filename'] = 'changed.xlsx'
    assert not ui.exports_are_available(exported)


@pytest.mark.parametrize('change', ['configuration', 'worksheet', 'workbook', 'edit', 'mode'])
def test_invalidation(exported, change):
    if change == 'configuration':
        ui.update_configuration(exported, {'case_sensitive_headers': False})
    elif change == 'worksheet':
        ui.update_worksheet_settings(exported, 'source', exported['roles']['source']['sheet_name'], 1, 3)
    elif change == 'workbook':
        ui.store_uploaded_workbook(exported, 'source', 'new.xlsx', workbook([('code', 'amount'), ('X', 1)]))
    elif change == 'mode':
        ui.update_configuration(exported, {'mapping_mode': ui.MAPPING_MODE_STANDARD})
    else:
        ui.return_to_input_editing(exported)
    for key in ('result', 'enhanced_integrity_report', 'enhanced_preview_plan', 'import_export', 'report_export', 'input_signature', 'export_signature'):
        assert exported[key] is None
    assert not ui.exports_are_available(exported)


def test_direct_stale_signature_blocks_result(processed):
    processed['configuration']['case_sensitive_headers'] = False
    assert not ui.enhanced_context_is_current(processed)


class Recorder:
    def __init__(self, session=None):
        self.session_state = {} if session is None else session
        self.events = []
    def columns(self, count):
        return [self] * count
    def __getattr__(self, name):
        def record(*args, **kwargs):
            self.events.append((name, tuple(str(a) for a in args)))
            if name == 'number_input':
                return kwargs.get('value', 1)
        return record


def test_preview_renderer_hides_values(state, monkeypatch):
    assert ui.validate_enhanced_mapping_preview(state)
    recorder = Recorder()
    monkeypatch.setattr(ui, 'st', recorder)
    ui.render_enhanced_mapping_preview(state)
    assert any(name == 'dataframe' for name, _ in recorder.events)
    assert SECRET not in str(recorder.events)


def test_local_reset_preserves_other_session(exported, monkeypatch):
    session = {ui.STATE_KEY: exported, 'unrelated_test_key': 'keep'}
    monkeypatch.setattr(ui, 'st', Recorder(session))
    ui.reset_general_migration_session()
    assert session['unrelated_test_key'] == 'keep'
    assert session[ui.STATE_KEY]['result'] is None
    assert session[ui.STATE_KEY]['configuration']['mapping_mode'] == ui.MAPPING_MODE_STANDARD
    assert not ui.exports_are_available(session[ui.STATE_KEY])


@pytest.fixture
def application():
    import app
    return app


def test_app_privacy_and_global_reset(application, exported, monkeypatch):
    session = {ui.STATE_KEY: exported, 'synthetic_old_widget': SECRET}
    monkeypatch.setattr(application, 'st', Recorder(session))
    status = application.get_general_session_status()
    assert status['uploaded_workbooks'] == 3
    assert status['loaded_worksheets'] == 3
    assert status['working_data_detected'] and status['generated_export_available']
    assert SECRET not in str(status)
    application.clear_all_session_data()
    assert 'synthetic_old_widget' not in session
    assert not application.get_general_session_status()['working_data_detected']
    assert session[ui.STATE_KEY]['configuration']['mapping_mode'] == ui.MAPPING_MODE_STANDARD


def test_app_validation_renderer(application, processed, monkeypatch):
    recorder = Recorder()
    monkeypatch.setattr(application, 'st', recorder)
    application.render_enhanced_validation_summary(processed)
    assert any(name == 'success' for name, _ in recorder.events)
    assert any(name == 'dataframe' for name, _ in recorder.events)
    assert SECRET not in str(recorder.events)
    processed['input_signature'] = None
    recorder.events.clear()
    application.render_enhanced_validation_summary(processed)
    assert not any(name == 'success' for name, _ in recorder.events)


def test_app_dashboard_current_and_stale(application, processed, monkeypatch):
    recorder = Recorder({ui.STATE_KEY: processed})
    monkeypatch.setattr(application, 'st', recorder)
    for name in ('render_page_header', 'render_quick_actions', 'render_dashboard_metrics',
                 'render_matching_statistics', 'render_matching_chart', 'render_comparison_dashboard', 'render_recent_activity'):
        monkeypatch.setattr(application, name, lambda *a, **k: None)
    monkeypatch.setattr(application, 'get_dashboard_statistics', lambda: {})
    application.render_dashboard()
    assert ('metric', ('Static columns', '2/5')) in recorder.events
    processed['input_signature'] = None
    recorder.events.clear()
    application.render_dashboard()
    assert not any(name == 'metric' for name, _ in recorder.events)
