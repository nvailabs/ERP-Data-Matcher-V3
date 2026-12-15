"""Standalone Data Comparison UI; integration with app.py is a later phase.

All comparison, authorization and export logic belongs to core.data_comparison.
No shared cache, database, automatic workbook saves or application log files.
"""
from __future__ import annotations

from dataclasses import replace
from decimal import Decimal
from enum import Enum
from hashlib import sha256
from itertools import islice
from pathlib import Path
import sys

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

# Support direct Streamlit execution of this page as well as future app import.
if __name__ == "__main__":
    root = str(Path(__file__).resolve().parents[1])
    if root not in sys.path:
        sys.path.insert(0, root)

from core.data_comparison.models import (
    AggregationMethod, ColumnDefinition, ColumnPair, ComparisonConfig,
    ComparisonMode, FieldComparisonRule, MappingStatus, FieldStatus, MatchStatus,
    ValueComparisonType, ValidationSeverity,
)
from core.data_comparison.excel_reader import (
    inspect_workbook, inspect_worksheet_columns,
)
from core.data_comparison.column_mapper import (
    build_column_mapping_plan, get_mapping_plan_preview,
    get_mapping_findings_preview,
)
from core.data_comparison.comparison_engine import (
    load_comparison_workbooks, prepare_comparison,
    prepare_transaction_selection, get_available_transactions,
    execute_prepared_comparison,
    get_comparison_record_preview, get_field_difference_preview,
    get_unassigned_record_preview, get_unselected_record_preview,
    get_comparison_transaction_preview, get_comparison_aggregate_preview,
    get_comparison_aggregate_audit_preview, get_comparison_findings_preview,
)
from core.data_comparison.validator import (
    VerificationSource, ComparisonProvenance, certify_comparison,
    get_verification_summary, get_integrity_check_preview,
)
from core.data_comparison.comparison_report import (
    generate_comparison_report, get_report_summary,
)
from core.data_comparison.value_comparator import parse_numeric_text
from core.privacy_manager import configure_private_logging, verify_private_logging

STATE_KEY = "data_comparison_state"
RESET_GENERATION_KEY = "data_comparison_reset_generation"
PREFIX = "data_comparison_ui_"
MAX_UPLOAD_BYTES = 200 * 1024 * 1024
PREVIEW_LIMIT = 1000


def create_initial_state():
    return {"inspections": {}, "headers": {}, "input_key": None,
            "workbooks": None, "provenance": None, "selection_key": None,
            "selection": None, "result_key": None, "execution": None,
            "outcome": None, "artifact": None}


def initialize_session_state():
    if STATE_KEY not in st.session_state:
        st.session_state[STATE_KEY] = create_initial_state()
    if RESET_GENERATION_KEY not in st.session_state:
        st.session_state[RESET_GENERATION_KEY] = 0
    return st.session_state[STATE_KEY]


def widget_key(name):
    return f"{PREFIX}{st.session_state[RESET_GENERATION_KEY]}_{name}"


def digest(value):
    return sha256(repr(value).encode("utf-8")).hexdigest()


def invalidate_results():
    state = initialize_session_state()
    for name in ("result_key", "execution", "outcome", "artifact"):
        state[name] = None


def invalidate_inputs():
    state = initialize_session_state()
    invalidate_results()
    for name in ("input_key", "workbooks", "provenance", "selection_key", "selection"):
        state[name] = None


def clear_comparison_session():
    generation = st.session_state.get(RESET_GENERATION_KEY, 0)
    for key in list(st.session_state.keys()):
        if key == STATE_KEY or key.startswith(PREFIX):
            del st.session_state[key]
    st.session_state[RESET_GENERATION_KEY] = generation + 1
    st.session_state[STATE_KEY] = create_initial_state()


def safe_error(stage, error):
    # Never expose exception messages, source values or local paths.
    st.error(f"{stage} failed. Review workbook settings and try again. "
             f"Error category: {type(error).__name__}.")


def label(value):
    return value.value if isinstance(value, Enum) else str(value)


def display_value(value):
    if value is None:
        return "[blank]"
    if isinstance(value, Enum):
        return str(value.value)
    if isinstance(value, str):
        return value if value else '[empty text]'
    if isinstance(value, dict):
        return repr(value)
    return str(value)


def display_rows(rows, limit=PREVIEW_LIMIT):
    """Avoid Arrow/Pandas numeric inference for exact financial values."""
    iterator = iter(rows)
    data = list(islice(iterator, limit + 1))
    truncated = len(data) > limit
    data = data[:limit]
    if not data:
        st.info("No records in this view.")
        return
    st.dataframe([{str(k): display_value(v) for k, v in row.items()}
                  for row in data], hide_index=True, width="stretch")
    st.caption(f"Showing {len(data):,} rows" +
               (f" (preview limited to {limit:,})." if truncated or len(data) == limit else "."))


def cell_display(cell):
    if cell.raw_numeric_text is not None:
        return cell.raw_numeric_text
    return display_value(cell.value)


def column_label(column):
    return f"{get_column_letter(column.excel_column)} | {column.name or '[blank header]'}"


def select_column(title, columns, key, index=0):
    positions = {c.excel_column: c for c in columns}
    if not positions:
        raise ValueError("No columns")
    return st.selectbox(title, list(positions), index=None if index is None else min(index, len(positions)-1),
                        format_func=lambda p: column_label(positions[p]),
                        key=widget_key(key), on_change=invalidate_results)


def inspect_columns(source):
    result = inspect_worksheet_columns(source.content, source.filename,
                                      source.sheet_name, source.header_row,
                                      source.data_start_row)
    # Accept the column tuple or a model exposing the same column tuple.
    columns = getattr(result, "columns", result)
    columns = tuple(columns)
    if not columns or not all(isinstance(c, ColumnDefinition) for c in columns):
        raise TypeError("Unexpected worksheet column inspection result")
    return columns


def upload_source(role, state):
    st.markdown(f"**{role} workbook**")
    upload = st.file_uploader(f"Select {role.lower()} Excel", type=["xlsx", "xlsm"],
                              key=widget_key(f"upload_{role}"),
                              on_change=invalidate_inputs)
    if upload is None:
        state["inspections"].pop(role, None)
        state["headers"].pop(role, None)
        return None, ()
    if not 0 < upload.size <= MAX_UPLOAD_BYTES:
        raise ValueError("Upload size outside limit")
    content = upload.getvalue()
    file_key = (upload.name, sha256(content).hexdigest())
    cached = state["inspections"].get(role)
    if cached is None or cached[0] != file_key:
        state["headers"].pop(role, None)
        state["inspections"][role] = (file_key, inspect_workbook(content, upload.name))
    inspection = state["inspections"][role][1]
    prefix = f"{role}_{digest(file_key)}"
    if len(inspection.sheet_names) == 1:
        sheet = inspection.sheet_names[0]
        st.caption(f"Worksheet: {sheet}")
    else:
        sheet = st.selectbox("Worksheet", inspection.sheet_names,
                             key=widget_key(prefix + "_sheet"), on_change=invalidate_inputs)
    with st.expander(f"Advanced settings — {role} file"):
        header = int(st.number_input("Header row", 1, 1048575, 1, step=1,
                                     key=widget_key(prefix + "_header"), on_change=invalidate_inputs))
        first = int(st.number_input("First data row", header + 1, 1048576, header + 1,
                                    step=1, key=widget_key(prefix + f"_first_{header}"),
                                    on_change=invalidate_inputs))
    if first <= header:
        raise ValueError("First data row must follow header")
    source = VerificationSource(content, upload.name, sheet, header, first)
    header_key = (file_key, sheet, header, first)
    cached = state["headers"].get(role)
    if cached is None or cached[0] != header_key:
        state["headers"][role] = (header_key, inspect_columns(source))
    return source, state["headers"][role][1]


def source_key(source):
    return (source.filename, source.fingerprint, source.sheet_name,
            source.header_row, source.data_start_row)


def load_inputs(state, old, new, mapping, old_col, new_col):
    key = (source_key(old), source_key(new), source_key(mapping), old_col, new_col)
    if state["input_key"] != key:
        invalidate_inputs()
        with st.spinner("Reading original Excel data..."):
            workbooks = load_comparison_workbooks(
                old.content, old.filename, old.sheet_name,
                new.content, new.filename, new.sheet_name,
                mapping.content, mapping.filename, mapping.sheet_name,
                old_header_row=old.header_row, old_data_start_row=old.data_start_row,
                new_header_row=new.header_row, new_data_start_row=new.data_start_row,
                mapping_header_row=mapping.header_row,
                mapping_data_start_row=mapping.data_start_row,
                mapping_old_column=old_col, mapping_new_column=new_col)
        state["workbooks"] = workbooks
        state["provenance"] = ComparisonProvenance(old, new, mapping, old_col, new_col)
        state["input_key"] = key
    return state["workbooks"]


def mapping_plan(workbooks, config):
    return build_column_mapping_plan(workbooks.old_data, workbooks.new_data,
                                     workbooks.mapping_data, config)


def render_mapping(plan, config):
    st.markdown("**Columns to compare (from Mapping Excel)**")
    st.caption(f"{plan.resolved_count:,} resolved · {plan.unresolved_count:,} unresolved · {plan.error_count:,} errors")
    rows = [{"Old column": m.old_column.name, "New column": m.new_column.name}
            for m in plan.mappings if m.status == MappingStatus.RESOLVED
            and m.old_column is not None and m.new_column is not None]
    # Display only authorized mapped pairs. Identity fields may be selected
    # independently, but never add them as new comparison mappings.
    unique = list({(r["Old column"], r["New column"]): r for r in rows}.values())
    if unique:
        with st.expander("View mapped columns", expanded=len(unique) <= 8):
            display_rows(unique)
    if plan.unresolved_count or plan.error_count or not plan.can_compare:
        with st.expander("Mapping issues — review required", expanded=True):
            display_rows(get_mapping_plan_preview(plan, config))
            display_rows(get_mapping_findings_preview(plan))


def resolved_pairs(plan):
    return tuple(dict.fromkeys(
        (m.old_column.excel_column, m.new_column.excel_column)
        for m in plan.mappings
        if m.status == MappingStatus.RESOLVED and m.old_column is not None
        and m.new_column is not None))


def render_configuration(workbooks, provenance, key):
    st.subheader("2. Select matching fields")
    st.caption("Choose the ID that identifies the same record or transaction in both files. Only mapped columns are compared.")
    old, new = workbooks.old_data, workbooks.new_data
    left, right = st.columns(2)
    with left:
        old_primary = select_column("Old Excel matching field", old.columns, key + "_op", index=None)
    with right:
        new_primary = select_column("New Excel matching field", new.columns, key + "_np", index=None)
    if old_primary is None or new_primary is None:
        st.info("Select one matching field from each workbook.")
        return None
    mode = st.radio("Comparison mode", list(ComparisonMode), format_func=label,
                    horizontal=True, key=widget_key(key+"_mode"), on_change=invalidate_results)
    with st.expander("Advanced Settings — optional"):
        st.caption("Default: exact matching, zero tolerance, strict mapping and no inherited IDs. Numeric text is not automatically converted to a number.")
        inherit_old = st.checkbox("Inherit blank old voucher IDs", key=widget_key(key+"_io"), on_change=invalidate_results)
        inherit_new = st.checkbox("Inherit blank new voucher IDs", key=widget_key(key+"_in"), on_change=invalidate_results)
        strict_headers = st.checkbox("Case-sensitive column headers", value=True, key=widget_key(key+"_case"), on_change=invalidate_results)
        trim = st.checkbox("Ignore surrounding header whitespace", key=widget_key(key+"_trim"), on_change=invalidate_results)
        primary_type = st.selectbox("Matching field comparison type", list(ValueComparisonType), format_func=label,
                                   key=widget_key(key+"_pt"), on_change=invalidate_results)
        require_all = st.checkbox("Require all mapping rows to resolve", value=True,
                                  key=widget_key(key+"_strict_mapping"), on_change=invalidate_results)
        primary = ColumnPair(old_primary, new_primary, primary_type)
        base = ComparisonConfig(mode=ComparisonMode.SHEET, primary_key=primary,
                                mapping_old_column=provenance.mapping_old_column,
                                mapping_new_column=provenance.mapping_new_column,
                                inherit_old_parent_id=inherit_old, inherit_new_parent_id=inherit_new,
                                case_sensitive_headers=strict_headers, trim_header_whitespace=trim)
        plan = mapping_plan(workbooks, base)
        pairs = resolved_pairs(plan)
        primary_key = (old_primary, new_primary)
        names = {p: f"{column_label(old.get_column(p[0]))} → {column_label(new.get_column(p[1]))}" for p in pairs}
        pair_key = key + digest((base, pairs))
        options = [p for p in pairs if p[0] != old_primary and p[1] != new_primary]
        item = st.selectbox("Optional item identity", [None, *options],
                            format_func=lambda p: "Not configured" if p is None else names[p],
                            key=widget_key(pair_key+"_item"), on_change=invalidate_results)
        line_pairs = st.multiselect("Optional composite line identity",
                                    [p for p in options if p != item],
                                    format_func=lambda p: names[p],
                                    key=widget_key(pair_key+digest(item)+"_lines"), on_change=invalidate_results)
        base = replace(base, item_key=ColumnPair(*item) if item is not None else None,
                       line_identity_columns=tuple(ColumnPair(*p) for p in line_pairs))
        identity_pairs = {primary_key, item, *line_pairs}
        available = [p for p in pairs if p not in identity_pairs]
        rules_key = pair_key + digest((item, tuple(line_pairs), mode))
        chosen = st.multiselect("Mapped fields requiring custom comparison / aggregation rules", available,
                                format_func=lambda p: names[p], key=widget_key(rules_key+"_fields"),
                                on_change=invalidate_results)
        rules = []
        for p in chosen:
            field_key = rules_key + digest(p)
            st.markdown("---")
            st.text(names[p])
            kind = st.selectbox("Comparison type", list(ValueComparisonType), format_func=label,
                                key=widget_key(field_key+"_type"), on_change=invalidate_results)
            tolerance = Decimal("0")
            if kind == ValueComparisonType.NUMERIC:
                text = st.text_input("Exact decimal tolerance", value="0", key=widget_key(field_key+"_tol"),
                                     on_change=invalidate_results)
                tolerance = parse_numeric_text(text)
                if tolerance < 0:
                    raise ValueError("Negative tolerance")
            method = AggregationMethod.NONE
            if mode == ComparisonMode.VOUCHER:
                methods = [AggregationMethod.NONE, AggregationMethod.COUNT, AggregationMethod.CONSISTENT_VALUE]
                if kind == ValueComparisonType.NUMERIC:
                    methods.append(AggregationMethod.SUM)
                method = st.selectbox("Voucher aggregation", methods, format_func=label,
                                      key=widget_key(field_key+digest(kind)+"_agg"), on_change=invalidate_results)
            rules.append(FieldComparisonRule(ColumnPair(*p, comparison_type=kind), tolerance, method))
    selection_rules = tuple(replace(r, aggregation_method=AggregationMethod.NONE) for r in rules)
    selection_config = replace(base, field_rules=selection_rules)
    plan = mapping_plan(workbooks, selection_config)
    render_mapping(plan, selection_config)
    if not plan.can_compare or (require_all and plan.unresolved_count):
        st.error("Mapping is blocked. Correct the mapping workbook or review Advanced Settings.")
        return None
    if plan.unresolved_count:
        st.warning("Partial mapping: unresolved fields are excluded. Review the mapping issues.")
    if mode == ComparisonMode.SHEET:
        return selection_config, require_all
    state = initialize_session_state()
    selection_key = (state["input_key"], selection_config, require_all)
    if state["selection_key"] != selection_key:
        state["selection"] = None
        state["selection_key"] = None
        with st.spinner("Preparing voucher identities..."):
            state["selection"] = prepare_transaction_selection(workbooks, selection_config, require_all_mappings=require_all)
        state["selection_key"] = selection_key
    search = st.text_input("Search voucher ID", key=widget_key(key+"_voucher_search"), on_change=invalidate_results)
    transactions = get_available_transactions(state["selection"], search=search)
    identities = {row["Identity"]: row for row in transactions}
    if not identities:
        st.info("No vouchers match the current search.")
        return None
    identity = st.selectbox("Voucher", [None, *identities],
                            format_func=lambda i: "Select a voucher" if i is None else
                            f"{identities[i]['Label']} ({identities[i]['Typed Label']}) | Old: {identities[i]['Old Records']} | New: {identities[i]['New Records']}",
                            key=widget_key(key+digest((selection_config, search))+"_voucher"), on_change=invalidate_results)
    if identity is None:
        return None
    return replace(base, mode=ComparisonMode.VOUCHER, selected_identity=identity, field_rules=tuple(rules)), require_all


def render_original_preview(workbook):
    def rows():
        for record in workbook.records:
            row = {"Excel row": record.excel_row}
            for column, cell in zip(workbook.columns, record.cells, strict=True):
                row[column_label(column)] = cell_display(cell)
            yield row
    display_rows(rows(), limit=100)


def build_row_comparison(workbooks, config, plan, matches, show_unmapped=False):
    """Build display-only pairs from backend matches; never rematch records."""
    old, new = workbooks.old_data, workbooks.new_data
    primary = (config.primary_key.old_excel_column, config.primary_key.new_excel_column)
    mapped = resolved_pairs(plan)
    pairs = tuple(dict.fromkeys((primary, *mapped)))
    fields = []
    for o, n in pairs:
        title = f"{column_label(old.get_column(o))} / {column_label(new.get_column(n))}"
        fields.append((title, o, n))
    if show_unmapped:
        used_old = {o for o, _ in pairs}
        used_new = {n for _, n in pairs}
        fields.extend((f"Old only: {column_label(c)}", c.excel_column, None)
                      for c in old.columns if c.excel_column not in used_old)
        fields.extend((f"New only: {column_label(c)}", None, c.excel_column)
                      for c in new.columns if c.excel_column not in used_new)
    headers = ["Pair", "Source", "Excel row", "Status", *[f[0] for f in fields]]
    rows, styles = [], []
    status_colors = {
        FieldStatus.MISMATCHED: "background-color: #fecaca; color: #7f1d1d; font-weight: bold;",
        FieldStatus.WITHIN_TOLERANCE: "background-color: #fef3c7; color: #78350f;",
        FieldStatus.NOT_COMPARABLE: "background-color: #ede9fe; color: #4c1d95;",
    }
    absent_style = "background-color: #e5e7eb; color: #374151;"
    for number, match in matches:
        # Field statuses come exclusively from the verified comparison engine.
        highlights = {(f.old_column.excel_column, f.new_column.excel_column):
                      status_colors.get(f.status, "") for f in match.fields}
        for side, grouped, workbook in (("Old", match.old_record, old),
                                         ("New", match.new_record, new)):
            record = grouped.record if grouped is not None else None
            status = label(match.status)
            if record is None:
                status += " — no paired row"
            values = [str(number), side, str(record.excel_row) if record else "—", status]
            colors = ["", "", "", ""]
            if record is None:
                colors = [absent_style] * 4
            elif match.status in (MatchStatus.MISSING_IN_NEW, MatchStatus.EXTRA_IN_NEW):
                colors[3] = "background-color: #fef3c7; color: #78350f;"
            elif match.status in (MatchStatus.AMBIGUOUS, MatchStatus.NOT_COMPARABLE):
                colors[3] = status_colors[FieldStatus.NOT_COMPARABLE]
            for _, o, n in fields:
                position = o if side == "Old" else n
                if record is None or position is None:
                    values.append("—")
                    colors.append(absent_style if record is None else "")
                else:
                    values.append(cell_display(workbook.get_cell(record, position)))
                    colors.append(highlights.get((o, n), ""))
            rows.append(values)
            styles.append(colors)
    return headers, rows, styles


def render_row_comparison(execution, result, config_key):
    st.markdown("**Compare Old and New rows**")
    st.caption("Each numbered pair contains the original Old and New Excel rows. "
               "Red = mismatch; amber = within tolerance; purple = not comparable. "
               "Gray indicates an absent counterpart. Ambiguous rows are never paired by the UI.")
    key = widget_key("row_compare_" + digest(config_key))
    left, right = st.columns(2)
    with left:
        selected = st.selectbox("Show records", ["All differences", "Mismatched", "Missing in New",
                                "Extra in New", "Ambiguous", "Not Comparable", "Within Tolerance", "All records"],
                                key=key + "_filter")
    with right:
        show_unmapped = st.checkbox("Show all original columns", key=key + "_all_columns",
                                    help="Unmapped columns are displayed for reference only and are never compared.")
    matches = [(i, m) for i, m in enumerate(result.record_matches, 1)
               if selected == "All records" or
               (selected == "All differences" and m.status != MatchStatus.MATCHED) or
               label(m.status) == selected]
    if not matches:
        st.info("No records in this view.")
        return
    # Keep pairs together and limit the size of each rendered page.
    width = (len(execution.workbooks.old_data.columns) + len(execution.workbooks.new_data.columns)
             if show_unmapped else len(resolved_pairs(result.mapping_plan)) + 1)
    page_size = max(1, min(25, 10000 // max(1, 2 * (width + 4))))
    page_count = (len(matches) + page_size - 1) // page_size
    page = 1
    if page_count > 1:
        page = int(st.number_input("Results page", min_value=1, max_value=page_count, value=1,
                                   step=1, key=key + digest((selected, show_unmapped, page_count))))
    start = (page - 1) * page_size
    headers, rows, styles = build_row_comparison(execution.workbooks, result.config,
                                                 result.mapping_plan, matches[start:start + page_size],
                                                 show_unmapped)
    frame = pd.DataFrame(rows, columns=headers, dtype=str)
    style_frame = pd.DataFrame(styles, columns=headers, index=frame.index)
    st.dataframe(frame.style.apply(lambda _: style_frame, axis=None), hide_index=True, width="stretch")
    st.caption(f"Showing comparison outcomes {start + 1:,}–{min(start + page_size, len(matches)):,} "
               f"of {len(matches):,}. Original Excel row numbers are shown. "
               "Unassigned and unselected records remain available in their separate views.")


def render_results(state, config_key):
    execution, outcome = state["execution"], state["outcome"]
    if state["result_key"] != config_key or execution is None or outcome is None:
        return
    result = outcome.result
    st.subheader("Comparison results")
    st.write("Comparison status:", label(outcome.status))
    metrics = [("Matched", result.matched_records), ("Mismatched", result.mismatched_records),
               ("Missing in New", result.missing_records), ("Extra in New", result.extra_records),
               ("Old original rows", execution.workbooks.old_record_count),
               ("New original rows", execution.workbooks.new_record_count)]
    columns = st.columns(3)
    for i, (name, count) in enumerate(metrics):
        columns[i % 3].metric(name, f"{count:,}")
    st.caption(f"Ambiguous: {result.ambiguous_records:,} · Not comparable: {result.not_comparable_records:,} · "
               f"Within tolerance: {result.within_tolerance_records:,} · "
               f"Unassigned: {len(result.old_unassigned_records)+len(result.new_unassigned_records):,} · "
               f"Unselected: {len(execution.old_unselected_records)+len(execution.new_unselected_records):,}")
    st.caption("Match counts represent comparison outcomes, not a count of original physical rows.")
    with st.expander("Original record accounting"):
        display_rows([
            {"Source": "Old", "Original": execution.workbooks.old_record_count,
             "Compared": result.old_compared_records, "Unassigned": len(result.old_unassigned_records),
             "Unselected": len(execution.old_unselected_records), "Accounted": execution.old_original_accounted_records},
            {"Source": "New", "Original": execution.workbooks.new_record_count,
             "Compared": result.new_compared_records, "Unassigned": len(result.new_unassigned_records),
             "Unselected": len(execution.new_unselected_records), "Accounted": execution.new_original_accounted_records},
        ])
    st.markdown("**Independent integrity verification**")
    report = outcome.report
    st.metric("Integrity checks", f"{report.passed_checks}/{report.total_checks}")
    if outcome.integrity_verified:
        st.success("Independent integrity verification passed. Differences may still exist.")
    else:
        st.error("Independent integrity verification failed. Export is blocked.")
    with st.expander("Integrity check details", expanded=not outcome.integrity_verified):
        display_rows(get_integrity_check_preview(report))
        display_rows([get_verification_summary(outcome)])
    view = st.selectbox("Detailed results", ["Compare Old and New rows", "Field differences", "Record matches", "Transactions",
                         "Unassigned records", "Unselected records", "Voucher totals", "Aggregate audit",
                         "Validation findings", "Old original records", "New original records"],
                        key=widget_key("view_"+digest(config_key)))
    if view == "Compare Old and New rows":
        render_row_comparison(execution, result, config_key)
    elif view == "Transactions":
        display_rows(get_comparison_transaction_preview(execution))
    elif view == "Record matches":
        only = st.checkbox("Differences only", value=True, key=widget_key("records_diff"))
        display_rows(get_comparison_record_preview(execution, differences_only=only,
                                                   limit=PREVIEW_LIMIT))
    elif view == "Field differences":
        include = st.checkbox("Include matched fields", key=widget_key("include_matched"))
        display_rows(get_field_difference_preview(execution, include_matched=include,
                                                 limit=PREVIEW_LIMIT))
    elif view == "Unassigned records":
        display_rows(get_unassigned_record_preview(execution, limit=PREVIEW_LIMIT))
    elif view == "Unselected records":
        display_rows(get_unselected_record_preview(execution, limit=PREVIEW_LIMIT))
    elif view == "Voucher totals":
        display_rows(get_comparison_aggregate_preview(execution))
    elif view == "Aggregate audit":
        display_rows(get_comparison_aggregate_audit_preview(execution))
    elif view == "Validation findings":
        severity = st.selectbox("Severity", [None, *ValidationSeverity],
                                format_func=lambda s: "All" if s is None else label(s),
                                key=widget_key("severity"))
        display_rows(get_comparison_findings_preview(execution, severity=severity))
    elif view == "Old original records":
        render_original_preview(execution.workbooks.old_data)
    elif view == "New original records":
        render_original_preview(execution.workbooks.new_data)
    st.caption("Previews are limited. The verified report includes complete original record accounting.")
    st.subheader("Excel comparison report")
    if not outcome.can_export_report:
        state["artifact"] = None
        st.info("Export unavailable for this result.")
        return
    st.warning("The report contains all original rows and columns from both workbooks, including "
               "unmapped data and unselected vouchers. Treat the downloaded file as confidential.")
    acknowledged = st.checkbox("I understand the report contains complete original data.",
                                key=widget_key("export_ack_"+digest(config_key)))
    if not acknowledged:
        state["artifact"] = None
        return
    if st.button("Generate verified Excel report", type="primary", key=widget_key("generate")):
        state["artifact"] = None
        try:
            with st.spinner("Fresh authorization, report generation and reopen verification..."):
                artifact = generate_comparison_report(execution, state["provenance"], result)
            if not artifact.reopen_verified:
                raise ValueError("Unverified report")
            state["artifact"] = artifact
        except Exception as error:
            safe_error("Excel report generation", error)
    artifact = state["artifact"]
    if artifact is not None and artifact.reopen_verified and state["result_key"] == config_key:
        st.success("Report generated and independently reopened for verification.")
        with st.expander("Report verification details"):
            display_rows([get_report_summary(artifact)])
        st.download_button("Download verified Excel", data=artifact.content,
                           file_name=artifact.filename, mime=artifact.mime_type,
                           key=widget_key("download_"+artifact.fingerprint), on_click="ignore")


def render_data_comparison():
    state = initialize_session_state()
    st.title("Data Comparison")
    st.caption("Upload Old, New and Mapping Excel files. Select matching fields and compare mapped columns only.")
    st.button("Clear comparison session", key=widget_key("clear"),
              on_click=clear_comparison_session)
    try:
        st.subheader("1. Upload Excel files")
        cols = st.columns(3)
        with cols[0]:
            old, old_columns = upload_source("Old", state)
        with cols[1]:
            new, new_columns = upload_source("New", state)
        with cols[2]:
            mapping, map_columns = upload_source("Mapping", state)
        if old is None or new is None or mapping is None:
            invalidate_inputs()
            st.info("Upload all three workbooks to continue.")
            return
        map_key = digest(source_key(mapping))
        if len(map_columns) < 2:
            invalidate_inputs()
            st.error("Mapping Excel must contain two columns: old header names and new header names.")
            return
        with st.expander("Advanced settings — Mapping columns (default A and B)"):
            a, b = st.columns(2)
            with a:
                old_col = select_column("Mapping: Old header column", map_columns, map_key+"_old")
            with b:
                new_col = select_column("Mapping: New header column", map_columns, map_key+"_new", index=1)
        st.caption("Mapping Excel: " + get_column_letter(old_col) + " → " + get_column_letter(new_col))
        if old_col == new_col:
            invalidate_inputs()
            st.error("Select two different mapping columns.")
            return
        workbooks = load_inputs(state, old, new, mapping, old_col, new_col)
        a, b, c = st.columns(3)
        a.metric("Old original rows", workbooks.old_record_count)
        b.metric("New original rows", workbooks.new_record_count)
        c.metric("Mapping rows", workbooks.mapping_data.mapping_count)
        with st.expander("Original data previews (first 100 rows each)"):
            st.write("Old")
            render_original_preview(workbooks.old_data)
            st.write("New")
            render_original_preview(workbooks.new_data)
        configured = render_configuration(workbooks, state["provenance"], digest(state["input_key"]))
        if configured is None:
            invalidate_results()
            return
        config, require_all = configured
        config_key = (state["input_key"], config, require_all)
        if state["result_key"] != config_key:
            invalidate_results()
        st.subheader("3. Compare data")
        if st.button("Run Data Comparison", type="primary",
                     key=widget_key("run")):
            invalidate_results()
            with st.spinner("Comparing and independently verifying original data..."):
                preparation = prepare_comparison(workbooks, config, require_all_mappings=require_all)
                execution = execute_prepared_comparison(preparation)
                outcome = certify_comparison(execution, state["provenance"])
            state["execution"] = execution
            state["outcome"] = outcome
            state["result_key"] = config_key
        render_results(state, config_key)
    except Exception as error:
        invalidate_results()
        safe_error("Data Comparison", error)


def main():
    st.set_page_config(page_title="Data Comparison — Standalone", layout="wide")
    try:
        configure_private_logging()
        if not verify_private_logging():
            raise RuntimeError("Privacy initialization failed")
    except Exception as error:
        safe_error("Privacy initialization", error)
        return
    render_data_comparison()


if __name__ == "__main__":
    main()
