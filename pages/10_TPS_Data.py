from io import BytesIO

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

import core
from web_ui import (
    dashboard_interactive_metric_grid,
    page,
    report_page_header,
    search_frame,
    table_search,
)


PAGE_SIZE = 250
SUMMARY_COLUMNS = {
    "packaging_supplier": "Packaging supplier",
    "approved_allocation": "Approved allocation",
    "not_approved_allocation": "Not approved allocation",
    "rejected_allocation": "Rejected",
    "escalated_allocation": "Escalated",
    "total_allocation": "Total planned",
    "actual_supply": "Actual supplied",
    "remaining_to_approved": "Remaining to approved allocation",
    "over_approved": "Above approved allocation",
    "remaining_to_total": "Remaining to total plan",
    "over_total": "Above total plan",
    "fulfilment_approved_pct": "Approved fulfilment %",
}
ACTIVE_MEASURES = {
    "approved": ("Approved allocation", "approved_allocation"),
    "not_approved": ("Not approved allocation", "not_approved_allocation"),
    "actual": ("Actual supplied", "actual_supply"),
    "approved_remaining": ("Remaining to approved allocation", "remaining_to_approved"),
    "total_remaining": ("Remaining to total plan", "remaining_to_total"),
}


def clear_tps_suppliers():
    """Clear the native supplier multiselect from the compact header control."""
    st.session_state["tps_supplier_filter"] = []


def _sheet(wb, title, rows):
    ws = wb.create_sheet(title)
    if not rows:
        ws.append(["No data for the selected filters"])
        return
    headers = list(rows[0])
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="173B6D")
    for item in rows:
        ws.append([item.get(header) for header in headers])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column in ws.columns:
        letter = column[0].column_letter
        ws.column_dimensions[letter].width = min(
            45, max(11, max(len(str(cell.value or "")) for cell in column) + 2)
        )


def cached_workbook(con, namespace, key_parts, sheets):
    key = core.cache_key(namespace, core.data_revision(con), *key_parts)
    cached = core.cache_get(con, key)
    if cached is not None:
        return cached
    wb = Workbook()
    wb.remove(wb.active)
    for title, rows in sheets:
        _sheet(wb, title, rows)
    output = BytesIO()
    wb.save(output)
    value = output.getvalue()
    core.cache_set(con, key, namespace, value, max_entries=30)
    return value


def density_records(con, suppliers, start, end, approval, limit=None):
    rows = []
    for supplier in suppliers or [None]:
        remaining = None if limit is None else max(limit - len(rows), 0)
        if remaining == 0:
            break
        rows.extend(core.density_rows(
            con, supplier, start, end, limit=remaining, approval=approval
        ))
    return rows


def tracker_records(con, start, end, suppliers):
    return [{
        "Shipment Date": row["shipment_date"],
        "Packaging Supplier": row["packaging_supplier"],
        "Carton Type": row["carton_type"],
        "eBiz Customer Reference #": row["ebiz_customer_ref"],
        "eBiz Sales Order #": row["ebiz_so"],
        "Carton QTY": row["carton_qty"],
        "Source file": row["source_file"],
    } for row in core.tps_tracker_rows(con, start, end, suppliers)]


def summary_records(summary):
    return [{
        SUMMARY_COLUMNS.get(key, key): value
        for key, value in row.items()
        if key not in {"supplier_key", "variance_approved", "variance_total"}
    } for row in summary]


def summary_chart(frame):
    chart = frame[[
        "Packaging supplier", "Approved allocation", "Not approved allocation", "Actual supplied"
    ]].melt("Packaging supplier", var_name="Measure", value_name="Cartons")
    return (
        alt.Chart(chart)
        .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
        .encode(
            x=alt.X("Packaging supplier:N", title=None, sort="-y",
                    axis=alt.Axis(labelAngle=-25, labelLimit=180)),
            xOffset="Measure:N",
            y=alt.Y("Cartons:Q", title="Cartons"),
            color=alt.Color("Measure:N", scale=alt.Scale(
                domain=["Approved allocation", "Not approved allocation", "Actual supplied"],
                range=["#244A78", "#B82046", "#58779E"],
            )),
            tooltip=["Packaging supplier:N", "Measure:N", alt.Tooltip("Cartons:Q", format=",.0f")],
        )
        .properties(height=330)
        .configure_view(stroke=None, fill="#F4F7FB")
        .configure_axis(
            gridColor="#DFE6EF", gridOpacity=1, domain=False, tickSize=0,
            labelColor="#6B7C94", labelFont="Inter", labelFontSize=11,
            titleColor="#6B7C94", titleFont="Inter", titleFontSize=11,
        )
        .configure_legend(
            orient="top", direction="horizontal", symbolType="circle", symbolSize=85,
            labelColor="#53657E", labelFont="Inter", labelFontSize=11,
        )
    )


def tps_filter_styles():
    """Keep TPS filters compact while preserving Streamlit's native widgets."""
    st.html("""
    <style>
    [class*="st-key-manage_filter_tps"] {
      padding:10px 12px !important; margin-bottom:1.5rem !important;
      background:rgba(255,255,255,.46) !important; border:1px solid var(--mc-line) !important;
    }
    [class*="st-key-manage_filter_tps"] > [data-testid="stVerticalBlock"] { gap:.4rem; }
    [class*="st-key-manage_filter_tps"] [data-testid="stHorizontalBlock"] { align-items:center; }
    .mc-tps-filter-label { min-height:36px; display:flex; align-items:center; gap:8px;
      color:var(--mc-navy); font:700 .82rem/1.15 "DM Sans",Arial,sans-serif;
      white-space:nowrap; }
    .mc-tps-filter-label::before { content:""; width:19px; height:19px; flex:0 0 19px;
      background:var(--mc-red); }
    .mc-tps-filter-label--period::before {
      -webkit-mask:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='1.7' stroke-linecap='round' stroke-linejoin='round'%3E%3Crect x='3' y='5' width='18' height='16' rx='2'/%3E%3Cpath d='M16 3v4M8 3v4M3 10h18'/%3E%3C/svg%3E") center/contain no-repeat;
      mask:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='1.7' stroke-linecap='round' stroke-linejoin='round'%3E%3Crect x='3' y='5' width='18' height='16' rx='2'/%3E%3Cpath d='M16 3v4M8 3v4M3 10h18'/%3E%3C/svg%3E") center/contain no-repeat; }
    .mc-tps-filter-label--supplier::before {
      -webkit-mask:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='1.7' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='m12 2 9 5-9 5-9-5 9-5Z'/%3E%3Cpath d='m3 12 9 5 9-5M3 17l9 5 9-5'/%3E%3C/svg%3E") center/contain no-repeat;
      mask:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='1.7' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='m12 2 9 5-9 5-9-5 9-5Z'/%3E%3Cpath d='m3 12 9 5 9-5M3 17l9 5 9-5'/%3E%3C/svg%3E") center/contain no-repeat; }
    .mc-tps-filter-divider { width:1px; height:27px; margin:auto; background:var(--mc-line); }
    .mc-tps-selected-count { min-height:34px; padding:0 10px; display:flex; align-items:center;
      justify-content:center; color:#fff; background:var(--mc-red); border:1px solid var(--mc-red);
      font:700 .78rem/1 "DM Sans",Arial,sans-serif; white-space:nowrap; }
    [class*="st-key-tps_clear_suppliers"] button { width:34px !important; min-width:34px !important;
      min-height:34px !important; height:34px !important; padding:0 !important; color:#fff !important;
      background:var(--mc-red-hover) !important; border-color:var(--mc-red-hover) !important;
      font-size:1.05rem !important; line-height:1 !important; }
    [class*="st-key-tps_clear_suppliers"] button:hover { background:var(--mc-navy) !important;
      border-color:var(--mc-navy) !important; }
    [class*="st-key-tps_comparison_period"] [data-testid="stWidgetLabel"] { display:none; }
    [class*="st-key-tps_comparison_period"] [data-baseweb="input"] > div,
    [class*="st-key-tps_comparison_period"] input { min-height:36px !important; height:36px !important; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelect"] > label { display:none; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelect"] button[aria-label="Clear all"] {
      display:none !important; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"] {
      min-height:0; padding:6px !important; position:relative; align-content:flex-start; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"]:has([data-tag])::before {
      content:"Search packaging supplier..."; position:absolute; z-index:2; top:15px; left:39px;
      color:#7b838c; font:400 .78rem/1 "DM Sans",Arial,sans-serif; pointer-events:none; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"]:has(input:focus)::before {
      opacity:0; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"] input {
      width:100% !important; min-width:100% !important; height:30px; order:1;
      margin:0 0 2px !important; padding:0 8px 0 31px !important; color:var(--mc-ink);
      background-color:#fff; border:1px solid var(--mc-control-line);
      background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%236f7881' stroke-width='1.7' stroke-linecap='round'%3E%3Ccircle cx='11' cy='11' r='7'/%3E%3Cpath d='m20 20-4-4'/%3E%3C/svg%3E");
      background-position:8px center; background-repeat:no-repeat; background-size:15px 15px; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"]
      span[role="group"][aria-label="Selected values"] {
      width:100%; order:2; display:flex !important; flex-wrap:wrap; align-items:center;
      justify-content:flex-start; gap:4px 5px; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"] [data-tag] {
      min-height:24px; max-width:100%; margin:0 !important; padding:3px 6px 3px 8px !important;
      display:inline-flex; flex:0 1 auto; align-items:center; color:#fff !important;
      background:var(--mc-red) !important; border:1px solid var(--mc-red) !important;
      border-left:0 !important; border-radius:0 !important; box-shadow:none !important; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"] [data-tag] > span {
      color:#fff !important; font-size:.68rem !important; font-weight:600 !important;
      line-height:1.15; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
    [class*="st-key-manage_filter_tps"] [data-testid="stMultiSelectTagsContainer"] [data-tag] button {
      color:#fff !important; }
    @media (max-width:900px) {
      .mc-tps-filter-label { min-height:34px; }
      .mc-tps-filter-divider { display:none; }
    }
    </style>
    """)


@page
def main():
    con = core.connect()
    status = core.density_status(con)
    if not status:
        report_page_header("TPS Data", "Density<br>rows", "0")
        st.info("No Density data yet. Upload a Density report on the Data import page.")
        return

    density_range = core.density_date_range(con)
    tracker_range = core.date_range(con)
    first = min(value[0] for value in (density_range, tracker_range) if value)
    last = max(value[1] for value in (density_range, tracker_range) if value)
    header_slot = st.empty()
    supplier_keys = sorted(set(core.density_suppliers(con)) | set(core.tracker_suppliers(con)))
    names = {key: core.supplier_name(con, key) for key in supplier_keys}
    if "tps_supplier_filter" not in st.session_state:
        st.session_state["tps_supplier_filter"] = supplier_keys
    tps_filter_styles()
    with st.container(key="manage_filter_tps"):
        period_label, period_input, divider, supplier_label, selected_badge, clear_badge = st.columns(
            [1.05, 1.7, .08, 1.25, .65, .18], gap="small", vertical_alignment="center"
        )
        with period_label:
            st.html("<div class='mc-tps-filter-label mc-tps-filter-label--period'>Comparison period</div>")
        with period_input:
            picked = st.date_input(
                "Comparison period", value=(first, last), min_value=first, max_value=last,
                key="tps_comparison_period", label_visibility="collapsed",
            )
        with divider:
            st.html("<div class='mc-tps-filter-divider' aria-hidden='true'></div>")
        with supplier_label:
            st.html("<div class='mc-tps-filter-label mc-tps-filter-label--supplier'>Packaging suppliers</div>")
        with selected_badge:
            selected_badge_slot = st.empty()
        with clear_badge:
            st.button(
                "×", key="tps_clear_suppliers", help="Clear all suppliers",
                on_click=clear_tps_suppliers,
            )
        selected = st.multiselect(
            "Packaging suppliers", supplier_keys,
            format_func=lambda key: names.get(key, key),
            placeholder="Search packaging supplier...", label_visibility="collapsed",
            key="tps_supplier_filter",
        )
        selected_badge_slot.html(
            f"<div class='mc-tps-selected-count'>{len(selected):,} selected</div>"
        )

    filtered_density_rows = 0
    if isinstance(picked, (tuple, list)) and len(picked) == 2 and selected:
        count_start, count_end = picked
        if set(selected) == set(supplier_keys):
            filtered_density_rows = core.density_row_count(con, None, count_start, count_end)
        else:
            filtered_density_rows = sum(
                core.density_row_count(con, supplier, count_start, count_end)
                for supplier in selected
            )
    with header_slot.container():
        report_page_header("TPS Data", "Filtered<br>rows", f"{filtered_density_rows:,}")

    if not isinstance(picked, (tuple, list)) or len(picked) != 2:
        st.info("Choose a start and end date.")
        return
    if not selected:
        st.info("Choose at least one packaging supplier.")
        return
    start, end = picked
    supplier_filter = None if set(selected) == set(supplier_keys) else selected
    summary = core.tps_summary(con, start, end, supplier_filter)
    if not summary:
        st.info("No Density allocation or Tracker supply exists for these filters.")
        return

    totals = {key: sum(row[key] or 0 for row in summary) for key in (
        "approved_allocation", "not_approved_allocation", "actual_supply",
        "remaining_to_approved", "remaining_to_total",
    )}
    active = dashboard_interactive_metric_grid([
        {"id": "approved", "label": "Approved allocation",
         "value": f"{totals['approved_allocation']:,.0f}", "note": "Density approved rows",
         "tone": "navy"},
        {"id": "not_approved", "label": "Not approved allocation",
         "value": f"{totals['not_approved_allocation']:,.0f}", "note": "Rejected and escalated",
         "tone": "red"},
        {"id": "actual", "label": "Actual supplied",
         "value": f"{totals['actual_supply']:,.0f}", "note": "Tracker shipment rows",
         "tone": "navy-mid"},
        {"id": "approved_remaining", "label": "Remaining to approved allocation",
         "value": f"{totals['remaining_to_approved']:,.0f}", "note": "Positive shortage only",
         "tone": "red-mid"},
        {"id": "total_remaining", "label": "Remaining to total plan",
         "value": f"{totals['remaining_to_total']:,.0f}", "note": "Approved + not approved",
         "tone": "navy-soft"},
    ], "tps_metrics", default="approved", columns=5)

    frame = pd.DataFrame(summary).rename(columns=SUMMARY_COLUMNS)
    measure_label, measure_key = ACTIVE_MEASURES[active]
    filtered_summary = [row for row in summary if (row.get(measure_key) or 0) > 0]

    if active in {"approved", "not_approved"}:
        approval = "approved" if active == "approved" else "not_approved"
        all_records = density_records(con, supplier_filter, start, end, approval)
        record_title = f"{measure_label} rows"
    elif active == "actual":
        all_records = tracker_records(con, start, end, supplier_filter)
        record_title = "Actual supplied Tracker rows"
    else:
        all_records = summary_records(filtered_summary)
        record_title = f"Suppliers with {measure_label.lower()}"

    with st.container(border=True, key="manage_panel_tps_active_rows"):
        heading, action = st.columns([3, 1], vertical_alignment="center")
        with heading:
            st.subheader(record_title)
            st.caption(f"Active card filter · {len(all_records):,} row(s)")
        with action:
            active_book = cached_workbook(
                con, "tps-active-rows-v2",
                [str(start), str(end), sorted(supplier_filter or []), active],
                [(measure_label[:31], all_records)],
            )
            st.download_button(
                f"Download {measure_label}", active_book,
                file_name=f"TPS_{active}_{start}_{end}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:", width="stretch",
            )
        active_frame = pd.DataFrame(all_records[:PAGE_SIZE])
        active_frame = search_frame(
            active_frame, table_search("Search active rows", "tps_active_rows_search")
        )
        st.caption(f"Showing up to {PAGE_SIZE:,} rows; the Excel download contains all filtered rows.")
        st.dataframe(active_frame, hide_index=True, width="stretch", height=480)

    with st.container(border=True, key="card_tps_chart"):
        st.subheader("Allocated vs current supply")
        st.caption("Approved and not-approved Density allocation beside Tracker shipments.")
        st.altair_chart(summary_chart(frame), width="stretch")

    with st.container(border=True, key="manage_panel_tps_summary"):
        heading, action = st.columns([3, 1], vertical_alignment="center")
        with heading:
            st.subheader("Packaging supplier supply position")
            st.caption(f"Filtered by the active {measure_label.lower()} card")
        variance_rows = summary_records(filtered_summary)
        with action:
            variance_book = cached_workbook(
                con, "tps-supplier-position-v2",
                [str(start), str(end), sorted(supplier_filter or []), active],
                [("Supplier Supply Position", variance_rows)],
            )
            st.download_button(
                "Download supplier position", variance_book,
                file_name=f"Packaging_Supplier_Supply_Position_{active}_{start}_{end}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:", width="stretch",
            )
        shown = pd.DataFrame(variance_rows)
        shown = search_frame(
            shown, table_search("Search supplier position", "tps_summary_search")
        )
        st.dataframe(
            shown, hide_index=True, width="stretch", height=min(500, 38 + 35 * len(shown)),
            column_config={
                "Packaging supplier": st.column_config.TextColumn(pinned=True),
                **{column: st.column_config.NumberColumn(format="localized") for column in (
                    "Approved allocation", "Not approved allocation", "Rejected", "Escalated",
                    "Total planned", "Actual supplied", "Remaining to approved allocation",
                    "Above approved allocation", "Remaining to total plan", "Above total plan",
                )},
                "Approved fulfilment %": st.column_config.NumberColumn(format="%.1f%%"),
            },
        )


main()
