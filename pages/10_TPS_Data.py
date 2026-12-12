"""TPS detailed supplier/factory report generation page."""

from html import escape
from io import BytesIO

import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

import core
from tps_reporting import (
    comparison_rows, entity_options, load_comparison_dataset,
)
from web_ui import dashboard_interactive_metric_grid, page, report_page_header


# Detailed per-entity PDF/Excel generation is intentionally disabled while its
# allocation methodology is reviewed. The implementation and worker imports are
# preserved below so they can be re-enabled later without reconstructing them.
REPORT_GENERATION_ENABLED = False
if REPORT_GENERATION_ENABLED:  # pragma: no cover - paused pending methodology review
    from tps_reporting.jobs import JobConflict, active_job, replace_job, snapshot, start_job


def clear_tps_suppliers():
    st.session_state["tps_supplier_filter"] = []


@st.cache_data(show_spinner=False, ttl=30, max_entries=1)
def _data_revision_cached(_con):
    """Avoid rescanning every source table during rapid page navigation."""
    return core.data_revision(_con)


@st.cache_resource(show_spinner=False, max_entries=8)
def _load_comparison_cached(_con, revision, start, end, packaging_keys):
    """Keep the prepared comparison in memory until the source revision changes."""
    del revision
    dataset = load_comparison_dataset(_con, start, end, list(packaging_keys) or None)
    return (
        dataset,
        comparison_rows(dataset, "Supplier"),
        comparison_rows(dataset, "Factory"),
    )


def _comparison_table(rows, level):
    body = []
    for row in rows:
        filters = " ".join(
            filter_id for filter_id, field in (
                ("allocation", "Total order"),
                ("actual", "Actual collected"),
                ("remaining", "Remaining"),
                ("above", "Over collected"),
            ) if (row.get(field) or 0) > 0
        )
        body.append(
            f"<tr data-filters='{filters}'>"
            f"<td>{escape(str(row['Name']))}</td>"
            f"<td class='num'>{row['Total order']:,.0f}</td>"
            f"<td class='num'>{row['Actual collected']:,.0f}</td>"
            f"<td class='num'>{row['Average monthly need']:,.0f}</td>"
            f"<td class='num'>{row['Variance']:+,.0f}</td>"
            f"<td><span class='mc-comparison-status'>{escape(row['Status'])}</span></td>"
            "</tr>"
        )
    if not body:
        body.append("<tr><td colspan='6' class='empty'>No matching records.</td></tr>")
    return (
        "<div class='mc-comparison-table-wrap' data-active='allocation'>"
        "<table class='mc-comparison-table'>"
        f"<thead><tr><th>{level}</th><th>TPS allocated cartons</th>"
        "<th>Tracker collected cartons</th><th>Monthly required cartons</th>"
        "<th>Variance</th><th>Status</th></tr></thead><tbody>"
        + "".join(body)
        + "</tbody></table></div>"
    )


COMPARISON_COLUMNS = (
    ("Name", None),
    ("Total order", "TPS allocated cartons"),
    ("Actual collected", "Tracker collected cartons"),
    ("Average monthly need", "Monthly required cartons"),
    ("Variance", None),
    ("Status", None),
)


def _comparison_workbook(supplier_rows, factory_rows):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in (("Supplier Comparison", supplier_rows),
                        ("Factory Comparison", factory_rows)):
        sheet = workbook.create_sheet(title)
        subject = "Supplier" if title.startswith("Supplier") else "Factory"
        headers = [subject] + [label or field for field, label in COMPARISON_COLUMNS[1:]]
        sheet.append(headers)
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="071B33")
            cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.alignment = Alignment(vertical="center")
        for row in rows:
            sheet.append([row.get(field) for field, _ in COMPARISON_COLUMNS])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        widths = (34, 22, 24, 24, 16, 20)
        for index, width in enumerate(widths, 1):
            sheet.column_dimensions[chr(64 + index)].width = width
        for row in sheet.iter_rows(min_row=2, min_col=2, max_col=5):
            for cell in row:
                cell.number_format = "#,##0;[Red]-#,##0"
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _job_progress(job):
    percent = max(0, min(100, round(float(job["progress"]) * 100)))
    st.html(
        "<div class='mc-job-progress'>"
        "<div class='mc-job-progress__label'>"
        f"<span>{escape(job['message'])}</span><strong>{percent}%</strong>"
        "</div>"
        f"<div class='mc-job-progress__track' role='progressbar' aria-valuemin='0' "
        f"aria-valuemax='100' aria-valuenow='{percent}'>"
        f"<div class='mc-job-progress__fill' style='width:{percent}%'></div>"
        "</div></div>"
    )


def _styles():
    st.html("""
    <style>
    [class*="st-key-tps_filter_panel"],[class*="st-key-tps_report_builder"]{
      padding:12px 14px!important;background:rgba(255,255,255,.48)!important;
      border:1px solid var(--mc-line)!important;margin-bottom:1.25rem!important}
    [class*="st-key-tps_filter_panel"]>[data-testid="stVerticalBlock"],
    [class*="st-key-tps_report_builder"]>[data-testid="stVerticalBlock"]{gap:.55rem}
    .mc-tps-label{min-height:36px;display:flex;align-items:center;gap:8px;color:var(--mc-navy);
      font:700 .8rem/1.15 "DM Sans",Arial,sans-serif;white-space:nowrap}
    .mc-tps-label:before{content:"";width:18px;height:18px;background:var(--mc-red);
      -webkit-mask:var(--mc-icon) center/contain no-repeat;mask:var(--mc-icon) center/contain no-repeat}
    .mc-tps-period{--mc-icon:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='1.7'%3E%3Crect x='3' y='5' width='18' height='16' rx='1'/%3E%3Cpath d='M16 3v4M8 3v4M3 10h18'/%3E%3C/svg%3E")}
    .mc-tps-package{--mc-icon:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='1.7'%3E%3Cpath d='m12 2 9 5-9 5-9-5 9-5Z'/%3E%3Cpath d='m3 12 9 5 9-5M3 17l9 5 9-5'/%3E%3C/svg%3E")}
    .mc-tps-count{height:34px;display:flex;align-items:center;justify-content:center;color:#fff;
      background:var(--mc-red);font-size:.72rem;font-weight:800;white-space:nowrap}
    [class*="st-key-tps_clear_suppliers"] button{height:34px!important;min-height:34px!important;
      min-width:34px!important;padding:0!important;color:#fff!important;background:var(--mc-red-hover)!important}
    [class*="st-key-tps_period"] [data-testid="stWidgetLabel"],
    [class*="st-key-tps_filter_panel"] [data-testid="stMultiSelect"]>label{display:none}
    [class*="st-key-tps_period"] [data-baseweb="input"]>div,
    [class*="st-key-tps_period"] input{min-height:36px!important;height:36px!important}
    .mc-report-intro{display:grid;grid-template-columns:minmax(0,1.4fr) repeat(3,minmax(130px,.55fr));
      border:1px solid var(--mc-line);border-top:3px solid var(--mc-red);margin-bottom:1.25rem;background:#fff8}
    .mc-report-intro__title{padding:17px 18px;border-right:1px solid var(--mc-line)}
    .mc-report-intro__title span{display:block;color:var(--mc-red);font-size:.62rem;font-weight:800;
      letter-spacing:.13em;text-transform:uppercase}.mc-report-intro__title strong{display:block;margin-top:5px;
      color:var(--mc-navy);font:800 1.18rem/1.2 "Manrope",Arial,sans-serif}
    .mc-report-stat{padding:14px;border-right:1px solid var(--mc-line);display:flex;flex-direction:column;justify-content:center}
    .mc-report-stat:last-child{border-right:0}.mc-report-stat span{color:var(--mc-muted);font-size:.58rem;
      font-weight:800;letter-spacing:.08em;text-transform:uppercase}.mc-report-stat strong{margin-top:4px;
      color:var(--mc-navy);font:800 1.15rem "Manrope",Arial,sans-serif}
    [class*="st-key-tps_comparison_loader"] [data-testid="stSpinner"]{min-height:26px;gap:7px;
      color:var(--mc-muted);font-size:.72rem}
    [class*="st-key-tps_comparison_loader"] [data-testid="stSpinner"] svg{
      width:16px!important;height:16px!important;color:var(--mc-red)!important;fill:var(--mc-red)!important}
    .mc-comparison-table-wrap{max-height:560px;overflow:auto;border:1px solid var(--mc-line);
      background:#fff;isolation:isolate;position:relative}
    .mc-comparison-table{width:100%;border-collapse:separate;border-spacing:0;table-layout:fixed;
      font-size:.72rem;color:var(--mc-navy);background:#fff}
    .mc-comparison-table thead{position:sticky;top:0;z-index:20;background:#f7f5f0}
    .mc-comparison-table th{position:relative;z-index:21;padding:9px 10px;text-align:left;
      background:#f7f5f0!important;border-bottom:1px solid #d9d6cf;box-shadow:0 1px 0 #d9d6cf;
      font-weight:700;opacity:1}
    .mc-comparison-table tbody{position:relative;z-index:1;background:#fff}
    .mc-comparison-table td{padding:8px 10px;border-bottom:1px solid var(--mc-line);vertical-align:middle}
    .mc-comparison-table tbody tr:last-child td{border-bottom:0}.mc-comparison-table .num{text-align:right;
      font-variant-numeric:tabular-nums}.mc-comparison-table .empty{text-align:center;color:var(--mc-muted)}
    .mc-comparison-table-wrap[data-active="allocation"] tbody tr:not([data-filters~="allocation"]),
    .mc-comparison-table-wrap[data-active="actual"] tbody tr:not([data-filters~="actual"]),
    .mc-comparison-table-wrap[data-active="remaining"] tbody tr:not([data-filters~="remaining"]),
    .mc-comparison-table-wrap[data-active="above"] tbody tr:not([data-filters~="above"]){display:none}
    .mc-comparison-status{white-space:nowrap;font-weight:700}
    .mc-job-progress{margin:.9rem 0 1rem}.mc-job-progress__label{display:flex;align-items:center;
      justify-content:space-between;gap:16px;margin-bottom:7px;color:var(--mc-navy);
      font:700 .78rem/1.25 "DM Sans",Arial,sans-serif}.mc-job-progress__label span{overflow:hidden;
      text-overflow:ellipsis;white-space:nowrap}.mc-job-progress__label strong{flex:0 0 auto;
      color:var(--mc-red);font:800 .84rem/1 "Manrope",Arial,sans-serif}
    .mc-job-progress__track{height:10px;overflow:hidden;background:#d9d8d3;border:1px solid #cfcec8}
    .mc-job-progress__fill{height:100%;background:var(--mc-red);transition:width .35s ease}
    .mc-report-note{padding:10px 12px;border-left:3px solid var(--mc-red);background:rgba(189,18,53,.05);
      color:var(--mc-text);font-size:.73rem;line-height:1.45}
    [class*="st-key-tps_report_level"] [role="radiogroup"]{display:grid!important;grid-template-columns:1fr 1fr;gap:0}
    [class*="st-key-tps_report_level"] [role="radiogroup"] label{min-height:38px;margin:0!important;padding:0 12px;
      border:1px solid var(--mc-control-line);background:#fff;color:var(--mc-navy)}
    [class*="st-key-tps_report_level"] [role="radiogroup"] label+label{border-left:0}
    @media(max-width:900px){.mc-report-intro{grid-template-columns:1fr 1fr}.mc-report-intro__title{grid-column:1/-1}}
    </style>
    """)


@st.dialog("Replace active report generation?")
def _replace_job_dialog(level, start, end, packaging_keys, entity_keys, current):
    st.warning(
        f"A {current['level'].lower()} report job is still {current['status']}. "
        f"Starting the {level.lower()} job will cancel it."
    )
    keep_column, replace_column = st.columns(2)
    with keep_column:
        if st.button("Keep current job", width="stretch"):
            st.rerun()
    with replace_column:
        if st.button("Cancel and start new", type="primary", width="stretch"):
            replace_job(level, start, end, packaging_keys, entity_keys)
            st.rerun()


@st.fragment(run_every=1)
def _report_job_status():
    job = snapshot()
    if job is None:
        return
    if job["status"] in {"queued", "running", "cancelling"}:
        _job_progress(job)
        return
    if job["status"] == "cancelled":
        st.warning("The previous TPS report job was cancelled.")
        return
    if job["status"] == "failed":
        st.error(f"TPS report generation failed: {job['message']}")
        return

    _job_progress(job)
    if job["failures"]:
        st.warning("Some reports could not be generated:\n\n" + "\n\n".join(job["failures"]))
    st.download_button(
        f"Download {job['completed']:,} {job['level'].lower()} reports (ZIP)",
        job["archive"],
        file_name=f"Matalan_TPS_{job['level']}_Reports_{job['start']}_to_{job['end']}.zip",
        mime="application/zip", icon=":material/folder_zip:", width="stretch",
        key=f"tps_download_report_zip_{job['job_id']}",
    )


@page
def main():
    con = core.connect()
    status = core.density_status(con)
    if not status:
        report_page_header("TPS Data", "Reports", "0")
        st.info("No Density data yet. Upload a Density report on the Data import page.")
        return

    density_range = core.density_date_range(con)
    tracker_range = core.date_range(con)
    ranges = [value for value in (density_range, tracker_range) if value]
    first = min(value[0] for value in ranges)
    last = max(value[1] for value in ranges)
    supplier_keys = sorted(set(core.density_suppliers(con)) | set(core.tracker_suppliers(con)))
    names = {key: core.supplier_name(con, key) for key in supplier_keys}
    if "tps_supplier_filter" not in st.session_state:
        st.session_state["tps_supplier_filter"] = supplier_keys

    _styles()
    header_slot = st.empty()
    with st.container(key="tps_filter_panel"):
        period_label, period_input, package_label, count_slot, clear_slot = st.columns(
            [1.0, 1.65, 1.15, .6, .18], gap="small", vertical_alignment="center"
        )
        with period_label:
            st.html("<div class='mc-tps-label mc-tps-period'>Report period</div>")
        with period_input:
            picked = st.date_input(
                "Report period", value=(first, last), min_value=first, max_value=last,
                key="tps_period", label_visibility="collapsed",
            )
        with package_label:
            st.html("<div class='mc-tps-label mc-tps-package'>Packaging suppliers</div>")
        with count_slot:
            count_placeholder = st.empty()
        with clear_slot:
            st.button("×", key="tps_clear_suppliers", help="Clear all suppliers", on_click=clear_tps_suppliers)
        selected_packages = st.multiselect(
            "Packaging suppliers", supplier_keys, format_func=lambda key: names.get(key, key),
            placeholder="Search packaging supplier...", label_visibility="collapsed",
            key="tps_supplier_filter",
        )
        count_placeholder.html(f"<div class='mc-tps-count'>{len(selected_packages):,} selected</div>")

    valid_period = isinstance(picked, (tuple, list)) and len(picked) == 2
    filtered_rows = 0
    if valid_period and selected_packages:
        start, end = picked
        filtered_rows = sum(core.density_row_count(con, key, start, end) for key in selected_packages)
    with header_slot.container():
        report_page_header("TPS Data", "Density<br>rows", f"{filtered_rows:,}")

    if not valid_period:
        st.info("Choose a start and end date.")
        return
    if not selected_packages:
        st.info("Choose at least one packaging supplier.")
        return

    start, end = picked
    packaging_filter = None if set(selected_packages) == set(supplier_keys) else selected_packages
    revision = _data_revision_cached(con)
    with st.container(key="tps_comparison_loader"):
        with st.spinner("Loading comparison…"):
            comparison_data, supplier_rows, factory_rows = _load_comparison_cached(
                con, revision, start, end, tuple(sorted(packaging_filter or []))
            )
    # Detailed report generation is paused. Keep this block intact for later
    # methodology review; the feature flag prevents any worker or UI execution.
    if REPORT_GENERATION_ENABLED:
        supplier_options = entity_options(comparison_data, "Supplier")
        factory_options = entity_options(comparison_data, "Factory")
        st.html(f"""
        <section class="mc-report-intro">
          <div class="mc-report-intro__title"><span>Detailed report generator</span>
            <strong>Supplier &amp; factory allocation reports</strong></div>
          <div class="mc-report-stat"><span>Suppliers</span><strong>{len(supplier_options):,}</strong></div>
          <div class="mc-report-stat"><span>Factories</span><strong>{len(factory_options):,}</strong></div>
          <div class="mc-report-stat"><span>Source rows</span><strong>{len(comparison_data['density']) + len(comparison_data['tracker']):,}</strong></div>
        </section>
        """)

        with st.form("tps_detailed_report_form", border=True):
            selector_column, action_column = st.columns(
                [3, 1], gap="medium", vertical_alignment="bottom"
            )
            with selector_column:
                report_level = st.radio(
                    "Build all reports by", ["Supplier", "Factory"], horizontal=True,
                    key="tps_bulk_report_level",
                )
            with action_column:
                generate = st.form_submit_button(
                    "Build reports", type="primary", icon=":material/description:",
                    width="stretch",
                )

        selected_entities = (
            [item["key"] for item in supplier_options]
            if report_level == "Supplier"
            else [item["key"] for item in factory_options]
        )
        if generate:
            if not selected_entities:
                st.warning(f"No {report_level.lower()} records exist for these filters.")
            else:
                current = active_job()
                if current is not None:
                    _replace_job_dialog(
                        report_level, start, end, packaging_filter, selected_entities, current,
                    )
                else:
                    try:
                        start_job(report_level, start, end, packaging_filter, selected_entities)
                    except JobConflict:
                        current = active_job()
                        if current is not None:
                            _replace_job_dialog(
                                report_level, start, end, packaging_filter,
                                selected_entities, current,
                            )

        _report_job_status()

    totals = {
        "allocation": sum(row["Total order"] for row in supplier_rows),
        "actual": sum(row["Actual collected"] for row in supplier_rows),
        "remaining": sum(row["Remaining"] for row in supplier_rows),
        "above": sum(row["Over collected"] for row in supplier_rows),
    }

    st.subheader("TPS and Tracker comparison")
    dashboard_interactive_metric_grid([
        {"id": "allocation", "label": "TPS allocation",
         "value": f"{totals['allocation']:,.0f}", "note": "Density allocated cartons", "tone": "navy"},
        {"id": "actual", "label": "Tracker actual",
         "value": f"{totals['actual']:,.0f}", "note": "Tracker collected cartons", "tone": "navy-mid"},
        {"id": "remaining", "label": "Remaining against allocation",
         "value": f"{totals['remaining']:,.0f}",
         "note": "Allocation not reflected in Tracker", "tone": "red-mid"},
        {"id": "above", "label": "Above allocation",
         "value": f"{totals['above']:,.0f}",
         "note": "Tracker quantity beyond allocation", "tone": "red"},
    ], "tps_comparison_metrics", default="allocation", columns=4,
       client_filter_selector=".mc-comparison-table-wrap", notify_selection=False)

    st.html("""
    <style>
      [class*="st-key-tps_comparison_controls"] { position:relative; margin-top:.35rem; }
      [class*="st-key-tps_comparison_controls"] > [data-testid="stElementContainer"]:first-child {
        position:absolute; right:0; top:0; z-index:5; width:7.5rem !important;
      }
      [class*="st-key-tps_comparison_controls"] [data-testid="stDownloadButton"] { width:100%; }
      [class*="st-key-tps_comparison_controls"] [data-testid="stDownloadButton"] button {
        min-height:2.25rem; height:2.25rem; padding:.35rem .75rem; font-size:.84rem;
        white-space:nowrap;
      }
      [class*="st-key-tps_comparison_controls"] [data-testid="stTabs"] [role="tablist"] {
        min-height:2.25rem; padding-right:9rem;
      }
      [class*="st-key-tps_comparison_controls"] [data-testid="stTabs"] [data-baseweb="tab-panel"] {
        padding-top:.7rem;
      }
    </style>
    """)
    with st.container(key="tps_comparison_controls"):
        comparison_book = _comparison_workbook(supplier_rows, factory_rows)
        st.download_button(
            "Download", comparison_book,
            file_name=f"TPS_Tracker_Comparison_{start}_to_{end}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            icon=":material/download:", width="content",
        )

        supplier_tab, factory_tab = st.tabs(["By supplier", "By factory"])
        for tab, level, rows in (
            (supplier_tab, "Supplier", supplier_rows),
            (factory_tab, "Factory", factory_rows),
        ):
            with tab:
                st.html(_comparison_table(rows, level))


main()
