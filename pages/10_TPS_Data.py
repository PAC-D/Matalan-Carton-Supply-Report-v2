"""TPS detailed supplier/factory report generation page."""

from io import BytesIO
import re
import zipfile

import streamlit as st

import core
from tps_reporting import (
    build_report_context, comparison_rows, entity_options, load_comparison_dataset,
    load_dataset, render_pdf, render_workbook,
)
from tps_reporting.pdf import close_browser
from web_ui import page, report_page_header


REPORT_VERSION = "matalan-tps-detailed-v1"


def clear_tps_suppliers():
    st.session_state["tps_supplier_filter"] = []


def _safe_name(value):
    value = re.sub(r'[\\/:*?"<>|]+', "_", str(value)).strip().rstrip(". ")
    return value or "Unknown"


def _build_key(start, end, packaging_keys, supplier_keys, factory_keys):
    return (
        REPORT_VERSION, str(start), str(end), tuple(sorted(packaging_keys or [])),
        tuple(sorted(supplier_keys)), tuple(sorted(factory_keys)),
    )


@st.cache_data(show_spinner=False, max_entries=8)
def _load_dataset_cached(_con, revision, start, end, packaging_keys):
    """Avoid re-querying and rebuilding all TPS source rows on UI reruns."""
    del revision
    return load_dataset(_con, start, end, list(packaging_keys) or None)


@st.cache_data(show_spinner=False, max_entries=8)
def _load_comparison_cached(_con, revision, start, end, packaging_keys):
    del revision
    return load_comparison_dataset(_con, start, end, list(packaging_keys) or None)


def _cached_report(con, context, packaging_keys, kind):
    key = core.cache_key(
        "tps-detailed-report", core.data_revision(con), REPORT_VERSION,
        context["report_level"], context["entity_key"], str(context["start"]), str(context["end"]),
        sorted(packaging_keys or []), kind,
    )
    cached = core.cache_get(con, key)
    if cached is not None:
        return cached
    content = render_pdf(context) if kind == "pdf" else render_workbook(context)
    core.cache_set(con, key, "tps-detailed-report", content, max_entries=300)
    return content


def _report_files(con, dataset, selections, packaging_keys, progress=None):
    files, failures = [], []
    try:
        total = len(selections)
        for index, (level, entity_key) in enumerate(selections, 1):
            context = build_report_context(dataset, level, entity_key)
            stem = (
                f"Matalan_TPS_{level}_{_safe_name(context['entity_name'])}_"
                f"{context['start']}_to_{context['end']}"
            )
            try:
                pdf = _cached_report(con, context, packaging_keys, "pdf")
                xlsx = _cached_report(con, context, packaging_keys, "xlsx")
                files.extend([
                    (f"PDF/{stem}.pdf", pdf, "application/pdf"),
                    (f"Excel/{stem}.xlsx", xlsx,
                     "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ])
            except Exception as exc:
                failures.append(f"{context['entity_name']}: {exc}")
            if progress is not None:
                progress.progress(index / total, text=f"Generated {index} of {total}")
    finally:
        close_browser()
    return files, failures


def _zip_files(files, failures):
    output = BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("PDF/", b"")
        archive.writestr("Excel/", b"")
        for name, content, _ in files:
            archive.writestr(name, content)
        if failures:
            archive.writestr("GENERATION_ERRORS.txt", "\n".join(failures))
    return output.getvalue()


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
    .mc-report-note{padding:10px 12px;border-left:3px solid var(--mc-red);background:rgba(189,18,53,.05);
      color:var(--mc-text);font-size:.73rem;line-height:1.45}
    [class*="st-key-tps_report_level"] [role="radiogroup"]{display:grid!important;grid-template-columns:1fr 1fr;gap:0}
    [class*="st-key-tps_report_level"] [role="radiogroup"] label{min-height:38px;margin:0!important;padding:0 12px;
      border:1px solid var(--mc-control-line);background:#fff;color:var(--mc-navy)}
    [class*="st-key-tps_report_level"] [role="radiogroup"] label+label{border-left:0}
    @media(max-width:900px){.mc-report-intro{grid-template-columns:1fr 1fr}.mc-report-intro__title{grid-column:1/-1}}
    </style>
    """)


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
    revision = core.data_revision(con)
    comparison_data = _load_comparison_cached(
        con, revision, start, end, tuple(sorted(packaging_filter or []))
    )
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
    build_key = _build_key(
        start, end, packaging_filter,
        selected_entities if report_level == "Supplier" else [],
        selected_entities if report_level == "Factory" else [],
    )
    if generate:
        selections = [(report_level, key) for key in selected_entities]
        if not selections:
            st.warning(f"No {report_level.lower()} records exist for these filters.")
        else:
            progress = st.progress(0, text="Preparing report data")
            with st.spinner("Building PDF and Excel reports..."):
                dataset = _load_dataset_cached(
                    con, revision, start, end, tuple(sorted(packaging_filter or []))
                )
                files, failures = _report_files(
                    con, dataset, selections, packaging_filter, progress,
                )
                archive = _zip_files(files, failures) if files else None
            progress.empty()
            st.session_state["tps_generated_reports"] = {
                "key": build_key, "files": files, "failures": failures,
                "archive": archive, "count": len(selections),
            }

    generated = st.session_state.get("tps_generated_reports")
    if generated and generated["key"] == build_key:
        if generated["failures"]:
            st.warning("Some reports could not be generated:\n\n" + "\n\n".join(generated["failures"]))
        if generated["files"]:
            report_count = generated["count"]
            noun = "report" if report_count == 1 else "reports"
            st.subheader("Generated reports")
            st.download_button(
                f"Download {report_count:,} {noun} (ZIP)", generated["archive"],
                file_name=f"Matalan_TPS_Reports_{start}_to_{end}.zip",
                mime="application/zip", icon=":material/folder_zip:", width="stretch",
                key="tps_download_report_zip",
            )
        elif generate:
            st.error("No report files were generated.")

    st.divider()
    st.subheader("TPS and Tracker comparison")
    supplier_tab, factory_tab = st.tabs(["By supplier", "By factory"])
    for tab, level in ((supplier_tab, "Supplier"), (factory_tab, "Factory")):
        with tab:
            rows = comparison_rows(comparison_data, level)
            shown = [{
                level: row["Name"],
                "TPS allocated cartons": row["Total order"],
                "Tracker collected cartons": row["Actual collected"],
                "Monthly required cartons": row["Average monthly need"],
                "Variance": row["Variance"],
                "Status": row["Status"],
            } for row in rows]
            st.dataframe(
                shown, hide_index=True, width="stretch",
                height=min(560, 38 + 35 * max(len(shown), 1)),
                column_config={
                    level: st.column_config.TextColumn(pinned=True),
                    "TPS allocated cartons": st.column_config.NumberColumn(format="localized"),
                    "Tracker collected cartons": st.column_config.NumberColumn(format="localized"),
                    "Monthly required cartons": st.column_config.NumberColumn(format="localized"),
                    "Variance": st.column_config.NumberColumn(format="localized"),
                },
            )


main()
