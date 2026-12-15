import os
from datetime import date
from pathlib import Path

import streamlit as st

import core
import reports
from compliance_reporting import (
    available_months, build_supplier_package, load_supplier_context, suppliers_for_month,
)
from compliance_reporting.package import REPORT_VERSION as COMPLIANCE_REPORT_VERSION
from web_ui import download_started, operation_status, page, reports_header

REPORTS_DIR = Path(os.environ.get(
    "REPORTS_DIR", Path(__file__).resolve().parents[1] / "Reports"))
REPORT_CACHE_VERSION = "built-reports-v3"


@st.cache_data(show_spinner=False, ttl=30, max_entries=1)
def _compliance_revision_cached(_con):
    return core.data_revision(_con)


@st.cache_data(show_spinner=False, ttl=30, max_entries=24)
def _compliance_options_cached(_con, revision, month=None):
    del revision
    return available_months(_con) if month is None else suppliers_for_month(_con, month)


@st.fragment
def compliance_report_controls():
    con = core.connect()
    revision = _compliance_revision_cached(con)
    current_month = date.today().strftime("%Y-%m")
    months = sorted(
        set(_compliance_options_cached(con, revision)) | {current_month}, reverse=True,
    )
    if st.session_state.get("compliance_month_default_version") != 2:
        st.session_state["compliance_report_month"] = current_month
        st.session_state.pop("compliance_report_supplier", None)
        st.session_state["compliance_month_default_version"] = 2
    st.html("<div class='mc-reports-section-label'>Supplier compliance</div>")
    with st.container(border=True, key="compliance_report_generator"):
        with st.container(
                key="compliance_report_header", horizontal=True,
                horizontal_alignment="right", vertical_alignment="center", gap="small"):
            st.subheader("Compliance Report Generator")
            st.caption("One supplier · PDF + Excel · ZIP")

        if not months:
            st.info("No Density data yet. Upload a Density report on the Data import page.")
            return

        month_column, supplier_column = st.columns([1, 2.4], gap="medium")
        with month_column:
            month = st.selectbox(
                "Planned ship month", months,
                index=months.index(current_month),
                format_func=lambda value: date.fromisoformat(f"{value}-01").strftime("%B %Y"),
                key="compliance_report_month",
            )
        suppliers = _compliance_options_cached(con, revision, month)
        with supplier_column:
            supplier = st.selectbox(
                "Garment supplier", suppliers, key="compliance_report_supplier",
                placeholder="Select a garment supplier",
            ) if suppliers else None

        if not supplier:
            st.info("No garment suppliers have Density rows in this month.")
            return

        start = date.fromisoformat(f"{month}-01")
        end = date(start.year + (start.month == 12), 1 if start.month == 12 else start.month + 1, 1)
        line_count = con.execute(
            "SELECT COUNT(*) FROM density WHERE planned_ship_date >= %s "
            "AND planned_ship_date < %s AND supplier = %s",
            (str(start), str(end), supplier),
        ).fetchone()[0]
        st.caption(
            f"{line_count:,} deduplicated Density lines · latest status · "
            "approval must be before Planned Ship Date"
        )

        selection_key = (month, supplier, COMPLIANCE_REPORT_VERSION, revision)
        artifact_key = core.cache_key("compliance-supplier-report", selection_key)
        prepared = st.session_state.get("compliance_report_package")
        if not prepared or prepared[0] != selection_key:
            cached = core.cache_get(con, artifact_key)
            prepared = (selection_key, cached) if cached is not None else None
            if prepared:
                st.session_state["compliance_report_package"] = prepared

        build_column, download_column = st.columns([1, 1.4], gap="small", vertical_alignment="bottom")
        with build_column:
            build = st.button(
                "Generate compliance report", type="primary", icon=":material/description:",
                key="compliance_report_build", width="stretch",
            )

        if build:
            try:
                with operation_status("Generating PDF and Excel…", "Compliance report is ready"):
                    cached = core.cache_get(con, artifact_key)
                    if cached is None:
                        context = load_supplier_context(con, month, supplier)
                        package = build_supplier_package(context)
                        cached = {
                            "package": package,
                            "summary": {
                                "total": context["total_lines"],
                                "compliant": context["compliant_lines"],
                                "non_compliant": context["non_compliant_lines"],
                                "rate": context["compliance_rate"],
                            },
                        }
                        core.cache_set(
                            con, artifact_key, "compliance-supplier-report", cached, max_entries=20,
                        )
                    st.session_state["compliance_report_package"] = (selection_key, cached)
            except Exception as exc:
                st.error(f"Compliance report generation failed: {exc}")
            else:
                st.rerun(scope="fragment")

        prepared = st.session_state.get("compliance_report_package")
        ready = bool(prepared and prepared[0] == selection_key and prepared[1])
        with download_column:
            st.download_button(
                "Download PDF + Excel (ZIP)",
                prepared[1]["package"]["zip"] if ready else b"",
                file_name=prepared[1]["package"]["zip_name"] if ready else "compliance-report.zip",
                mime="application/zip", icon=":material/folder_zip:", width="stretch",
                key="compliance_report_download", disabled=not ready,
                on_click=download_started,
                args=(prepared[1]["package"]["zip_name"],) if ready else ("compliance-report.zip",),
            )

        if ready:
            summary = prepared[1]["summary"]
            st.success(
                f"Ready: {summary['compliant']:,} compliant and "
                f"{summary['non_compliant']:,} non-compliant of {summary['total']:,} lines "
                f"({summary['rate']:.1f}% compliance)."
            )


@st.fragment
@page
def report_controls():
    con = core.connect()
    suppliers = core.suppliers(con)
    names = {key: core.supplier_name(con, key) for key in suppliers}
    st.html("<div class='mc-reports-section-label'>Report setup</div>")
    with st.container(border=True, key="reports_panel_selection"):
        has_ebiz = core.ebiz_status(con) is not None
        with st.container(
                key="reports_selection_header", horizontal=True,
                horizontal_alignment="right", vertical_alignment="center", gap="small"):
            st.subheader("Report selection")
            with_disc = st.checkbox(
                "Discrepancy report and cross reference", value=has_ebiz,
                disabled=not has_ebiz, key="report_discrepancy",
                help="Compares all tracker rows with eBiz; period filters do not apply.",
            )
        years = core.fiscal_years(con)
        picked = st.multiselect(
            "Packaging suppliers", suppliers, default=suppliers,
            format_func=names.get, key="report_suppliers",
            placeholder="Select packaging suppliers",
        )
        if not picked:
            st.warning("Pick at least one supplier.")
            return

        year_column, quarter_column = st.columns([1, 4.4], gap="small")
        with year_column:
            year = st.selectbox(
                "Fiscal year", years, index=len(years) - 1,
                key="report_fiscal_year",
            )
        available = core.quarters(con, suppliers=picked, fiscal_year=year) if picked else []
        if not available:
            st.info("No data for this selection.")
            return
        with quarter_column:
            chosen = st.pills(
                "Quarters", available, default=available, selection_mode="multi",
                format_func=lambda q: core.quarter_label(year, q), width="content",
            )
        if not chosen:
            st.warning("Pick at least one quarter.")
            return

    # Keep the builder version in both keys so a code-only report layout change cannot reuse an old
    # database artifact or an already prepared download from this browser session.
    key = (tuple(picked), year, tuple(chosen), with_disc, REPORT_CACHE_VERSION)
    artifact_key = core.cache_key(REPORT_CACHE_VERSION, key, core.data_revision(con))
    if "built_reports" not in st.session_state:
        cached = core.cache_get(con, artifact_key)
        if cached is not None:
            st.session_state["built_reports"] = (key, *cached)

    built = st.session_state.get("built_reports")
    ready = bool(built and built[0] == key and built[1])
    if ready:
        _, items, zipped, zip_name = built
    else:
        items, zipped, zip_name = [], b"", "reports.zip"

    st.html("<div class='mc-reports-section-label'>Prepared files</div>")
    with st.container(border=True, key="reports_panel_downloads"):
        with st.container(
                key="reports_file_header", horizontal=True,
                horizontal_alignment="right", vertical_alignment="center", gap="small"):
            st.subheader("Individual files")
            build = st.button(
                "Build reports", type="primary", icon=":material/package_2:",
                key="report_build_button", width="content",
            )
            st.download_button(
                f"Download all ({len(items)} files)" if ready else "Download all",
                zipped, file_name=zip_name, type="secondary", icon=":material/download:",
                key="report_download_all", width="content", disabled=not ready,
                on_click=download_started, args=(zip_name,),
            )
            save = st.button(
                "Save to Reports folder", icon=":material/save:",
                key="report_save_button", width="content",
            )
        if ready:
            with st.expander("Download individual files"):
                with st.container(key="reports_individual_files"):
                    for path, data in items:
                        st.download_button(
                            path, data, file_name=Path(path).name, key=path,
                            type="secondary", icon=":material/download:", width="content",
                            on_click=download_started, args=(Path(path).name,),
                        )
        else:
            st.caption("Build the current selection to prepare downloads.")
    if build:
        with operation_status("Building reports…", "Reports are ready to download"):
            cached = core.cache_get(con, artifact_key)
            if cached is None:
                items = reports.build_all(con, picked, year, chosen, discrepancy=with_disc)
                month = reports.month_name(con, picked, year, chosen)
                cached = (items, reports.to_zip(items),
                          f"Matalan Carton Reports_{month} {year}.zip")
                core.cache_set(con, artifact_key, REPORT_CACHE_VERSION, cached, max_entries=12)
            st.session_state["built_reports"] = (key, *cached)
        st.rerun(scope="fragment")
    if save:
        try:
            with operation_status("Saving reports…", "Reports saved to the Reports folder"):
                paths = reports.save_all(con, picked, year, chosen, REPORTS_DIR,
                                         discrepancy=with_disc)
        except OSError as exc:
            st.error(f"Could not save: {exc}. Close any open report files and try again.")
        else:
            st.toast(f"Saved {len(paths)} report files", icon=":material/check_circle:")

    built = st.session_state.get("built_reports")
    if built and built[0] == key and not built[1]:
        st.info("No data for this selection.")


@page
def main():
    con = core.connect()
    suppliers = core.suppliers(con)
    reports_header(len(suppliers))
    if not suppliers:
        st.info("No dated tracker data yet. Import a tracker workbook first.")
    else:
        report_controls()
    compliance_report_controls()


main()
