from io import BytesIO

import pandas as pd
import streamlit as st

import core
import density_importer
from web_ui import clear_built_reports, operation_status, page, report_page_header

DATE_EDITS = {
    "PO Received Date": "PO Received Date to import",
    "Shipment Date": "Shipment Date to import",
}


def read_cached_upload(con, content, kind):
    """Parse once and keep the validated result in the persistent PostgreSQL cache."""
    namespace = f"upload-{kind}-v1"
    key = core.cache_key(namespace, content)
    cached = core.cache_get(con, key)
    if cached is not None:
        return cached, True
    parsed = (core.read_workbook(BytesIO(content)) if kind == "tracker" else
              core.read_ebiz(BytesIO(content)) if kind == "ebiz" else
              core.read_density(BytesIO(content)))
    core.cache_set(con, key, namespace, parsed, max_entries=20)
    return parsed, False


def as_date(value):
    return None if pd.isna(value) else pd.Timestamp(value).date()


def _read_uploads(con, uploads, kind):
    files, failures = {}, 0
    if not uploads:
        return files
    label = {"tracker": "tracker", "ebiz": "eBiz", "density": "Density"}[kind]
    total = len(uploads)
    with st.status(
        f"Validating {total} {label} file{'s' if total != 1 else ''}…",
        expanded=True,
        state="running",
        type="compact",
    ) as validation:
        progress = st.progress(0, text="Preparing validation…")
        for index, upload in enumerate(uploads, 1):
            progress.progress(
                (index - 1) / total,
                text=f"Checking {upload.name} · file {index} of {total}",
            )
            try:
                files[upload.name], cached = read_cached_upload(con, upload.getvalue(), kind)
                st.write(
                    f":material/check_circle: **{upload.name}** — "
                    f"{'restored from cache' if cached else 'validated successfully'}"
                )
            except core.ImportFileError as exc:
                failures += 1
                st.error(f"{upload.name}: {exc} This file will not be imported.")
            progress.progress(index / total, text=f"Checked {index} of {total} files")
        progress.empty()
        if failures:
            validation.update(
                label=f"Validation finished · {len(files)} ready · {failures} failed",
                state="error",
                expanded=True,
            )
        else:
            validation.update(
                label=f"{len(files)} {label} file{'s' if len(files) != 1 else ''} ready",
                state="complete",
                expanded=False,
            )
    return files


def _highlight(table):
    """Red cells: a value that differs from the calculation, or a blank that can't be calculated."""
    style = pd.DataFrame("", index=table.index, columns=table.columns)
    style["Value"] = "background-color: rgba(220, 60, 40, 0.22)"
    return style


def calc_table(issues, message, first, last=None):
    """Calculation check: saved values that differ from the workbook formulas, kept as they are."""
    if not issues:
        return
    st.warning(f"{len(issues):,} {message}")
    table = pd.DataFrame(issues)
    order = first + ["Column", "Value", "Calculated", "Problem", "Carton Selection",
                     "Packaging supplier", "eBiz Sales Order #", last]
    st.dataframe(table[[c for c in order if c in table]].style.apply(_highlight, axis=None)
                 .format({"Value": "{:,.4f}", "Calculated": "{:,.4f}"}, na_rep="—"), hide_index=True)


def saved_calc_check(con):
    issues = core.saved_calc_issues(con)
    if issues:
        with st.expander(f"Calculation check of saved tracker rows ({len(issues):,})", icon=":material/calculate:"):
            calc_table(issues, "saved cell(s) differ from the calculation or can't be calculated. "
                       "Edit them on the Tracker page or in the next import.", ["Sheet", "Row ID"])


def tracker_import(con, uploads):
    if not uploads:
        return
    with st.container(key="manage_panel_tracker_import"):
        st.subheader("Tracker validation")
        st.caption("Files are checked before any Tracker rows are changed.")
        files = _read_uploads(con, uploads, "tracker")
        if files:
            reused, issues = core.check_dates(con, files)
            if reused:
                st.info(f"{reused} row(s) used a previously saved date correction.")
            if issues:
                st.warning(f"{len(issues)} row(s) have dates that need review. Edit the proposed values below.")
                table = pd.DataFrame([{k: v for k, v in item.items() if k != "row"}
                                      for item in issues])
                for col in DATE_EDITS:
                    table[col] = pd.to_datetime(table[col])
                edited = st.data_editor(
                    table, key="date_review_editor", hide_index=True,
                    disabled=[c for c in table.columns if c not in DATE_EDITS],
                    column_order=["Sheet", "Excel row", "PO Received Date in file",
                                  "PO Received Date", "Shipment Date in file", "Shipment Date",
                                  "Problem", "Packaging supplier", "eBiz Sales Order #",
                                  "Carton QTY", "File"],
                    column_config={
                        "Problem": st.column_config.TextColumn(width="large"),
                        **{col: st.column_config.DateColumn(label, format="DD-MMM-YYYY")
                           for col, label in DATE_EDITS.items()},
                    })
                core.apply_dates(issues, zip(map(as_date, edited["PO Received Date"]),
                                             map(as_date, edited["Shipment Date"])))

            calc_table(core.calc_check(con, files),
                       "cell(s) in the uploaded files differ from the calculation or can't be calculated. "
                       "Blank cells that can be calculated are filled in on import.",
                       ["Sheet", "Excel row"], "File")

            st.dataframe(pd.DataFrame([{"File": name, **row}
                                       for name, data in files.items()
                                       for row in core.preview(con, data)]), hide_index=True)
            clash = core.clashes(files)
            if clash:
                st.error("These files contain the same sheet, supplier and month. Remove one file.")
                st.dataframe(pd.DataFrame(clash), hide_index=True)
            if st.button("Confirm tracker import", type="primary", disabled=bool(clash),
                         icon=":material/upload:", key="manage_primary_tracker_import"):
                try:
                    with operation_status("Importing tracker data…", "Tracker import complete"):
                        counts = core.save_many(con, files)
                        total = sum(sum(c.values()) for c in counts.values())
                        clear_built_reports()
                except Exception as exc:
                    st.error(f"Tracker import failed. No partial changes were saved. {exc}")
                else:
                    st.success(f"Import finished: {total:,} tracker rows are saved.")
                    st.toast(f"Imported {total:,} tracker rows", icon=":material/check_circle:")
                    if core.unrated_count(con):
                        st.warning("Some shipments are earlier than the first rate. Add an earlier rate.")


def saved_date_corrections(con):
    saved = core.saved_dates(con)
    if saved:
        with st.expander(f"Saved date corrections ({len(saved)})", icon=":material/event_repeat:"):
            st.caption("These corrections are reused when the same source row is imported again.")
            picked = st.dataframe(pd.DataFrame(saved).drop(columns="key"), hide_index=True,
                                  on_select="rerun", selection_mode="multi-row",
                                  key=f"saved_dates_{hash(tuple(item['key'] for item in saved))}")
            if st.button("Forget selected corrections", disabled=not picked.selection.rows,
                         icon=":material/delete:"):
                with operation_status("Removing date corrections…", "Date corrections removed"):
                    core.forget_dates(con, [saved[i]["key"] for i in picked.selection.rows])
                st.rerun()


def ebiz_import(con, uploads):
    if not uploads:
        return
    with st.container(key="manage_panel_ebiz_import"):
        st.subheader("eBiz validation")
        st.caption("Files are checked before any vendor rows are replaced.")
        files = _read_uploads(con, uploads, "ebiz")
        if not files:
            return
        st.dataframe(pd.DataFrame(core.ebiz_preview(files)), hide_index=True)
        uploaded = {row["vendor_key"] for rows in files.values() for row in rows}
        unknown = sorted(uploaded - set(core.suppliers(con)), key=str)
        if unknown:
            st.warning(f"No tracker rows exist for: {', '.join(map(str, unknown))}.")
        clash = core.ebiz_clashes(files)
        if clash:
            st.error("These files contain the same vendor. Remove one file.")
            st.dataframe(pd.DataFrame(clash), hide_index=True)
        st.caption("Only the uploaded vendors will be replaced. All other vendors will be kept unchanged.")
        if st.button("Update eBiz data", type="primary", disabled=bool(clash),
                     icon=":material/sync:", key="manage_primary_ebiz_import"):
            try:
                with operation_status("Updating eBiz data…", "eBiz update complete"):
                    counts = core.replace_ebiz(con, files)
                    total = sum(counts.values())
                    clear_built_reports()
            except Exception as exc:
                st.error(f"eBiz import failed. Existing eBiz data is unchanged. {exc}")
            else:
                st.session_state["import_flash"] = (
                    f"Update finished: {total:,} uploaded eBiz rows are saved.")
                st.rerun()


def density_import(con, uploads):
    with st.container(key="manage_panel_density_import"):
        st.subheader("Density import jobs")
        st.caption(
            "Large files validate in a protected background worker. Duplicate rows must be reviewed "
            "before active Density data changes."
        )
        if uploads:
            uploads = uploads if isinstance(uploads, list) else [uploads]
            queued = []
            failures = []
            for upload in uploads:
                try:
                    queued.append((upload.name, density_importer.queue_upload(con, upload)))
                except Exception as exc:
                    failures.append(f"{upload.name}: {exc}")
            if queued:
                st.session_state["density_upload_version"] = (
                    st.session_state.get("density_upload_version", 0) + 1
                )
                st.session_state["density_selected_job"] = queued[-1][1]
                st.session_state["import_flash"] = (
                    f"Queued {len(queued)} Density file{'s' if len(queued) != 1 else ''} for validation."
                    + (f" {len(failures)} file(s) could not be queued." if failures else "")
                )
                st.rerun()
            for failure in failures:
                st.error(f"Density upload could not be queued. Existing data is unchanged. {failure}")

        jobs = density_importer.list_jobs(con)
        if not jobs:
            st.info("No Density import jobs yet. Select a CSV, XLSX or XLSM file above.")
            return

        labels = {
            int(job["id"]): f"#{job['id']} · {job['source_file']} · {job['state'].replace('_', ' ')}"
            for job in jobs
        }
        ids = list(labels)
        preferred = st.session_state.get("density_selected_job")
        selected_index = ids.index(preferred) if preferred in ids else 0
        job_id = st.selectbox(
            "Import job", ids, index=selected_index, format_func=labels.get,
            key="density_job_picker",
        )
        st.session_state["density_selected_job"] = job_id
        job = density_importer.get_job(con, job_id)
        st.dataframe(pd.DataFrame([{
            "File": job["source_file"],
            "Status": job["state"].replace("_", " ").title(),
            "Size (MB)": round(job["byte_size"] / 1024 / 1024, 1),
            "Processed": int(job["processed_rows"]),
            "Source rows": int(job["source_rows"]),
            "Unique identities": int(job["unique_rows"]),
            "Exact duplicate rows": int(job["exact_duplicate_rows"]),
            "Conflicting duplicate rows": int(job["conflicting_duplicate_rows"]),
            "Excluded": int(job["excluded_rows"]),
        }]), hide_index=True, width="stretch")

        if job["state"] in {"queued", "validating", "merge_queued", "merging"}:
            action = "validating" if job["state"] in {"queued", "validating"} else "updating"
            st.info(f"Density data is {action} in the background. You can leave this page safely.")
            if st.button("Refresh job status", icon=":material/refresh:", key="density_refresh"):
                st.rerun()
            return
        if job["state"] == "failed":
            st.error(
                f"Density import failed. Existing Density data is unchanged. "
                f"{job['error'] or 'Unknown error.'}"
            )
            return
        if job["state"] == "cancelled":
            st.warning("This Density import was cancelled. Existing Density data is unchanged.")
            return
        if job["state"] == "completed":
            st.success(
                f"Density update finished: {int(job['inserted_count']):,} new and "
                f"{int(job['updated_count']):,} existing rows processed; "
                f"{int(job['excluded_rows']):,} source rows excluded."
            )
            return

        st.dataframe(
            pd.DataFrame([density_importer.preview(con, job_id)]),
            hide_index=True, width="stretch",
        )
        group_count = density_importer.duplicate_group_count(con, job_id)
        if group_count:
            st.subheader("Duplicate review")
            st.caption(
                "Every duplicate occurrence is shown. Edit values if needed, then choose Keep or "
                "Delete for every row. Delete excludes that source occurrence from this import; it "
                "does not remove previously active data. Zero or one row may be kept for each identity."
            )
            page_size = 50
            page_count = max(1, (group_count + page_size - 1) // page_size)
            review_page = st.number_input(
                "Duplicate group page", min_value=1, max_value=page_count, value=1, step=1,
                key=f"density_duplicate_page_{job_id}",
            )
            groups = density_importer.duplicate_groups(
                con, job_id, page_size, (int(review_page) - 1) * page_size
            )
            st.dataframe(pd.DataFrame([{
                "SupplierCode": row["supplier_code"],
                "Supplier PO": row["supplier_po"],
                "Child PO": row["child_po"],
                "Line Code": row["line_code"],
                "Occurrences": int(row["occurrences"]),
                "Type": row["duplicate_kind"],
                "Undecided": int(row["undecided"]),
                "Kept": int(row["kept"]),
            } for row in groups]), hide_index=True, width="stretch")
            group_labels = {
                row["row_key"]: (
                    f"Source row {row['first_row']} · {row['occurrences']} occurrences · "
                    f"{row['duplicate_kind']} · {row['undecided']} undecided · {row['kept']} kept"
                ) for row in groups
            }
            selected_key = st.selectbox(
                f"Duplicate identity ({group_count:,} total groups)",
                list(group_labels), format_func=group_labels.get,
                key=f"density_duplicate_group_{job_id}_{review_page}",
            )
            rows = density_importer.duplicate_rows(con, job_id, selected_key)
            display = []
            for row in rows:
                item = {
                    "Stage row": int(row["id"]),
                    "Source row": int(row["source_row_number"]),
                    "Decision": (
                        "Keep" if row["decision"] == "keep" else
                        "Delete" if row["decision"] == "exclude" else ""
                    ),
                    "Duplicate type": row["duplicate_kind"],
                }
                item.update({header: row[column] for column, header in core.DENSITY_FIELDS.items()})
                display.append(item)
            edited = st.data_editor(
                pd.DataFrame(display), hide_index=True, width="stretch",
                disabled=["Stage row", "Source row", "Duplicate type"],
                column_config={
                    "Decision": st.column_config.SelectboxColumn(
                        "Decision", options=["", "Keep", "Delete"], required=True,
                    )
                },
                key=f"density_duplicate_editor_{job_id}_{selected_key}",
            )
            if st.button(
                "Save duplicate decisions and edits", type="primary",
                icon=":material/save:", key=f"density_save_duplicates_{job_id}_{selected_key}",
            ):
                try:
                    changes = []
                    for record in edited.to_dict("records"):
                        choice = record["Decision"]
                        values = {
                            "id": record["Stage row"],
                            "decision": "keep" if choice == "Keep" else
                                        "exclude" if choice == "Delete" else "",
                        }
                        for column, header in core.DENSITY_FIELDS.items():
                            value = record.get(header)
                            values[column] = None if pd.isna(value) else value
                        changes.append(values)
                    density_importer.save_duplicate_rows(con, job_id, changes)
                except Exception as exc:
                    st.error(f"Duplicate changes were not saved. {exc}")
                else:
                    st.success("Duplicate decisions and edits saved.")
                    st.rerun()

        status = density_importer.review_status(con, job_id)
        if status["undecided"]:
            st.warning(f"{status['undecided']:,} duplicate rows still need a decision.")
        if status["multiple_kept"]:
            st.error(
                f"{status['multiple_kept']:,} identities have more than one kept row. "
                "Keep no more than one row in each group."
            )
        if st.button(
            "Update Density data", type="primary", icon=":material/sync:",
            key=f"manage_primary_density_import_{job_id}", disabled=not status["ready"],
        ):
            try:
                density_importer.request_merge(con, job_id)
            except Exception as exc:
                st.error(f"Density import failed. Existing Density data is unchanged. {exc}")
            else:
                clear_built_reports()
                st.session_state["import_flash"] = "Density update queued safely in the background."
                st.rerun()


def upload_sources(con):
    """Render compact upload choices; validation and database changes stay separate."""
    ebiz_status = core.ebiz_status(con)
    tracker_files = core.tracker_files(con)
    tracker_rows = sum(item["STD"] + item["CUS"] for item in tracker_files)
    tracker_loaded = max(
        (item["imported_at"] or "" for item in tracker_files), default=""
    ).replace("T", " ")[:16]
    with st.container(key="manage_import_sources"):
        tracker_column, ebiz_column, density_column = st.columns(3, gap="small")
        with tracker_column:
            st.subheader("Tracker workbooks")
            if tracker_files:
                st.caption(
                    f"Current data: {tracker_rows:,} rows from {len(tracker_files)} file(s) · "
                    f"Last loaded: {tracker_loaded or 'Unknown'}"
                )
            else:
                st.caption("No Tracker data loaded · XLSX or XLSM · multiple files allowed")
            tracker_uploads = st.file_uploader(
                "Tracker workbooks",
                type=["xlsx", "xlsm"],
                accept_multiple_files=True,
                key="tracker_upload",
                label_visibility="collapsed",
            )
        with ebiz_column:
            st.subheader("eBiz exports")
            if ebiz_status:
                st.caption(
                    f"Current data: {ebiz_status[0]:,} rows from {len(ebiz_status[1])} file(s) · "
                    f"Last loaded: {ebiz_status[2].replace('T', ' ')[:16]}"
                )
            else:
                st.caption("No eBiz data loaded · XLSX or XLSM · multiple files allowed")
            ebiz_uploads = st.file_uploader(
                "eBiz exports",
                type=["xlsx", "xlsm"],
                accept_multiple_files=True,
                key="ebiz_upload",
                label_visibility="collapsed",
            )
        with density_column:
            st.subheader("Density reports")
            density_status = core.density_status(con)
            if density_status:
                rows, files, loaded, imports = density_status
                st.caption(
                    f"Current data: {rows:,} rows from {files} active file(s) · "
                    f"{imports} upload(s) retained · Last loaded: {loaded.replace('T', ' ')[:16]}"
                )
            else:
                st.caption("No Density data loaded · CSV, XLSX or XLSM")
            density_uploads = st.file_uploader(
                "Density reports", type=["csv", "xlsx", "xlsm"],
                accept_multiple_files=False,
                key=f"density_upload_{st.session_state.get('density_upload_version', 0)}",
                label_visibility="collapsed",
            )
    return tracker_uploads, ebiz_uploads, density_uploads


@page
def main():
    con = core.connect()
    tracker_count = sum(core.editable_row_count(con, kind) for kind in core.TABLES)
    report_page_header("Data import", "Tracker<br>rows", f"{tracker_count:,}")
    if message := st.session_state.pop("import_flash", None):
        st.success(message, icon=":material/check_circle:")
        st.toast(message, icon=":material/check_circle:")
    tracker_uploads, ebiz_uploads, density_uploads = upload_sources(con)
    tracker_import(con, tracker_uploads)
    saved_date_corrections(con)
    saved_calc_check(con)
    ebiz_import(con, ebiz_uploads)
    density_import(con, density_uploads)


main()
