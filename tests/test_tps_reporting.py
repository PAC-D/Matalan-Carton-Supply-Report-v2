from datetime import date
from io import BytesIO

from openpyxl import load_workbook
import pytest

from tps_reporting.data import build_report_context, entity_options, normalise_name
from tps_reporting.excel import render_workbook
from tps_reporting.pdf import _render_html
from tps_reporting import jobs


def row(supplier, factory, packaging, when, quantity, detail=None):
    return {
        "_supplier": supplier,
        "_factory": factory,
        "_packaging_supplier": packaging,
        "_packaging_key": packaging.upper(),
        "_date": when,
        "_quantity": quantity,
        "_source_file": "fixture.xlsx",
        "detail": detail or {},
    }


def dataset():
    return {
        "start": date(2026, 1, 1),
        "end": date(2026, 3, 31),
        "packaging_keys": (),
        "density": [
            row("ACME Ltd.", "Factory A|100", "Pack One", "2026-01-10", 300,
                {"Supplier": "ACME Ltd.", "Factory": "Factory A|100", "Number of cartons": 300}),
            row("ACME Ltd.", "Factory B", "Pack Two", "2026-03-10", 150,
                {"Supplier": "ACME Ltd.", "Factory": "Factory B", "Number of cartons": 150}),
        ],
        "tracker": [
            row("acme ltd", "Factory A", "Pack One", "2026-02-12", 320,
                {"Supplier Name": "acme ltd", "Factory Name": "Factory A", "Carton QTY": 320}),
            row("Tracker Only", "Factory C", "Pack Three", "2026-02-15", 25,
                {"Supplier Name": "Tracker Only", "Factory Name": "Factory C", "Carton QTY": 25}),
        ],
    }


def test_name_matching_is_deterministic_not_fuzzy():
    assert normalise_name(" Factory A|100 ") == normalise_name("factory-a")
    assert normalise_name("ACME Limited") != normalise_name("ACME Ltd")


def test_supplier_and_factory_report_options_exist():
    data = dataset()
    suppliers = {item["name"] for item in entity_options(data, "Supplier")}
    factories = {item["name"] for item in entity_options(data, "Factory")}
    assert suppliers == {"ACME Ltd.", "Tracker Only"}
    assert factories == {"Factory A", "Factory B", "Factory C"}


def test_context_uses_documented_calculations():
    data = dataset()
    key = normalise_name("ACME Ltd")
    context = build_report_context(data, "Supplier", key)
    assert context["subject"] == {
        "Name": "ACME Ltd.",
        "Total order": 450,
        "Actual collected": 320,
        "Average monthly need": 150,
        "Remaining": 130,
        "Over collected": 0,
        "Variance": -130,
        "Collection rate": 71.1,
        "Status": "Within allocation",
        "Density rows": 2,
        "Tracker rows": 1,
    }
    assert [row["Month"] for row in context["monthly_rows"]] == ["2026-01", "2026-02", "2026-03"]
    assert {row["Name"]: row["Status"] for row in context["factory_rows"]} == {
        "Factory A": "Over allocation",
        "Factory B": "No collection",
    }


def test_workbook_has_all_required_sheets_and_detail_columns():
    context = build_report_context(dataset(), "Supplier", normalise_name("ACME Ltd"))
    workbook = load_workbook(BytesIO(render_workbook(context)), data_only=False)
    assert workbook.sheetnames == [
        "Overview", "Supplier Comparison", "Factory Comparison", "Packaging Suppliers",
        "Monthly Requirements", "Density Detail", "Tracker Detail", "Unmatched Names", "Methodology",
    ]
    density_headers = [cell.value for cell in workbook["Density Detail"][1]]
    tracker_headers = [cell.value for cell in workbook["Tracker Detail"][1]]
    assert {"Supplier", "Factory", "Number of cartons"} <= set(density_headers)
    assert {"Supplier Name", "Factory Name", "Carton QTY"} <= set(tracker_headers)
    assert workbook["Density Detail"].freeze_panes == "A2"
    assert workbook["Density Detail"].auto_filter.ref


def test_html_is_matalan_specific_and_contains_both_annexes():
    context = build_report_context(dataset(), "Factory", normalise_name("Factory A"))
    output = _render_html(context)
    for text in (
        "Matalan Carton Supply Report", "TPS detailed factory report",
        "Density order details", "Tracker collection details",
    ):
        assert text.casefold() in output.casefold()
    for forbidden in ("Primark", "Dean Moss", "Compliance Report (Initial Lines Only)"):
        assert forbidden not in output


def test_background_job_replacement_cancels_the_active_job(monkeypatch):
    submitted = []

    class Executor:
        def submit(self, function, job):
            submitted.append((function, job))

    monkeypatch.setattr(jobs, "_executor", Executor())
    monkeypatch.setattr(jobs, "_current_job", None)
    first = jobs.start_job(
        "Supplier", date(2026, 1, 1), date(2026, 1, 31), [], ["one"]
    )
    first_job = submitted[0][1]
    assert first["status"] == "queued"
    assert jobs.active_job()["level"] == "Supplier"

    replacement = jobs.replace_job(
        "Factory", date(2026, 1, 1), date(2026, 1, 31), [], ["factory-one"]
    )
    assert first_job.cancel_event.is_set()
    assert first_job.status == "cancelling"
    assert replacement["level"] == "Factory"
    assert jobs.active_job()["job_id"] == replacement["job_id"]
    with pytest.raises(jobs.JobConflict):
        jobs.start_job(
            "Supplier", date(2026, 1, 1), date(2026, 1, 31), [], ["two"]
        )
