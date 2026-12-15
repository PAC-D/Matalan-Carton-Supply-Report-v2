from datetime import date
from io import BytesIO
from zipfile import ZipFile

from openpyxl import load_workbook

from compliance_reporting.data import DENSITY_HEADERS, build_context
from compliance_reporting.excel import render_workbook
from compliance_reporting.pdf import _render_html
from compliance_reporting.rules import classify_line
import compliance_reporting.package as report_package


def source(status, planned="2026-09-10", confirmation=None, submitted=None, **values):
    row = {header: None for header in DENSITY_HEADERS}
    row.update({
        "SupplierCode": "100",
        "Supplier": "Example Supplier",
        "Factory": "Factory A",
        "Origin Country": "Bangladesh",
        "Planned Ship Date": planned,
        "Supplier PO": "PO-1",
        "Child PO": "CH-1",
        "Line Code": "LN-1",
        "PO Qty": "100",
        "Pieces Per Outer": "10",
        "Outer Carton Type": "S-B1 595x285x375",
        "Outer Carton Length (mm)": "595",
        "Outer Carton Width (mm)": "285",
        "Outer Carton Height (mm)": "375",
        "Packaging Supplier": "Pack Co",
        "Packaging Confirmation Status": status,
        "Packaging Confirmation Supplier Submission Date Stamp": submitted,
        "Packaging Confirmation EV/Matalan Confirmation": confirmation,
        "Number of cartons": "10",
    })
    row.update(values)
    return row


def item(row):
    return {"source": row, "source_file": "density.csv", "imported_at": "2026-12-13 10:00:00"}


def test_classification_matrix_uses_strict_before_date_rule():
    assert classify_line(source("Approved", confirmation="2026-09-09 23:59:59")).compliant
    same_day = classify_line(source("Approved", confirmation="2026-09-10 00:00:00"))
    assert not same_day.compliant
    assert same_day.reason == "Approved on/after planned ship date"
    assert not classify_line(source("Approved", confirmation="2026-09-11 01:00:00")).compliant


def test_classification_matrix_covers_latest_density_statuses():
    pending = classify_line(source("Pending"))
    awaiting = classify_line(source("Awaiting Approval", submitted="2026-09-09 10:00:00"))
    rejected = classify_line(source("Rejected", confirmation="2026-09-09 11:00:00"))
    escalated = classify_line(source("Escalated", confirmation="2026-09-09 11:00:00"))
    unknown = classify_line(source("New Future Status"))
    assert pending.reason == "Not submitted"
    assert awaiting.reason == "Awaiting approval"
    assert rejected.reason == "Rejected"
    assert escalated.reason == "Escalated"
    assert unknown.reason == "Unknown status: New Future Status"
    assert not any(result.compliant for result in (pending, awaiting, rejected, escalated, unknown))


def context():
    rows = [
        item(source("Approved", confirmation="2026-09-09 10:00:00")),
        item(source(
            "Rejected", confirmation="2026-09-10 10:00:00",
            **{"Child PO": "CH-2", "Line Code": "LN-2", "Outer Carton Type": "", "Number of cartons": "5"},
        )),
    ]
    return build_context(rows, rows, date(2026, 9, 1), "Example Supplier")


def test_context_reconciles_metrics_and_carton_usage():
    report = context()
    assert report["total_lines"] == 2
    assert report["compliant_lines"] == 1
    assert report["non_compliant_lines"] == 1
    assert report["compliance_rate"] == 50.0
    assert report["cartons"] == 15
    assert report["standard_cartons"] == 10
    assert report["standard_carton_rate"] == 66.7
    assert report["factory_rows"][0]["rejected"] == 1


def test_workbook_contains_only_original_density_columns():
    workbook = load_workbook(BytesIO(render_workbook(context())), data_only=False)
    sheet = workbook["Density Data"]
    assert workbook.sheetnames == ["Density Data"]
    assert [cell.value for cell in sheet[1]] == DENSITY_HEADERS
    assert sheet.max_column == 43
    assert sheet.max_row == 3
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref is None
    assert sheet.tables["DensityData"].autoFilter.ref == "A1:AQ3"
    assert "Compliance Status" not in [cell.value for cell in sheet[1]]


def test_html_is_matalan_specific_and_has_required_sections():
    output = _render_html(context())
    for text in (
        "Matalan Supplier Compliance Report", "Associated factories", "Line status by factory",
        "Carton usage by factory", "Report notes", "Transaction details",
    ):
        assert text in output
    for forbidden in ("Ranking", "Prepared By", "Primark", "Corrugated"):
        assert forbidden.casefold() not in output.casefold()


def test_package_contains_one_pdf_and_one_excel_without_duplicate_cached_bytes(monkeypatch):
    monkeypatch.setattr(report_package, "render_pdf", lambda report: b"pdf")
    monkeypatch.setattr(report_package, "render_workbook", lambda report: b"xlsx")
    package = report_package.build_supplier_package(context())
    with ZipFile(BytesIO(package["zip"])) as archive:
        assert archive.namelist() == [
            "PDF/Example_Supplier_September_2026.pdf",
            "Excel/Example_Supplier_September_2026.xlsx",
        ]
        assert archive.read(archive.namelist()[0]) == b"pdf"
        assert archive.read(archive.namelist()[1]) == b"xlsx"
    assert "pdf" not in package and "excel" not in package
