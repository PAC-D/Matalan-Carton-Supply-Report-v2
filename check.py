"""Self-check for the carton tracker. Run: python -m pytest check.py -v"""
import gc
import logging
import os
import re
import time
import zipfile
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import openpyxl
import psycopg
import pypdf
import pytest

import core
import density_importer
import reports
import web_ui

HERE = Path(__file__).parent
DEMO = HERE / "samples" / "Matalan Carton Shipment Tracking_NPS_BD Aug-26.xlsx"
TW = "Transworld Packaging (BD) Ltd."
UG = "Uniglory Packaging Industries Ltd."
TW_KEY = "TRANSWORLD"
UG_KEY = "UNIGLORY"


TEST_DATABASE_URL = os.environ.get("TEST_DATABASE_URL", "postgresql://postgres:postgres@localhost:5432/postgres")


@pytest.fixture(autouse=True)
def pg(monkeypatch):
    """A clean database for every test; core.connect() finds it through DATABASE_URL."""
    with psycopg.connect(TEST_DATABASE_URL, autocommit=True) as con:
        con.execute("DROP SCHEMA public CASCADE")
        con.execute("CREATE SCHEMA public")
    core._ready.clear()
    monkeypatch.setenv("DATABASE_URL", TEST_DATABASE_URL)
    yield TEST_DATABASE_URL


def insert(con, kind, **values):
    cols = ", ".join(values)
    marks = ", ".join(["%s"] * len(values))
    with con.transaction():
        con.execute(f"INSERT INTO {core.TABLES[kind]} ({cols}) VALUES ({marks})", list(values.values()))


def test_shared_chrome_reserves_header_space_without_a_footer(monkeypatch):
    rendered = []
    monkeypatch.setattr(web_ui.st, "html", rendered.append)

    web_ui.app_chrome()
    web_ui.header("Dashboard")

    assert "mc-topbrand-spacer" in rendered[1]
    assert '[data-testid="stHeader"]::after' in rendered[0]
    assert "data:image/png;base64" in rendered[0]
    assert "height: 68px" in web_ui.THEME
    assert rendered[1] == "<div class='mc-topbrand-spacer' aria-hidden='true'></div>"
    assert "class='mc-topbrand'" not in rendered[1]
    assert "class='mc-topbrand'" not in rendered[2]
    assert "mc-header" in rendered[2]
    assert len(rendered) == 3


def test_quarter_mapping(tmp_path):
    con = core.connect()
    cases = {
        "2025-11-30": (2025, 4), "2025-12-01": (2026, 1), "2026-03-31": (2026, 1), "2026-04-01": (2026, 2),
        "2026-08-31": (2026, 3), "2026-09-30": (2026, 3), "2026-10-01": (2026, 4), "2026-12-31": (2026, 4),
        "2027-01-01": (2027, 1),
    }
    for d in cases:
        insert(con, "STD", shipment_date=d, carton_qty=1, unit_price=1.0, total_amount=1.0)
    got = {r["shipment_date"]: (r["fiscal_year"], r["quarter"]) for r in con.execute("SELECT * FROM v_std")}
    assert got == cases


def test_rate_follows_shipment_date(tmp_path):
    con = core.connect()
    insert(con, "CUS", shipment_date="2026-06-30", carton_qty=100, unit_price=2.0, total_amount=200.0)
    insert(con, "CUS", shipment_date="2026-07-01", carton_qty=100, unit_price=2.0, total_amount=200.0)
    insert(con, "STD", shipment_date="2026-07-01", carton_qty=100, unit_price=2.0, total_amount=200.0)
    cus = {r["shipment_date"]: r for r in con.execute("SELECT * FROM v_cus")}
    assert cus["2026-06-30"]["matalan_rebate"] == pytest.approx(20.0)  # 10%
    assert cus["2026-06-30"]["pacd"] == pytest.approx(13.5)  # (200 - 20) * 7.5%
    assert cus["2026-07-01"]["matalan_rebate"] == pytest.approx(10.0)  # 5% from Q3 2026
    assert cus["2026-07-01"]["pacd"] == pytest.approx(14.25)  # (200 - 10) * 7.5%
    std = con.execute("SELECT * FROM v_std").fetchone()
    assert std["matalan_rebate"] == pytest.approx(10.0)  # 5%
    assert std["pacd"] == pytest.approx(7.6)  # (200 - 10) * 4%


def test_rebate_uses_unit_price_and_pacd_uses_total(tmp_path):
    con = core.connect()
    insert(con, "STD", shipment_date="2026-08-01", carton_qty=100, unit_price=2.0, total_amount=999.0)
    r = con.execute("SELECT * FROM v_std").fetchone()
    assert r["matalan_rebate"] == pytest.approx(10.0)  # 2.0 * 100 * 5%
    assert r["pacd"] == pytest.approx((999.0 - 10.0) * 0.04)


def test_row_without_date_has_no_rate_or_quarter(tmp_path):
    con = core.connect()
    insert(con, "CUS", shipment_date=None, carton_qty=5, unit_price=1.0, total_amount=5.0)
    r = con.execute("SELECT * FROM v_cus").fetchone()
    assert (r["pacd"], r["matalan_rebate"], r["fiscal_year"], r["quarter"]) == (None, None, None, None)


def test_view_numbers_are_python_ints_and_floats():
    con = core.connect()
    insert(con, "STD", shipment_date="2026-08-01", carton_qty=100, unit_price=2.0, total_amount=200.0)
    r = con.execute("SELECT * FROM v_std").fetchone()
    assert type(r["fiscal_year"]) is int and type(r["quarter"]) is int
    assert type(r["pacd"]) is float and type(r["matalan_rebate"]) is float
    totals = con.execute("SELECT SUM(carton_qty), SUM(total_amount) FROM v_std").fetchone()
    assert type(totals[0]) is int and type(totals[1]) is float


def test_rows_read_by_name_and_position():
    con = core.connect()
    r = con.execute("SELECT 1 AS a, 'x' AS b").fetchone()
    assert (r[0], r["b"], dict(r), tuple(r)) == (1, "x", {"a": 1, "b": "x"}, (1, "x"))


def test_connect_without_url_is_a_clear_error(monkeypatch):
    monkeypatch.delenv("DATABASE_URL")
    with pytest.raises(RuntimeError, match="DATABASE_URL is not set"):
        core.connect()


def test_quarter_labels_follow_the_year():
    assert core.quarter_label(2026, 1) == "Q1 2026 (Dec-Mar)"
    assert core.quarter_label(2026, 3) == "Q3 2026 (Jul-Sep)"
    assert core.quarter_label(2026, 4) == "Q4 2026 (Oct-Dec)"
    assert core.quarter_label(2027, 1) == "Q1 2027 (Jan-Mar)"


def test_cache_keys_change_with_the_cache_version(monkeypatch):
    before = core.cache_key("x", 1)
    monkeypatch.setattr(core, "CACHE_VERSION", core.CACHE_VERSION + 1)
    assert core.cache_key("x", 1) != before


def test_connect_is_repeatable_and_seeds_once(tmp_path):
    core.connect()
    con = core.connect()
    assert con.execute("SELECT COUNT(*) FROM rates").fetchone()[0] == 4


def test_connect_does_not_rewrite_a_current_schema(monkeypatch):
    core.connect()

    def fail():
        raise AssertionError("schema re-run on a current database")

    monkeypatch.setattr(core, "_schema", fail)
    core.connect()


@pytest.mark.parametrize("name, key", [
    ("M&U  Packaging Ltd.", "M&U"),
    ("Transworld  Packaging ( BD ) Ltd", "TRANSWORLD"),
    ("UNIGLORY PACKAGING IND LTD.", "UNIGLORY"),
    ("  ", None),
    (None, None),
])
def test_supplier_key(name, key):
    assert core.supplier_key(name) == key


def rec(ship="2026-08-03", sup="Pack A Ltd.", qty=100, price=1.0, **kw):
    """One tracker row for make_xlsx. Keys are core.COLUMNS names."""
    row = {
        "shipment_date": datetime.fromisoformat(ship) if ship else None,
        "packaging_supplier": sup,
        "carton_qty": qty,
        "unit_price": price,
        "final_price": price,
        "total_amount": qty * price if qty and price else None,
    }
    row.update(kw)
    return row


def make_xlsx(path, std=(), cus=(), drop=None, formula_total=False, names=("TRACK_STD", "TRACK_CUS"),
              header_row=2):
    """Write a minimal tracker workbook: headers in header_row, data right below."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in zip(names, (std, cus)):
        ws = wb.create_sheet(name)
        cols = [c for c in core.COLUMNS if c != drop]
        for i, c in enumerate(cols, 1):
            ws.cell(header_row, i, core.HEADERS[c])
        for r, row in enumerate(rows, header_row + 1):
            for i, c in enumerate(cols, 1):
                value = "=1+1" if c == "total_amount" and formula_total else row.get(c)
                ws.cell(r, i, value)
    wb.save(path)
    return path


def test_demo_import_counts_and_totals(tmp_path):
    con = core.connect()
    data = core.read_workbook(DEMO)
    assert {k: len(v) for k, v in data.items()} == {"STD": 88, "CUS": 118}
    assert core.save_many(con, {DEMO.name: data})[DEMO.name] == {"STD": 88, "CUS": 118}

    def sums(view):
        return tuple(con.execute(f"SELECT SUM(carton_qty), SUM(total_amount), SUM(pacd), "
                                 f"SUM(matalan_rebate) FROM {view}").fetchone())

    assert sums("v_std") == pytest.approx((28001, 33646.9152, 1278.5828, 1682.3458), abs=1e-3)
    assert sums("v_cus") == pytest.approx((41529, 37815.6551, 2694.3654, 1890.7828), abs=1e-3)

    core.save_many(con, {DEMO.name: core.read_workbook(DEMO)})  # importing again replaces, not duplicates
    assert con.execute("SELECT COUNT(*) FROM track_std").fetchone()[0] == 88
    assert con.execute("SELECT COUNT(*) FROM track_cus").fetchone()[0] == 118


def test_supplier_names_with_quotes_and_percent_import_safely(tmp_path):
    con = core.connect()
    name = "M&U 100% O'Neil Pack Ltd."
    make_xlsx(tmp_path / "q.xlsx", std=[rec(sup=name)])
    data = core.read_workbook(tmp_path / "q.xlsx")
    assert core.preview(con, data)[0]["Supplier"] == "M&U"
    core.save_many(con, {"q.xlsx": data})
    row = con.execute("SELECT packaging_supplier, supplier_key FROM track_std").fetchone()
    assert tuple(row) == (name, "M&U")


def test_template_rows_are_skipped(tmp_path):
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec(), {"carton_selection": "Custom", "flute": "BC-Flute"}])
    assert len(core.read_workbook(path)["STD"]) == 1


def test_values_are_cleaned(tmp_path):
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec(supplier_name="Lariz Fashion Ltd ", ebiz_so=7124457,
                                                   ebiz_customer_ref="#N/A")])
    row = core.read_workbook(path)["STD"][0]
    assert row["supplier_name"] == "Lariz Fashion Ltd"
    assert row["ebiz_so"] == "7124457"
    assert row["ebiz_customer_ref"] is None
    assert row["shipment_date"] == "2026-08-03"
    assert row["carton_qty"] == 100


def test_sheet_names_match_any_case(tmp_path):
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec()], cus=[rec()], names=("track_std", "Track_Cus"))
    assert {k: len(v) for k, v in core.read_workbook(path).items()} == {"STD": 1, "CUS": 1}


def test_missing_sheet_is_an_error(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "TRACK_STD"
    wb.save(tmp_path / "a.xlsx")
    with pytest.raises(core.ImportFileError, match="TRACK_CUS"):
        core.read_workbook(tmp_path / "a.xlsx")


def test_missing_header_is_an_error(tmp_path):
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec()], drop="carton_qty")
    with pytest.raises(core.ImportFileError, match="Carton QTY"):
        core.read_workbook(path)


def test_headers_in_row_1_are_found(tmp_path):
    # exported per-supplier trackers have no title row: headers in row 1, data from row 2
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec(), rec(qty=7)], cus=[rec()], header_row=1)
    data = core.read_workbook(path)
    assert [(r["_row"], r["carton_qty"]) for r in data["STD"]] == [(2, 100), (3, 7)]
    assert [r["_row"] for r in data["CUS"]] == [2]


def test_sheet_without_header_row_is_an_error(tmp_path):
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec()], drop="shipment_date")
    with pytest.raises(core.ImportFileError, match="TRACK_STD: header row not found"):
        core.read_workbook(path)


def test_file_without_cached_values_is_an_error(tmp_path):
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec()], formula_total=True)
    with pytest.raises(core.ImportFileError, match="no calculated values"):
        core.read_workbook(path)


TODAY = date(2026, 10, 7)


def date_check(con, tmp_path, *recs, name="a.xlsx"):
    """Read a STD-only workbook of recs and run the date check. Returns (files, reused, issues)."""
    files = {name: core.read_workbook(make_xlsx(tmp_path / name, std=recs))}
    reused, issues = core.check_dates(con, files, today=TODAY)
    return files, reused, issues


def proposals(issues):
    return [(i["Excel row"], i["Problem"], i["PO Received Date"], i["Shipment Date"]) for i in issues]


def test_dates_that_look_right_are_not_listed(tmp_path):
    con = core.connect()
    _, reused, issues = date_check(con, tmp_path,
                                   rec(ship="2025-12-21", po_received_date=datetime(2025, 12, 6)),
                                   rec(ship="2026-04-21", po_received_date=datetime(2025, 12, 25)),  # long lead time
                                   rec(ship="2026-04-21"))  # no PO date
    assert (reused, issues) == (0, [])


def test_text_dates_are_read_day_first(tmp_path):
    con = core.connect()
    files, _, issues = date_check(con, tmp_path, rec(ship="2025-12-21", po_received_date="18/12/2025"))
    assert files["a.xlsx"]["STD"][0]["po_received_date"] == "2025-12-18"
    assert proposals(issues) == [(3, "PO Received Date typed as text, read as day/month/year",
                                  date(2025, 12, 18), date(2025, 12, 21))]
    assert issues[0]["PO Received Date in file"] == "18/12/2025"


def test_swapped_po_date_gets_a_suggestion(tmp_path):
    # factory typed 06/12/2025 on a month-first PC: Excel stored 12 June
    con = core.connect()
    _, _, issues = date_check(con, tmp_path, rec(ship="2025-12-21", po_received_date=datetime(2025, 6, 12)))
    assert proposals(issues) == [(3, "PO Received Date: day and month look swapped",
                                  date(2025, 12, 6), date(2025, 12, 21))]
    assert issues[0]["PO Received Date in file"] == "12-Jun-2025"


def test_swapped_shipment_date_gets_a_suggestion(tmp_path):
    con = core.connect()
    _, _, issues = date_check(con, tmp_path, rec(ship="2026-02-04", po_received_date=datetime(2026, 3, 20)),
                              rec(ship="2026-12-05"))  # after TODAY
    assert proposals(issues) == [
        (3, "Shipment Date: day and month look swapped", date(2026, 3, 20), date(2026, 4, 2)),
        (4, "Shipment Date is in the future; day and month look swapped", None, date(2026, 5, 12))]


def test_po_date_without_its_year_gets_the_shipment_year(tmp_path):
    con = core.connect()
    _, _, issues = date_check(con, tmp_path, rec(ship="2026-06-15", po_received_date=datetime(1900, 6, 13)),
                              rec(ship="2026-01-05", po_received_date=datetime(1900, 12, 28)))
    assert proposals(issues) == [
        (3, "PO Received Date is before 2020; the year looks wrong", date(2026, 6, 13), date(2026, 6, 15)),
        (4, "PO Received Date is before 2020; the year looks wrong", date(2025, 12, 28), date(2026, 1, 5))]


def test_po_after_shipment_is_listed_without_a_suggestion(tmp_path):
    con = core.connect()
    _, _, issues = date_check(con, tmp_path, rec(ship="2026-04-07", po_received_date=datetime(2026, 4, 18)),
                              rec(ship="2026-04-07", po_received_date=datetime(1900, 6, 13)))
    assert proposals(issues) == [
        (3, "PO Received Date is after Shipment Date", date(2026, 4, 18), date(2026, 4, 7)),
        (4, "PO Received Date is before 2020", date(1900, 6, 13), date(2026, 4, 7))]


def test_missing_or_bad_shipment_date_is_listed_and_kept(tmp_path):
    con = core.connect()
    files, _, issues = date_check(con, tmp_path, rec(), rec(ship=None, shipment_date="TBC"), rec(ship=None))
    assert proposals(issues) == [
        (4, "Shipment Date is not a date; the row is left out of reports", None, None),
        (5, "Shipment Date is empty; the row is left out of reports", None, None)]
    core.save_many(con, files)
    assert con.execute("SELECT COUNT(*) FROM v_std WHERE quarter IS NULL").fetchone()[0] == 2


def test_reviewed_dates_are_imported_and_reused_next_time(tmp_path):
    con = core.connect()
    bad = rec(ship="2025-12-21", po_received_date=datetime(2025, 6, 12))
    files, _, issues = date_check(con, tmp_path, bad, rec())
    core.apply_dates(issues, [(date(2025, 12, 5), date(2025, 12, 20))])  # user's own choice
    core.save_many(con, files)
    assert [tuple(r) for r in con.execute("SELECT po_received_date, shipment_date FROM track_std ORDER BY id")] == [
        ("2025-12-05", "2025-12-20"), (None, "2026-08-03")]

    # next month's cumulative file carries the same row: corrected again, not listed
    files, reused, issues = date_check(con, tmp_path, bad, rec(), rec(qty=7), name="b.xlsx")
    assert (reused, issues) == (1, [])
    assert files["b.xlsx"]["STD"][0]["po_received_date"] == "2025-12-05"
    assert files["b.xlsx"]["STD"][0]["shipment_date"] == "2025-12-20"
    saved = core.saved_dates(con)
    assert len(saved) == 1 and saved[0].pop("key") and saved[0].pop("Saved at")
    assert saved[0] == {
        "Sheet": "TRACK_STD", "Packaging supplier": "Pack A Ltd.", "eBiz Sales Order #": None, "Carton QTY": 100,
        "PO Received Date in file": "12-Jun-2025", "Shipment Date in file": "21-Dec-2025",
        "PO Received Date": "05-Dec-2025", "Shipment Date": "20-Dec-2025"}


def test_changed_row_is_checked_again(tmp_path):
    con = core.connect()
    files, _, issues = date_check(con, tmp_path, rec(ship="2025-12-21", po_received_date=datetime(2025, 6, 12)))
    core.apply_dates(issues, [(date(2025, 12, 6), date(2025, 12, 21))])
    core.save_many(con, files)
    _, reused, issues = date_check(con, tmp_path, rec(ship="2025-12-21", po_received_date=datetime(2025, 6, 12),
                                                      qty=99), name="b.xlsx")
    assert reused == 0 and len(issues) == 1


def test_forgotten_correction_is_checked_again(tmp_path):
    con = core.connect()
    bad = rec(ship="2025-12-21", po_received_date=datetime(2025, 6, 12))
    files, _, issues = date_check(con, tmp_path, bad)
    core.apply_dates(issues, [(date(2025, 12, 6), date(2025, 12, 21))])
    core.save_many(con, files)
    core.forget_dates(con, [core.saved_dates(con)[0]["key"]])
    assert core.saved_dates(con) == []
    _, reused, issues = date_check(con, tmp_path, bad, name="b.xlsx")
    assert reused == 0 and len(issues) == 1



def test_reimport_replaces_only_overlapping_supplier_months(tmp_path):
    con = core.connect()
    first = make_xlsx(tmp_path / "a.xlsx", std=[rec(sup="A"), rec(sup="A"), rec(sup="B"),
                                                rec(ship="2026-07-15", sup="A")])
    core.save_many(con, {"a.xlsx": core.read_workbook(first)})
    second = core.read_workbook(make_xlsx(tmp_path / "b.xlsx", std=[rec(sup="A", qty=5)]))
    assert core.preview(con, second) == [{"Sheet": "TRACK_STD", "Supplier": "A", "Spellings in file": "A",
                                          "Shipment month": "2026-08", "Rows in file": 1,
                                          "Rows replaced in DB": 2}]
    core.save_many(con, {"b.xlsx": second})
    got = sorted((r["packaging_supplier"], r["shipment_date"], r["carton_qty"])
                 for r in con.execute("SELECT * FROM track_std"))
    assert got == [("A", "2026-07-15", 100), ("A", "2026-08-03", 5), ("B", "2026-08-03", 100)]


def test_supplier_spellings_merge(tmp_path):
    con = core.connect()
    spellings = ["M&U Packaging Ltd", "M&U Packaging Ltd", "M&U  Packaging Ltd.", "m&u packaging ltd."]
    data = core.read_workbook(make_xlsx(tmp_path / "a.xlsx", std=[rec(sup=s, qty=10 * i)
                                                                  for i, s in enumerate(spellings, 1)]))
    assert core.preview(con, data) == [{
        "Sheet": "TRACK_STD", "Supplier": "M&U",
        "Spellings in file": "M&U  Packaging Ltd. / M&U Packaging Ltd / m&u packaging ltd.",
        "Shipment month": "2026-08", "Rows in file": 4, "Rows replaced in DB": 0}]
    core.save_many(con, {"a.xlsx": data})
    assert core.suppliers(con) == ["M&U"]
    assert core.supplier_name(con, "M&U") == "M&U Packaging Ltd"
    _, rows = summary_sheet(reports.summary_xlsx(con, 2026)[1])
    assert [r[0] for r in rows if r[0] and r[0].startswith("M&U")] == ["M&U Packaging Ltd"] * 2  # overview, block
    assert [r[4] for r in rows if r[0] == "Grand Total"] == [10 + 20 + 30 + 40]


def test_spelling_fixed_on_reimport_replaces_rows(tmp_path):
    con = core.connect()
    old = make_xlsx(tmp_path / "a.xlsx", std=[rec(sup="Uniglory Packging Industries Ltd.")] * 2)
    core.save_many(con, {"a.xlsx": core.read_workbook(old)})
    new = make_xlsx(tmp_path / "b.xlsx", std=[rec(sup="Uniglory Packaging Industries Ltd.")] * 2)
    core.save_many(con, {"b.xlsx": core.read_workbook(new)})
    assert [r[0] for r in con.execute("SELECT packaging_supplier FROM track_std")] == [UG] * 2


def test_several_files_import_together(tmp_path):
    con = core.connect()
    files = {
        "a.xlsx": core.read_workbook(make_xlsx(tmp_path / "a.xlsx", std=[rec(sup="Alpha Ltd")] * 2)),
        "b.xlsx": core.read_workbook(make_xlsx(tmp_path / "b.xlsx", std=[rec(sup="Beta Ltd")],
                                               cus=[rec(sup="Alpha Ltd")])),  # other sheet: no clash
    }
    assert core.clashes(files) == []
    assert core.save_many(con, files) == {"a.xlsx": {"STD": 2, "CUS": 0}, "b.xlsx": {"STD": 1, "CUS": 1}}
    got = sorted(tuple(r) for r in con.execute(
        "SELECT supplier_key, source_file FROM track_std UNION ALL SELECT supplier_key, source_file FROM track_cus"))
    assert got == [("ALPHA", "a.xlsx"), ("ALPHA", "a.xlsx"), ("ALPHA", "b.xlsx"), ("BETA", "b.xlsx")]


def test_files_with_the_same_supplier_month_clash(tmp_path):
    con = core.connect()
    files = {
        "cumulative.xlsx": core.read_workbook(make_xlsx(tmp_path / "a.xlsx", std=[
            rec(ship="2026-07-10", sup="Alpha Ltd"), rec(sup="Alpha Ltd")])),
        "august.xlsx": core.read_workbook(make_xlsx(tmp_path / "b.xlsx", std=[rec(sup="ALPHA LTD.")])),
    }
    assert core.clashes(files) == [{"Sheet": "TRACK_STD", "Supplier": "ALPHA", "Shipment month": "2026-08",
                                    "Files": "cumulative.xlsx / august.xlsx"}]
    with pytest.raises(ValueError, match="ALPHA"):
        core.save_many(con, files)
    assert con.execute("SELECT COUNT(*) FROM track_std").fetchone()[0] == 0


def test_failed_batch_leaves_database_unchanged(tmp_path):
    con = core.connect()
    good = core.read_workbook(make_xlsx(tmp_path / "a.xlsx", std=[rec(sup="Alpha Ltd")]))
    broken = {"STD": [{"supplier_key": "BETA", "shipment_date": "2026-08-03"}], "CUS": []}  # missing columns
    with pytest.raises(KeyError):
        core.save_many(con, {"a.xlsx": good, "b.xlsx": broken})
    assert con.execute("SELECT COUNT(*) FROM track_std").fetchone()[0] == 0


SEEDED = [
    {"carton_type": "STD", "effective_from": "2025-12-01", "pacd_pct": 0.04, "matalan_pct": 0.05},
    {"carton_type": "STD", "effective_from": "2026-07-01", "pacd_pct": 0.04, "matalan_pct": 0.05},
    {"carton_type": "CUS", "effective_from": "2025-12-01", "pacd_pct": 0.075, "matalan_pct": 0.10},
    {"carton_type": "CUS", "effective_from": "2026-07-01", "pacd_pct": 0.075, "matalan_pct": 0.05},
]


def test_seeded_rates(tmp_path):
    assert core.get_rates(core.connect()) == SEEDED


def test_rate_change_applies_to_existing_rows(tmp_path):
    con = core.connect()
    insert(con, "CUS", shipment_date="2026-09-10", carton_qty=100, unit_price=2.0, total_amount=200.0)
    rates = core.get_rates(con)
    rates[-1]["matalan_pct"] = 0.08
    core.save_rates(con, rates)
    assert con.execute("SELECT matalan_rebate FROM v_cus").fetchone()[0] == pytest.approx(16.0)


@pytest.mark.parametrize("change, message", [
    ({"carton_type": "XYZ"}, "STD or CUS"),
    ({"effective_from": "None"}, "must be a date"),
    ({"pacd_pct": 1.5}, "between 0 and 100"),
    ({"matalan_pct": float("nan")}, "between 0 and 100"),
    ({"effective_from": "2026-07-01"}, "duplicate"),
])
def test_invalid_rates_are_rejected(tmp_path, change, message):
    con = core.connect()
    rates = core.get_rates(con)
    rates[0].update(change)  # rates[0] is STD 2025-12-01; the duplicate case collides with STD 2026-07-01
    with pytest.raises(ValueError, match=message):
        core.save_rates(con, rates)
    assert core.get_rates(con) == SEEDED


def test_empty_rates_are_rejected(tmp_path):
    con = core.connect()
    with pytest.raises(ValueError, match="At least one"):
        core.save_rates(con, [])


def test_rates_that_leave_shipments_unrated_are_rejected(tmp_path):
    con = core.connect()
    insert(con, "STD", shipment_date="2026-01-15", carton_qty=1, unit_price=1.0, total_amount=1.0)
    message = ("1 shipment(s) from 2026-01-15 on would have no rate. "
               "Add a rate that starts on or before 2026-01-15.")
    with pytest.raises(ValueError, match=re.escape(message)):
        core.save_rates(con, SEEDED[1:])  # drops STD 2025-12-01
    assert core.get_rates(con) == SEEDED


def test_unrated_count(tmp_path):
    con = core.connect()
    insert(con, "STD", shipment_date="2025-06-01", carton_qty=1, unit_price=1.0, total_amount=1.0)
    insert(con, "CUS", shipment_date="2026-08-01", carton_qty=1, unit_price=1.0, total_amount=1.0)
    insert(con, "CUS", shipment_date=None, carton_qty=1, unit_price=1.0, total_amount=1.0)
    assert core.unrated_count(con) == 1


@pytest.fixture
def demo_con(tmp_path):
    con = core.connect()
    core.save_many(con, {DEMO.name: core.read_workbook(DEMO)})
    return con


def test_queries(demo_con):
    assert core.suppliers(demo_con) == [TW_KEY, UG_KEY]
    assert core.supplier_name(demo_con, TW_KEY) == TW
    assert core.supplier_name(demo_con, "NOBODY") == "NOBODY"
    assert core.fiscal_years(demo_con) == [2026]
    assert core.quarters(demo_con, supplier=TW_KEY, fiscal_year=2026) == [3]
    assert core.date_range(demo_con) == (date(2026, 8, 1), date(2026, 8, 31))
    assert core.date_range(demo_con, fiscal_year=2027) is None
    assert len(core.rows(demo_con, "STD", supplier=TW_KEY, fiscal_year=2026, quarters=[3])) == 55
    assert len(core.rows(demo_con, "CUS", supplier=TW_KEY)) == 91
    dates = [r["shipment_date"] for r in core.rows(demo_con, "CUS", supplier=UG_KEY)]
    assert dates == sorted(dates)
    qty, total, pacd, rebate = core.quarter_totals(demo_con, "STD", TW_KEY, 2026)[3]
    assert qty == sum(r["carton_qty"] for r in core.rows(demo_con, "STD", supplier=TW_KEY))
    assert core.quarter_label(2026, 1) == "Q1 2026 (Dec-Mar)"


def test_tracker_search_reads_both_carton_types():
    con = core.connect()
    common = dict(packaging_supplier="Pack Ltd", supplier_key="PACK", matalan_po="FIND-ME")
    insert(con, "STD", shipment_date="2026-08-01", carton_qty=1, **common)
    insert(con, "CUS", shipment_date="2026-08-02", carton_qty=2, **common)
    insert(con, "STD", shipment_date="2026-08-03", carton_qty=3,
           packaging_supplier="Pack Ltd", supplier_key="PACK", matalan_po="OTHER")
    rows = core.editable_rows_all(con, "PACK", search="find-me")
    assert [(row["carton_type"], row["carton_qty"]) for row in rows] == [("STD", 1), ("CUS", 2)]
    assert core.editable_row_count_all(con, "PACK", search="find-me") == 2


def test_tracker_rows_can_be_manually_edited(demo_con):
    row = core.editable_rows(demo_con, "STD", TW_KEY)[0]
    row["po_received_date"] = "04/08/2026"
    row["shipment_date"] = "2026-08-09"
    row["matalan_po"] = "PO-CORRECTED"
    row["carton_qty"] = "321"
    assert core.update_tracker_rows(demo_con, "STD", [row]) == 1
    saved = demo_con.execute(
        "SELECT po_received_date, shipment_date, matalan_po, carton_qty "
        "FROM track_std WHERE id = %s", (row["id"],)).fetchone()
    assert tuple(saved) == ("2026-08-04", "2026-08-09", "PO-CORRECTED", 321)


def test_invalid_tracker_edit_rolls_back(demo_con):
    rows = core.editable_rows(demo_con, "STD", TW_KEY)[:2]
    before = [r["matalan_po"] for r in rows]
    rows[0]["matalan_po"] = "SHOULD-NOT-SAVE"
    rows[1]["shipment_date"] = "not a date"
    with pytest.raises(ValueError, match="Shipment Date"):
        core.update_tracker_rows(demo_con, "STD", rows)
    after = [r[0] for r in demo_con.execute(
        "SELECT matalan_po FROM track_std WHERE id IN (%s, %s) ORDER BY id",
        [r["id"] for r in rows])]
    assert after == before


def test_live_summary_rows_match_report_totals(tmp_path):
    con = core.connect()
    insert(con, "STD", shipment_date="2026-08-01", packaging_supplier="Pack Ltd",
           supplier_key="PACK", supplier_name="Supplier A", factory_name="Factory A",
           carton_qty=10, unit_price=2.0, total_amount=20.0)
    insert(con, "CUS", shipment_date="2026-08-02", packaging_supplier="Pack Ltd",
           supplier_key="PACK", supplier_name="Supplier B", factory_name="Factory B",
           carton_qty=5, unit_price=4.0, total_amount=20.0)
    rows = core.summary_rows(con, 2026)
    assert [(row["carton_type"], row["cartons"], row["total_amount"])
            for row in rows] == [("Standard", 10, 20.0), ("Custom", 5, 20.0)]
    assert all(row["quarter_label"] == "Q3 (Jul-Sep)" for row in rows)
    assert rows[0]["pacd_rate"] == 0.04 and rows[1]["pacd_rate"] == 0.075
    assert core.summary_rows(con, 2027) == []


def test_rate_headers():
    one = [{"pacd_pct": 0.075, "matalan_pct": 0.05}] * 2
    mixed = [{"pacd_pct": 0.075, "matalan_pct": 0.05}, {"pacd_pct": 0.075, "matalan_pct": 0.10}]
    unrated = [{"pacd_pct": 0.04, "matalan_pct": 0.05}, {"pacd_pct": None, "matalan_pct": None}]
    assert core.rate_headers(one) == ("PACD Rebate (7.5%)", "Matalan Rebate (5%)")
    assert core.rate_headers(mixed) == ("PACD Rebate (7.5%)", "Matalan Rebate")
    assert core.rate_headers(unrated) == ("PACD Rebate", "Matalan Rebate")
    assert core.rate_headers([]) == ("PACD Rebate", "Matalan Rebate")


def test_pages_use_the_new_rebate_labels():
    for path in (HERE / "pages").glob("*.py"):
        text = path.read_text(encoding="utf-8")
        assert '"Rebate rate"' not in text and '"PACD"' not in text, path.name


def test_safe_name():
    assert reports.safe_name('A/B: "C". ') == "AB C"
    assert reports.safe_name(TW) == "Transworld Packaging (BD) Ltd"


def summary_sheet(data):
    ws = openpyxl.load_workbook(BytesIO(data)).active
    return ws, [[c.value for c in r] for r in ws.iter_rows()]


def test_summary_xlsx(demo_con):
    name, data = reports.summary_xlsx(demo_con, 2026)
    assert name == "Matalan Carton Shipment Tracking_Summary_Aug-Aug 26.xlsx"
    ws, rows = summary_sheet(data)
    assert rows[0][0] == "Carton Shipment Summary"
    assert rows[1][0] == "Fiscal year 2026  ·  Shipments Aug 2026"
    assert len(ws._images) == 2  # PacD and Matalan logos

    overview = [r for r in rows if r[0] in (TW, UG, "All suppliers") and r[4] is not None]
    assert [r[0] for r in overview] == [TW, UG, "All suppliers"]
    assert overview[2][4] == 28001 + 41529
    assert overview[2][5] == pytest.approx(33646.9152 + 37815.6551, abs=0.05)
    assert overview[2][7] == pytest.approx(1682.3458 + 1890.7828, abs=0.05)

    head = next(i for i, r in enumerate(rows) if r[0] == TW and r[4] is None)
    assert rows[head + 1] == ["Quarter", "Carton Type", "PACD Rate", "Matalan Rate", "Carton QTY", "Total Amount",
                              "PACD Rebate", "Matalan Rebate"]
    std, cus, total = rows[head + 2:head + 5]
    assert std[:4] == ["Q3 (Jul-Sep)", "Standard", 0.04, 0.05]
    assert cus[:4] == [None, "Custom", 0.075, 0.05]  # quarter cell merged over both lines
    assert total[0] == "Q3 Total"
    assert total[5] == pytest.approx(std[5] + cus[5], abs=1e-9)  # Total adds the rounded values
    grand = [r for r in rows if r[0] == "Grand Total"]
    assert len(grand) == 2 and sum(r[4] for r in grand) == overview[2][4]
    assert sum(r[7] for r in grand) == pytest.approx(overview[2][7], abs=1e-9)

    assert ws.page_setup.orientation == "portrait" and ws.page_setup.fitToWidth == 1
    assert ws.sheet_properties.pageSetUpPr.fitToPage and not ws.sheet_view.showGridLines
    assert ws.oddFooter.center.text == "Page &P of &N"
    assert reports.summary_xlsx(demo_con, 2027) is None


def test_summary_shows_mixed_and_missing_rates(tmp_path):
    con = core.connect()
    for d in ("2026-07-10", "2026-08-10"):
        insert(con, "STD", shipment_date=d, packaging_supplier="A", supplier_key="A", carton_qty=10,
               unit_price=1.0, total_amount=10.0)
    core.save_rates(con, core.get_rates(con) + [
        {"carton_type": "STD", "effective_from": "2026-08-01", "pacd_pct": 0.03, "matalan_pct": 0.05}])
    assert core.quarter_rates(con, "STD", "A", 2026) == {3: (None, 0.05)}
    _, rows = summary_sheet(reports.summary_xlsx(con, 2026)[1])
    head = next(i for i, r in enumerate(rows) if r[0] == "A" and r[4] is None)
    assert rows[head + 2][1:4] == ["Standard", "Mixed", 0.05]
    assert rows[head + 3][1:4] == ["Custom", "-", "-"]  # no Custom shipments


def test_raw_data_xlsx(demo_con):
    name, data = reports.raw_data_xlsx(demo_con, TW_KEY, 2026, 3)
    assert name == "Tracker Raw Data_Transworld Packaging (BD) Ltd_Q3_2026.xlsx"
    ws = openpyxl.load_workbook(BytesIO(data)).active
    assert ws.title == "Q3 2026"
    assert ws["A1"].value == "Standard Carton"
    assert [c.value for c in ws[2]][21:24] == ["PACD Rebate (4%)", "Matalan Rebate (5%)", "NOTE"]
    assert ws["A59"].value == "Custom Carton"  # 55 STD rows on 3-57, blank row 58
    assert [c.value for c in ws[60]][21:23] == ["PACD Rebate (7.5%)", "Matalan Rebate (5%)"]
    assert ws.max_row == 151  # 91 CUS rows on 61-151
    assert isinstance(ws["B3"].value, datetime)
    assert isinstance(ws["H3"].value, int)  # eBiz Sales Order #
    assert reports.raw_data_xlsx(demo_con, TW_KEY, 2026, 1) is None


def test_shipment_tracking_xlsx(demo_con):
    name, data = reports.shipment_tracking_xlsx(demo_con, TW_KEY)
    assert name == "Matalan Carton Shipment Tracking_NPS_BD Aug-26 to Aug-26 (Transworld).xlsx"
    wb = openpyxl.load_workbook(BytesIO(data))
    assert wb.sheetnames == ["TRACK_STD", "TRACK_CUS"]
    assert wb["TRACK_STD"].max_row == 56 and wb["TRACK_CUS"].max_row == 92
    assert wb["TRACK_STD"]["A1"].value == "PO Received Date"
    assert reports.shipment_tracking_xlsx(demo_con, "Nobody") is None


def pdf_text(data):
    """All pages as one line of words: line breaks inside wrapped table headers are layout, not content."""
    return " ".join(" ".join(p.extract_text() for p in pypdf.PdfReader(BytesIO(data)).pages).split())


def test_full_tracker_pdf_pacd(demo_con):
    name, data = reports.full_tracker_pdf(demo_con, TW_KEY, 2026, [3], "PacD")
    assert name == "Full Tracker Sheet for PacD_Transworld Packaging (BD) Ltd_Q3_2026.pdf"
    text = pdf_text(data)
    total = sum(r["total_amount"] for kind in ("STD", "CUS") for r in core.rows(demo_con, kind, supplier=TW_KEY))
    for expected in ("Full tracker", "Transworld Packaging (BD) Ltd.", "Standard carton",
                     "Q3 2026 (Jul-Sep)", "Q3 2026 (Jul-Sep) Total", "Standard Carton Total",
                     "Custom Carton Total", "Tracker Grand Total", f"{total:,.2f}", "PACD Rebate",
                     "Sheet 1 of", "Generated"):
        assert expected in text, expected
    quarter = text.index("Q3 2026 (Jul-Sep)", text.index("All tracker rows"))
    assert text.index("Standard carton", quarter) < text.index("Custom carton", quarter) \
        < text.index("Q3 2026 (Jul-Sep) Total", quarter)
    assert len(pypdf.PdfReader(BytesIO(data)).pages[0].images) == 2  # both logos


def demo_ebiz(con, tmp_path, key):
    """Load eBiz rows for every SO# of the supplier, so the Matalan Full Tracker keeps those rows."""
    sos = {r["ebiz_so"] for kind in core.TABLES for r in core.rows(con, kind, supplier=key) if core._so(r["ebiz_so"])}
    path = make_ebiz(tmp_path / f"{key}.xlsx", [erow(so, vendor=core.supplier_name(con, key)) for so in sorted(sos)])
    core.replace_ebiz(con, {path.name: core.read_ebiz(path)})


def test_full_tracker_pdf_matalan_has_no_pacd(demo_con, tmp_path):
    demo_ebiz(demo_con, tmp_path, UG_KEY)
    name, data = reports.full_tracker_pdf(demo_con, UG_KEY, 2026, [1, 2, 3], "Matalan")
    assert name == "Full Tracker Sheet for Matalan_Uniglory Packaging Industries Ltd_Q1-Q3_2026.pdf"
    text = pdf_text(data)
    assert "PACD" not in text
    assert "Matalan Rebate" in text and "Tracker Grand Total" in text


def test_full_tracker_pdf_without_rows_is_none(demo_con):
    assert reports.full_tracker_pdf(demo_con, TW_KEY, 2026, [1], "PacD") is None


SUMMARY = "Matalan Carton Shipment Tracking_Summary_Aug-Aug 26.xlsx"
TW_FILES = [
    "Transworld Packaging (BD) Ltd/Full Tracker Sheet for PacD_Transworld Packaging (BD) Ltd_Q3_2026.pdf",
    "Transworld Packaging (BD) Ltd/Full Tracker Sheet for PacD_Transworld Packaging (BD) Ltd_Q3_2026.xlsx",
    "Transworld Packaging (BD) Ltd/Full Tracker Sheet for Matalan_Transworld Packaging (BD) Ltd_Q3_2026.pdf",
    "Transworld Packaging (BD) Ltd/Full Tracker Sheet for Matalan_Transworld Packaging (BD) Ltd_Q3_2026.xlsx",
    "Transworld Packaging (BD) Ltd/Tracker Raw Data_Transworld Packaging (BD) Ltd_Q3_2026.xlsx",
    "Transworld Packaging (BD) Ltd/Matalan Carton Shipment Tracking_NPS_BD Aug-26 to Aug-26 (Transworld).xlsx",
]
UG_FILES = [
    "Uniglory Packaging Industries Ltd/Full Tracker Sheet for PacD_Uniglory Packaging Industries Ltd_Q3_2026.pdf",
    "Uniglory Packaging Industries Ltd/Full Tracker Sheet for PacD_Uniglory Packaging Industries Ltd_Q3_2026.xlsx",
    "Uniglory Packaging Industries Ltd/Full Tracker Sheet for Matalan_Uniglory Packaging Industries Ltd_Q3_2026.pdf",
    "Uniglory Packaging Industries Ltd/Full Tracker Sheet for Matalan_Uniglory Packaging Industries Ltd_Q3_2026.xlsx",
    "Uniglory Packaging Industries Ltd/Tracker Raw Data_Uniglory Packaging Industries Ltd_Q3_2026.xlsx",
    "Uniglory Packaging Industries Ltd/Matalan Carton Shipment Tracking_NPS_BD Aug-26 to Aug-26 (Uniglory).xlsx",
]
# The demo has no eBiz data, so no Matalan Full Tracker is built; TW_WITH_EBIZ is Transworld with eBiz loaded.
TW_WITH_EBIZ = TW_FILES
TW_FILES = [f for f in TW_FILES if "for Matalan" not in f]
UG_FILES = [f for f in UG_FILES if "for Matalan" not in f]


def test_save_all(demo_con, tmp_path):
    root = tmp_path / "Reports"
    paths = reports.save_all(demo_con, [TW_KEY], 2026, [3], root)
    assert sorted(p.relative_to(root).as_posix() for p in paths) == sorted(
        f"August/{p}" for p in [SUMMARY] + TW_FILES)
    assert all(p.stat().st_size > 0 for p in paths)
    assert reports.save_all(demo_con, [TW_KEY], 2026, [1], root) == []


def test_build_and_save_several_suppliers(demo_con, tmp_path):
    items = reports.build_all(demo_con, [TW_KEY, UG_KEY], 2026, [3])
    assert [path for path, _ in items] == [SUMMARY] + TW_FILES + UG_FILES
    with zipfile.ZipFile(BytesIO(reports.to_zip(items))) as z:
        assert z.namelist() == [SUMMARY] + TW_FILES + UG_FILES
        assert z.read(SUMMARY) == items[0][1]
    root = tmp_path / "Reports"
    paths = reports.save_all(demo_con, [TW_KEY, UG_KEY], 2026, [3], root)
    assert sorted(p.relative_to(root).as_posix() for p in paths) == sorted(
        f"August/{p}" for p in [SUMMARY] + TW_FILES + UG_FILES)
    assert reports.month_name(demo_con, [TW_KEY, UG_KEY], 2026, [3]) == "August"


def test_supplier_without_rows_in_selection_is_skipped(demo_con):
    insert(demo_con, "STD", shipment_date="2025-01-15", packaging_supplier="Old Supplier Ltd.",
           supplier_key="OLD", carton_qty=1, unit_price=1.0, total_amount=1.0)
    paths = [path for path, _ in reports.build_all(demo_con, [TW_KEY, "OLD"], 2026, [3])]
    assert paths == [SUMMARY] + TW_FILES


def test_app_smoke(tmp_path, monkeypatch):
    from streamlit.testing.v1 import AppTest
    core.save_many(core.connect(), {DEMO.name: core.read_workbook(DEMO)})
    at = AppTest.from_file(str(HERE / "pages" / "1_Dashboard.py"), default_timeout=30).run()
    assert not at.exception
    assert [item.value for item in at.subheader] == [
        "Quarterly total carton sales by packaging supplier",
        "Standard and custom cartons",
        "Live Summary sheet",
        "Tracker and eBiz cross-reference",
    ]
    assert at.selectbox[0].label == "Fiscal year"
    assert at.multiselect[0].label == "Packaging suppliers"

    next(button for button in at.button if button.label.startswith("Standard cartons")).click().run()
    assert at.session_state["dashboard_summary_active"] == "Standard"
    assert next(button for button in at.button
                if button.label.startswith("Standard cartons")).proto.type == "primary"
    assert at.subheader[0].value == "Quarterly standard carton sales by packaging supplier"


def test_app_builds_reports_for_every_selected_supplier(tmp_path, monkeypatch):
    from streamlit.testing.v1 import AppTest
    core.save_many(core.connect(), {DEMO.name: core.read_workbook(DEMO)})
    at = AppTest.from_file(str(HERE / "pages" / "2_Reports.py"), default_timeout=60).run()
    assert at.multiselect[0].options == [TW, UG]
    assert at.multiselect[0].value == [TW_KEY, UG_KEY]
    next(b for b in at.button if b.label == "Build reports").click().run()
    assert not at.exception
    _, items, zipped, zip_name = at.session_state["built_reports"]
    assert [path for path, _ in items] == [SUMMARY] + TW_FILES + UG_FILES
    assert zip_name == "Matalan Carton Reports_August 2026.zip"
    assert zipfile.ZipFile(BytesIO(zipped)).namelist() == [SUMMARY] + TW_FILES + UG_FILES


class FakeUpload:
    """Stands in for a Streamlit UploadedFile (AppTest can't drive the file uploader)."""

    def __init__(self, path):
        self.name, self._data = path.name, path.read_bytes()
        self._stream = BytesIO(self._data)

    def getvalue(self):
        return self._data

    def read(self, size=-1):
        return self._stream.read(size)

    def seek(self, offset, whence=0):
        return self._stream.seek(offset, whence)


def test_app_date_check_imports_and_remembers_suggested_dates(tmp_path, monkeypatch):
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    path = make_xlsx(tmp_path / "a.xlsx", std=[rec(ship="2025-12-21", po_received_date=datetime(2025, 6, 12)), rec()])
    monkeypatch.setattr(
        st, "file_uploader",
        lambda *a, **k: [FakeUpload(path)] if k.get("key") == "tracker_upload" else [],
    )
    at = AppTest.from_file(str(HERE / "pages" / "5_Import.py"), default_timeout=30).run()
    assert not at.exception
    assert at.warning[0].value.startswith("1 row(s) have dates that need review.")
    next(b for b in at.button if b.label == "Confirm tracker import").click().run()
    assert not at.exception
    con = core.connect()
    assert [r[0] for r in con.execute("SELECT po_received_date FROM track_std ORDER BY id")] == ["2025-12-06", None]
    at.run()  # same file still uploaded: the saved correction is used, nothing to review
    assert "1 row(s) used a previously saved date correction." in [i.value for i in at.info]
    assert not any("dates that need review" in w.value for w in at.warning)
    assert len(core.saved_dates(con)) == 1


def test_app_no_data_for_selection(tmp_path, monkeypatch):
    from streamlit.testing.v1 import AppTest
    con = core.connect()
    core.save_many(con, {DEMO.name: core.read_workbook(DEMO)})
    # Insert a row for Old Supplier with Q1 2025 data (shipment_date 2025-01-15)
    insert(con, "STD", shipment_date="2025-01-15", packaging_supplier="Old Supplier Ltd.", supplier_key="OLD",
           carton_qty=100, unit_price=1.0, total_amount=100.0)
    at = AppTest.from_file(str(HERE / "pages" / "2_Reports.py"), default_timeout=30).run()
    # Select only the old supplier, which has no 2026 data
    at.multiselect[0].set_value(["OLD"]).run()
    at.selectbox[0].select(2026).run()
    # Verify "No data for this selection." appears
    assert "No data for this selection." in [e.value for e in at.info]


def make_ebiz(path, rows, header_row=1, drop=None):
    """Write an eBiz export: headers in header_row, rows (dicts keyed by core.EBIZ_HEADERS names) below."""
    wb = openpyxl.Workbook()
    ws = wb.active
    cols = [c for c in core.EBIZ_HEADERS if c != drop]
    for i, c in enumerate(cols, 1):
        ws.cell(header_row, i, core.EBIZ_HEADERS[c])
    for r, row in enumerate(rows, header_row + 1):
        for i, c in enumerate(cols, 1):
            ws.cell(r, i, row.get(c))
    wb.save(path)
    return path


def erow(order="7001", qty=100, rebate=1.0, vendor="Pack A Ltd.", **kw):
    """One eBiz export row for make_ebiz."""
    return {"vendor": vendor, "vendor_code": "M0001", "product": "MLN-CARTONA1", "order_number": order,
            "qty_shipped": qty, "net_price_1000": 840, "gross_price_1000": 880, "total_rebate": rebate,
            "currency": "USD", **kw}


def test_read_ebiz_splits_order_numbers(tmp_path):
    path = make_ebiz(tmp_path / "e.xlsx", [erow("7001|7002"), erow(7003.0, qty=5), erow(None, qty=None),
                                           erow(" 7004 | ")], header_row=2)
    rows = core.read_ebiz(path)
    assert [(r["order_number"], r["so_1"], r["so_2"]) for r in rows] == [
        ("7001|7002", "7001", "7002"), ("7003", "7003", None), ("7004 |", "7004", None)]
    assert rows[0]["vendor_key"] == "PACK"
    assert rows[1]["qty_shipped"] == 5.0 and rows[1]["currency"] == "USD"


def test_read_ebiz_skips_vendorless_total_lines(tmp_path):
    total = erow(None, qty=10, vendor=None)  # a grand-total line: no Vendor, no Order Number
    files = {"a.xlsx": core.read_ebiz(make_ebiz(tmp_path / "a.xlsx", [erow("1"), total])),
             "b.xlsx": core.read_ebiz(make_ebiz(tmp_path / "b.xlsx", [erow("2", vendor="Other Co"), total]))}
    assert [r["vendor_key"] for rows in files.values() for r in rows] == ["PACK", "OTHER"]
    assert core.ebiz_clashes(files) == []
    con = core.connect()
    assert core.replace_ebiz(con, files) == {"a.xlsx": 1, "b.xlsx": 1}


def test_read_ebiz_needs_its_headers(tmp_path):
    with pytest.raises(core.ImportFileError, match="header row not found"):
        core.read_ebiz(make_ebiz(tmp_path / "a.xlsx", [erow()], drop="order_number"))
    with pytest.raises(core.ImportFileError, match="Qty Shipped"):
        core.read_ebiz(make_ebiz(tmp_path / "b.xlsx", [erow()], drop="qty_shipped"))
    assert core.read_ebiz(make_ebiz(tmp_path / "c.xlsx", [erow()], drop="currency"))[0]["currency"] is None


def test_ebiz_preview(tmp_path):
    rows = core.read_ebiz(make_ebiz(tmp_path / "a.xlsx", [erow("1", qty=10, rebate=1.5),
                                                          erow("2", qty=5, rebate=0.25, vendor="PACK A LIMITED")]))
    assert core.ebiz_preview({"a.xlsx": rows}) == [{
        "File": "a.xlsx", "Vendor": "PACK", "Spellings in file": "PACK A LIMITED / Pack A Ltd.", "Rows": 2,
        "Qty Shipped": 15.0, "Total Rebate": 1.75}]


def density_csv(rows):
    headers = [
        "SupplierCode", "Supplier", "Factory", "Planned Ship Date", "Due Date",
        "Supplier PO", "Child PO", "Line Code", "Carton Type", "PO Qty",
        "Pieces Per Outer", "Packaging Supplier", "Workflow Status",
        "Packaging Confirmation Status", "Quarter", "Number of cartons",
    ]
    lines = [",".join(headers)]
    lines.extend(",".join(str(row.get(header, "")) for header in headers) for row in rows)
    return BytesIO(("\n".join(lines) + "\n").encode())


def test_density_keeps_approved_and_not_approved_side_by_side():
    rows = core.read_density(density_csv([
        {"SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "01/11/2026",
         "Due Date": "01/12/2026", "Supplier PO": "P1", "Child PO": "C1", "Line Code": "L1",
         "PO Qty": 1000, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
         "Workflow Status": "Approved", "Packaging Confirmation Status": "Approved",
         "Quarter": "Quarter 4", "Number of cartons": 100},
        {"SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "02/11/2026",
         "Due Date": "01/12/2026", "Supplier PO": "P1", "Child PO": "C2", "Line Code": "L2",
         "PO Qty": 200, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
         "Workflow Status": "Rejected", "Packaging Confirmation Status": "Rejected",
         "Quarter": "Quarter 4", "Number of cartons": 20},
    ]))
    assert core.density_preview({"density.csv": rows})[0] == {
        "File": "density.csv", "Rows": 2, "Approved cartons": 100,
        "Not approved cartons": 20, "Suppliers": 1,
    }
    con = core.connect()
    assert core.save_density(con, {"density.csv": rows})["density.csv"] == {
        "rows": 2, "inserted": 2, "updated": 0,
    }
    assert core.save_density(con, {"density.csv": rows})["density.csv"] == {
        "rows": 2, "inserted": 0, "updated": 2,
    }
    assert core.density_status(con)[:2] == (2, 1)
    assert con.execute("SELECT COUNT(*) FROM density_history").fetchone()[0] == 4
    insert(con, "STD", shipment_date="2026-11-02", packaging_supplier="Pack A Ltd.",
           supplier_key="PACK", carton_qty=90)
    summary = core.tps_summary(con, "2026-11-01", "2026-11-30")
    assert summary[0]["approved_allocation"] == 100
    assert summary[0]["not_approved_allocation"] == 20
    assert summary[0]["actual_supply"] == 90
    assert summary[0]["variance_approved"] == -10
    assert summary[0]["variance_total"] == -30
    assert summary[0]["remaining_to_approved"] == 10
    assert summary[0]["over_approved"] == 0
    assert summary[0]["remaining_to_total"] == 30
    assert summary[0]["over_total"] == 0


def test_density_job_requires_explicit_duplicate_decisions_and_merges_atomically(monkeypatch):
    monkeypatch.setenv("DENSITY_STAGING_DIR", str(HERE / ".local" / "density-test-staging"))
    source_rows = [
        {"SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "01/11/2026",
         "Due Date": "01/12/2026", "Supplier PO": "P1", "Child PO": "C1", "Line Code": "L1",
         "PO Qty": 1000, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
         "Workflow Status": "Approved", "Packaging Confirmation Status": "Approved",
         "Quarter": "Quarter 4", "Number of cartons": 100},
        {"SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "01/11/2026",
         "Due Date": "01/12/2026", "Supplier PO": "P1", "Child PO": "C1", "Line Code": "L1",
         "PO Qty": 1000, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
         "Workflow Status": "Approved", "Packaging Confirmation Status": "Approved",
         "Quarter": "Quarter 4", "Number of cartons": 100},
        {"SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "02/11/2026",
         "Due Date": "01/12/2026", "Supplier PO": "P2", "Child PO": "C2", "Line Code": "L2",
         "PO Qty": 200, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
         "Workflow Status": "Rejected", "Packaging Confirmation Status": "Rejected",
         "Quarter": "Quarter 4", "Number of cartons": 20},
    ]
    upload = density_csv(source_rows)
    upload.name = "density.csv"
    con = core.connect()
    job_id = density_importer.queue_upload(con, upload)
    assert density_importer.process_one(con)
    job = density_importer.get_job(con, job_id)
    assert (job["state"], job["source_rows"], job["unique_rows"],
            job["exact_duplicate_rows"]) == ("ready", 3, 2, 2)
    status = density_importer.review_status(con, job_id)
    assert (status["undecided"], status["selected"], status["ready"]) == (2, 1, False)

    group = density_importer.duplicate_groups(con, job_id)[0]
    duplicates = density_importer.duplicate_rows(con, job_id, group["row_key"])
    assert len(duplicates) == 2
    both_kept = []
    for row in duplicates:
        values = {"id": row["id"], "decision": "keep"}
        values.update({column: row[column] for column in core.DENSITY_FIELDS})
        both_kept.append(values)
    density_importer.save_duplicate_rows(con, job_id, both_kept)
    assert density_importer.review_status(con, job_id)["multiple_kept"] == 1
    with pytest.raises(core.ImportFileError, match="Finish duplicate review"):
        density_importer.request_merge(con, job_id)

    decisions = []
    for index, row in enumerate(duplicates):
        values = {"id": row["id"], "decision": "keep" if index == 0 else "exclude"}
        values.update({column: row[column] for column in core.DENSITY_FIELDS})
        decisions.append(values)
    density_importer.save_duplicate_rows(con, job_id, decisions)
    assert density_importer.review_status(con, job_id) == {
        "undecided": 0, "multiple_kept": 0, "selected": 2, "ready": True,
    }

    density_importer.request_merge(con, job_id)
    assert density_importer.process_one(con)
    job = density_importer.get_job(con, job_id)
    assert (job["state"], job["inserted_count"], job["updated_count"],
            job["excluded_rows"]) == ("completed", 2, 0, 1)
    assert con.execute("SELECT COUNT(*) FROM density").fetchone()[0] == 2
    assert con.execute("SELECT COUNT(*) FROM density_history").fetchone()[0] == 3


def test_density_duplicate_edit_recalculates_identity(monkeypatch):
    monkeypatch.setenv("DENSITY_STAGING_DIR", str(HERE / ".local" / "density-test-staging"))
    base = {
        "SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "01/11/2026",
        "Due Date": "01/12/2026", "Supplier PO": "P1", "Child PO": "C1", "Line Code": "L1",
        "PO Qty": 1000, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
        "Workflow Status": "Approved", "Packaging Confirmation Status": "Approved",
        "Quarter": "Quarter 4", "Number of cartons": 100,
    }
    changed = dict(base, **{"Number of cartons": 120})
    upload = density_csv([base, changed])
    upload.name = "conflicts.csv"
    con = core.connect()
    job_id = density_importer.queue_upload(con, upload)
    density_importer.process_one(con)
    assert density_importer.get_job(con, job_id)["conflicting_duplicate_rows"] == 2
    group = density_importer.duplicate_groups(con, job_id)[0]
    rows = density_importer.duplicate_rows(con, job_id, group["row_key"])
    edited = []
    for index, row in enumerate(rows):
        values = {"id": row["id"], "decision": "keep"}
        values.update({column: row[column] for column in core.DENSITY_FIELDS})
        if index == 1:
            values["line_code"] = "L2"
        edited.append(values)
    density_importer.save_duplicate_rows(con, job_id, edited)
    assert density_importer.duplicate_group_count(con, job_id) == 0
    assert density_importer.review_status(con, job_id) == {
        "undecided": 0, "multiple_kept": 0, "selected": 2, "ready": True,
    }


def test_density_duplicate_review_page_renders_every_occurrence(monkeypatch):
    from streamlit.testing.v1 import AppTest
    monkeypatch.setenv("DENSITY_STAGING_DIR", str(HERE / ".local" / "density-test-staging"))
    first = {
        "SupplierCode": 1, "Supplier": "Factory A", "Planned Ship Date": "01/11/2026",
        "Due Date": "01/12/2026", "Supplier PO": "P1", "Child PO": "C1", "Line Code": "L1",
        "PO Qty": 1000, "Pieces Per Outer": 10, "Packaging Supplier": "Pack A Ltd.",
        "Workflow Status": "Approved", "Packaging Confirmation Status": "Approved",
        "Quarter": "Quarter 4", "Number of cartons": 100,
    }
    upload = density_csv([first, dict(first, **{"Number of cartons": 120})])
    upload.name = "review.csv"
    con = core.connect()
    job_id = density_importer.queue_upload(con, upload)
    density_importer.process_one(con)
    assert density_importer.get_job(con, job_id)["state"] == "ready"
    page = AppTest.from_file(str(HERE / "pages" / "5_Import.py"), default_timeout=30).run()
    assert not page.exception
    assert any(button.label == "Save duplicate decisions and edits" for button in page.button)
    assert any("2 duplicate rows still need a decision" in warning.value for warning in page.warning)


def test_ebiz_upload_replaces_only_uploaded_vendors(tmp_path):
    con = core.connect()
    assert core.ebiz_status(con) is None
    a = {"a.xlsx": core.read_ebiz(make_ebiz(tmp_path / "a.xlsx", [erow("1"), erow("2", vendor="Other Co")]))}
    assert core.replace_ebiz(con, a) == {"a.xlsx": 2}
    assert core.ebiz_vendors(con) == ["OTHER", "PACK"]
    b = {"b.xlsx": core.read_ebiz(make_ebiz(tmp_path / "b.xlsx", [erow("3")]))}
    core.replace_ebiz(con, b)
    assert [tuple(r) for r in con.execute(
        "SELECT vendor_key, order_number FROM ebiz ORDER BY vendor_key")] == [("OTHER", "2"), ("PACK", "3")]
    count, files, imported_at = core.ebiz_status(con)
    assert (count, files) == (2, ["a.xlsx", "b.xlsx"]) and imported_at
    clash = {"c.xlsx": b["b.xlsx"], "d.xlsx": b["b.xlsx"]}
    assert core.ebiz_clashes(clash) == [{"Vendor": "PACK", "Files": "c.xlsx / d.xlsx"}]
    with pytest.raises(ValueError, match="PACK"):
        core.replace_ebiz(con, clash)
    assert core.ebiz_status(con)[0] == 2  # a refused upload keeps both vendors' old data



@pytest.fixture
def xref_con(tmp_path):
    """Supplier PACK: tracker SOs 1001-1004 and rows without an SO#; eBiz rows giving every status."""
    con = core.connect()
    for so, qty, ship in [("1001", 100, "2026-08-03"), ("1002", 100, "2026-08-04"), ("1003", 50, "2026-08-05"),
                          ("1004", 10, "2026-08-06"), ("1004", 1, None), (None, 5, "2026-08-07"),
                          ("0", 2, "2026-08-08")]:
        insert(con, "STD", shipment_date=ship, packaging_supplier="Pack A Ltd.", supplier_key="PACK", ebiz_so=so,
               carton_qty=qty, unit_price=1.0, total_amount=float(qty))
    rows = core.read_ebiz(make_ebiz(tmp_path / "e.xlsx", [
        erow("1001", qty=100, rebate=8.8), erow("9999|1002", qty=80, rebate=4.0), erow("1003", qty=70, rebate=2.0),
        erow("8888|8889", qty=7, rebate=0.5), erow("1001", qty=3, vendor="Other Co")]))
    core.replace_ebiz(con, {"e.xlsx": rows})
    return con


def test_cross_reference(xref_con):
    x = core.cross_reference(xref_con, "PACK")
    got = [(o["so"], o["tracker_qty"], round(o["tracker_rebate"], 4), o["ebiz_qty"], o["ebiz_rebate"],
            o["status"], o["via_so2"]) for o in x["orders"]]
    assert got == [("1001", 100, 8.8, 100, 8.8, "Match", False),  # rebate 5 + PACD (100 - 5) * 4%
                   ("1002", 100, 8.8, 80, 4.0, "Tracker > eBiz", True),  # matched through SO_2
                   ("1003", 50, 4.4, 70, 2.0, "Tracker < eBiz", False),
                   ("1004", 11, 0.88, 0, 0.0, "Not in eBiz", False)]  # undated row counts, rebate 0
    assert [r["so"] for r in x["rows"]["STD"]] == ["1001", "1002", "1003", "1004", "1004", None, None]
    assert x["rows"]["CUS"] == []
    assert [(e["key"], e["qty_shipped"]) for e in x["ebiz_only"]] == [("8888", 7.0)]  # Other Co ignored
    assert core.cross_reference(xref_con, "NOBODY") == {"orders": [], "rows": {"STD": [], "CUS": []},
                                                        "ebiz_only": []}
    assert sorted(["12", None, "AB", "3", "²"], key=core.so_order) == ["3", "12", "AB", "²", None]  # "²".isdigit()


def test_cross_reference_overview_drives_live_dashboard(xref_con):
    rows = core.cross_reference_overview(xref_con)
    pack = next(row for row in rows if row["supplier_key"] == "PACK")
    assert pack == {
        "supplier_key": "PACK",
        "packaging_supplier": "Pack A Ltd.",
        "tracker_orders": 4,
        "matches": 1,
        "not_in_ebiz": 1,
        "quantity_mismatches": 2,
        "ebiz_only": 1,
    }


def test_live_cross_reference_rows_match_generated_report_structure(xref_con):
    xref = core.cross_reference(xref_con, "PACK")
    assert core.cross_reference_rows(xref)[-1] == {
        "so": "(No SO#)", "tracker_qty": 7, "tracker_rebate": 0.62,
        "ebiz_qty": None, "ebiz_rebate": None, "qty_difference": 7,
        "status": None, "via_so2": False,
    }
    assert core.ebiz_only_orders(xref) == [
        {"order": "8888", "ebiz_qty": 7.0, "ebiz_rebate": 0.5}
    ]


DISCREPANCY_TITLES = ("Tracker Orders Not Found in eBiz", "Quantity Mismatch (Tracker > eBiz)",
                      "Quantity Mismatch (Tracker < eBiz)", "Tracker Rows With No SO#",
                      "eBiz Orders Not Found in Tracker")


def test_discrepancy_pdf(xref_con):
    name, data = reports.discrepancy_pdf(xref_con, "PACK", core.cross_reference(xref_con, "PACK"))
    assert name == f"Discrepancy Report_Pack A Ltd_{date.today():%d-%b-%Y}.pdf"
    text = pdf_text(data)
    for expected in ("Discrepancy report", "Pack A Ltd.", *DISCREPANCY_TITLES, "Standard carton", "eBiz QTY",
                     "8888|8889", "Sheet 1 of", "Generated"):
        assert expected in text, expected
    assert "No discrepancies found." not in text
    assert len(pypdf.PdfReader(BytesIO(data)).pages[0].images) == 2  # both logos


def test_rebate_report_pdf(demo_con):
    name, data = reports.rebate_report_pdf(demo_con, TW_KEY, 2026, [3])
    assert name == "Rebate Report_Transworld Packaging (BD) Ltd_Q3_2026.pdf"
    text = pdf_text(data)
    assert "Rebate statement" in text and "Transworld Packaging (BD) Ltd." in text
    assert "Standard Carton" in text and "Custom Carton" in text
    assert "PACD Rebate" in text and "Matalan Rebate" in text


def xlsx_total(data, label, sheet=None):
    """Carton QTY on the first row whose column A is `label`, in `sheet` (default: the first sheet)."""
    wb = openpyxl.load_workbook(BytesIO(data))
    rows = list((wb[sheet] if sheet else wb.worksheets[0]).iter_rows(values_only=True))
    qty = next(r for r in rows if "Carton QTY" in r).index("Carton QTY")
    return next(r[qty] for r in rows if r[0] == label)


def test_rebate_report_with_so_only_drops_rows_without_an_ebiz_so(xref_con):
    name, data = reports.rebate_report_xlsx(xref_con, "PACK", 2026, [3])
    assert name == "Rebate Report_Pack A Ltd_Q3_2026.xlsx"
    assert xlsx_total(data, "Tracker Grand Total") == 267  # SO#s 1001-1004, a blank SO# (5) and SO# "0" (2)
    name, data = reports.rebate_report_xlsx(xref_con, "PACK", 2026, [3], so_only=True)
    assert name == "Rebate Report (with SO#)_Pack A Ltd_Q3_2026.xlsx"
    assert xlsx_total(data, "Tracker Grand Total") == 260
    name, data = reports.rebate_report_pdf(xref_con, "PACK", 2026, [3], so_only=True)
    assert name == "Rebate Report (with SO#)_Pack A Ltd_Q3_2026.pdf"
    text = pdf_text(data)
    assert "260" in text and "267" not in text
    assert "Rows with eBiz SO#" in text  # a printed copy says which type it is


def test_full_tracker_xlsx_matches_the_pdf(demo_con, tmp_path):
    demo_ebiz(demo_con, tmp_path, TW_KEY)
    name, data = reports.full_tracker_xlsx(demo_con, TW_KEY, 2026, [3], "PacD")
    assert name == "Full Tracker Sheet for PacD_Transworld Packaging (BD) Ltd_Q3_2026.xlsx"
    qty = sum(r["carton_qty"] for kind in ("STD", "CUS") for r in core.rows(demo_con, kind, supplier=TW_KEY))
    wb = openpyxl.load_workbook(BytesIO(data))
    assert wb.sheetnames == ["Q3", "Total"]
    assert xlsx_total(data, "Tracker Grand Total", "Total") == qty
    assert xlsx_total(data, "Q3 2026 (Jul-Sep) Subtotal") == sum(
        r["carton_qty"] for r in core.rows(demo_con, "STD", supplier=TW_KEY))
    cells = [c for row in wb.active.iter_rows(values_only=True) for c in row]
    assert "Full tracker" in cells and "Transworld Packaging (BD) Ltd." in cells
    assert any(isinstance(c, date) for c in cells)  # dates are real Excel dates
    _, matalan = reports.full_tracker_xlsx(demo_con, TW_KEY, 2026, [3], "Matalan")
    matalan_wb = openpyxl.load_workbook(BytesIO(matalan))
    header = next(r for r in matalan_wb.active.iter_rows(values_only=True)
                  if "Carton QTY" in r)
    assert not any("PACD" in str(h) for h in header)
    expected = sum(r["carton_qty"] for kind in ("STD", "CUS")
                   for r in core.rows(demo_con, kind, supplier=TW_KEY) if core._so(r["ebiz_so"]))
    assert xlsx_total(matalan, "Tracker Grand Total", "Total") == expected
    assert reports.full_tracker_xlsx(demo_con, TW_KEY, 2026, [1], "PacD") is None


def test_matalan_full_tracker_excludes_orders_not_found_in_ebiz(xref_con):
    _, pdf = reports.full_tracker_pdf(xref_con, "PACK", 2026, [3], "Matalan")
    text = pdf_text(pdf)
    assert "1004" not in text
    assert "1001" in text and "1002" in text and "1003" in text
    pdf_rows = reports._full_tracker_parts(xref_con, "PACK", 2026, [3], "Matalan")[1]
    assert sum(r["carton_qty"] for _, rows in pdf_rows for r in rows) == 250  # no SO# rows skipped too

    _, xlsx = reports.full_tracker_xlsx(xref_con, "PACK", 2026, [3], "Matalan")
    assert xlsx_total(xlsx, "Tracker Grand Total", "Total") == 250

    # A supplier without eBiz data gets no Matalan Full Tracker.
    insert(xref_con, "STD", shipment_date="2026-08-03", packaging_supplier="Lone Ltd", supplier_key="LONE",
           ebiz_so="5005", carton_qty=1, unit_price=1.0, total_amount=1.0)
    assert reports.full_tracker_pdf(xref_con, "LONE", 2026, [3], "Matalan") is None
    assert reports.full_tracker_xlsx(xref_con, "LONE", 2026, [3], "Matalan") is None
    assert reports.full_tracker_pdf(xref_con, "LONE", 2026, [3], "PacD") is not None

    # PacD Full Tracker and the Rebate Report keep their existing rows.
    _, pacd = reports.full_tracker_xlsx(xref_con, "PACK", 2026, [3], "PacD")
    assert xlsx_total(pacd, "Tracker Grand Total", "Total") == 267
    _, rebate = reports.rebate_report_xlsx(xref_con, "PACK", 2026, [3])
    assert xlsx_total(rebate, "Tracker Grand Total") == 267


def test_discrepancy_xlsx(xref_con):
    name, data = reports.discrepancy_xlsx(xref_con, "PACK", core.cross_reference(xref_con, "PACK"))
    assert name == f"Discrepancy Report_Pack A Ltd_{date.today():%d-%b-%Y}.xlsx"
    wb = openpyxl.load_workbook(BytesIO(data))
    assert wb.sheetnames == ["Not in eBiz", "Tracker > eBiz", "Tracker < eBiz", "No SO#", "eBiz not in Tracker"]
    assert xlsx_total(data, "Total", "Not in eBiz") == 11  # SO# 1004: dated 10 + undated 1
    assert xlsx_total(data, "Total", "No SO#") == 7
    ebiz = list(wb["eBiz not in Tracker"].iter_rows(values_only=True))
    assert any("8888|8889" in r for r in ebiz)
    assert "eBiz QTY" in next(r for r in wb["Tracker > eBiz"].iter_rows(values_only=True) if "Carton QTY" in r)


def test_rebate_page_switches_type_and_offers_pdf_and_excel(xref_con):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(HERE / "pages" / "8_Rebate_Report.py"), default_timeout=60).run()
    assert at.tabs[0].label == "Standard carton (6)"
    at.radio(key="rebate_rows").set_value("Rows with eBiz SO#").run()
    assert at.tabs[0].label == "Standard carton (4)"
    next(b for b in at.button if b.label == "Prepare Rebate Report").click().run()
    assert not at.exception
    assert [d.label for d in at.get("download_button")] == ["Download Rebate Report PDF",
                                                             "Download Rebate Report Excel"]


def test_discrepancy_page_offers_pdf_and_excel(xref_con):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(HERE / "pages" / "7_Discrepancy_Report.py"), default_timeout=60).run()
    next(b for b in at.button if b.label == "Prepare Discrepancy Report").click().run()
    assert not at.exception
    assert [d.label for d in at.get("download_button")] == ["Download Discrepancy Report PDF",
                                                             "Download Discrepancy Report Excel"]


@pytest.mark.parametrize("page_name, expected_control", [
    ("6_Cross_Reference.py", "Download Cross Reference workbook"),
    ("7_Discrepancy_Report.py", "Prepare Discrepancy Report"),
    ("8_Rebate_Report.py", "Prepare Rebate Report"),
])
def test_live_report_pages(xref_con, monkeypatch, page_name, expected_control):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(HERE / "pages" / page_name), default_timeout=60).run()
    assert not at.exception
    assert at.selectbox[0].label == "Packaging supplier"
    controls = [button.label for button in at.button]
    controls += [button.label for button in at.get("download_button")]
    assert expected_control in controls
    if page_name == "7_Discrepancy_Report.py":
        next(button for button in at.button
             if button.label.startswith("Tracker > eBiz")).click().run()
        assert at.session_state["discrepancy_active"] == "greater"
        assert next(button for button in at.button
                    if button.label.startswith("Tracker > eBiz")).proto.type == "primary"
        assert at.subheader[0].value == "Tracker quantity is greater"


def test_docker_image_never_contains_the_env_file():
    ignored = (HERE / ".dockerignore").read_text(encoding="utf-8-sig").split()
    assert ".env" in ignored


def test_connect_gives_up_on_a_silent_server():
    import socket
    import threading
    server = socket.socket()
    server.bind(("127.0.0.1", 0))
    server.listen()  # accepts TCP but never answers, like an RDS endpoint that went quiet
    url = f"postgresql://nobody:x@127.0.0.1:{server.getsockname()[1]}/none"
    outcome = []

    def attempt():
        try:
            core.connect(url)
        except psycopg.OperationalError as exc:
            outcome.append(exc)

    worker = threading.Thread(target=attempt, daemon=True)
    worker.start()
    worker.join(15)
    server.close()
    assert outcome, "connect() still waiting after 15 s"


def test_every_fragment_has_the_error_panel():
    # A fragment rerun skips main(); without @page a database error there shows a raw traceback.
    for path in (HERE / "pages").glob("*.py"):
        for decorator in re.findall(r"@st\.fragment\s*\n(\S+)", path.read_text(encoding="utf-8")):
            assert decorator == "@page", path.name


def test_supplier_lists_sort_like_python(tmp_path):
    con = core.connect()
    for name in ("M-Pack Ltd.", "M&U Pack Ltd.", "Maxpac Ltd."):
        insert(con, "STD", shipment_date="2026-08-03", packaging_supplier=name,
               supplier_key=core.supplier_key(name), carton_qty=1, unit_price=1.0, total_amount=1.0)
    expected = sorted(core.supplier_key(n) for n in ("M-Pack Ltd.", "M&U Pack Ltd.", "Maxpac Ltd."))
    assert core.suppliers(con) == expected
    assert core.tracker_suppliers(con) == expected


def test_page_shows_error_panel_when_database_is_unreachable(monkeypatch):
    from streamlit.testing.v1 import AppTest
    monkeypatch.setenv("DATABASE_URL", "postgresql://nobody:wrong@127.0.0.1:1/none?connect_timeout=2")
    at = AppTest.from_file(str(HERE / "pages" / "1_Dashboard.py"), default_timeout=30).run()
    assert any("could not be loaded" in e.value for e in at.error)


def test_page_runs_leave_no_open_connections(xref_con):
    from streamlit.testing.v1 import AppTest

    def open_connections():
        return xref_con.execute(
            "SELECT COUNT(*) FROM pg_stat_activity WHERE datname = current_database() AND pid <> pg_backend_pid()"
        ).fetchone()[0]

    def settled():  # a closed connection's backend leaves pg_stat_activity a moment later
        for handler in logging.getLogger().handlers:  # pytest keeps logged tracebacks, and so page frames
            if hasattr(handler, "records"):
                handler.reset()
        gc.collect()
        for _ in range(50):
            count = open_connections()
            if count == 0:
                break
            time.sleep(0.1)
        return count

    assert settled() == 0
    open_tabs = [AppTest.from_file(str(HERE / "pages" / page), default_timeout=60).run()  # sessions stay alive
                 for page in ("1_Dashboard.py", "3_Tracker.py", "6_Cross_Reference.py",
                              "7_Discrepancy_Report.py", "8_Rebate_Report.py")]
    assert settled() == 0
    assert all(not tab.exception for tab in open_tabs)


def test_discrepancy_pdf_says_when_a_section_is_empty(tmp_path):
    con = core.connect()
    insert(con, "STD", shipment_date="2026-08-03", packaging_supplier="Pack A Ltd.", supplier_key="PACK",
           ebiz_so="1001", carton_qty=100, unit_price=1.0, total_amount=100.0)
    core.replace_ebiz(con, {"e.xlsx": core.read_ebiz(make_ebiz(tmp_path / "e.xlsx", [erow("1001", qty=100)]))})
    _, data = reports.discrepancy_pdf(con, "PACK", core.cross_reference(con, "PACK"))
    text = pdf_text(data)
    assert all(t in text for t in DISCREPANCY_TITLES)
    assert text.count("No discrepancies found.") == 5


def test_discrepancy_pdf_section_bar_never_ends_a_page(tmp_path):
    con = core.connect()
    for so, qty in [(str(1000 + i), 1) for i in range(42)] + [("9000", 10)]:  # 42 not in eBiz, 1 mismatch
        insert(con, "STD", shipment_date="2026-08-03", packaging_supplier="Pack A Ltd.", supplier_key="PACK",
               ebiz_so=so, carton_qty=qty, unit_price=1.0, total_amount=float(qty))
    rows = core.read_ebiz(make_ebiz(tmp_path / "e.xlsx", [erow("9000", qty=5), erow("8888", qty=7)]))
    core.replace_ebiz(con, {"e.xlsx": rows})  # the mismatch and an eBiz-only order give two sections a table
    full = core.cross_reference(con, "PACK")
    for n in range(23, 42):  # the first table ends near the page foot (about 24 rows fit), so bars land there
        xref = {**full, "orders": full["orders"][:n] + full["orders"][-1:],
                "rows": {"STD": full["rows"]["STD"][:n] + full["rows"]["STD"][-1:], "CUS": []}}
        _, data = reports.discrepancy_pdf(con, "PACK", xref)
        for page in pypdf.PdfReader(BytesIO(data)).pages:
            above_footer = page.extract_text().splitlines()[-2]  # the last line is "Sheet x of y"
            assert above_footer not in DISCREPANCY_TITLES, (n, above_footer)


XREF_HEADER = ["SO#", "Tracker QTY", "Tracker Rebate", "eBiz QTY", "eBiz Rebate", "QTY Difference", "Status"]


def test_cross_reference_xlsx(xref_con):
    name, data = reports.cross_reference_xlsx(xref_con, "PACK", core.cross_reference(xref_con, "PACK"))
    assert name == f"Cross Reference_Pack A Ltd_{date.today():%d-%b-%Y}.xlsx"
    ws, rows = summary_sheet(data)
    assert rows[0][0] == "Cross Reference"
    assert len(ws._images) == 2  # PacD and Matalan logos
    head = rows.index(XREF_HEADER)
    assert rows[head + 1:head + 7] == [
        [1001, 100, 8.8, 100, 8.8, 0, "Match"],  # all-digit SO#s are numbers: no "stored as text" triangles
        [1002, 100, 8.8, 80, 4.0, 20, "Tracker > eBiz"],
        [1003, 50, 4.4, 70, 2.0, -20, "Tracker < eBiz"],
        [1004, 11, 0.88, 0, 0, 11, "Not in eBiz"],
        ["(No SO#)", 7, 0.62, None, None, 7, None],  # QTY Difference adds up to the Total line
        ["Total", 268, 23.5, 250, 14.8, 18, None]]
    assert ws.page_setup.orientation == "portrait" and ws.print_title_rows == f"${head + 1}:${head + 1}"
    assert ws.oddFooter.center.text == "Page &P of &N"
    # The eBiz-only list has its own sheet: a sheet's print titles repeat on all its pages, so on this sheet they
    # would put the tracker header above the list.
    wb = openpyxl.load_workbook(BytesIO(data))
    assert wb.sheetnames == ["Cross Reference", "eBiz not in tracker"] and not ws.row_breaks.brk
    assert ["Order", "eBiz QTY", "eBiz Rebate", None, None, None, None] not in rows
    only_ws = wb["eBiz not in tracker"]
    only = [[c.value for c in r] for r in only_ws.iter_rows()]
    first = only.index(["Order", "eBiz QTY", "eBiz Rebate", None, None, None, None])
    assert only[first + 1:first + 3] == [[8888, 7, 0.5, None, None, None, None],
                                         ["Total", 7, 0.5, None, None, None, None]]
    assert only_ws.print_title_rows == f"${first + 1}:${first + 1}" and len(only_ws._images) == 2


def test_build_all_adds_discrepancy_files_for_suppliers_with_ebiz(demo_con, tmp_path):
    so = demo_con.execute("SELECT ebiz_so FROM track_std WHERE supplier_key = %s AND ebiz_so IS NOT NULL",
                          (TW_KEY,)).fetchone()[0]
    core.replace_ebiz(demo_con, {"e.xlsx": core.read_ebiz(make_ebiz(tmp_path / "e.xlsx", [erow(so, vendor=TW)]))})
    folder = "Transworld Packaging (BD) Ltd"
    today = f"{date.today():%d-%b-%Y}"
    disc = [f"{folder}/Discrepancy Report_{folder}_{today}.pdf", f"{folder}/Discrepancy Report_{folder}_{today}.xlsx",
            f"{folder}/Cross Reference_{folder}_{today}.xlsx"]
    items = reports.build_all(demo_con, [TW_KEY, UG_KEY], 2026, [3], discrepancy=True)
    assert [p for p, _ in items] == [SUMMARY] + TW_WITH_EBIZ + disc + UG_FILES  # Uniglory has no eBiz rows
    assert [p for p, _ in reports.build_all(demo_con, [TW_KEY, UG_KEY], 2026, [3])] == [
        SUMMARY] + TW_WITH_EBIZ + UG_FILES
    # all tracker rows are compared, so a supplier with nothing in the chosen quarters still gets them
    assert [p for p, _ in reports.build_all(demo_con, [TW_KEY], 2026, [1], discrepancy=True)] == [SUMMARY] + disc
    root = tmp_path / "Reports"
    paths = reports.save_all(demo_con, [TW_KEY], 2026, [3], root, discrepancy=True)
    assert sorted(p.relative_to(root).as_posix() for p in paths) == sorted(
        f"August/{p}" for p in [SUMMARY] + TW_WITH_EBIZ + disc)


def test_app_updates_ebiz_data(tmp_path, monkeypatch):
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    core.save_many(core.connect(), {DEMO.name: core.read_workbook(DEMO)})
    path = make_ebiz(tmp_path / "ebiz.xlsx", [erow("1", vendor=TW), erow("2", vendor="Nobody Ltd")])
    monkeypatch.setattr(st, "file_uploader",
                        lambda *a, **k: [FakeUpload(path)] if k.get("key") == "ebiz_upload" else [])
    at = AppTest.from_file(str(HERE / "pages" / "5_Import.py"), default_timeout=30).run()
    assert not at.exception
    assert any("NOBODY" in w.value for w in at.warning)  # vendor without tracker rows
    next(b for b in at.button if b.label == "Update eBiz data").click().run()
    assert not at.exception
    assert core.ebiz_status(core.connect())[0] == 2
    report = AppTest.from_file(str(HERE / "pages" / "2_Reports.py"), default_timeout=30).run()
    checkbox = next(c for c in report.checkbox if c.label == "Discrepancy report and cross reference")
    assert checkbox.value and not checkbox.disabled
    assert not any("current eBiz data will be removed" in w.value for w in at.warning)


def test_app_preserves_vendors_not_in_the_upload(tmp_path, monkeypatch):
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    con = core.connect()
    core.save_many(con, {DEMO.name: core.read_workbook(DEMO)})
    old = {name: core.read_ebiz(make_ebiz(tmp_path / name, [erow("1", vendor=v)]))
           for name, v in [("tw.xlsx", TW), ("other.xlsx", "Other Co"), ("nobody.xlsx", "Nobody Ltd")]}
    core.replace_ebiz(con, old)
    path = make_ebiz(tmp_path / "new.xlsx", [erow("2", vendor=TW)])
    monkeypatch.setattr(st, "file_uploader",
                        lambda *a, **k: [FakeUpload(path)] if k.get("key") == "ebiz_upload" else [])
    at = AppTest.from_file(str(HERE / "pages" / "5_Import.py"), default_timeout=30).run()
    assert not at.exception
    assert not any("will be removed" in warning.value for warning in at.warning)
    next(b for b in at.button if b.label == "Update eBiz data").click().run()
    assert not at.exception
    saved = [tuple(row) for row in core.connect().execute(
        "SELECT vendor_key, order_number FROM ebiz ORDER BY vendor_key")]
    assert saved == [("NOBODY", "1"), ("OTHER", "1"), (TW_KEY, "2")]


def test_docker_build_replaces_the_streamlit_tab_title():
    text = (HERE / "Dockerfile").read_text(encoding="utf-8")
    assert "s|<title>Streamlit</title>|<title>Matalan Carton Supply Report</title>|" in text


def test_delete_selected_tracker_rows_and_a_stale_repeat():
    con = core.connect()
    for qty in (1, 2, 3):
        insert(con, "STD", shipment_date="2026-08-03", supplier_key="PACK", carton_qty=qty)
    ids = [r["id"] for r in core.editable_rows(con, "STD", "PACK")][:2]
    revision = core.data_revision(con)
    assert core.delete_tracker_rows(con, "STD", ids) == 2
    assert [r["carton_qty"] for r in core.editable_rows(con, "STD", "PACK")] == [3]
    assert core.data_revision(con) != revision
    assert core.delete_tracker_rows(con, "STD", ids) == 0  # already gone in another tab


def test_delete_supplier_month_clears_both_sheets_but_not_undated_rows():
    con = core.connect()
    insert(con, "STD", shipment_date="2026-08-03", supplier_key="PACK", carton_qty=1)
    insert(con, "CUS", shipment_date="2026-08-20", supplier_key="PACK", carton_qty=2)
    insert(con, "STD", shipment_date="2026-07-31", supplier_key="PACK", carton_qty=3)
    insert(con, "STD", shipment_date="2026-08-03", supplier_key="OTHER", carton_qty=4)
    insert(con, "STD", shipment_date=None, supplier_key="PACK", carton_qty=5)
    assert core.tracker_months(con, "PACK") == ["2026-08", "2026-07"]
    assert core.delete_supplier_month(con, "PACK", "2026-08") == {"STD": 1, "CUS": 1}
    left = sorted(r["carton_qty"] for k in core.TABLES for r in core.editable_rows(con, k))
    assert left == [3, 4, 5]


def test_delete_source_file(tmp_path):
    con = core.connect()
    core.save_many(con, {"a.xlsx": core.read_workbook(make_xlsx(tmp_path / "a.xlsx", std=[rec()], cus=[rec()])),
                         "b.xlsx": core.read_workbook(make_xlsx(tmp_path / "b.xlsx", std=[rec(sup="Other Ltd")]))})
    assert [(f["source_file"], f["STD"], f["CUS"]) for f in core.tracker_files(con)] in (
        [("a.xlsx", 1, 1), ("b.xlsx", 1, 0)], [("b.xlsx", 1, 0), ("a.xlsx", 1, 1)])
    assert core.delete_source_file(con, "a.xlsx") == {"STD": 1, "CUS": 1}
    assert [f["source_file"] for f in core.tracker_files(con)] == ["b.xlsx"]


def test_tracker_page_offers_the_delete_tools(xref_con):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(HERE / "pages" / "3_Tracker.py"), default_timeout=60).run()
    assert not at.exception
    assert at.radio(key="tracker_delete_mode").options == ["Selected rows", "Supplier and month", "Imported file"]


def test_tracker_page_deletes_an_imported_file_only_after_confirming():
    from streamlit.testing.v1 import AppTest
    con = core.connect()
    core.save_many(con, {DEMO.name: core.read_workbook(DEMO)})
    at = AppTest.from_file(str(HERE / "pages" / "3_Tracker.py"), default_timeout=60).run()
    at.radio(key="tracker_delete_mode").set_value("Imported file").run()
    next(b for b in at.button if b.label == "Delete this file's rows").click().run()
    assert sum(core.editable_row_count(con, k) for k in core.TABLES) == 206  # nothing gone before confirming
    next(b for b in at.button if b.label == "Delete").click().run()
    assert not at.exception
    assert sum(core.editable_row_count(con, k) for k in core.TABLES) == 0


def test_ebiz_edit_recomputes_keys_and_keeps_rows_with_a_blank_order(tmp_path):
    con = core.connect()
    core.replace_ebiz(con, {"e.xlsx": core.read_ebiz(make_ebiz(tmp_path / "e.xlsx", [erow("7001"), erow("7002")]))})
    first, second = core.ebiz_rows(con)
    revision = core.data_revision(con)
    assert core.update_ebiz_rows(con, [{**first, "vendor": "Other Co", "order_number": "8001|8002"},
                                       {**second, "order_number": None}]) == 2
    first, second = core.ebiz_rows(con)
    assert (first["vendor_key"], first["so_1"], first["so_2"]) == ("OTHER", "8001", "8002")
    assert (second["so_1"], second["so_2"]) == (None, None)
    assert core.data_revision(con) != revision
    with pytest.raises(ValueError, match="Vendor is required"):
        core.update_ebiz_rows(con, [{**first, "vendor": " "}])
    assert core.delete_ebiz_rows(con, [second["id"]]) == 1
    assert [r["id"] for r in core.ebiz_rows(con)] == [first["id"]]
    assert core.delete_ebiz_rows(con, [second["id"]]) == 0


def test_ebiz_data_page(xref_con):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(HERE / "pages" / "9_Ebiz_Data.py"), default_timeout=60).run()
    assert not at.exception
    assert at.selectbox[0].label == "Vendor"
    assert "Save eBiz changes" in [b.label for b in at.button]


def test_ebiz_page_deletes_only_after_confirming(xref_con):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(HERE / "pages" / "9_Ebiz_Data.py"), default_timeout=60).run()
    before = core.ebiz_row_count(xref_con)
    at.session_state["ebiz_delete_pending"] = [core.ebiz_rows(xref_con)[0]["id"]]  # what "Delete N selected" stores
    at.run()
    assert core.ebiz_row_count(xref_con) == before
    next(b for b in at.button if b.label == "Delete").click().run()
    assert not at.exception
    assert core.ebiz_row_count(xref_con) == before - 1
    assert "ebiz_delete_pending" not in at.session_state


def test_statement_pdf_layout(demo_con):
    name, data = reports.rebate_report_pdf(demo_con, TW_KEY, 2026, [3])
    text = pdf_text(data)
    for expected in ("Rebate statement", "Transworld Packaging (BD) Ltd.", "Q3 2026 · 1 Jul – 30 Sep 2026",
                     "All tracker rows", "Cartons shipped", "Total amount", "PACD Rebate", "Matalan Rebate",
                     "Sheet 1 of", "01 Aug 2026", "Length (mm)"):
        assert expected in text, expected
    assert "l_mm" not in reports.PDF_COLS and "w_mm" not in reports.PDF_COLS
    assert "1,851" not in text  # the first row's L value: the L column is gone from the PDF
    assert "8/1/2026" not in text
    assert len(pypdf.PdfReader(BytesIO(data)).pages[0].images) == 2


def test_statement_pdf_variants(demo_con, xref_con, tmp_path):
    demo_ebiz(demo_con, tmp_path, TW_KEY)
    so_text = pdf_text(reports.rebate_report_pdf(xref_con, "PACK", 2026, [3], so_only=True)[1])
    assert "Rows with eBiz SO#" in so_text
    matalan = pdf_text(reports.full_tracker_pdf(demo_con, TW_KEY, 2026, [3], "Matalan")[1])
    assert "PACD" not in matalan and "Full tracker" in matalan
    disc = pdf_text(reports.discrepancy_pdf(xref_con, "PACK", core.cross_reference(xref_con, "PACK"))[1])
    assert "All shipments · eBiz data loaded" in disc and "Discrepancy report" in disc


def test_excel_twins_have_the_statement_header_and_keep_l_and_w(demo_con, xref_con):
    _, data = reports.rebate_report_xlsx(demo_con, TW_KEY, 2026, [3])
    rows = list(openpyxl.load_workbook(BytesIO(data)).active.iter_rows(values_only=True))
    cells = [c for r in rows for c in r if c is not None]
    for expected in ("Rebate statement", "Transworld Packaging (BD) Ltd.", "Q3 2026 · 1 Jul – 30 Sep 2026",
                     "All tracker rows · 146 shipments", "Cartons shipped", "PACD Rebate", "Matalan Rebate (5%)"):
        assert expected in cells, expected
    assert 52115 in cells  # figures are numbers Excel can use, not text
    header = next(r for r in rows if "Carton QTY" in r)
    assert "L" in header and "W" in header
    _, disc = reports.discrepancy_xlsx(xref_con, "PACK", core.cross_reference(xref_con, "PACK"))
    first = [c for r in openpyxl.load_workbook(BytesIO(disc)).worksheets[0].iter_rows(values_only=True) for c in r]
    assert "Discrepancy report" in first and "Pack A Ltd." in first


def test_editors_reset_when_the_data_changes():
    # st.data_editor keeps ticks and edits by row position; after a delete (here or in another tab) the same
    # positions hold other rows, so the editor key must change with the data revision.
    for page in ("3_Tracker.py", "9_Ebiz_Data.py"):
        text = (HERE / "pages" / page).read_text(encoding="utf-8")
        key = re.search(r"st\.data_editor\(frame, key=f\"([^\"]+)\"", text).group(1)
        assert "{revision}" in key, page
        assert "revision = core.data_revision(con)" in text, page


def test_tracker_editor_uses_select_and_hides_last_changed():
    text = (HERE / "pages" / "3_Tracker.py").read_text(encoding="utf-8")
    assert 'CheckboxColumn("Select"' in text
    assert 'TextColumn("Last changed"' not in text
    assert "editable_rows_all" in text and "editable_row_count_all" in text


def test_statement_period_shows_gaps_between_quarters():
    assert reports._period(2026, [3]) == "Q3 2026 · 1 Jul – 30 Sep 2026"
    assert reports._period(2026, [1, 2]) == "Q1–Q2 2026 · 1 Dec 2025 – 30 Jun 2026"
    assert reports._period(2026, [1, 3]) == "Q1 + Q3 2026 · 1 Dec 2025 – 31 Mar 2026, 1 Jul – 30 Sep 2026"
    assert reports._period(2027, [1, 2, 4]) == "Q1–Q2 + Q4 2027 · 1 Jan – 30 Jun 2027, 1 Oct – 31 Dec 2027"


def _prices():
    return [dict(zip(["carton_type", "carton_selection", "effective_from", "price", "per"], p))
            for p in core.SEED_PRICES]


def test_calculation_follows_the_tracker_formulas():
    std = core.calculate("STD", {"carton_selection": "D2", "shipment_date": "2026-10-11", "carton_qty": 22}, _prices())
    assert (std["length_mm"], std["width_mm"], std["height_mm"]) == (595, 380, 310)
    assert (std["l_mm"], std["w_mm"]) == (1961, 674)  # (L+W)*2+11, (W+H)-16
    assert std["area_sqm"] == pytest.approx(1.321714)
    assert std["unit_price"] == std["final_price"] == 1.27 and std["total_amount"] == pytest.approx(27.94)
    custom = core.calculate("STD", {"carton_selection": "Custom", "shipment_date": "2026-10-11", "carton_qty": 180,
                                    "length_mm": 595, "width_mm": 380, "height_mm": 260}, _prices())
    assert custom["unit_price"] == pytest.approx(1.223664 * 0.96)
    ratio = core.calculate("CUS", {"carton_selection": "R-FPD", "shipment_date": "2026-10-11", "carton_qty": 254,
                                   "height_mm": 160}, _prices())
    assert (ratio["l_mm"], ratio["w_mm"]) == (1965, 530)  # (L+W)*2+15, (W+H)-10
    assert ratio["area_sqm"] == pytest.approx(1965 * 530 * 1.025 / 1e6)
    assert ratio["unit_price"] == pytest.approx(ratio["area_sqm"] * 1.03)
    # Nothing to price before the first price, and no size for a Custom Carton without dimensions.
    assert core.calculate("STD", {"carton_selection": "D2", "shipment_date": "2025-01-01"}, _prices())["unit_price"] is None
    assert core.calculate("CUS", {"carton_selection": "Custom Carton"}, _prices())["l_mm"] is None


def test_fill_row_fills_blanks_and_flags_differences():
    row = dict.fromkeys(core.COLUMNS) | {"carton_selection": "A1", "shipment_date": "2026-10-01", "carton_qty": 10,
                                         "unit_price": 2.0}
    found = core.fill_row("STD", row, _prices())
    assert row["length_mm"] == 495 and row["area_sqm"] == pytest.approx(1.011724)
    assert row["final_price"] == 2.0 and row["total_amount"] == 20.0  # later steps follow the saved value
    assert found == [("unit_price", 2.0, 0.97)]
    row["unit_price"] = 0.975  # within the 0.01 tolerance
    row["final_price"] = row["total_amount"] = None
    assert core.fill_row("STD", row, _prices()) == []
    blank = dict.fromkeys(core.COLUMNS) | {"carton_selection": "Custom Carton", "carton_qty": 1}
    assert ("l_mm", None, None) in core.fill_row("CUS", blank, _prices())
    # Up to Q3 2026 saved values stay as they are: blanks are filled, nothing is flagged.
    old = dict.fromkeys(core.COLUMNS) | {"carton_selection": "A1", "shipment_date": "2026-09-30", "carton_qty": 10,
                                         "unit_price": 2.0, "height_mm": 999}
    assert core.fill_row("STD", old, _prices()) == []
    assert (old["unit_price"], old["height_mm"], old["length_mm"], old["total_amount"]) == (2.0, 999, 495, 20.0)


def test_import_fills_saved_rows_and_lists_differences():
    con = core.connect()
    insert(con, "STD", shipment_date="2026-10-02", packaging_supplier="Calc Ltd", supplier_key="CALC",
           carton_selection="B1", carton_qty=4, unit_price=5.0)
    insert(con, "STD", shipment_date="2026-08-01", packaging_supplier="Old Ltd", supplier_key="OLD",
           carton_selection="B1", carton_qty=4, unit_price=5.0)
    assert core.fill_saved(con) == 2
    assert not [i for i in core.saved_calc_issues(con) if i["Packaging supplier"] == "Old Ltd"]
    row = core.rows(con, "STD", supplier="CALC")[0]
    assert (row["l_mm"], row["final_price"], row["total_amount"]) == (1771, 5.0, 20.0)
    issues = [i for i in core.saved_calc_issues(con) if i["Packaging supplier"] == "Calc Ltd"]
    assert [(i["Column"], i["Value"], i["Calculated"]) for i in issues] == [(core.HEADERS["unit_price"], 5.0, 1.10)]
    assert core.fill_saved(con) == 0


def test_save_prices_validates_and_refills():
    con = core.connect()
    with pytest.raises(ValueError, match="price must be more than 0"):
        core.save_prices(con, [{"carton_type": "STD", "carton_selection": "A1", "effective_from": "2025-12-01",
                                "price": 0, "per": "carton"}])
    assert len(core.get_prices(con)) == len(core.SEED_PRICES)
    core.save_prices(con, _prices())


def test_prices_are_usd_and_old_cny_headers_still_import():
    assert "USD" in core.HEADERS["unit_price"] and "USD" in core.HEADERS["final_price"]
    assert not any("CNY" in h for h in core.HEADERS.values())
    data = core.read_workbook(DEMO)  # the sample tracker still has the CNY headers
    assert any(r["final_price"] is not None for r in data["STD"])
