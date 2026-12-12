"""Matalan-branded detailed TPS workbook renderer."""

from io import BytesIO
from pathlib import Path
import re

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parents[1]
PACD_LOGO = ROOT / "assets" / "logo_left.png"
MATALAN_LOGO = ROOT / "assets" / "logo_right.png"

NAVY = "0A203B"
NAVY_PANEL = "0C2745"
RED = "BD1235"
CANVAS = "F3F0E9"
INK = "102238"
MUTED = "6F7881"
LINE = "D9D6CF"
GREEN = "26734D"
AMBER = "A85D00"
WHITE = "FFFFFF"

THIN = Side(style="thin", color=LINE)
BODY_BORDER = Border(bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
ACCENT_FILL = PatternFill("solid", fgColor=RED)
CANVAS_FILL = PatternFill("solid", fgColor=CANVAS)

DENSITY_ORDER = [
    "SupplierCode", "Supplier", "Factory", "Planned Ship Date", "Due Date",
    "Supplier PO", "Child PO", "Line Code", "Category", "Description", "Season",
    "Initial/Repeat", "Product Template", "Department", "Colour", "Size", "PO Qty",
    "PO Pack Type", "Compliance Pack Type", "Pieces Per Outer",
    "Pieces Per Outer (supplier confirmation)", "Carton Type", "Outer Carton Type",
    "Outer Carton Length (mm)", "Outer Carton Width (mm)", "Outer Carton Height (mm)",
    "Outer Carton Gross Weight (kg)", "CBM per Carton", "Total CBM", "Outer Carton Price",
    "Outer Carton Currency", "Outer Carton Price inc VAT", "Packaging Supplier",
    "Workflow Status", "Packaging Confirmation Status",
    "Packaging Confirmation EV/Matalan Confirmation",
    "Packaging Confirmation Supplier Submission Date Stamp", "Event completed by", "Dialog",
    "Quarter", "Origin Country", "Origin Port", "Number of cartons", "Source file",
    "Imported", "Row ID",
]

TRACKER_ORDER = [
    "PO Received Date", "Shipment Date", "Matalan Product PO#", "Supplier Name", "Factory Name",
    "Packaging Supplier Name", "eBiz Customer Reference #", "eBiz Sales Order #", "Carton QTY",
    "Carton Style", "FLUTE", "Carton Selection", "Length(mm)", "Width(mm)", "Height(mm)",
    "L", "W", "Area(sqm)", "Carton's Unit Price (USD,EXW w/VAT)", "Final Price, USD/CTN",
    "Total Amount", "NOTE", "Carton Type", "Source file", "Imported", "Row ID",
]


def _font(size=10, bold=False, color=INK, name="DM Sans"):
    return Font(name=name, size=size, bold=bold, color=color)


def _safe_table_name(value):
    value = re.sub(r"[^A-Za-z0-9_]", "_", value)
    return ("T_" + value)[:200]


def _number_format(header):
    lower = header.casefold()
    if "rate" in lower or "%" in lower:
        return "0.0"
    if "date" in lower or header in {"Imported"}:
        return "dd mmm yyyy"
    if any(word in lower for word in ("price", "amount")):
        return "$#,##0.00"
    if any(word in lower for word in ("carton", "qty", "quantity", "variance", "remaining", "order", "rows")):
        return '#,##0;-#,##0;"-"'
    return "General"


def _ordered_headers(rows, preferred=None):
    found = []
    for row in rows:
        for key in row:
            if key not in found:
                found.append(key)
    if not preferred:
        return found
    return [key for key in preferred if key in found] + [key for key in found if key not in preferred]


def _style_table(ws, rows, headers, table_name, start_row=1):
    for col, header in enumerate(headers, 1):
        cell = ws.cell(start_row, col, header)
        cell.font = _font(9, bold=True, color=WHITE, name="Manrope")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[start_row].height = 30
    for row_index, item in enumerate(rows, start_row + 1):
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row_index, col, item.get(header))
            cell.font = _font(9)
            cell.border = BODY_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=header in {
                "Name", "Supplier", "Factory", "Packaging Supplier", "Packaging Supplier Name",
                "Source files", "NOTE", "Dialog", "Description",
            })
            cell.number_format = _number_format(header)
    last_row = start_row + max(len(rows), 1)
    if rows and headers:
        table = Table(displayName=_safe_table_name(table_name), ref=f"A{start_row}:{get_column_letter(len(headers))}{last_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
            showRowStripes=True, showColumnStripes=False,
        )
        ws.add_table(table)
    ws.freeze_panes = f"A{start_row + 1}"
    ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(headers))}{last_row}"
    for col, header in enumerate(headers, 1):
        samples = [str(header)] + [str(row.get(header) or "") for row in rows[:300]]
        width = min(42, max(10, max(len(value) for value in samples) + 2))
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.sheet_view.showGridLines = False
    ws.print_title_rows = f"{start_row}:{start_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _add_logos(ws):
    if PACD_LOGO.exists():
        logo = XLImage(PACD_LOGO)
        logo.width, logo.height = 92, 36
        ws.add_image(logo, "A1")
    if MATALAN_LOGO.exists():
        logo = XLImage(MATALAN_LOGO)
        logo.width, logo.height = 108, 36
        ws.add_image(logo, "G1")


def _overview(wb, context):
    ws = wb.active
    ws.title = "Overview"
    ws.sheet_view.showGridLines = False
    _add_logos(ws)
    ws.row_dimensions[1].height = 34
    ws.merge_cells("A3:H3")
    ws["A3"] = "MATALAN CARTON SUPPLY REPORT"
    ws["A3"].font = _font(10, bold=True, color=RED, name="Manrope")
    ws["A3"].alignment = Alignment(horizontal="left")
    ws.merge_cells("A4:H5")
    ws["A4"] = f"TPS Allocation & Collection — {context['report_level']} Report"
    ws["A4"].font = _font(22, bold=True, color=NAVY, name="Manrope")
    ws["A4"].alignment = Alignment(vertical="center")

    labels = [
        ("Report subject", context["entity_name"]),
        ("Reporting period", context["period_label"]),
        ("Origin country", context["origin_countries"]),
        ("Overall status", context["subject"]["Status"]),
    ]
    for row, (label, value) in enumerate(labels, 7):
        ws.cell(row, 1, label).font = _font(9, bold=True, color=MUTED)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
        ws.cell(row, 2, value).font = _font(10, bold=True, color=NAVY)

    cards = [
        ("Total order", context["subject"]["Total order"]),
        ("Actual collected", context["subject"]["Actual collected"]),
        ("Variance", context["subject"]["Variance"]),
        ("Avg monthly need", context["subject"]["Average monthly need"]),
        ("Collection rate", context["subject"]["Collection rate"]),
        ("Unmatched names", len(context["unmatched_rows"])),
    ]
    for index, (label, value) in enumerate(cards):
        col = 1 + (index % 3) * 3
        row = 13 + (index // 3) * 4
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 2, end_column=col + 1)
        ws.cell(row, col, label.upper()).font = _font(8, bold=True, color=MUTED)
        ws.cell(row, col).fill = CANVAS_FILL
        ws.cell(row + 1, col, "—" if value is None else value).font = _font(18, bold=True, color=NAVY, name="Manrope")
        ws.cell(row + 1, col).fill = CANVAS_FILL
        ws.cell(row + 1, col).alignment = Alignment(vertical="center")
        ws.cell(row + 1, col).number_format = "0.0%" if label == "Collection rate" else '#,##0;-#,##0;"-"'

    start = 23
    headers = ["Month", "Total order", "Actual collected", "Variance"]
    for col, header in enumerate(headers, 1):
        ws.cell(start, col, header).font = _font(9, bold=True, color=WHITE)
        ws.cell(start, col).fill = HEADER_FILL
    for row_index, item in enumerate(context["monthly_rows"], start + 1):
        for col, header in enumerate(headers, 1):
            ws.cell(row_index, col, item.get(header)).number_format = '#,##0;-#,##0;"-"'
    if context["monthly_rows"]:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Monthly order vs actual collection"
        chart.y_axis.title = "Cartons"
        chart.height, chart.width = 8.5, 16
        data = Reference(ws, min_col=2, max_col=3, min_row=start, max_row=start + len(context["monthly_rows"]))
        categories = Reference(ws, min_col=1, min_row=start + 1, max_row=start + len(context["monthly_rows"]))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)
        chart.legend.position = "b"
        ws.add_chart(chart, "F23")

    ws.column_dimensions["A"].width = 19
    for column in "BCDEFGH":
        ws.column_dimensions[column].width = 16
    ws.freeze_panes = "A6"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _comparison_rows(rows, first_header):
    return [{first_header: row["Name"], **{key: value for key, value in row.items() if key != "Name"}} for row in rows]


def _data_sheet(wb, title, rows, preferred=None):
    ws = wb.create_sheet(title)
    headers = _ordered_headers(rows, preferred)
    if not headers:
        ws["A1"] = "No data for the selected subject and period"
        ws["A1"].font = _font(10, bold=True, color=MUTED)
        ws.sheet_view.showGridLines = False
        return
    _style_table(ws, rows, headers, title)
    if "Variance" in headers:
        col = get_column_letter(headers.index("Variance") + 1)
        ws.conditional_formatting.add(
            f"{col}2:{col}{len(rows) + 1}",
            CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="F8DDE4")),
        )
    if "Status" in headers:
        col = get_column_letter(headers.index("Status") + 1)
        for text, colour in (("Within allocation", GREEN), ("Over allocation", RED),
                             ("No allocation", AMBER), ("No collection", MUTED)):
            ws.conditional_formatting.add(
                f"{col}2:{col}{len(rows) + 1}",
                FormulaRule(formula=[f'EXACT({col}2,"{text}")'], font=Font(bold=True, color=colour)),
            )


def _methodology(wb, context):
    ws = wb.create_sheet("Methodology")
    ws.sheet_view.showGridLines = False
    rows = [
        ("Report subject", f"{context['report_level']}: {context['entity_name']}"),
        ("Period", context["period_label"]),
        ("Total order", "Sum of Density/TPS Number of cartons."),
        ("Actual collected", "Sum of Tracker Carton QTY."),
        ("Variance", "Actual collected minus total order."),
        ("Average monthly need", "Total Density order divided by inclusive calendar months in the selected period."),
        ("Within allocation", "Both sources exist and actual collected does not exceed total order."),
        ("Over allocation", "Actual collected exceeds total order."),
        ("No allocation", "Tracker collection exists without matching Density allocation."),
        ("No collection", "Density allocation exists without matching Tracker collection."),
        ("Matching", "Case-folded names with punctuation/spacing removed; factory suffix after | is ignored. No fuzzy matching."),
        ("Source files", "\n".join(context["source_files"]) or "None"),
    ]
    ws["A1"] = "TPS REPORT METHODOLOGY"
    ws["A1"].font = _font(15, bold=True, color=NAVY, name="Manrope")
    ws["A1"].fill = CANVAS_FILL
    for index, (label, description) in enumerate(rows, 3):
        ws.cell(index, 1, label).font = _font(9, bold=True, color=RED)
        ws.cell(index, 2, description).font = _font(9)
        ws.cell(index, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[index].height = 30 if "Source" not in label else 60
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 95


def render_workbook(context):
    """Return a complete detailed report workbook as bytes."""
    wb = Workbook()
    _overview(wb, context)
    _data_sheet(wb, "Supplier Comparison", _comparison_rows(context["supplier_rows"], "Supplier"))
    _data_sheet(wb, "Factory Comparison", _comparison_rows(context["factory_rows"], "Factory"))
    _data_sheet(wb, "Packaging Suppliers", _comparison_rows(context["packaging_rows"], "Packaging Supplier"))
    _data_sheet(wb, "Monthly Requirements", context["monthly_rows"])
    _data_sheet(wb, "Density Detail", context["density_detail"], DENSITY_ORDER)
    _data_sheet(wb, "Tracker Detail", context["tracker_detail"], TRACKER_ORDER)
    _data_sheet(wb, "Unmatched Names", context["unmatched_rows"])
    _methodology(wb, context)
    output = BytesIO()
    wb.save(output)
    return output.getvalue()
