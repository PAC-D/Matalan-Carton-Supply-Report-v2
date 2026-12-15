"""Original-column Density workbook renderer."""

from datetime import datetime
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .data import DENSITY_HEADERS


NAVY = "0A203B"
WHITE = "FFFFFF"
RED = "BD1235"
DATE_HEADERS = {"Planned Ship Date", "Due Date"}
DATETIME_HEADERS = {
    "Packaging Confirmation Supplier Submission Date Stamp",
    "Packaging Confirmation EV/Matalan Confirmation",
}
NUMERIC_HEADERS = {
    "PO Qty", "Pieces Per Outer", "Pieces Per Outer (supplier confirmation)",
    "Outer Carton Length (mm)", "Outer Carton Width (mm)", "Outer Carton Height (mm)",
    "Outer Carton Gross Weight (kg)", "Outer Carton Price", "Outer Carton Price inc VAT",
    "Number of cartons", "CBM per Carton", "Total CBM",
}


def _date_value(value, with_time=False):
    if value in (None, "") or isinstance(value, datetime):
        return value
    text = str(value).strip()
    patterns = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d") if with_time else ("%Y-%m-%d",)
    for pattern in patterns:
        try:
            return datetime.strptime(text[:19] if "%S" in pattern else text[:10], pattern)
        except ValueError:
            continue
    return text


def _cell_value(header, value):
    if value in (None, ""):
        return None
    if header in DATE_HEADERS:
        return _date_value(value)
    if header in DATETIME_HEADERS:
        return _date_value(value, with_time=True)
    if header in NUMERIC_HEADERS:
        try:
            return float(value)
        except (TypeError, ValueError):
            return value
    text = str(value)
    if text.startswith(("=", "+", "-", "@")):
        return "'" + text
    return text


def render_workbook(context):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Density Data"
    sheet.sheet_view.showGridLines = False

    for column, header in enumerate(DENSITY_HEADERS, 1):
        cell = sheet.cell(1, column, header)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 32

    for row_index, source in enumerate(context["source_rows"], 2):
        for column, header in enumerate(DENSITY_HEADERS, 1):
            cell = sheet.cell(row_index, column, _cell_value(header, source.get(header)))
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=header in {"Description", "Dialog"})
            if header in DATE_HEADERS and isinstance(cell.value, datetime):
                cell.number_format = "dd mmm yyyy"
            elif header in DATETIME_HEADERS and isinstance(cell.value, datetime):
                cell.number_format = "dd mmm yyyy hh:mm:ss"
            elif header in NUMERIC_HEADERS and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00" if header in {
                    "Outer Carton Gross Weight (kg)", "Outer Carton Price",
                    "Outer Carton Price inc VAT", "CBM per Carton", "Total CBM",
                } else "#,##0.##"

    last_row = max(2, len(context["source_rows"]) + 1)
    last_column = get_column_letter(len(DENSITY_HEADERS))
    if context["source_rows"]:
        table = Table(displayName="DensityData", ref=f"A1:{last_column}{last_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
            showRowStripes=True, showColumnStripes=False,
        )
        sheet.add_table(table)
    sheet.freeze_panes = "A2"
    # The Table owns its AutoFilter. Adding a second worksheet AutoFilter over
    # the same range makes desktop Excel repair/remove both features.

    for column, header in enumerate(DENSITY_HEADERS, 1):
        samples = [str(header)] + [
            str(row.get(header) or "") for row in context["source_rows"][:250]
        ]
        sheet.column_dimensions[get_column_letter(column)].width = min(
            42, max(10, max(len(value) for value in samples) + 2)
        )
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.oddHeader.center.text = "Matalan Compliance Report - &A"
    sheet.oddHeader.center.size = 9
    sheet.oddHeader.center.color = NAVY
    sheet.oddFooter.left.text = f"{context['supplier']} | {context['period_label']}"
    sheet.oddFooter.right.text = "Page &P of &N"

    workbook.properties.title = f"Matalan Compliance - {context['supplier']} - {context['period_label']}"
    workbook.properties.subject = "Original Density rows for the selected supplier and month"
    workbook.properties.creator = "PACD"
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
