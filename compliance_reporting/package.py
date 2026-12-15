"""Package one supplier's matched PDF and XLSX outputs."""

from io import BytesIO
import re
import zipfile

from .excel import render_workbook
from .pdf import render_pdf


REPORT_VERSION = "compliance-report-v1"


def safe_filename(value):
    value = re.sub(r'[\\/:*?"<>|]+', "_", str(value)).strip().rstrip(". ")
    value = re.sub(r"\s+", "_", value)
    return value or "Unknown"


def build_supplier_package(context):
    stem = f"{safe_filename(context['supplier'])}_{context['month']:%B_%Y}"
    pdf_name = f"{stem}.pdf"
    excel_name = f"{stem}.xlsx"
    pdf = render_pdf(context)
    excel = render_workbook(context)
    output = BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(f"PDF/{pdf_name}", pdf)
        archive.writestr(f"Excel/{excel_name}", excel)
    return {
        "pdf_name": pdf_name,
        "excel_name": excel_name,
        "zip": output.getvalue(),
        "zip_name": f"Matalan_Compliance_{stem}.zip",
    }
