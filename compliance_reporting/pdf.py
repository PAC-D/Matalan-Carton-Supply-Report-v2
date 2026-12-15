"""Branded mixed-orientation compliance PDF renderer."""

import base64
from datetime import date, datetime
from pathlib import Path
import threading

from jinja2 import Environment, FileSystemLoader, select_autoescape
from markupsafe import Markup
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import sync_playwright


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
FONTS = ASSETS / "report_fonts"
TEMPLATES = Path(__file__).parent / "templates"
VIEWPORT = {"width": 1240, "height": 1754, "device_scale_factor": 2}
RECYCLE_AFTER = 10
_local = threading.local()


def _data_uri(path, mime):
    return f"data:{mime};base64,{base64.b64encode(path.read_bytes()).decode()}"


def _font_css():
    return Markup(
        "@font-face{font-family:'Manrope';src:url('" +
        _data_uri(FONTS / "Manrope-Variable.ttf", "font/ttf") +
        "') format('truetype');font-weight:200 800;font-style:normal;font-display:block}" +
        "@font-face{font-family:'DM Sans';src:url('" +
        _data_uri(FONTS / "DMSans-Variable.ttf", "font/ttf") +
        "') format('truetype');font-weight:100 900;font-style:normal;font-display:block}"
    )


def _page():
    if getattr(_local, "renders", 0) >= RECYCLE_AFTER:
        close_browser()
    if getattr(_local, "page", None) is None:
        _local.renders = 0
        _local.playwright = sync_playwright().start()
        try:
            _local.browser = _local.playwright.chromium.launch(headless=True)
        except PlaywrightError as original:
            try:
                _local.browser = _local.playwright.chromium.launch(headless=True, channel="chrome")
            except PlaywrightError:
                _local.playwright.stop()
                _local.playwright = None
                raise RuntimeError(
                    "PDF rendering needs Playwright Chromium or Google Chrome. "
                    "Run: python -m playwright install chromium"
                ) from original
        _local.page = _local.browser.new_page(viewport=VIEWPORT)
    return _local.page


def close_browser():
    if getattr(_local, "page", None) is None:
        return
    try:
        try:
            _local.browser.close()
        finally:
            _local.playwright.stop()
    finally:
        _local.page = _local.browser = _local.playwright = None
        _local.renders = 0


def _fmt_number(value, decimals=0):
    if value in (None, ""):
        return "—"
    try:
        return f"{float(value):,.{decimals}f}"
    except (TypeError, ValueError):
        return str(value)


def _fmt_percent(value):
    return "—" if value is None else f"{float(value):.1f}%"


def _fmt_date(value, with_time=False):
    if value in (None, ""):
        return "—"
    if isinstance(value, datetime):
        return value.strftime("%d %b %Y %H:%M" if with_time else "%d %b %Y")
    if isinstance(value, date):
        return value.strftime("%d %b %Y")
    text = str(value).strip()
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            parsed = datetime.strptime(text[:19] if "%S" in pattern else text[:10], pattern)
            return parsed.strftime("%d %b %Y %H:%M" if with_time and "%S" in pattern else "%d %b %Y")
        except ValueError:
            continue
    return text


def _render_html(context):
    environment = Environment(
        loader=FileSystemLoader(str(TEMPLATES)),
        autoescape=select_autoescape(["html", "j2"]),
        trim_blocks=True,
        lstrip_blocks=True,
    )
    return environment.get_template("supplier_compliance.html.j2").render(
        **context,
        generated_at=datetime.now().strftime("%d %B %Y"),
        font_css=_font_css(),
        number=_fmt_number,
        percent=_fmt_percent,
        fmt_date=_fmt_date,
    )


def render_pdf(context):
    page = _page()
    _local.renders += 1
    page.set_content(_render_html(context), wait_until="load")
    page.evaluate("document.fonts.ready.then(() => true)")
    header = (
        '<div style="width:100%;padding:0 10mm;margin-top:4mm;display:flex;'
        'justify-content:space-between;align-items:center">'
        f'<img src="{_data_uri(ASSETS / "logo_left.png", "image/png")}" style="height:19px;width:auto">'
        f'<img src="{_data_uri(ASSETS / "logo_right.png", "image/png")}" style="height:19px;width:auto"></div>'
    )
    footer = (
        '<div style="width:100%;padding:2mm 10mm 0;margin-bottom:3mm;display:flex;'
        'justify-content:space-between;font-family:Arial,sans-serif;font-size:7px;'
        'color:#6f7881;border-top:1px solid #d9d6cf">'
        f'<span>Generated: {datetime.now():%d %B %Y}</span>'
        '<span>Matalan Compliance Report &nbsp;·&nbsp; Page '
        '<span class="pageNumber"></span> of <span class="totalPages"></span></span></div>'
    )
    return page.pdf(
        prefer_css_page_size=True,
        print_background=True,
        display_header_footer=True,
        header_template=header,
        footer_template=footer,
    )
