"""Standalone HTML/CSS to mixed-orientation PDF renderer."""

import base64
from datetime import date, datetime
import html
from pathlib import Path
import threading

from jinja2 import Environment, FileSystemLoader, Undefined, select_autoescape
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
    return "".join((
        "@font-face{font-family:'Manrope';src:url('",
        _data_uri(FONTS / "Manrope-Variable.ttf", "font/ttf"),
        "') format('truetype');font-weight:200 800;font-style:normal;font-display:block}",
        "@font-face{font-family:'DM Sans';src:url('",
        _data_uri(FONTS / "DMSans-Variable.ttf", "font/ttf"),
        "') format('truetype');font-weight:100 900;font-style:normal;font-display:block}",
    ))


def _page():
    if getattr(_local, "renders", 0) >= RECYCLE_AFTER:
        close_browser()
    if getattr(_local, "page", None) is None:
        _local.renders = 0
        _local.playwright = sync_playwright().start()
        try:
            _local.browser = _local.playwright.chromium.launch(headless=True)
        except PlaywrightError as original:
            # Windows workstations already run this app in Chrome; use that
            # installation when the optional bundled Playwright browser has not
            # been installed. Deployment installs bundled Chromium explicitly.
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


def _fmt_date(value):
    if not value:
        return "—"
    if isinstance(value, (datetime, date)):
        return value.strftime("%d %b %Y")
    text = str(value).strip()
    for pattern in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text[:19], pattern).strftime("%d %b %Y")
        except ValueError:
            pass
    return text


def _number(value, decimals=0):
    if isinstance(value, Undefined) or value in (None, ""):
        return "—"
    try:
        return f"{float(value):,.{decimals}f}"
    except (TypeError, ValueError):
        return str(value)


def _status_class(value):
    return {
        "Within allocation": "ok",
        "Over allocation": "bad",
        "No allocation": "warn",
        "No collection": "muted",
    }.get(value, "muted")


def _chart_svg(labels, series, colours, height=155):
    """Inline grouped-bar SVG: deterministic and network-free."""
    width, left, right, top, bottom = 720, 44, 12, 18, 30
    plot_w, plot_h = width - left - right, height - top - bottom
    values = [float(value or 0) for _, points in series for value in points]
    maximum = max(values or [1]) or 1
    group_w = plot_w / max(len(labels), 1)
    bar_w = min(18, group_w / max(len(series) + 1, 2))
    elements = [
        f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="Monthly comparison chart">',
        f'<line x1="{left}" y1="{top + plot_h}" x2="{width-right}" y2="{top + plot_h}" stroke="#d9d6cf"/>',
    ]
    for index, label in enumerate(labels):
        center = left + group_w * (index + 0.5)
        for series_index, (_, points) in enumerate(series):
            value = float(points[index] or 0)
            bar_h = value / maximum * (plot_h - 10)
            x = center + (series_index - (len(series) - 1) / 2) * (bar_w + 3) - bar_w / 2
            y = top + plot_h - bar_h
            elements.append(
                f'<rect x="{x:.1f}" y="{y:.1f}" width="{bar_w:.1f}" height="{bar_h:.1f}" fill="{colours[series_index]}"/>'
            )
        short = html.escape(label.replace("20", "’", 1) if len(label) == 7 else label)
        elements.append(f'<text x="{center:.1f}" y="{height-10}" text-anchor="middle">{short}</text>')
    legend_x = left
    for index, (name, _) in enumerate(series):
        elements.append(f'<rect x="{legend_x}" y="2" width="8" height="8" fill="{colours[index]}"/>')
        elements.append(f'<text x="{legend_x+12}" y="9" text-anchor="start">{html.escape(name)}</text>')
        legend_x += 112
    elements.append("</svg>")
    return Markup("".join(elements))


def _rate_svg(monthly):
    width, height, left, right, top, bottom = 360, 155, 34, 12, 18, 28
    rates = [row["Collection rate"] for row in monthly]
    points = []
    for index, rate in enumerate(rates):
        x = left + (width - left - right) * index / max(len(rates) - 1, 1)
        y = top + (height - top - bottom) * (1 - min(max(float(rate or 0), 0), 150) / 150)
        points.append((x, y, rate))
    elements = [f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="Monthly collection rate">']
    for value in (0, 50, 100, 150):
        y = top + (height - top - bottom) * (1 - value / 150)
        elements.append(f'<line x1="{left}" y1="{y:.1f}" x2="{width-right}" y2="{y:.1f}" stroke="#e7e3db"/>')
        elements.append(f'<text x="{left-5}" y="{y+3:.1f}" text-anchor="end">{value}%</text>')
    if points:
        elements.append('<polyline fill="none" stroke="#bd1235" stroke-width="2.4" points="' +
                        " ".join(f"{x:.1f},{y:.1f}" for x, y, _ in points) + '"/>')
        for x, y, rate in points:
            elements.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3" fill="#0a203b"/>')
    elements.append("</svg>")
    return Markup("".join(elements))


def _distribution_svg(rows):
    width, height, label_w = 360, 155, 128
    values = [row["Actual collected"] or row["Total order"] for row in rows[:5]]
    maximum = max(values or [1]) or 1
    elements = [f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="Packaging supplier distribution">']
    for index, row in enumerate(rows[:5]):
        y = 12 + index * 27
        value = row["Actual collected"] or row["Total order"]
        bar_w = (width - label_w - 45) * value / maximum
        name = html.escape(row["Name"][:22] + ("…" if len(row["Name"]) > 22 else ""))
        elements.append(f'<text x="0" y="{y+9}" text-anchor="start">{name}</text>')
        elements.append(f'<rect x="{label_w}" y="{y}" width="{bar_w:.1f}" height="12" fill="#0a203b"/>')
        elements.append(f'<text x="{label_w+bar_w+5:.1f}" y="{y+9}" text-anchor="start">{value:,.0f}</text>')
    elements.append("</svg>")
    return Markup("".join(elements))


def _pdf_context(context):
    output = dict(context)
    monthly = context["monthly_rows"]
    output.update({
        "generated_at": datetime.now().strftime("%d %B %Y"),
        "fmt_date": _fmt_date,
        "number": _number,
        "status_class": _status_class,
        "monthly_chart": _chart_svg(
            [row["Month"] for row in monthly],
            [("Total order", [row["Total order"] for row in monthly]),
             ("Actual", [row["Actual collected"] for row in monthly])],
            ["#bd1235", "#0a203b"],
        ),
        "rate_chart": _rate_svg(monthly),
        "distribution_chart": _distribution_svg(context["packaging_rows"]),
        "font_css": Markup(_font_css()),
        "pacd_logo": _data_uri(ASSETS / "logo_left.png", "image/png"),
        "matalan_logo": _data_uri(ASSETS / "logo_right.png", "image/png"),
    })
    return output


def _render_html(context):
    environment = Environment(
        loader=FileSystemLoader(str(TEMPLATES)),
        autoescape=select_autoescape(["html", "j2"]),
        trim_blocks=True,
        lstrip_blocks=True,
    )
    return environment.get_template("detailed_report.html.j2").render(**_pdf_context(context))


def render_pdf(context):
    """Return the complete mixed-orientation supplier/factory report as bytes."""
    page = _page()
    _local.renders += 1
    report_html = _render_html(context)
    page.set_content(report_html, wait_until="load")
    page.evaluate("document.fonts.ready.then(() => true)")
    header = (
        '<div style="width:100%;padding:0 10mm;margin-top:4mm;display:flex;justify-content:space-between;align-items:center">'
        f'<img src="{_data_uri(ASSETS / "logo_left.png", "image/png")}" style="height:19px;width:auto">'
        f'<img src="{_data_uri(ASSETS / "logo_right.png", "image/png")}" style="height:19px;width:auto"></div>'
    )
    footer = (
        '<div style="width:100%;padding:0 10mm;margin-bottom:3mm;display:flex;justify-content:space-between;'
        'font-family:Arial,sans-serif;font-size:7px;color:#6f7881;border-top:1px solid #d9d6cf;padding-top:2mm">'
        f'<span>Generated: {datetime.now():%d %B %Y}</span>'
        '<span>Matalan Carton Supply Report &nbsp;·&nbsp; Page <span class="pageNumber"></span> of '
        '<span class="totalPages"></span></span></div>'
    )
    return page.pdf(
        prefer_css_page_size=True,
        print_background=True,
        display_header_footer=True,
        header_template=header,
        footer_template=footer,
    )
