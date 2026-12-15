"""Read and prepare Density-only supplier compliance report data."""

from collections import Counter, defaultdict
from datetime import date
import json

from .rules import classify_line, parse_datetime


DENSITY_HEADERS = [
    "SupplierCode", "Supplier", "Factory", "Origin Country", "Origin Port",
    "Planned Ship Date", "Due Date", "Supplier PO", "Child PO", "Line Code",
    "Carton Type", "Department", "Category", "Season", "Product Template",
    "Description", "Colour", "Size", "PO Qty", "Pieces Per Outer",
    "Outer Carton Type", "Pieces Per Outer (supplier confirmation)", "PO Pack Type",
    "Compliance Pack Type", "Outer Carton Length (mm)", "Outer Carton Width (mm)",
    "Outer Carton Height (mm)", "Outer Carton Gross Weight (kg)", "Outer Carton Price",
    "Outer Carton Currency", "Outer Carton Price inc VAT", "Packaging Supplier",
    "Workflow Status", "Packaging Confirmation Status",
    "Packaging Confirmation Supplier Submission Date Stamp",
    "Packaging Confirmation EV/Matalan Confirmation", "Event completed by",
    "Initial/Repeat", "Dialog", "Quarter", "Number of cartons", "CBM per Carton",
    "Total CBM",
]


def _next_month(month):
    return date(month.year + (month.month == 12), 1 if month.month == 12 else month.month + 1, 1)


def _shift_month(month, offset):
    index = month.year * 12 + month.month - 1 + offset
    return date(index // 12, index % 12 + 1, 1)


def month_from_value(value):
    if isinstance(value, date):
        return value.replace(day=1)
    return date.fromisoformat(f"{str(value)[:7]}-01")


def available_months(con):
    return [row[0] for row in con.execute(
        "SELECT DISTINCT substr(planned_ship_date, 1, 7) AS month FROM density "
        "WHERE planned_ship_date IS NOT NULL ORDER BY month DESC"
    )]


def suppliers_for_month(con, month):
    start = month_from_value(month)
    end = _next_month(start)
    return [row[0] for row in con.execute(
        "SELECT DISTINCT supplier COLLATE \"C\" AS supplier_name FROM density "
        "WHERE planned_ship_date >= %s "
        "AND planned_ship_date < %s AND supplier IS NOT NULL AND btrim(supplier) <> '' "
        "ORDER BY supplier_name",
        (str(start), str(end)),
    )]


def _read_rows(records):
    rows = []
    for record in records:
        payload = json.loads(record["payload"])
        rows.append({
            "source": {header: payload.get(header) for header in DENSITY_HEADERS},
            "source_file": record["source_file"],
            "imported_at": record["imported_at"],
        })
    return rows


def _number(value):
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _preferred(values, fallback="Not available"):
    counts = Counter(str(value).strip() for value in values if str(value or "").strip())
    return sorted(counts, key=lambda value: (-counts[value], value.casefold()))[0] if counts else fallback


def _rate(compliant, total):
    return round(compliant / total * 100, 1) if total else None


def _summarise_factory(name, items):
    total = len(items)
    compliant = sum(item["result"].compliant for item in items)
    cartons = sum(_number(item["source"].get("Number of cartons")) for item in items)
    standard = sum(
        _number(item["source"].get("Number of cartons")) for item in items
        if str(item["source"].get("Outer Carton Type") or "").strip().upper().startswith("S-")
    )
    statuses = Counter(str(item["source"].get("Packaging Confirmation Status") or "Pending").strip() for item in items)
    orders = {
        (str(item["source"].get("Supplier PO") or ""), str(item["source"].get("Child PO") or ""))
        for item in items
    }
    return {
        "factory": name,
        "origin_countries": ", ".join(sorted({
            str(item["source"].get("Origin Country") or "").strip()
            for item in items if str(item["source"].get("Origin Country") or "").strip()
        })) or "Not available",
        "orders": len(orders),
        "total_lines": total,
        "compliant_lines": compliant,
        "non_compliant_lines": total - compliant,
        "compliance_rate": _rate(compliant, total),
        "pending": statuses["Pending"],
        "awaiting": statuses["Awaiting Approval"],
        "approved": statuses["Approved"],
        "rejected": statuses["Rejected"],
        "escalated": statuses["Escalated"],
        "cartons": round(cartons),
        "standard_cartons": round(standard),
        "standard_carton_rate": _rate(standard, cartons),
    }


def build_context(rows, history_rows, month, supplier):
    month = month_from_value(month)
    prepared = []
    for item in rows:
        source = item["source"]
        prepared.append({**item, "result": classify_line(source)})

    total = len(prepared)
    compliant = sum(item["result"].compliant for item in prepared)
    factories = defaultdict(list)
    for item in prepared:
        factories[str(item["source"].get("Factory") or "Not available").strip()].append(item)
    factory_rows = [_summarise_factory(name, items) for name, items in factories.items()]
    factory_rows.sort(key=lambda item: item["factory"].casefold())

    status_counts = Counter(
        str(item["source"].get("Packaging Confirmation Status") or "Pending").strip()
        for item in prepared
    )
    reason_counts = Counter(item["result"].reason for item in prepared if not item["result"].compliant)
    cartons = sum(_number(item["source"].get("Number of cartons")) for item in prepared)
    standard = sum(
        _number(item["source"].get("Number of cartons")) for item in prepared
        if str(item["source"].get("Outer Carton Type") or "").strip().upper().startswith("S-")
    )

    history = defaultdict(lambda: [0, 0])
    for item in history_rows:
        source = item["source"]
        planned = parse_datetime(source.get("Planned Ship Date"))
        if planned is None:
            continue
        key = planned.strftime("%Y-%m")
        history[key][1] += 1
        history[key][0] += int(classify_line(source).compliant)
    history_rows_out = [{
        "month": key,
        "label": date.fromisoformat(f"{key}-01").strftime("%b %y"),
        "compliant": values[0],
        "total": values[1],
        "rate": _rate(values[0], values[1]) or 0,
    } for key, values in sorted(history.items())]

    source_files = sorted({item["source_file"] for item in prepared if item["source_file"]})
    imports = sorted({item["imported_at"] for item in prepared if item["imported_at"]})
    transactions = []
    for sequence, item in enumerate(prepared, 1):
        source, result = item["source"], item["result"]
        transactions.append({
            "sequence": sequence,
            "source": source,
            "compliance_status": result.status,
            "compliance_reason": result.reason,
        })

    return {
        "month": month,
        "month_key": month.strftime("%Y-%m"),
        "period_label": month.strftime("%B %Y"),
        "supplier": supplier,
        "origin_countries": ", ".join(sorted({
            str(item["source"].get("Origin Country") or "").strip()
            for item in prepared if str(item["source"].get("Origin Country") or "").strip()
        })) or "Not available",
        "total_lines": total,
        "compliant_lines": compliant,
        "non_compliant_lines": total - compliant,
        "compliance_rate": _rate(compliant, total),
        "factory_count": len(factory_rows),
        "factory_rows": factory_rows,
        "status_counts": dict(sorted(status_counts.items())),
        "reason_counts": dict(sorted(reason_counts.items())),
        "cartons": round(cartons),
        "standard_cartons": round(standard),
        "standard_carton_rate": _rate(standard, cartons),
        "history": history_rows_out,
        "transactions": transactions,
        "source_rows": [item["source"] for item in prepared],
        "source_files": source_files,
        "latest_import": imports[-1] if imports else None,
    }


def load_supplier_context(con, month, supplier):
    month = month_from_value(month)
    end = _next_month(month)
    records = con.execute(
        "SELECT payload, source_file, imported_at FROM density WHERE planned_ship_date >= %s "
        "AND planned_ship_date < %s AND supplier = %s ORDER BY planned_ship_date, id",
        (str(month), str(end), supplier),
    )
    rows = _read_rows(records)
    if not rows:
        raise ValueError(f"No Density rows found for {supplier} in {month:%B %Y}.")

    history_start = _shift_month(month, -11)
    history_records = con.execute(
        "SELECT payload, source_file, imported_at FROM density WHERE planned_ship_date >= %s "
        "AND planned_ship_date < %s AND supplier = %s ORDER BY planned_ship_date, id",
        (str(history_start), str(end), supplier),
    )
    return build_context(rows, _read_rows(history_records), month, supplier)
