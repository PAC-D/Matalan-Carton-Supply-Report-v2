"""Read-only TPS report data and shared calculations.

This module deliberately owns no Streamlit UI and performs no writes. PDF and
Excel renderers receive the same context so their values cannot drift apart.
"""

from collections import Counter, defaultdict
from datetime import date
import json
import re

import core


LEVEL_FIELDS = {
    "Supplier": ("_supplier", "Supplier"),
    "Factory": ("_factory", "Factory"),
}


def normalise_name(value):
    """Stable exact-ish match key; never performs fuzzy matching."""
    value = str(value or "").split("|", 1)[0]
    return re.sub(r"[^a-z0-9]+", "", value.casefold())


def display_name(value):
    return str(value or "").split("|", 1)[0].strip() or "Unassigned"


def _as_number(value):
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _density_rows(con, start, end, packaging_keys):
    wanted = set(packaging_keys or [])
    rows = []
    for record in con.execute(
        "SELECT id, payload, source_file, imported_at, supplier_key, supplier, factory, "
        "planned_ship_date, number_cartons, packaging_supplier "
        "FROM density WHERE planned_ship_date BETWEEN %s AND %s "
        "ORDER BY planned_ship_date, id",
        (str(start), str(end)),
    ):
        item = dict(record)
        if wanted and item["supplier_key"] not in wanted:
            continue
        payload = json.loads(item["payload"])
        payload.update({
            "Row ID": item["id"],
            "Source file": item["source_file"],
            "Imported": item["imported_at"],
        })
        rows.append({
            "_supplier": item["supplier"],
            "_factory": item["factory"],
            "_date": item["planned_ship_date"],
            "_quantity": _as_number(item["number_cartons"]),
            "_packaging_supplier": item["packaging_supplier"],
            "_packaging_key": item["supplier_key"],
            "_source_file": item["source_file"],
            "detail": payload,
        })
    return rows


def _tracker_rows(con, start, end, packaging_keys):
    wanted = set(packaging_keys or [])
    rows = []
    for carton_type, table in core.TABLES.items():
        for record in con.execute(
            f"SELECT * FROM {table} WHERE shipment_date BETWEEN %s AND %s ORDER BY shipment_date, id",
            (str(start), str(end)),
        ):
            item = dict(record)
            if wanted and item["supplier_key"] not in wanted:
                continue
            detail = {core.HEADERS[column]: item.get(column) for column in core.COLUMNS}
            detail.update({
                "Carton Type": carton_type,
                "Source file": item.get("source_file"),
                "Imported": item.get("imported_at"),
                "Row ID": item.get("id"),
            })
            rows.append({
                "_supplier": item.get("supplier_name"),
                "_factory": item.get("factory_name"),
                "_date": item.get("shipment_date"),
                "_quantity": _as_number(item.get("carton_qty")),
                "_packaging_supplier": item.get("packaging_supplier"),
                "_packaging_key": item.get("supplier_key"),
                "_source_file": item.get("source_file"),
                "detail": detail,
            })
    return rows


def load_dataset(con, start, end, packaging_keys=None):
    """All filtered source rows required by either report format."""
    return {
        "start": start,
        "end": end,
        "packaging_keys": tuple(sorted(packaging_keys or [])),
        "density": _density_rows(con, start, end, packaging_keys),
        "tracker": _tracker_rows(con, start, end, packaging_keys),
    }


def load_entity_catalog(con, start, end, packaging_keys=None):
    """Load only names needed by the report selectors, never full row payloads."""
    wanted = set(packaging_keys or [])
    density = []
    for record in con.execute(
        "SELECT supplier, factory, supplier_key FROM density "
        "WHERE planned_ship_date BETWEEN %s AND %s",
        (str(start), str(end)),
    ):
        item = dict(record)
        if wanted and item["supplier_key"] not in wanted:
            continue
        density.append({"_supplier": item["supplier"], "_factory": item["factory"]})

    tracker = []
    for table in core.TABLES.values():
        for record in con.execute(
            f"SELECT supplier_name, factory_name, supplier_key FROM {table} "
            "WHERE shipment_date BETWEEN %s AND %s",
            (str(start), str(end)),
        ):
            item = dict(record)
            if wanted and item["supplier_key"] not in wanted:
                continue
            tracker.append({
                "_supplier": item["supplier_name"],
                "_factory": item["factory_name"],
            })
    return {"density": density, "tracker": tracker}


def load_comparison_dataset(con, start, end, packaging_keys=None):
    """Load the small field set required for the on-page name comparison."""
    wanted = set(packaging_keys or [])
    density = []
    for record in con.execute(
        "SELECT supplier, factory, planned_ship_date, number_cartons, "
        "packaging_supplier, supplier_key FROM density "
        "WHERE planned_ship_date BETWEEN %s AND %s",
        (str(start), str(end)),
    ):
        item = dict(record)
        if wanted and item["supplier_key"] not in wanted:
            continue
        density.append({
            "_supplier": item["supplier"], "_factory": item["factory"],
            "_date": item["planned_ship_date"],
            "_quantity": _as_number(item["number_cartons"]),
            "_packaging_supplier": item["packaging_supplier"],
        })

    tracker = []
    for table in core.TABLES.values():
        for record in con.execute(
            f"SELECT supplier_name, factory_name, shipment_date, carton_qty, "
            f"packaging_supplier, supplier_key FROM {table} "
            "WHERE shipment_date BETWEEN %s AND %s",
            (str(start), str(end)),
        ):
            item = dict(record)
            if wanted and item["supplier_key"] not in wanted:
                continue
            tracker.append({
                "_supplier": item["supplier_name"], "_factory": item["factory_name"],
                "_date": item["shipment_date"],
                "_quantity": _as_number(item["carton_qty"]),
                "_packaging_supplier": item["packaging_supplier"],
            })
    return {"start": start, "end": end, "density": density, "tracker": tracker}


def _preferred_label(rows, field, key):
    labels = Counter(
        display_name(row.get(field)) for row in rows
        if normalise_name(row.get(field)) == key
    )
    return sorted(labels, key=lambda value: (-labels[value], value.casefold()))[0]


def entity_options(dataset, level):
    """Report subjects available in either source, with source-row counts."""
    field, _ = LEVEL_FIELDS[level]
    labels = defaultdict(Counter)
    density_counts = Counter()
    tracker_counts = Counter()
    for source, counts in ((dataset["density"], density_counts),
                           (dataset["tracker"], tracker_counts)):
        for row in source:
            value = row.get(field)
            key = normalise_name(value)
            if not key:
                continue
            counts[key] += 1
            labels[key][display_name(value)] += 1
    names = {
        key: sorted(values, key=lambda value: (-values[value], value.casefold()))[0]
        for key, values in labels.items()
    }
    return [{
        "key": key,
        "name": names[key],
        "density_rows": density_counts[key],
        "tracker_rows": tracker_counts[key],
    } for key in sorted(names, key=lambda key: names[key].casefold())]


def _month_key(value):
    return str(value or "")[:7]


def _months(start, end):
    year, month = start.year, start.month
    out = []
    while (year, month) <= (end.year, end.month):
        out.append(f"{year:04d}-{month:02d}")
        month += 1
        if month == 13:
            year, month = year + 1, 1
    return out


def _status(order, actual, has_order, has_actual):
    if not has_order:
        return "No allocation"
    if not has_actual:
        return "No collection"
    return "Over allocation" if actual > order else "Within allocation"


def _metric_row(name, density_rows, tracker_rows, months):
    order = sum(row["_quantity"] for row in density_rows)
    actual = sum(row["_quantity"] for row in tracker_rows)
    variance = actual - order
    return {
        "Name": name,
        "Total order": round(order),
        "Actual collected": round(actual),
        "Average monthly need": round(order / max(len(months), 1)),
        "Remaining": round(max(order - actual, 0)),
        "Over collected": round(max(actual - order, 0)),
        "Variance": round(variance),
        "Collection rate": round(actual / order * 100, 1) if order else None,
        "Status": _status(order, actual, bool(density_rows), bool(tracker_rows)),
        "Density rows": len(density_rows),
        "Tracker rows": len(tracker_rows),
    }


def _group_rows(density, tracker, field, months):
    all_rows = density + tracker
    keys = {normalise_name(row.get(field)) for row in all_rows if normalise_name(row.get(field))}
    output = []
    for key in keys:
        d_rows = [row for row in density if normalise_name(row.get(field)) == key]
        t_rows = [row for row in tracker if normalise_name(row.get(field)) == key]
        output.append(_metric_row(_preferred_label(all_rows, field, key), d_rows, t_rows, months))
    return sorted(output, key=lambda row: row["Name"].casefold())


def comparison_rows(dataset, level):
    """TPS order versus Tracker collection grouped by normalized subject name."""
    field, _ = LEVEL_FIELDS[level]
    return _group_rows(
        dataset["density"], dataset["tracker"], field,
        _months(dataset["start"], dataset["end"]),
    )


def _monthly_rows(density, tracker, months):
    output = []
    for month in months:
        d_rows = [row for row in density if _month_key(row["_date"]) == month]
        t_rows = [row for row in tracker if _month_key(row["_date"]) == month]
        row = _metric_row(month, d_rows, t_rows, [month])
        row["Month"] = month
        output.append(row)
    return output


def _unmatched_rows(density, tracker):
    output = []
    for level, field in (("Supplier", "_supplier"), ("Factory", "_factory"),
                         ("Packaging supplier", "_packaging_supplier")):
        d_keys = {normalise_name(row.get(field)) for row in density if normalise_name(row.get(field))}
        t_keys = {normalise_name(row.get(field)) for row in tracker if normalise_name(row.get(field))}
        for key in sorted(d_keys ^ t_keys):
            source = density if key in d_keys else tracker
            rows = [row for row in source if normalise_name(row.get(field)) == key]
            output.append({
                "Level": level,
                "Name": _preferred_label(source, field, key),
                "Found in": "TPS / Density only" if key in d_keys else "Tracker only",
                "Cartons": round(sum(row["_quantity"] for row in rows)),
                "Normalized match key": key,
                "Source files": ", ".join(sorted({str(row["_source_file"]) for row in rows if row["_source_file"]})),
            })
    return output


def _period_label(start, end):
    if start.year == end.year and start.month == end.month:
        return start.strftime("%B %Y")
    return f"{start:%d %b %Y} – {end:%d %b %Y}"


def _origin_countries(density):
    values = sorted({
        str(row["detail"].get("Origin Country") or "").strip()
        for row in density if str(row["detail"].get("Origin Country") or "").strip()
    })
    return ", ".join(values) or "Not available"


def build_report_context(dataset, level, entity_key):
    """One supplier- or factory-wise report context."""
    field, label = LEVEL_FIELDS[level]
    options = {item["key"]: item for item in entity_options(dataset, level)}
    if entity_key not in options:
        raise ValueError(f"Unknown {level.lower()} report subject: {entity_key}")
    density = [row for row in dataset["density"] if normalise_name(row.get(field)) == entity_key]
    tracker = [row for row in dataset["tracker"] if normalise_name(row.get(field)) == entity_key]
    months = _months(dataset["start"], dataset["end"])
    subject = _metric_row(options[entity_key]["name"], density, tracker, months)
    supplier_rows = _group_rows(density, tracker, "_supplier", months)
    factory_rows = _group_rows(density, tracker, "_factory", months)
    packaging_rows = _group_rows(density, tracker, "_packaging_supplier", months)
    monthly_rows = _monthly_rows(density, tracker, months)
    unmatched = _unmatched_rows(density, tracker)
    source_files = sorted({
        str(row["_source_file"]) for row in density + tracker if row["_source_file"]
    })
    return {
        "report_level": level,
        "report_level_lower": level.lower(),
        "entity_label": label,
        "entity_name": options[entity_key]["name"],
        "entity_key": entity_key,
        "associated_label": "Factories" if level == "Supplier" else "Suppliers",
        "associated_rows": factory_rows if level == "Supplier" else supplier_rows,
        "start": dataset["start"],
        "end": dataset["end"],
        "period_label": _period_label(dataset["start"], dataset["end"]),
        "months": months,
        "subject": subject,
        "origin_countries": _origin_countries(density),
        "supplier_rows": supplier_rows,
        "factory_rows": factory_rows,
        "packaging_rows": packaging_rows,
        "monthly_rows": monthly_rows,
        "unmatched_rows": unmatched,
        "density_detail": [row["detail"] for row in density],
        "tracker_detail": [row["detail"] for row in tracker],
        "source_files": source_files,
        "factory_count": len(factory_rows),
        "supplier_count": len(supplier_rows),
        "packaging_supplier_count": len(packaging_rows),
    }
