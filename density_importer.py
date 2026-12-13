"""Disk-backed, bounded-memory Density import jobs and duplicate review."""

from __future__ import annotations

import codecs
import csv
import hashlib
import json
import math
import os
import shutil
import time
import zipfile
from datetime import date, datetime
from pathlib import Path

import openpyxl

import core


BATCH_SIZE = int(os.environ.get("DENSITY_IMPORT_BATCH_SIZE", "2000"))
MAX_UPLOAD_BYTES = int(os.environ.get("DENSITY_MAX_UPLOAD_MB", "250")) * 1024 * 1024
MAX_ROWS = int(os.environ.get("DENSITY_MAX_ROWS", "1000000"))
MAX_COLUMNS = int(os.environ.get("DENSITY_MAX_COLUMNS", "250"))
MAX_FIELD_CHARS = int(os.environ.get("DENSITY_MAX_FIELD_CHARS", "100000"))
MAX_PAYLOAD_CHARS = int(os.environ.get("DENSITY_MAX_PAYLOAD_CHARS", "1000000"))
MIN_FREE_BYTES = int(os.environ.get("DENSITY_MIN_FREE_MB", "512")) * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = int(
    os.environ.get("DENSITY_MAX_UNCOMPRESSED_MB", "1500")
) * 1024 * 1024

STAGE_COLUMNS = [
    "job_id", "source_row_number", "original_row_key", "row_key",
    *core.DENSITY_FIELDS, "supplier_key", "original_payload", "payload",
    "duplicate_kind", "decision",
]


def staging_dir() -> Path:
    configured = os.environ.get("DENSITY_STAGING_DIR")
    path = Path(configured) if configured else Path(__file__).parent / ".local" / "density-imports"
    path.mkdir(parents=True, exist_ok=True)
    return path.resolve()


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _safe_error(exc: Exception) -> str:
    text = " ".join(str(exc).split())
    return text[:2000] or exc.__class__.__name__


def queue_upload(con, upload) -> int:
    """Spool one Streamlit upload in chunks and create a durable validation job."""
    name = Path(str(upload.name)).name
    suffix = Path(name).suffix.casefold()
    if suffix not in {".csv", ".xlsx", ".xlsm"}:
        raise core.ImportFileError("Density files must be CSV, XLSX or XLSM.")

    stage_root = staging_dir()
    if shutil.disk_usage(stage_root).free < MAX_UPLOAD_BYTES + MIN_FREE_BYTES:
        raise core.ImportFileError("The Density staging disk does not have enough free space.")
    digest = hashlib.sha256()
    size = 0
    temporary = stage_root / f"upload-{os.getpid()}-{time.time_ns()}.part"
    job_id = None
    try:
        upload.seek(0)
        with temporary.open("xb") as target:
            while chunk := upload.read(1024 * 1024):
                size += len(chunk)
                if size > MAX_UPLOAD_BYTES:
                    raise core.ImportFileError(
                        f"Density file exceeds the configured {MAX_UPLOAD_BYTES // 1024 // 1024} MB limit."
                    )
                digest.update(chunk)
                target.write(chunk)
        if not size:
            raise core.ImportFileError("The Density file is empty.")
        with temporary.open("rb") as source:
            signature = source.read(4)
        if suffix in {".xlsx", ".xlsm"} and signature[:2] != b"PK":
            raise core.ImportFileError("The Density workbook is not a valid XLSX/XLSM file.")
        if suffix == ".csv" and signature[:2] == b"PK":
            raise core.ImportFileError("The selected CSV is an Excel workbook; use its correct extension.")

        now = _now()
        with con.transaction():
            job_id = con.execute(
                "INSERT INTO density_import_jobs "
                "(source_file, staged_path, file_sha256, byte_size, state, created_at, updated_at) "
                "VALUES (%s, %s, %s, %s, 'queued', %s, %s) RETURNING id",
                (name, str(temporary), digest.hexdigest(), size, now, now),
            ).fetchone()[0]
        final = stage_root / f"density-{job_id}{suffix}"
        temporary.replace(final)
        con.execute(
            "UPDATE density_import_jobs SET staged_path = %s, updated_at = %s WHERE id = %s",
            (str(final), _now(), job_id),
        )
        return int(job_id)
    except Exception:
        temporary.unlink(missing_ok=True)
        if job_id is not None:
            con.execute("DELETE FROM density_import_jobs WHERE id = %s", (job_id,))
        raise


def _csv_encoding(path: Path) -> str:
    decoder = codecs.getincrementaldecoder("utf-8-sig")()
    try:
        with path.open("rb") as source:
            while chunk := source.read(1024 * 1024):
                decoder.decode(chunk)
            decoder.decode(b"", final=True)
        return "utf-8-sig"
    except UnicodeDecodeError:
        return "cp1252"


def _check_workbook_archive(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as archive:
            infos = archive.infolist()
            if len(infos) > 10000:
                raise core.ImportFileError("The Density workbook contains too many archive entries.")
            total = 0
            compressed = 0
            for info in infos:
                total += info.file_size
                compressed += info.compress_size
                parts = Path(info.filename).parts
                if info.filename.startswith(("/", "\\")) or ".." in parts:
                    raise core.ImportFileError("The Density workbook contains an unsafe archive path.")
                if info.flag_bits & 0x1:
                    raise core.ImportFileError("Encrypted Density workbooks are not supported.")
                if total > MAX_UNCOMPRESSED_BYTES:
                    raise core.ImportFileError(
                        "The expanded Density workbook exceeds the configured safety limit."
                    )
            if total > 100 * 1024 * 1024 and total > max(compressed, 1) * 200:
                raise core.ImportFileError("The Density workbook compression ratio is unsafe.")
    except (zipfile.BadZipFile, OSError) as exc:
        raise core.ImportFileError(f"Can't open the Density workbook: {exc}") from exc


def _source_rows(path: Path):
    """Yield (headers, row iterator, close callback) without loading the file."""
    if path.suffix.casefold() in {".xlsx", ".xlsm"}:
        _check_workbook_archive(path)
        try:
            workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheet = workbook.worksheets[0]
            values = sheet.iter_rows(values_only=True)
            first = next(values)
        except StopIteration:
            workbook.close()
            raise core.ImportFileError("The Density workbook is empty.") from None
        except Exception as exc:
            raise core.ImportFileError(f"Can't open the Density workbook: {exc}") from exc
        headers = [str(value or "").strip() for value in first]

        def rows():
            for values_row in values:
                yield dict(zip(headers, values_row))

        return headers, rows(), workbook.close

    handle = path.open("r", encoding=_csv_encoding(path), newline="")
    reader = csv.DictReader(handle)
    if not reader.fieldnames:
        handle.close()
        raise core.ImportFileError("The Density CSV is empty.")
    headers = [str(value or "").strip() for value in reader.fieldnames]
    return headers, iter(reader), handle.close


def _json_value(value):
    if isinstance(value, (date, datetime)):
        return core._shown(value)
    return core._clean(value)


def _normalise_source(source: dict, row_number: int) -> dict:
    if not any(core._clean(value) is not None for value in source.values()):
        return {}
    row = {}
    for column, header in core.DENSITY_FIELDS.items():
        value = core._clean(source.get(header))
        if column in {"planned_ship_date", "due_date"}:
            value = core._density_date(value, header, row_number)
        elif column in core.DENSITY_NUMERIC and value is not None:
            try:
                value = float(value)
            except (TypeError, ValueError):
                raise core.ImportFileError(
                    f"Density row {row_number}: '{header}' must be a number."
                ) from None
        elif value is not None:
            if isinstance(value, float) and value.is_integer():
                value = int(value)
            value = str(value).strip()
            if len(value) > MAX_FIELD_CHARS:
                raise core.ImportFileError(
                    f"Density row {row_number}: '{header}' exceeds the field-size limit."
                )
        row[column] = value
    identity = [row[column] for column in core.DENSITY_KEY_FIELDS]
    if any(value is None for value in identity):
        raise core.ImportFileError(
            f"Density row {row_number}: SupplierCode, Supplier PO, Child PO and Line Code are required."
        )
    row_key = hashlib.sha256(
        json.dumps(identity, separators=(",", ":"), default=str).encode()
    ).hexdigest()
    payload = json.dumps(
        {header: _json_value(value) for header, value in source.items()},
        ensure_ascii=False,
        default=str,
    )
    if len(payload) > MAX_PAYLOAD_CHARS:
        raise core.ImportFileError(
            f"Density row {row_number}: the complete source row exceeds the payload-size limit."
        )
    row.update({
        "row_key": row_key,
        "supplier_key": core.supplier_key(row["packaging_supplier"]),
        "payload": payload,
    })
    return row


def _insert_batch(con, job_id: int, batch: list[tuple]) -> None:
    placeholders = ", ".join(["%s"] * len(STAGE_COLUMNS))
    con.cursor().executemany(
        f"INSERT INTO density_import_stage ({', '.join(STAGE_COLUMNS)}) VALUES ({placeholders})",
        batch,
    )
    con.execute(
        "UPDATE density_import_jobs SET processed_rows = processed_rows + %s, "
        "heartbeat_at = %s, updated_at = %s WHERE id = %s",
        (len(batch), _now(), _now(), job_id),
    )


def _classify(con, job_id: int) -> dict:
    with con.transaction():
        con.execute(
            "WITH grouped AS ("
            " SELECT row_key, COUNT(*) AS copies, COUNT(DISTINCT payload) AS versions"
            " FROM density_import_stage WHERE job_id = %s GROUP BY row_key"
            ") UPDATE density_import_stage s SET "
            " duplicate_kind = CASE WHEN g.copies = 1 THEN NULL "
            "   WHEN g.versions = 1 THEN 'exact' ELSE 'conflicting' END,"
            " decision = CASE WHEN g.copies = 1 THEN COALESCE(s.decision, 'keep') "
            "   ELSE s.decision END "
            "FROM grouped g WHERE s.job_id = %s AND s.row_key = g.row_key",
            (job_id, job_id),
        )
        counts = con.execute(
            "SELECT COUNT(*), COUNT(DISTINCT row_key), "
            "COUNT(*) FILTER (WHERE duplicate_kind = 'exact'), "
            "COUNT(*) FILTER (WHERE duplicate_kind = 'conflicting'), "
            "COUNT(*) FILTER (WHERE decision = 'exclude') "
            "FROM density_import_stage WHERE job_id = %s",
            (job_id,),
        ).fetchone()
        con.execute(
            "UPDATE density_import_jobs SET source_rows = %s, unique_rows = %s, "
            "exact_duplicate_rows = %s, conflicting_duplicate_rows = %s, "
            "excluded_rows = %s, updated_at = %s WHERE id = %s",
            (*[int(value or 0) for value in counts], _now(), job_id),
        )
    return {
        "source_rows": int(counts[0] or 0),
        "unique_rows": int(counts[1] or 0),
        "exact_duplicate_rows": int(counts[2] or 0),
        "conflicting_duplicate_rows": int(counts[3] or 0),
        "excluded_rows": int(counts[4] or 0),
    }


def validate_job(con, job_id: int) -> None:
    job = get_job(con, job_id)
    if not job or job["state"] != "validating":
        return
    path = Path(job["staged_path"])
    close = lambda: None
    try:
        con.execute("DELETE FROM density_import_stage WHERE job_id = %s", (job_id,))
        headers, rows, close = _source_rows(path)
        if len(headers) > MAX_COLUMNS:
            raise core.ImportFileError("The Density file contains too many columns.")
        missing = sorted(core.DENSITY_REQUIRED - set(headers))
        if missing:
            raise core.ImportFileError("Density columns not found: " + ", ".join(missing) + ".")
        batch = []
        accepted = 0
        for row_number, source in enumerate(rows, 2):
            if row_number - 1 > MAX_ROWS:
                raise core.ImportFileError(
                    f"The Density file exceeds the configured {MAX_ROWS:,}-row limit."
                )
            parsed = _normalise_source(source, row_number)
            if not parsed:
                continue
            accepted += 1
            batch.append(tuple([
                job_id, row_number, parsed["row_key"], parsed["row_key"],
                *[parsed[column] for column in core.DENSITY_FIELDS],
                parsed["supplier_key"], parsed["payload"], parsed["payload"], None, None,
            ]))
            if len(batch) >= BATCH_SIZE:
                _insert_batch(con, job_id, batch)
                batch.clear()
        if batch:
            _insert_batch(con, job_id, batch)
        if not accepted:
            raise core.ImportFileError("The Density report has no data rows.")
        _classify(con, job_id)
        con.execute(
            "UPDATE density_import_jobs SET state = 'ready', processed_rows = %s, "
            "heartbeat_at = %s, updated_at = %s, error = NULL WHERE id = %s",
            (accepted, _now(), _now(), job_id),
        )
    except Exception as exc:
        con.execute("DELETE FROM density_import_stage WHERE job_id = %s", (job_id,))
        con.execute(
            "UPDATE density_import_jobs SET state = 'failed', error = %s, "
            "heartbeat_at = %s, updated_at = %s WHERE id = %s",
            (_safe_error(exc), _now(), _now(), job_id),
        )
    finally:
        close()


def get_job(con, job_id: int):
    return con.execute("SELECT * FROM density_import_jobs WHERE id = %s", (int(job_id),)).fetchone()


def list_jobs(con, limit: int = 20):
    return list(con.execute(
        "SELECT * FROM density_import_jobs ORDER BY id DESC LIMIT %s", (int(limit),)
    ))


def duplicate_groups(con, job_id: int, limit: int = 100, offset: int = 0):
    return list(con.execute(
        "SELECT row_key, MIN(source_row_number) AS first_row, COUNT(*) AS occurrences, "
        "MIN(supplier_code) AS supplier_code, MIN(supplier_po) AS supplier_po, "
        "MIN(child_po) AS child_po, MIN(line_code) AS line_code, "
        "MAX(duplicate_kind) AS duplicate_kind, "
        "COUNT(*) FILTER (WHERE decision IS NULL) AS undecided, "
        "COUNT(*) FILTER (WHERE decision = 'keep') AS kept "
        "FROM density_import_stage WHERE job_id = %s AND duplicate_kind IS NOT NULL "
        "GROUP BY row_key ORDER BY first_row LIMIT %s OFFSET %s",
        (int(job_id), int(limit), int(offset)),
    ))


def duplicate_group_count(con, job_id: int) -> int:
    return int(con.execute(
        "SELECT COUNT(DISTINCT row_key) FROM density_import_stage "
        "WHERE job_id = %s AND duplicate_kind IS NOT NULL", (int(job_id),)
    ).fetchone()[0])


def duplicate_rows(con, job_id: int, row_key: str):
    columns = ["id", "source_row_number", "decision", "duplicate_kind", *core.DENSITY_FIELDS]
    return list(con.execute(
        f"SELECT {', '.join(columns)} FROM density_import_stage "
        "WHERE job_id = %s AND row_key = %s ORDER BY source_row_number, id",
        (int(job_id), row_key),
    ))


def _normalise_edit(values: dict, row_number: int) -> dict:
    source = {
        header: values.get(column)
        for column, header in core.DENSITY_FIELDS.items()
    }
    return _normalise_source(source, row_number)


def save_duplicate_rows(con, job_id: int, edited_rows: list[dict]) -> None:
    with con.transaction():
        state = con.execute(
            "SELECT state FROM density_import_jobs WHERE id = %s FOR UPDATE", (int(job_id),)
        ).fetchone()
        if not state or state["state"] != "ready":
            raise core.ImportFileError("This Density job is no longer open for duplicate editing.")
        for values in edited_rows:
            stage_id = int(values["id"])
            current = con.execute(
                "SELECT source_row_number, payload FROM density_import_stage "
                "WHERE id = %s AND job_id = %s FOR UPDATE",
                (stage_id, int(job_id)),
            ).fetchone()
            if not current:
                raise core.ImportFileError("The selected duplicate row no longer exists.")
            decision = values.get("decision") or None
            if decision not in {"keep", "exclude"}:
                raise core.ImportFileError("Choose Keep or Exclude for every duplicate row.")
            parsed = _normalise_edit(values, int(current["source_row_number"]))
            payload = json.loads(current["payload"])
            for column, header in core.DENSITY_FIELDS.items():
                payload[header] = parsed[column]
            parsed["payload"] = json.dumps(payload, ensure_ascii=False, default=str)
            assignments = ["row_key = %s"] + [f"{column} = %s" for column in core.DENSITY_FIELDS]
            assignments += ["supplier_key = %s", "payload = %s", "decision = %s"]
            params = [parsed["row_key"], *[parsed[column] for column in core.DENSITY_FIELDS],
                      parsed["supplier_key"], parsed["payload"], decision, stage_id, int(job_id)]
            con.execute(
                f"UPDATE density_import_stage SET {', '.join(assignments)} "
                "WHERE id = %s AND job_id = %s",
                params,
            )
    _classify(con, int(job_id))


def review_status(con, job_id: int) -> dict:
    undecided = int(con.execute(
        "SELECT COUNT(*) FROM density_import_stage WHERE job_id = %s "
        "AND duplicate_kind IS NOT NULL AND decision IS NULL", (int(job_id),)
    ).fetchone()[0])
    multiple = int(con.execute(
        "SELECT COUNT(*) FROM (SELECT row_key FROM density_import_stage "
        "WHERE job_id = %s AND decision = 'keep' GROUP BY row_key HAVING COUNT(*) > 1) q",
        (int(job_id),),
    ).fetchone()[0])
    selected = int(con.execute(
        "SELECT COUNT(*) FROM density_import_stage WHERE job_id = %s AND decision = 'keep'",
        (int(job_id),),
    ).fetchone()[0])
    return {"undecided": undecided, "multiple_kept": multiple, "selected": selected,
            "ready": undecided == 0 and multiple == 0 and selected > 0}


def preview(con, job_id: int) -> dict:
    row = con.execute(
        "SELECT COUNT(*), "
        "COALESCE(SUM(number_cartons) FILTER (WHERE lower(workflow_status) = 'approved'), 0), "
        "COALESCE(SUM(number_cartons) FILTER (WHERE lower(workflow_status) <> 'approved' "
        " OR workflow_status IS NULL), 0), COUNT(DISTINCT supplier_key) "
        "FROM density_import_stage WHERE job_id = %s AND decision = 'keep'",
        (int(job_id),),
    ).fetchone()
    return {"Rows to import": int(row[0]), "Approved cartons": round(float(row[1])),
            "Not approved cartons": round(float(row[2])), "Suppliers": int(row[3])}


def request_merge(con, job_id: int) -> None:
    status = review_status(con, job_id)
    if not status["ready"]:
        raise core.ImportFileError("Finish duplicate review before updating Density data.")
    changed = con.execute(
        "UPDATE density_import_jobs SET state = 'merge_queued', updated_at = %s "
        "WHERE id = %s AND state = 'ready' RETURNING id", (_now(), int(job_id))
    ).fetchone()
    if not changed:
        raise core.ImportFileError("This Density job is no longer ready to update.")


def merge_job(con, job_id: int) -> None:
    job = get_job(con, job_id)
    if not job or job["state"] != "merging":
        return
    path = Path(job["staged_path"])
    try:
        status = review_status(con, job_id)
        if not status["ready"]:
            raise core.ImportFileError("Duplicate review is incomplete.")
        columns = list(core.DENSITY_FIELDS) + ["supplier_key", "payload", "source_file", "imported_at"]
        selected = status["selected"]
        now = _now()
        with con.transaction():
            con.execute("SELECT pg_advisory_xact_lock(hashtext('matalan-density-import-merge'))")
            existing = int(con.execute(
                "SELECT COUNT(*) FROM density_import_stage s JOIN density d ON d.row_key = s.row_key "
                "WHERE s.job_id = %s AND s.decision = 'keep'", (job_id,)
            ).fetchone()[0])
            import_id = con.execute(
                "INSERT INTO density_imports "
                "(source_file, imported_at, row_count, inserted_count, updated_count) "
                "VALUES (%s, %s, %s, %s, %s) RETURNING id",
                (job["source_file"], now, selected, selected - existing, existing),
            ).fetchone()[0]
            con.execute(
                "INSERT INTO density_history (import_id, row_key, payload) "
                "SELECT %s, original_row_key, original_payload FROM density_import_stage "
                "WHERE job_id = %s ORDER BY source_row_number, id", (import_id, job_id)
            )
            select_columns = [*core.DENSITY_FIELDS, "supplier_key", "payload"]
            con.execute(
                "INSERT INTO density (row_key, " + ", ".join(columns) + ") "
                "SELECT row_key, " + ", ".join(select_columns) + ", %s, %s "
                "FROM density_import_stage WHERE job_id = %s AND decision = 'keep' "
                "ON CONFLICT (row_key) DO UPDATE SET " +
                ", ".join(f"{column} = EXCLUDED.{column}" for column in columns),
                (job["source_file"], now, job_id),
            )
            core._bump_revision(con)
            con.execute(
                "UPDATE density_import_jobs SET state = 'completed', import_id = %s, "
                "inserted_count = %s, updated_count = %s, excluded_rows = "
                "(SELECT COUNT(*) FROM density_import_stage WHERE job_id = %s AND decision = 'exclude'), "
                "heartbeat_at = %s, updated_at = %s, error = NULL WHERE id = %s",
                (import_id, selected - existing, existing, job_id, now, now, job_id),
            )
    except Exception as exc:
        con.execute(
            "UPDATE density_import_jobs SET state = 'failed', error = %s, "
            "heartbeat_at = %s, updated_at = %s WHERE id = %s",
            (_safe_error(exc), _now(), _now(), job_id),
        )
    else:
        con.execute("DELETE FROM density_import_stage WHERE job_id = %s", (job_id,))
        try:
            path.unlink(missing_ok=True)
        except OSError:
            # Active data is already committed. Stale-file cleanup can retry separately.
            pass


def recover_stale_jobs(con) -> int:
    """Requeue work abandoned by a terminated worker; final merges are transactional."""
    seconds = int(os.environ.get("DENSITY_WORKER_STALE_SECONDS", "600"))
    with con.transaction():
        rows = con.execute(
            "UPDATE density_import_jobs SET "
            "state = CASE WHEN state = 'validating' THEN 'queued' ELSE 'merge_queued' END, "
            "error = NULL, updated_at = %s "
            "WHERE state IN ('validating', 'merging') "
            "AND heartbeat_at::timestamp < NOW() - (%s * INTERVAL '1 second') RETURNING id, state",
            (_now(), seconds),
        ).fetchall()
        for row in rows:
            if row["state"] == "queued":
                con.execute("DELETE FROM density_import_stage WHERE job_id = %s", (row["id"],))
                con.execute(
                    "UPDATE density_import_jobs SET processed_rows = 0 WHERE id = %s", (row["id"],)
                )
    return len(rows)


def cleanup_expired_jobs(con) -> int:
    """Bound staging growth while keeping ready reviews for a configurable period."""
    days = int(os.environ.get("DENSITY_JOB_RETENTION_DAYS", "7"))
    expired = list(con.execute(
        "SELECT id, staged_path, state FROM density_import_jobs "
        "WHERE (state IN ('failed', 'cancelled') OR "
        "(state = 'ready' AND updated_at::timestamp < NOW() - (%s * INTERVAL '1 day'))) "
        "ORDER BY id LIMIT 100", (days,),
    ))
    for job in expired:
        if job["state"] == "ready":
            con.execute(
                "UPDATE density_import_jobs SET state = 'cancelled', "
                "error = 'Review period expired before import.', updated_at = %s WHERE id = %s",
                (_now(), job["id"]),
            )
        con.execute("DELETE FROM density_import_stage WHERE job_id = %s", (job["id"],))
        try:
            Path(job["staged_path"]).unlink(missing_ok=True)
        except OSError:
            pass
    con.execute(
        "DELETE FROM density_import_stage WHERE job_id IN "
        "(SELECT id FROM density_import_jobs WHERE state = 'completed')"
    )
    return len(expired)


def claim_next(con):
    with con.transaction():
        job = con.execute(
            "SELECT id, state FROM density_import_jobs "
            "WHERE state IN ('queued', 'merge_queued') ORDER BY id "
            "FOR UPDATE SKIP LOCKED LIMIT 1"
        ).fetchone()
        if not job:
            return None
        next_state = "validating" if job["state"] == "queued" else "merging"
        con.execute(
            "UPDATE density_import_jobs SET state = %s, heartbeat_at = %s, updated_at = %s "
            "WHERE id = %s", (next_state, _now(), _now(), job["id"])
        )
        return int(job["id"]), next_state


def process_one(con) -> bool:
    claimed = claim_next(con)
    if not claimed:
        return False
    job_id, state = claimed
    if state == "validating":
        validate_job(con, job_id)
    else:
        merge_job(con, job_id)
    return True


def worker_forever() -> None:
    while True:
        try:
            con = core.connect()
            recover_stale_jobs(con)
            cleanup_expired_jobs(con)
            worked = process_one(con)
            con.close()
            if not worked:
                time.sleep(2)
        except KeyboardInterrupt:
            return
        except Exception:
            time.sleep(5)


if __name__ == "__main__":
    import sys
    if len(sys.argv) == 2 and sys.argv[1] == "worker":
        worker_forever()
    else:
        raise SystemExit("Usage: python density_importer.py worker")
