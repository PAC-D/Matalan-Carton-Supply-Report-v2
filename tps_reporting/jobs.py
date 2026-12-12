"""Process-wide background queue for bulk TPS report generation."""

from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import date
from io import BytesIO
from threading import Event, Lock
import re
import uuid
import zipfile

import core
from .data import build_report_context, load_dataset
from .excel import render_workbook
from .pdf import close_browser, render_pdf


REPORT_VERSION = "matalan-tps-detailed-v1"
ACTIVE_STATUSES = {"queued", "running", "cancelling"}


class JobConflict(RuntimeError):
    """Raised when another report job already owns the single worker."""


@dataclass
class ReportJob:
    job_id: str
    level: str
    start: date
    end: date
    packaging_keys: tuple
    entity_keys: tuple
    status: str = "queued"
    progress: float = 0.0
    message: str = "Queued"
    completed: int = 0
    archive: bytes | None = None
    failures: list[str] = field(default_factory=list)
    cancel_event: Event = field(default_factory=Event, repr=False)
    lock: Lock = field(default_factory=Lock, repr=False)


_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="tps-report")
_manager_lock = Lock()
_current_job: ReportJob | None = None


def _safe_name(value):
    value = re.sub(r'[\\/:*?"<>|]+', "_", str(value)).strip().rstrip(". ")
    return value or "Unknown"


def _update(job, **values):
    with job.lock:
        for key, value in values.items():
            setattr(job, key, value)


def _cached_report(con, context, packaging_keys, kind):
    key = core.cache_key(
        "tps-detailed-report", core.data_revision(con), REPORT_VERSION,
        context["report_level"], context["entity_key"], str(context["start"]),
        str(context["end"]), sorted(packaging_keys or []), kind,
    )
    cached = core.cache_get(con, key)
    if cached is not None:
        return cached
    content = render_pdf(context) if kind == "pdf" else render_workbook(context)
    core.cache_set(con, key, "tps-detailed-report", content, max_entries=300)
    return content


def _zip_files(files, failures):
    output = BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("PDF/", b"")
        archive.writestr("Excel/", b"")
        for name, content in files:
            archive.writestr(name, content)
        if failures:
            archive.writestr("GENERATION_ERRORS.txt", "\n".join(failures))
    return output.getvalue()


def _cancelled(job):
    if not job.cancel_event.is_set():
        return False
    _update(job, status="cancelled", message="Report generation cancelled")
    return True


def _run(job):
    con = None
    files = []
    failures = []
    total = len(job.entity_keys)
    total_steps = max(total * 2, 1)
    completed_steps = 0
    try:
        _update(job, status="running", progress=0.01, message="Loading TPS and Tracker data")
        con = core.connect()
        dataset = load_dataset(con, job.start, job.end, list(job.packaging_keys) or None)
        if _cancelled(job):
            return

        for index, entity_key in enumerate(job.entity_keys, 1):
            if _cancelled(job):
                return
            context = build_report_context(dataset, job.level, entity_key)
            entity_name = context["entity_name"]
            stem = (
                f"Matalan_TPS_{job.level}_{_safe_name(entity_name)}_"
                f"{job.start}_to_{job.end}"
            )
            try:
                _update(
                    job,
                    progress=0.05 + 0.88 * (completed_steps / total_steps),
                    message=f"PDF {index} of {total} · {entity_name}",
                )
                pdf = _cached_report(con, context, job.packaging_keys, "pdf")
                completed_steps += 1
                if _cancelled(job):
                    return
                _update(
                    job,
                    progress=0.05 + 0.88 * (completed_steps / total_steps),
                    message=f"Excel {index} of {total} · {entity_name}",
                )
                workbook = _cached_report(con, context, job.packaging_keys, "xlsx")
                completed_steps += 1
                files.extend([
                    (f"PDF/{stem}.pdf", pdf),
                    (f"Excel/{stem}.xlsx", workbook),
                ])
            except Exception as exc:
                failures.append(f"{entity_name}: {exc}")
                completed_steps = index * 2
            _update(
                job,
                completed=index,
                progress=0.05 + 0.88 * (completed_steps / total_steps),
                message=f"Completed {index} of {total} reports",
                failures=list(failures),
            )

        if _cancelled(job):
            return
        _update(job, progress=0.96, message="Creating ZIP file")
        archive = _zip_files(files, failures)
        _update(
            job, status="completed", progress=1.0, archive=archive,
            completed=total, failures=list(failures),
            message=f"Ready · {total - len(failures)} of {total} reports generated",
        )
    except Exception as exc:
        _update(job, status="failed", message=str(exc), failures=failures + [str(exc)])
    finally:
        close_browser()
        if con is not None:
            con.close()


def start_job(level, start, end, packaging_keys, entity_keys):
    global _current_job
    job = ReportJob(
        job_id=uuid.uuid4().hex,
        level=level,
        start=start,
        end=end,
        packaging_keys=tuple(sorted(packaging_keys or [])),
        entity_keys=tuple(entity_keys),
    )
    with _manager_lock:
        if _current_job is not None and _current_job.status in ACTIVE_STATUSES:
            raise JobConflict("A TPS report job is already active")
        _current_job = job
        _executor.submit(_run, job)
    return snapshot(job)


def cancel_current():
    with _manager_lock:
        job = _current_job
        if job is not None and job.status in ACTIVE_STATUSES:
            job.cancel_event.set()
            _update(job, status="cancelling", message="Cancelling current report job")
        return snapshot(job) if job is not None else None


def replace_job(level, start, end, packaging_keys, entity_keys):
    global _current_job
    job = ReportJob(
        job_id=uuid.uuid4().hex,
        level=level,
        start=start,
        end=end,
        packaging_keys=tuple(sorted(packaging_keys or [])),
        entity_keys=tuple(entity_keys),
    )
    with _manager_lock:
        previous = _current_job
        if previous is not None and previous.status in ACTIVE_STATUSES:
            previous.cancel_event.set()
            _update(previous, status="cancelling", message="Cancelling current report job")
        _current_job = job
        _executor.submit(_run, job)
    return snapshot(job)


def snapshot(job=None):
    if job is None:
        with _manager_lock:
            job = _current_job
    if job is None:
        return None
    with job.lock:
        return {
            "job_id": job.job_id,
            "level": job.level,
            "start": job.start,
            "end": job.end,
            "status": job.status,
            "progress": job.progress,
            "message": job.message,
            "completed": job.completed,
            "total": len(job.entity_keys),
            "archive": job.archive,
            "failures": list(job.failures),
        }


def active_job():
    current = snapshot()
    return current if current and current["status"] in ACTIVE_STATUSES else None
