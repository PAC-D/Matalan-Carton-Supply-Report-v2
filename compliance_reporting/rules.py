"""Pure, shared compliance classification rules."""

from dataclasses import dataclass
from datetime import date, datetime


@dataclass(frozen=True)
class ComplianceResult:
    status: str
    reason: str
    compliant: bool


def parse_datetime(value):
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    text = str(value).strip()
    if not text:
        return None
    for pattern in (
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d",
        "%d/%m/%Y %H:%M:%S", "%d/%m/%Y",
    ):
        try:
            return datetime.strptime(text[:19] if "%S" in pattern else text[:10], pattern)
        except ValueError:
            continue
    return None


def _normalise(value):
    return " ".join(str(value or "").strip().casefold().replace("_", " ").split())


def classify_line(row):
    """Classify one latest-status Density row using the approved business rules."""
    status = _normalise(row.get("Packaging Confirmation Status"))
    planned = parse_datetime(row.get("Planned Ship Date"))
    confirmation = parse_datetime(row.get("Packaging Confirmation EV/Matalan Confirmation"))
    submitted = parse_datetime(row.get("Packaging Confirmation Supplier Submission Date Stamp"))

    if status == "approved":
        if planned is None:
            return ComplianceResult("Non-Compliant", "Planned ship date unavailable", False)
        if confirmation is None:
            return ComplianceResult("Non-Compliant", "Approval date unavailable", False)
        if confirmation.date() < planned.date():
            return ComplianceResult("Compliant", "Approved before planned ship date", True)
        return ComplianceResult("Non-Compliant", "Approved on/after planned ship date", False)

    if status in {"rejected", "approval rejected"}:
        return ComplianceResult("Non-Compliant", "Rejected", False)
    if status in {"escalate", "escalated"}:
        return ComplianceResult("Non-Compliant", "Escalated", False)
    if status in {"awaiting approval", "awaitingapproval"}:
        return ComplianceResult("Non-Compliant", "Awaiting approval", False)
    if status in {"", "pending", "not submitted", "notsubmitted"}:
        reason = "Pending" if submitted is not None else "Not submitted"
        return ComplianceResult("Non-Compliant", reason, False)
    return ComplianceResult(
        "Non-Compliant",
        f"Unknown status: {row.get('Packaging Confirmation Status') or 'blank'}",
        False,
    )
