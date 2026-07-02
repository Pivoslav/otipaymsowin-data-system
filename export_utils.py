"""Export demo tables to CSV or Excel."""

from __future__ import annotations

import csv
import io
from typing import Any, Dict, List, Tuple

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


def _referral_queue_rows(state: dict) -> Tuple[List[str], List[List[Any]]]:
    headers = [
        "Referral ID", "Date Received", "Status", "Assigned Worker", "Intake Date",
        "Legal First", "Legal Last", "Preferred Name", "Phone", "Release Status",
        "Priority Services", "Referrer", "Admin Notes",
    ]
    rows = []
    for r in sorted(state.get("referrals", {}).values(), key=lambda x: x["id"]):
        rows.append([
            r.get("id"), r.get("dateReceived"), r.get("status"), r.get("assignedWorker"),
            r.get("intakeDate"), r.get("legalFirst"), r.get("legalLast"), r.get("preferredName"),
            r.get("phone"), r.get("releaseStatus"), ", ".join(r.get("priorityServices") or []),
            r.get("referrerName"), r.get("adminNotes"),
        ])
    return headers, rows


def _participants_rows(state: dict) -> Tuple[List[str], List[List[Any]]]:
    headers = [
        "Participant ID", "Legal Name", "Preferred Name", "Status", "Worker",
        "Enrollment", "Last Contact", "Next Appt", "Report Back Requested",
    ]
    rows = []
    for r in sorted(state.get("referrals", {}).values(), key=lambda x: x["id"]):
        if not r.get("assignedWorker") and r.get("status") == "New":
            continue
        rows.append([
            r.get("id"),
            f"{r.get('legalFirst', '')} {r.get('legalLast', '')}".strip(),
            r.get("preferredName"),
            r.get("status"),
            r.get("assignedWorker"),
            r.get("enrollmentDate"),
            r.get("lastContact"),
            r.get("nextAppt"),
            "Yes" if r.get("reportBackRequested") else "No",
        ])
    return headers, rows


def _meetings_rows(state: dict, participant_id: str | None = None) -> Tuple[List[str], List[List[Any]]]:
    headers = [
        "Participant ID", "Date", "Worker", "Type", "Summary",
        "Domains Updated", "Suicide Check", "Next Steps", "Next Appt",
    ]
    rows = []
    for m in state.get("meetings", []):
        if participant_id and m.get("participantId") != participant_id:
            continue
        rows.append([
            m.get("participantId"), m.get("date"), m.get("worker"), m.get("type"),
            m.get("summary"), ", ".join(m.get("domainsUpdated") or []),
            m.get("suicideCheck"), m.get("nextSteps"), m.get("nextAppt"),
        ])
    return headers, rows


def _status_log_rows(state: dict) -> Tuple[List[str], List[List[Any]]]:
    headers = [
        "Log ID", "Referral ID", "Participant Name", "Previous Status", "New Status",
        "Changed At", "Changed By", "Source", "Notes",
    ]
    rows = []
    for entry in state.get("statusLog") or []:
        rows.append([
            entry.get("id"),
            entry.get("referralId"),
            entry.get("participantName"),
            entry.get("previousStatus"),
            entry.get("newStatus"),
            entry.get("changedAt"),
            entry.get("changedBy"),
            entry.get("source"),
            entry.get("notes"),
        ])
    return headers, rows


def _form_change_log_rows(state: dict) -> Tuple[List[str], List[List[Any]]]:
    headers = [
        "Log ID", "Referral ID", "Participant Name", "Form Type", "Action",
        "Changed At", "Changed By", "Word File", "PDF File", "Notes",
    ]
    rows = []
    for entry in state.get("formChangeLog") or []:
        rows.append([
            entry.get("id"),
            entry.get("referralId"),
            entry.get("participantName"),
            entry.get("formLabel"),
            entry.get("action"),
            entry.get("changedAt"),
            entry.get("changedBy"),
            entry.get("docxPath"),
            entry.get("pdfPath"),
            entry.get("notes"),
        ])
    return headers, rows


EXPORTERS = {
    "referral-queue": _referral_queue_rows,
    "participants": _participants_rows,
    "meeting-log": lambda s: _meetings_rows(s, None),
    "status-log": _status_log_rows,
    "form-change-log": _form_change_log_rows,
}


def to_csv(headers: List[str], rows: List[List[Any]]) -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(headers)
    writer.writerows(rows)
    return buf.getvalue().encode("utf-8-sig")


def to_xlsx(headers: List[str], rows: List[List[Any]], sheet_name: str = "Export") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]
    header_fill = PatternFill("solid", fgColor="8B6914")
    header_font = Font(bold=True, color="FFFFFF")
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
    for ri, row in enumerate(rows, 2):
        for ci, val in enumerate(row, 1):
            ws.cell(row=ri, column=ci, value=val)
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[chr(64 + col) if col <= 26 else "A"].width = 16
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def export_table(state: dict, table: str, fmt: str, participant_id: str | None = None) -> Tuple[bytes, str, str]:
    if table == "meeting-log" and participant_id:
        headers, rows = _meetings_rows(state, participant_id)
    elif table in EXPORTERS:
        headers, rows = EXPORTERS[table](state)
    else:
        raise ValueError(f"Unknown table: {table}")

    base = table.replace("-", "_")
    if fmt == "csv":
        return to_csv(headers, rows), f"{base}.csv", "text/csv"
    if fmt == "xlsx":
        return to_xlsx(headers, rows, base), f"{base}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    raise ValueError(f"Unknown format: {fmt}")
