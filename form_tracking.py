"""Audit log for form saves/uploads and SharePoint sync export."""

from __future__ import annotations

import csv
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from status_tracking import SYNC_FOLDER, _participant_name

FORM_LOG_CSV = "form-changes-log.csv"

FORM_TYPE_LABELS = {
    "referral-form": "Referral Form",
    "intake-form": "Intake Form",
    "privacy-form": "Privacy Notification",
    "report-back": "Report Back",
}


def _next_form_log_id(state: dict) -> str:
    max_num = 0
    for entry in state.get("formChangeLog") or []:
        raw = str(entry.get("id", ""))
        if raw.startswith("FL-"):
            try:
                max_num = max(max_num, int(raw.split("-", 1)[1]))
            except ValueError:
                pass
    return f"FL-{max_num + 1:04d}"


def record_form_change(
    state: dict,
    referral_id: str,
    form_type: str,
    *,
    action: str = "save",
    changed_by: str = "",
    docx_path: str = "",
    pdf_path: str = "",
    notes: str = "",
) -> dict:
    ref = state.get("referrals", {}).get(referral_id, {})
    now = datetime.now().replace(microsecond=0).isoformat()
    entry = {
        "id": _next_form_log_id(state),
        "referralId": referral_id,
        "participantName": _participant_name(ref) if ref else referral_id,
        "formType": form_type,
        "formLabel": FORM_TYPE_LABELS.get(form_type, form_type),
        "action": action,
        "changedAt": now,
        "changedBy": (changed_by or "Unknown").strip(),
        "docxPath": docx_path,
        "pdfPath": pdf_path,
        "notes": (notes or "").strip(),
    }
    state.setdefault("formChangeLog", []).insert(0, entry)
    return entry


def write_form_change_sync_file(state: dict, data_root: Path) -> None:
    sync_dir = data_root / SYNC_FOLDER
    sync_dir.mkdir(parents=True, exist_ok=True)
    path = sync_dir / FORM_LOG_CSV
    headers = [
        "Log ID",
        "Referral ID",
        "Participant Name",
        "Form Type",
        "Action",
        "Changed At",
        "Changed By",
        "Word File",
        "PDF File",
        "Notes",
    ]
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        for entry in reversed(state.get("formChangeLog") or []):
            writer.writerow([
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


def seed_form_change_log() -> List[dict]:
    return [
        {
            "id": "FL-0001",
            "referralId": "ORC-2026-0003",
            "participantName": "Maria Whiteduck",
            "formType": "referral-form",
            "formLabel": "Referral Form",
            "action": "save",
            "changedAt": "2026-06-10T09:30:00",
            "changedBy": "Admin Assistant",
            "docxPath": "Participants/ORC-2026-0003/referral-application.docx",
            "pdfPath": "Participants/ORC-2026-0003/signed-referral-20260610-093000-001.pdf",
            "notes": "Initial referral filed.",
        },
        {
            "id": "FL-0002",
            "referralId": "ORC-2026-0003",
            "participantName": "Maria Whiteduck",
            "formType": "intake-form",
            "formLabel": "Intake Form",
            "action": "save",
            "changedAt": "2026-06-10T14:00:00",
            "changedBy": "Support Worker B",
            "docxPath": "Participants/ORC-2026-0003/new-intake-form.docx",
            "pdfPath": "Participants/ORC-2026-0003/intake-consent-20260610-140000-001.pdf",
            "notes": "Intake assessment completed.",
        },
    ]


def next_sequential_pdf_path(folder: Path, prefix: str) -> Path:
    """Name PDFs: {prefix}-{YYYYMMDD}-{HHMMSS}-{seq:03d}.pdf"""
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    pattern = re.compile(rf"^{re.escape(prefix)}-(\d{{8}}-\d{{6}})-(\d{{3}})\.pdf$", re.I)
    max_seq = 0
    for path in folder.glob(f"{prefix}-*.pdf"):
        match = pattern.match(path.name)
        if match:
            max_seq = max(max_seq, int(match.group(2)))
    return folder / f"{prefix}-{stamp}-{max_seq + 1:03d}.pdf"
