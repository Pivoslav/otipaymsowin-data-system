"""Persist referral status changes for local demo and SharePoint handoff."""

from __future__ import annotations

import csv
import json
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

from form_data import REFERRAL_STATUSES

SYNC_FOLDER = "SharePoint-Sync"
LOG_CSV = "referral-status-log.csv"
CURRENT_CSV = "referral-status-current.csv"
CURRENT_JSON = "referral-status-current.json"


def _participant_name(ref: dict) -> str:
    first = ref.get("legalFirst", "")
    last = ref.get("legalLast", "")
    preferred = ref.get("preferredName", "")
    name = f"{first} {last}".strip()
    if preferred and preferred != first:
        return f"{name} ({preferred})"
    return name


def _next_log_id(state: dict) -> str:
    existing = state.get("statusLog") or []
    max_num = 0
    for entry in existing:
        raw = str(entry.get("id", ""))
        if raw.startswith("ST-"):
            try:
                max_num = max(max_num, int(raw.split("-", 1)[1]))
            except ValueError:
                pass
    return f"ST-{max_num + 1:04d}"


def apply_status_change(
    state: dict,
    referral_id: str,
    new_status: str,
    *,
    changed_by: str = "",
    source: str = "manual",
    notes: str = "",
) -> dict:
    """Update referral status, append audit log entry, refresh SharePoint sync files."""
    if new_status not in REFERRAL_STATUSES:
        raise ValueError(f"Invalid status: {new_status}")

    ref = state.get("referrals", {}).get(referral_id)
    if not ref:
        raise KeyError(referral_id)

    previous = ref.get("status", "")
    if previous == new_status and not notes.strip():
        return ref

    now = datetime.now().replace(microsecond=0).isoformat()
    entry = {
        "id": _next_log_id(state),
        "referralId": referral_id,
        "participantName": _participant_name(ref),
        "previousStatus": previous,
        "newStatus": new_status,
        "changedAt": now,
        "changedBy": changed_by.strip() or "Unknown",
        "source": source,
        "notes": notes.strip(),
    }
    state.setdefault("statusLog", []).insert(0, entry)

    ref["status"] = new_status
    ref["statusUpdatedAt"] = now
    ref["statusUpdatedBy"] = entry["changedBy"]
    if new_status == "Active" and not ref.get("enrollmentDate"):
        ref["enrollmentDate"] = datetime.now().date().isoformat()

    return entry


def write_sharepoint_sync_files(state: dict, data_root: Path) -> Path:
    """Write CSV/JSON snapshots staff can drop into a SharePoint document library."""
    sync_dir = data_root / SYNC_FOLDER
    sync_dir.mkdir(parents=True, exist_ok=True)

    log_path = sync_dir / LOG_CSV
    log_headers = [
        "Log ID",
        "Referral ID",
        "Participant Name",
        "Previous Status",
        "New Status",
        "Changed At",
        "Changed By",
        "Source",
        "Notes",
    ]
    with log_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(log_headers)
        for entry in reversed(state.get("statusLog") or []):
            writer.writerow([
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

    current_path = sync_dir / CURRENT_CSV
    current_headers = [
        "Referral ID",
        "Participant Name",
        "Status",
        "Status Updated At",
        "Status Updated By",
        "Assigned Worker",
        "Intake Date",
        "Enrollment Date",
        "Last Contact",
    ]
    current_rows: List[List[Any]] = []
    for ref in sorted(state.get("referrals", {}).values(), key=lambda r: r.get("id", "")):
        current_rows.append([
            ref.get("id"),
            _participant_name(ref),
            ref.get("status"),
            ref.get("statusUpdatedAt", ""),
            ref.get("statusUpdatedBy", ""),
            ref.get("assignedWorker", ""),
            ref.get("intakeDate", ""),
            ref.get("enrollmentDate", ""),
            ref.get("lastContact", ""),
        ])
    with current_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(current_headers)
        writer.writerows(current_rows)

    json_path = sync_dir / CURRENT_JSON
    json_path.write_text(
        json.dumps(
            {
                "exportedAt": datetime.now().replace(microsecond=0).isoformat(),
                "referrals": [
                    {
                        "referralId": row[0],
                        "participantName": row[1],
                        "status": row[2],
                        "statusUpdatedAt": row[3],
                        "statusUpdatedBy": row[4],
                        "assignedWorker": row[5],
                        "intakeDate": row[6],
                        "enrollmentDate": row[7],
                        "lastContact": row[8],
                    }
                    for row in current_rows
                ],
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    from form_tracking import write_form_change_sync_file

    write_form_change_sync_file(state, data_root)
    return sync_dir


def seed_status_log() -> list:
    """Demo history — mirrors typical queue progression."""
    return [
        {
            "id": "ST-0001",
            "referralId": "ORC-2026-0003",
            "participantName": "Maria Whiteduck",
            "previousStatus": "",
            "newStatus": "New",
            "changedAt": "2026-06-10T09:00:00",
            "changedBy": "Admin Assistant",
            "source": "import",
            "notes": "Referral received and filed.",
        },
        {
            "id": "ST-0002",
            "referralId": "ORC-2026-0003",
            "participantName": "Maria Whiteduck",
            "previousStatus": "New",
            "newStatus": "Intake Scheduled",
            "changedAt": "2026-06-10T10:15:00",
            "changedBy": "Admin Assistant",
            "source": "assign",
            "notes": "Support Worker B assigned; intake same day.",
        },
        {
            "id": "ST-0003",
            "referralId": "ORC-2026-0003",
            "participantName": "Maria Whiteduck",
            "previousStatus": "Intake Scheduled",
            "newStatus": "Active",
            "changedAt": "2026-06-10T14:30:00",
            "changedBy": "Support Worker B",
            "source": "manual",
            "notes": "Intake completed — enrolled in program.",
        },
        {
            "id": "ST-0004",
            "referralId": "ORC-2026-0001",
            "participantName": "James Cardinal (Jamie)",
            "previousStatus": "New",
            "newStatus": "Intake Scheduled",
            "changedAt": "2026-06-17T11:00:00",
            "changedBy": "Admin Assistant",
            "source": "assign",
            "notes": "Support Worker A assigned.",
        },
    ]
