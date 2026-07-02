"""Read filled Word form templates back into app form dicts."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Tuple

from docx import Document
from docx.oxml.ns import qn

from form_data import (
    CULTURAL_OPTIONS,
    DOMAINS,
    LIFE_SKILLS_OPTIONS,
    PRIORITY_SERVICES,
    REPORT_BACK_SERVICES,
    empty_intake_form,
    empty_privacy_notification,
    empty_referral_form,
    empty_report_back,
)
from form_utils import _CHECKED, _UNCHECKED

_PRIORITY_SERVICES_MAP = {
    "Housing": (1, 0),
    "Income": (1, 1),
    "Basic Needs": (1, 2),
    "Employment": (2, 0),
    "Education": (2, 1),
    "Professional Training": (2, 2),
    "Physical Health": (3, 0),
    "Mental Health": (3, 1),
    "Substance Use": (3, 2),
    "ID Assistance": (4, 0),
}


def _cell_lines(cell) -> List[str]:
    return [ln.strip() for ln in (cell.text or "").splitlines() if ln.strip()]


def _cell_tail(cell) -> str:
    """Value appended after template text (append_cell pattern)."""
    lines = _cell_lines(cell)
    if not lines:
        return ""
    if lines[0].startswith(_CHECKED) or lines[0].startswith(_UNCHECKED):
        return ""
    if len(lines) == 1:
        return lines[0]
    return "\n".join(lines[1:]).strip()


def _read_choice_cell(cell) -> Tuple[str, str]:
    selected = ""
    other = ""
    for line in _cell_lines(cell):
        if not (line.startswith(_CHECKED) or line.startswith("☑")):
            continue
        label = re.sub(r"^[\u2610\u2611☑☐]\s*", "", line).strip()
        if label.lower().startswith("other:"):
            selected = "Other"
            detail = label.split(":", 1)[1].strip()
            if detail and detail.replace("_", "").strip():
                other = detail
        else:
            selected = label
    return selected, other


def _collect_checked_labels(table, row_start: int, row_end: int) -> List[str]:
    out: List[str] = []
    for row in table.rows[row_start:row_end]:
        for cell in row.cells:
            text = (cell.text or "").strip()
            if text.startswith(_CHECKED) or text.startswith("☑"):
                label = re.sub(r"^[\u2610\u2611☑☐]\s*", "", text).split("\n")[0].strip()
                if label and label not in out:
                    out.append(label)
    return out


def _read_priority_services(table) -> List[str]:
    selected: List[str] = []
    for service, (row, col) in _PRIORITY_SERVICES_MAP.items():
        if row >= len(table.rows):
            continue
        if col >= len(table.rows[row].cells):
            continue
        text = (table.rows[row].cells[col].text or "").strip()
        if text.startswith(_CHECKED) or text.startswith("☑"):
            selected.append(service)
    return selected


def _read_intake_header(doc: Document) -> Tuple[str, str]:
    name = ""
    intake_date = ""
    w_p = qn("w:p")
    w_r = qn("w:r")
    w_t = qn("w:t")

    for section in doc.sections:
        header_parts = [section.first_page_header._element]
        if section.header._element is not section.first_page_header._element:
            header_parts.append(section.header._element)
        for hdr in header_parts:
            for para in hdr.findall(f".//{w_p}"):
                runs = para.findall(w_r)
                name_label_idx = None
                date_label_idx = None
                for idx, run in enumerate(runs):
                    te = run.find(w_t)
                    if te is None or not te.text:
                        continue
                    if te.text == "Name: ":
                        name_label_idx = idx
                    elif te.text.strip().startswith("Date:"):
                        date_label_idx = idx
                        intake_date = te.text.replace("Date:", "").strip()
                if name_label_idx is None:
                    continue
                parts: List[str] = []
                end = date_label_idx if date_label_idx is not None else len(runs)
                for run in runs[name_label_idx + 1 : end]:
                    te = run.find(w_t)
                    if te is not None and te.text:
                        parts.append(te.text.strip())
                name = " ".join(parts).strip()
    return name, intake_date


def _read_domain_block(table, start: int) -> Dict[str, str]:
    priority, other = "", ""
    for offset in range(min(3, len(table.rows) - start)):
        p, o = _read_choice_cell(table.rows[start + offset].cells[1])
        if p:
            priority, other = p, o
            break
    tried = worked = barriers = resource = ""
    if start < len(table.rows):
        tried = _cell_tail(table.rows[start].cells[2])
        resource = _cell_tail(table.rows[start].cells[3])
    if start + 1 < len(table.rows):
        worked = _cell_tail(table.rows[start + 1].cells[2])
    if start + 2 < len(table.rows):
        barriers = _cell_tail(table.rows[start + 2].cells[2])
    return {
        "priority": priority or "Not important",
        "priority_other": other,
        "tried": tried,
        "worked": worked,
        "barriers": barriers,
        "resource": resource,
    }


def parse_referral_form(path: Path) -> Dict[str, Any]:
    doc = Document(path)
    if len(doc.tables) < 9:
        raise ValueError("File does not look like the Centre Referral form (expected Word tables).")

    data = empty_referral_form()
    t0, t1, t2, t3, t4, t8 = (
        doc.tables[0],
        doc.tables[1],
        doc.tables[2],
        doc.tables[3],
        doc.tables[4],
        doc.tables[8],
    )

    data["legal_first"] = _cell_tail(t0.rows[1].cells[0])
    data["legal_last"] = _cell_tail(t0.rows[1].cells[1])
    data["middle_name"] = _cell_tail(t0.rows[1].cells[3])
    data["preferred_name"] = _cell_tail(t0.rows[2].cells[0])
    data["pronouns"], data["pronouns_other"] = _read_choice_cell(t0.rows[2].cells[1])
    data["marital_status"], data["marital_status_other"] = _read_choice_cell(t0.rows[2].cells[2])
    data["dob"] = _cell_tail(t0.rows[3].cells[0])
    data["birthplace"] = _cell_tail(t0.rows[3].cells[1])
    data["health_care"] = _cell_tail(t0.rows[4].cells[0])
    data["sin"] = _cell_tail(t0.rows[4].cells[1])
    data["fps_orca"] = _cell_tail(t0.rows[5].cells[0])
    data["release_status"], data["release_status_other"] = _read_choice_cell(t0.rows[5].cells[1])
    data["release_date"] = _cell_tail(t0.rows[5].cells[2])
    data["web_date"] = _cell_tail(t0.rows[6].cells[0])

    data["release_conditions"] = _cell_tail(t1.rows[0].cells[0])
    data["court_dates"] = _cell_tail(t1.rows[1].cells[0])
    data["priority_services"] = _read_priority_services(t2)
    data["cultural_interests"] = _collect_checked_labels(t2, 7, 10)
    data["life_skills"] = _collect_checked_labels(t2, 11, 13)

    data["address"] = _cell_tail(t3.rows[1].cells[0])
    data["city"] = _cell_tail(t3.rows[1].cells[1]) or data["city"]
    data["province"] = _cell_tail(t3.rows[1].cells[2]) or data["province"]
    data["postal_code"] = _cell_tail(t3.rows[1].cells[3])
    data["phone"] = _cell_tail(t4.rows[0].cells[0])
    data["email"] = _cell_tail(t4.rows[0].cells[1])
    data["contact_method"], _ = _read_choice_cell(t4.rows[0].cells[2])

    data["referrer_name"] = _cell_tail(t8.rows[1].cells[0])
    data["referrer_phone"] = _cell_tail(t8.rows[1].cells[1])
    data["referrer_email"] = _cell_tail(t8.rows[1].cells[2])
    data["referrer_contact"] = _cell_tail(t8.rows[2].cells[0]) or data["referrer_contact"]

    if len(doc.tables) > 7 and doc.tables[7].rows:
        data["charges_conditions"] = _cell_tail(doc.tables[7].rows[0].cells[0])
    if len(doc.tables) > 9 and len(doc.tables[9].rows) > 1:
        data["completion_date"] = _cell_tail(doc.tables[9].rows[1].cells[0])
        data["completed_by"] = _cell_tail(doc.tables[9].rows[1].cells[1])

    return data


def parse_intake_form(path: Path) -> Dict[str, Any]:
    doc = Document(path)
    if len(doc.tables) < 6:
        raise ValueError("File does not look like the New Intake form (expected Word tables).")

    participant_name, intake_date = _read_intake_header(doc)
    data = empty_intake_form(participant_name, intake_date)
    data["activities_incarcerated"] = _cell_tail(doc.tables[0].rows[0].cells[0])

    domain_rows = {
        "Housing": (doc.tables[2], 1),
        "Income": (doc.tables[2], 4),
        "Employment": (doc.tables[2], 7),
        "Basic Needs": (doc.tables[2], 10),
        "Mental Health": (doc.tables[2], 13),
        "Physical Health": (doc.tables[2], 16),
        "Substance Use": (doc.tables[3], 0),
        "Education/Training": (doc.tables[4], 0),
    }
    for domain, (table, start) in domain_rows.items():
        if start < len(table.rows):
            data["domains"][domain] = _read_domain_block(table, start)

    cult_table = doc.tables[5]
    cultural = _collect_checked_labels(cult_table, 1, 4)
    data["cultural"] = [c for c in cultural if any(c.lower() in o.lower() for o in CULTURAL_OPTIONS)] or cultural
    life = _collect_checked_labels(cult_table, 5, 9)
    data["life_skills"] = [s for s in life if any(s.lower() in o.lower() for o in LIFE_SKILLS_OPTIONS)] or life
    if len(cult_table.rows) > 10:
        data["safety_planning"] = _cell_tail(cult_table.rows[10].cells[0])

    return data


def parse_privacy_form(path: Path) -> Dict[str, Any]:
    doc = Document(path)
    if len(doc.tables) < 3:
        raise ValueError("File does not look like the Client Privacy Notification form.")

    data = empty_privacy_notification()
    if len(doc.paragraphs) > 10:
        date_line = (doc.paragraphs[10].text or "").strip()
        if date_line.lower().startswith("date:"):
            data["notification_date"] = date_line.split(":", 1)[1].strip()
    if len(doc.paragraphs) > 12:
        data["participant_understands"] = "☑" in doc.paragraphs[12].text or _CHECKED in doc.paragraphs[12].text

    data["participant_name"] = _cell_tail(doc.tables[1].rows[0].cells[0])
    data["participant_signature"] = _cell_tail(doc.tables[1].rows[1].cells[0])
    data["worker_name"] = _cell_tail(doc.tables[2].rows[0].cells[0])
    data["worker_signature"] = _cell_tail(doc.tables[2].rows[1].cells[0])
    return data


def parse_report_back_form(path: Path) -> Dict[str, Any]:
    doc = Document(path)
    if not doc.tables:
        raise ValueError("File does not look like the Parole/Probation Report Back form.")

    data = empty_report_back()
    table = doc.tables[0]
    for i, key in enumerate(REPORT_BACK_SERVICES, start=1):
        if i >= len(table.rows):
            break
        data["services"][key] = {
            "date": _cell_tail(table.rows[i].cells[1]),
            "notes": _cell_tail(table.rows[i].cells[2]),
        }
    if len(table.rows) > 16:
        data["prepared_by"] = _cell_tail(table.rows[16].cells[0])
        data["worker"] = data["prepared_by"]
    if len(table.rows) > 17:
        data["report_date"] = _cell_tail(table.rows[17].cells[0])
    return data


UPLOAD_FORM_CONFIG: Dict[str, Dict[str, Any]] = {
    "referral-form": {
        "parser": parse_referral_form,
        "dest_name": "referral-application.docx",
        "state_key": "referralForm",
        "sync_queue": True,
    },
    "intake-form": {
        "parser": parse_intake_form,
        "dest_name": "new-intake-form.docx",
        "state_key": "intakeForm",
        "sync_queue": False,
    },
    "privacy-form": {
        "parser": parse_privacy_form,
        "dest_name": "client-privacy-notification.docx",
        "state_key": "privacyForm",
        "sync_queue": False,
    },
    "report-back": {
        "parser": parse_report_back_form,
        "dest_name": "parole-report-back.docx",
        "state_key": "reportBack",
        "sync_queue": False,
    },
}
