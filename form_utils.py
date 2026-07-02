"""Helpers to fill Otipaymsowin Word form templates with demo data."""

from __future__ import annotations

import base64
import io
import re
import shutil
from pathlib import Path
from typing import Any, Dict, List

from form_data import REPORT_BACK_SERVICES, intake_is_filled, privacy_is_filled, report_is_filled
from form_tracking import next_sequential_pdf_path
from pdf_export import docx_to_pdf_with_error, ensure_windows_com, is_windows, quit_word_application
from app_paths import is_frozen, template_path, verify_templates

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from docx.table import _Cell


REFERRAL_TEMPLATE = "2026-05-29 Final Referral Form.docx"
INTAKE_TEMPLATE = "2026-06-01 New Intake Form.docx"
PRIVACY_TEMPLATE = "2026-06 Client Privacy Notification.docx"
REPORT_BACK_TEMPLATE = "2026-06 Draft Parole- Probation Report Back Form.docx"


def append_cell(cell: _Cell, value: str) -> None:
    if not value:
        return
    text = (cell.text or "").rstrip()
    cell.text = f"{text}\n{value}" if text else value


def _signature_is_image(value: str) -> bool:
    return bool(value) and str(value).strip().startswith("data:image")


def append_signature_cell(cell: _Cell, value: str, *, width_inches: float = 2.25) -> None:
    """Insert a drawn signature (base64 PNG) or fall back to typed text."""
    if not value:
        return
    if _signature_is_image(value):
        b64 = str(value).split(",", 1)[1]
        paragraph = cell.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(2)
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run()
        run.add_picture(io.BytesIO(base64.b64decode(b64)), width=Inches(width_inches))
        return
    append_cell(cell, value)


_CHECKED = "\u2611"
_UNCHECKED = "\u2610"
_CHECKBOX_FONT = "Segoe UI Symbol"


def _reset_cell(cell: _Cell) -> None:
    """Remove cell body content but keep table-cell properties."""
    tc = cell._tc
    for child in list(tc):
        if child.tag != qn("w:tcPr"):
            tc.remove(child)
    tc.append(OxmlElement("w:p"))


def _add_checkbox_line(cell: _Cell, checked: bool, label: str, *, bold: bool = False) -> None:
    p = cell.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    mark = p.add_run(_CHECKED if checked else _UNCHECKED)
    mark.font.name = _CHECKBOX_FONT
    mark.font.size = Pt(11)
    text = p.add_run(f" {label}")
    if bold:
        text.bold = True


def _set_choice_cell(
    cell: _Cell,
    heading: str,
    options_by_row: List[List[str]],
    selected: str,
    other_text: str = "",
) -> None:
    """Rewrite a choice cell with checkbox runs that survive Word PDF export."""
    sel = (selected or "").strip().lower()
    _reset_cell(cell)
    if heading:
        head = cell.paragraphs[0]
        head.text = heading
        head.paragraph_format.space_after = Pt(2)
    else:
        _reset_cell(cell)

    flat_options: List[str] = []
    for row in options_by_row:
        for opt in row:
            if opt != "__OTHER__":
                flat_options.append(opt)

    if any("__OTHER__" in row for row in options_by_row):
        flat_options.append("__OTHER__")

    for opt in flat_options:
        if opt == "__OTHER__":
            if sel == "other":
                detail = other_text.strip() if other_text else "____________"
                _add_checkbox_line(cell, True, f"Other: {detail}")
            else:
                _add_checkbox_line(cell, False, "Other: ____________")
        else:
            _add_checkbox_line(cell, sel == opt.lower(), opt)


def _tick_matching_label(cell: _Cell, needle: str) -> None:
    """Mark a template label cell as checked (same line as the label text)."""
    label = (cell.text or "").strip()
    if not label or not needle:
        return
    if needle.lower() not in label.lower():
        return
    if label.startswith(_CHECKED) or label.startswith(_UNCHECKED):
        return
    _reset_cell(cell)
    p = cell.paragraphs[0]
    mark = p.add_run(_CHECKED)
    mark.font.name = _CHECKBOX_FONT
    mark.font.size = Pt(11)
    p.add_run(f" {label}")


def mark_checkbox_cell(cell: _Cell, selected: bool = True) -> None:
    if not selected:
        return
    label = (cell.text or "").strip().split("\n")[0]
    if label:
        _tick_matching_label(cell, label)


def _mark_single_choice(
    cell: _Cell,
    option_labels: List[str],
    selected: str,
    other_text: str = "",
) -> None:
    """Legacy wrapper — prefer _set_choice_cell for layout control."""
    rows: List[List[str]] = []
    row: List[str] = []
    for label in option_labels:
        key = "__OTHER__" if label.lower() == "other" else label
        row.append(key)
        if len(row) >= 3:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    heading = (cell.text or "").split("\n")[0].strip() or "Select one"
    _set_choice_cell(cell, heading, rows, selected, other_text)


def fill_referral_form(data: Dict[str, Any], dest: Path) -> None:
    verify_templates()
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path(REFERRAL_TEMPLATE), dest)
    doc = Document(dest)
    t0, t1, t2, t3, t4, t8 = (
        doc.tables[0],
        doc.tables[1],
        doc.tables[2],
        doc.tables[3],
        doc.tables[4],
        doc.tables[8],
    )

    append_cell(t0.rows[1].cells[0], data.get("legal_first", ""))
    append_cell(t0.rows[1].cells[1], data.get("legal_last", ""))
    append_cell(t0.rows[1].cells[3], data.get("middle_name", ""))
    append_cell(t0.rows[2].cells[0], data.get("preferred_name", ""))
    _set_choice_cell(
        t0.rows[2].cells[1],
        "Preferred Pronouns",
        [["He/Him", "They/Them"], ["She/Her", "__OTHER__"]],
        data.get("pronouns", ""),
        data.get("pronouns_other", ""),
    )
    _set_choice_cell(
        t0.rows[2].cells[2],
        "Marital Status",
        [["Single", "Married", "Divorced"], ["Common Law", "__OTHER__"]],
        data.get("marital_status", ""),
        data.get("marital_status_other", ""),
    )
    append_cell(t0.rows[3].cells[0], data.get("dob", ""))
    append_cell(t0.rows[3].cells[1], data.get("birthplace", "Edmonton, AB, Canada"))
    append_cell(t0.rows[4].cells[0], data.get("health_care", "Demo-0000"))
    append_cell(t0.rows[4].cells[1], data.get("sin", "Demo-XXX-XXX"))
    append_cell(t0.rows[5].cells[0], data.get("fps_orca", ""))
    _set_choice_cell(
        t0.rows[5].cells[1],
        "Status",
        [["Day Parole", "__OTHER__"], ["Full Parole"]],
        data.get("release_status", ""),
        data.get("release_status_other", ""),
    )
    append_cell(t0.rows[5].cells[2], data.get("release_date", ""))
    append_cell(t0.rows[6].cells[0], data.get("web_date", ""))

    append_cell(t1.rows[0].cells[0], data.get("release_conditions", ""))
    append_cell(t1.rows[1].cells[0], data.get("court_dates", "No"))

    priority_map = {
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
    for service in data.get("priority_services", []):
        pos = priority_map.get(service)
        if pos:
            mark_checkbox_cell(t2.rows[pos[0]].cells[pos[1]])

    for interest in data.get("cultural_interests", []):
        for row in t2.rows[7:10]:
            for cell in row.cells:
                if interest.lower() in (cell.text or "").lower():
                    append_cell(cell, "☑")

    for skill in data.get("life_skills", []):
        for row in t2.rows[11:13]:
            for cell in row.cells:
                if skill.lower() in (cell.text or "").lower():
                    append_cell(cell, "☑")

    append_cell(t3.rows[1].cells[0], data.get("address", ""))
    append_cell(t3.rows[1].cells[1], data.get("city", "Edmonton"))
    append_cell(t3.rows[1].cells[2], data.get("province", "AB"))
    append_cell(t3.rows[1].cells[3], data.get("postal_code", ""))

    append_cell(t4.rows[0].cells[0], data.get("phone", ""))
    append_cell(t4.rows[0].cells[1], data.get("email", ""))
    _set_choice_cell(
        t4.rows[0].cells[2],
        "Preferred Contact Method",
        [["Phone"], ["Email"]],
        data.get("contact_method", ""),
    )

    append_cell(t8.rows[1].cells[0], data.get("referrer_name", ""))
    append_cell(t8.rows[1].cells[1], data.get("referrer_phone", ""))
    append_cell(t8.rows[1].cells[2], data.get("referrer_email", ""))
    append_cell(t8.rows[2].cells[0], data.get("referrer_contact", "Email"))

    if doc.tables[7].rows:
        append_cell(doc.tables[7].rows[0].cells[0], data.get("charges_conditions", ""))

    if len(doc.tables) > 9:
        append_cell(doc.tables[9].rows[1].cells[0], data.get("completion_date", ""))
        append_cell(doc.tables[9].rows[1].cells[1], data.get("completed_by", ""))
        append_cell(doc.tables[9].rows[1].cells[2], "Signed — demo copy")

    doc.save(dest)


def _normalize_intake_priority(priority: str) -> str:
    p = (priority or "").strip().lower()
    if p == "other":
        return "Other"
    if p.startswith("urgent") and "important" not in p:
        return "Urgent"
    if "important" in p and "not" in p and "urgent" in p:
        return "Important but not Urgent"
    if "not" in p and "important" in p:
        return "Not important"
    return (priority or "").strip() or "Not important"


def _set_priority_cell(cell: _Cell, priority: str, other_text: str = "") -> None:
    """Set domain urgency — one checkbox per line, all three template rows stay in sync."""
    selected = _normalize_intake_priority(priority)
    _set_choice_cell(
        cell,
        "Priority",
        [["Urgent"], ["Important but not Urgent"], ["Not important"], ["__OTHER__"]],
        selected,
        other_text,
    )


def _apply_domain_priority(table, start: int, priority: str, other: str) -> None:
    """Write priority marks to every row in a 3-row domain block."""
    for offset in range(3):
        if start + offset < len(table.rows):
            _set_priority_cell(table.rows[start + offset].cells[1], priority, other)

def _insert_text_run_after(run_elem, text: str) -> None:
    """Insert a Word run immediately after run_elem."""
    if not text:
        return
    from copy import deepcopy

    W = qn("w:r")
    new_r = OxmlElement("w:r")
    r_pr = run_elem.find(qn("w:rPr"))
    if r_pr is not None:
        new_r.append(deepcopy(r_pr))
    t_elem = OxmlElement("w:t")
    t_elem.set(qn("xml:space"), "preserve")
    t_elem.text = text if text.startswith(" ") else f" {text}"
    new_r.append(t_elem)
    run_elem.addnext(new_r)


def _clear_value_runs_between(para, start_run, end_run) -> None:
    """Remove prior filled text between two label runs (re-save safe)."""
    removing = False
    to_remove = []
    for run in para.findall(qn("w:r")):
        if run is start_run:
            removing = True
            continue
        if run is end_run:
            break
        if removing:
            text_el = run.find(qn("w:t"))
            if text_el is not None and (text_el.text or "").strip():
                to_remove.append(run)
    for run in to_remove:
        para.remove(run)


def _trim_tabs_before(para, before_run, remove_count: int) -> None:
    """Remove tab runs immediately before a label to make room for filled values."""
    if remove_count <= 0:
        return
    tab_runs = []
    for run in para.findall(qn("w:r")):
        if run is before_run:
            break
        if run.find(qn("w:tab")) is not None:
            tab_runs.append(run)
    for run in tab_runs[-remove_count:]:
        para.remove(run)


def _is_intake_name_date_para(para) -> bool:
    """Match only the header bar paragraph (direct runs), not nested textbox copies."""
    for run in para.findall(qn("w:r")):
        text_el = run.find(qn("w:t"))
        if text_el is not None and text_el.text:
            return text_el.text == "Name: "
    return False


def _fill_intake_header(doc: Document, name: str, intake_date: str) -> None:
    """Fill Name (left) and Date (right) on the first-page header bar in the template textbox."""
    name = (name or "").strip()
    intake_date = (intake_date or "").strip()
    if not name and not intake_date:
        return

    w_p = qn("w:p")
    w_r = qn("w:r")
    w_t = qn("w:t")

    for section in doc.sections:
        header_parts = [section.first_page_header._element]
        if section.header._element is not section.first_page_header._element:
            header_parts.append(section.header._element)

        for hdr in header_parts:
            for para in hdr.findall(f".//{w_p}"):
                if not _is_intake_name_date_para(para):
                    continue

                runs = para.findall(w_r)
                name_label = None
                date_label = None
                for run in runs:
                    text_el = run.find(w_t)
                    if text_el is None or not text_el.text:
                        continue
                    if text_el.text == "Name: ":
                        name_label = run
                    elif text_el.text.strip() == "Date:":
                        date_label = run

                if name_label is None:
                    continue

                if date_label is not None:
                    _clear_value_runs_between(para, name_label, date_label)
                if name:
                    _insert_text_run_after(name_label, name)
                if date_label is not None and intake_date:
                    _trim_tabs_before(para, date_label, remove_count=8)
                    date_text = date_label.find(w_t)
                    date_text.text = f"Date: {intake_date}"
                    date_text.set(qn("xml:space"), "preserve")


def fill_intake_form(data: Dict[str, Any], dest: Path) -> None:
    verify_templates()
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path(INTAKE_TEMPLATE), dest)
    doc = Document(dest)

    _fill_intake_header(
        doc,
        data.get("participant_name", ""),
        data.get("intake_date", ""),
    )

    append_cell(doc.tables[0].rows[0].cells[0], data.get("activities_incarcerated", ""))

    domain_rows = {
        "Housing": 1,
        "Income": 4,
        "Employment": 7,
        "Basic Needs": 10,
        "Mental Health": 13,
        "Physical Health": 16,
        "Substance Use": 0,
        "Education/Training": 0,
    }
    domains: Dict[str, Dict[str, str]] = data.get("domains", {})
    main = doc.tables[2]
    for domain, start in domain_rows.items():
        if domain not in domains:
            continue
        block = domains[domain]
        if domain == "Substance Use":
            table = doc.tables[3]
            start = 0
        elif domain == "Education/Training":
            table = doc.tables[4]
            start = 0
        else:
            table = main
        priority = block.get("priority", "Not important")
        other = block.get("priority_other", "")
        _apply_domain_priority(table, start, priority, other)
        append_cell(table.rows[start].cells[3], block.get("resource", ""))
        append_cell(table.rows[start].cells[2], block.get("tried", ""))
        append_cell(table.rows[start + 1].cells[2], block.get("worked", ""))
        append_cell(table.rows[start + 2].cells[2], block.get("barriers", ""))

    cult_table = doc.tables[5]
    for interest in data.get("cultural", []):
        for row in cult_table.rows[1:4]:
            for cell in row.cells:
                _tick_matching_label(cell, interest)

    for skill in data.get("life_skills", []):
        for row in cult_table.rows[5:9]:
            for cell in row.cells:
                _tick_matching_label(cell, skill)

    if data.get("safety_planning"):
        append_cell(cult_table.rows[10].cells[0], data["safety_planning"])

    doc.save(dest)


def docx_to_pdf(docx_path: Path, pdf_path: Path, *, word=None) -> bool:
    """Convert filled Word document to PDF using Microsoft Word."""
    ok, _ = docx_to_pdf_with_error(docx_path, pdf_path, word=word)
    return ok


def _docx_to_pdf_with_error(
    docx_path: Path, pdf_path: Path, *, word=None
) -> tuple[bool, str | None]:
    return docx_to_pdf_with_error(docx_path, pdf_path, word=word)


class _WordPdfSession:
    """Reuse one hidden Word instance for several PDF exports (Windows only)."""

    def __init__(self) -> None:
        self.word = None

    def __enter__(self) -> "_WordPdfSession":
        if is_windows():
            ensure_windows_com()
            import win32com.client  # type: ignore

            try:
                self.word = win32com.client.DispatchEx("Word.Application")
            except Exception:
                self.word = win32com.client.Dispatch("Word.Application")
            self.word.Visible = False
            self.word.DisplayAlerts = 0
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if self.word is not None:
            quit_word_application(self.word)
        self.word = None

    def convert(self, docx_path: Path, pdf_path: Path) -> tuple[bool, str | None]:
        return _docx_to_pdf_with_error(docx_path, pdf_path, word=self.word)


def fill_privacy_notification(data: Dict[str, Any], dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path(PRIVACY_TEMPLATE), dest)
    doc = Document(dest)

    if data.get("notification_date"):
        doc.paragraphs[10].text = f"Date: {data['notification_date']}"

    understand = doc.paragraphs[12].text.rstrip()
    if data.get("participant_understands"):
        understand += " ☑"
    doc.paragraphs[12].text = understand

    append_cell(doc.tables[1].rows[0].cells[0], data.get("participant_name", ""))
    append_signature_cell(doc.tables[1].rows[1].cells[0], data.get("participant_signature", ""))
    append_cell(doc.tables[2].rows[0].cells[0], data.get("worker_name", ""))
    append_signature_cell(doc.tables[2].rows[1].cells[0], data.get("worker_signature", ""))
    doc.save(dest)


def fill_parole_report_back(data: Dict[str, Any], dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path(REPORT_BACK_TEMPLATE), dest)
    doc = Document(dest)
    table = doc.tables[0]
    services: Dict[str, Dict[str, str]] = data.get("services", {})

    for i, key in enumerate(REPORT_BACK_SERVICES, start=1):
        block = services.get(key, {})
        append_cell(table.rows[i].cells[1], block.get("date", ""))
        append_cell(table.rows[i].cells[2], block.get("notes", ""))

    prepared = data.get("prepared_by") or data.get("worker", "")
    append_cell(table.rows[16].cells[0], prepared)
    append_cell(table.rows[17].cells[0], data.get("report_date", ""))
    doc.save(dest)


def fill_report_back_docx(data: Dict[str, Any], dest: Path) -> None:
    """Fill the official Parole/Probation Report Back Word template."""
    fill_parole_report_back(data, dest)


def write_signed_referral_pdf(referral_docx: Path, dest: Path, *, word=None) -> bool:
    return docx_to_pdf(referral_docx, dest, word=word)


def write_report_back_pdf(data: Dict[str, Any], dest: Path, *, word=None) -> None:
    docx_path = dest.parent / "parole-report-back.docx"
    fill_parole_report_back(data, docx_path)
    ok, _ = _docx_to_pdf_with_error(docx_path, dest, word=word)
    if not ok:
        _write_report_back_pdf_fallback(data, dest)


def _write_report_back_pdf_fallback(data: Dict[str, Any], dest: Path) -> None:
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import inch
    from reportlab.pdfgen import canvas

    dest.parent.mkdir(parents=True, exist_ok=True)
    c = canvas.Canvas(str(dest), pagesize=letter)
    y = letter[1] - inch
    c.setFont("Helvetica-Bold", 14)
    c.drawString(inch, y, "Native Counselling Services of Alberta")
    y -= 18
    c.setFont("Helvetica-Bold", 12)
    c.drawString(inch, y, "Otipaymsowin Reintegration Centre — Report Back Form")
    y -= 28
    c.setFont("Helvetica", 10)
    for label, key in [
        ("Participant", "participant"),
        ("Referral ID", "referral_id"),
        ("Report date", "report_date"),
        ("Reporting worker", "worker"),
        ("Referrer", "referrer"),
    ]:
        c.drawString(inch, y, f"{label}: {data.get(key, '')}")
        y -= 14
    y -= 8
    for section in ("progress", "referrals_made", "barriers", "safety", "recommendations"):
        title = section.replace("_", " ").title()
        c.setFont("Helvetica-Bold", 10)
        c.drawString(inch, y, title)
        y -= 14
        c.setFont("Helvetica", 10)
        text = data.get(section, "")
        for chunk in _wrap(text, 90):
            c.drawString(inch, y, chunk)
            y -= 12
        y -= 6
    c.showPage()
    c.save()


FORM_EXPORT_CONFIG = {
    "referral-form": {
        "prefix": "signed-referral",
        "docx": "referral-application.docx",
        "fill": fill_referral_form,
        "needs_filled_check": lambda _data: True,
    },
    "intake-form": {
        "prefix": "intake-consent",
        "docx": "new-intake-form.docx",
        "fill": fill_intake_form,
        "needs_filled_check": intake_is_filled,
    },
    "privacy-form": {
        "prefix": "client-privacy-notification",
        "docx": "client-privacy-notification.docx",
        "fill": fill_privacy_notification,
        "needs_filled_check": privacy_is_filled,
    },
    "report-back": {
        "prefix": "parole-report-back",
        "docx": "parole-report-back.docx",
        "fill": fill_parole_report_back,
        "needs_filled_check": report_is_filled,
    },
}


def export_participant_form(
    folder: Path,
    form_kind: str,
    data: Dict[str, Any],
    *,
    session: _WordPdfSession | None = None,
) -> tuple[list[str], Path | None, Path | None]:
    """Fill the working Word copy and export a new timestamped PDF."""
    cfg = FORM_EXPORT_CONFIG.get(form_kind)
    if not cfg:
        raise ValueError(f"Unknown form type: {form_kind}")
    if not cfg["needs_filled_check"](data):
        return [], None, None

    # Packaged builds use PowerShell for PDF export; skip shared Word sessions.
    if is_frozen() and is_windows():
        session = None

    folder.mkdir(parents=True, exist_ok=True)
    docx_path = folder / cfg["docx"]
    cfg["fill"](data, docx_path)
    pdf_path = next_sequential_pdf_path(folder, cfg["prefix"])

    warnings: list[str] = []
    owned_session = session is None
    try:
        if owned_session and is_frozen() and is_windows():
            ok, err = _docx_to_pdf_with_error(docx_path, pdf_path)
            if not ok:
                if form_kind == "report-back":
                    _write_report_back_pdf_fallback(data, pdf_path)
                    warnings.append(f"Report back PDF used fallback export: {err}")
                else:
                    warnings.append(f"{cfg['prefix']} PDF export failed: {err}")
                    pdf_path = None
        elif owned_session:
            with _WordPdfSession() as active_session:
                ok, err = active_session.convert(docx_path, pdf_path)
                if not ok:
                    if form_kind == "report-back":
                        _write_report_back_pdf_fallback(data, pdf_path)
                        warnings.append(f"Report back PDF used fallback export: {err}")
                    else:
                        warnings.append(f"{cfg['prefix']} PDF export failed: {err}")
                        pdf_path = None
        else:
            ok, err = session.convert(docx_path, pdf_path)
            if not ok:
                if form_kind == "report-back":
                    _write_report_back_pdf_fallback(data, pdf_path)
                    warnings.append(f"Report back PDF used fallback export: {err}")
                else:
                    warnings.append(f"{cfg['prefix']} PDF export failed: {err}")
                    pdf_path = None
    except Exception as exc:
        if form_kind == "report-back":
            try:
                _write_report_back_pdf_fallback(data, pdf_path)
                warnings.append(f"Report back PDF used fallback export: {exc}")
            except Exception:
                warnings.append(f"{cfg['prefix']} PDF export failed: {exc}")
                pdf_path = None
        else:
            warnings.append(f"{cfg['prefix']} PDF export failed: {exc}")
            pdf_path = None
    return warnings, pdf_path, docx_path


def regenerate_participant_documents(
    folder: Path,
    referral_form: Dict[str, Any],
    intake_form: Dict[str, Any] | None = None,
    report_back: Dict[str, Any] | None = None,
    privacy_form: Dict[str, Any] | None = None,
) -> list[str]:
    """Rewrite docx copies from templates and export timestamped PDFs for each form."""
    warnings: list[str] = []
    folder.mkdir(parents=True, exist_ok=True)

    if is_frozen() and is_windows():
        for form_kind, data in (
            ("referral-form", referral_form),
            ("privacy-form", privacy_form),
            ("intake-form", intake_form),
            ("report-back", report_back),
        ):
            if data is None:
                continue
            form_warnings, _, _ = export_participant_form(folder, form_kind, data)
            warnings.extend(form_warnings)
        return warnings

    try:
        with _WordPdfSession() as session:
            for form_kind, data in (
                ("referral-form", referral_form),
                ("privacy-form", privacy_form),
                ("intake-form", intake_form),
                ("report-back", report_back),
            ):
                if data is None:
                    continue
                form_warnings, _, _ = export_participant_form(
                    folder, form_kind, data, session=session
                )
                warnings.extend(form_warnings)
    except Exception as exc:
        warnings.append(f"Document export failed: {exc}")
    return warnings


def _wrap(text: str, width: int) -> List[str]:
    words = (text or "").split()
    if not words:
        return [""]
    lines, cur = [], words[0]
    for word in words[1:]:
        if len(cur) + 1 + len(word) <= width:
            cur += " " + word
        else:
            lines.append(cur)
            cur = word
    lines.append(cur)
    return lines
