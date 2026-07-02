# -*- coding: utf-8 -*-
"""Local demo server - workflow UI, form editors, template PDF export."""

from __future__ import annotations

import json
import re
import shutil
import tempfile
import threading
from datetime import date
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory

from build_demo_documents import DANIEL, main as rebuild_demo
from export_utils import export_table
from form_data import (
    REFERRAL_STATUSES,
    empty_intake_form,
    empty_privacy_notification,
    empty_report_back,
    intake_is_filled,
    privacy_is_filled,
    report_is_filled,
    sync_queue_from_referral_form,
)
from form_import import UPLOAD_FORM_CONFIG
from form_utils import FORM_EXPORT_CONFIG, export_participant_form, regenerate_participant_documents
from pdf_export import ensure_windows_com, is_windows
from form_tracking import FORM_TYPE_LABELS, record_form_change
from app_paths import (
    data_dir,
    ensure_data_dir,
    participant_folder,
    state_path,
    ui_html_path,
    verify_templates,
)
from status_tracking import apply_status_change, write_sharepoint_sync_files

ROOT = Path(__file__).resolve().parent
DEMO_DATA = data_dir()
STATE_PATH = state_path()

app = Flask(__name__, static_folder=str(ROOT), static_url_path="")

# Word export + docx writes must not overlap (Flask serves requests on worker threads).
_document_export_lock = threading.Lock()


def load_state() -> dict:
    ensure_data_dir()
    if not STATE_PATH.exists():
        rebuild_demo()
    state = json.loads(STATE_PATH.read_text(encoding="utf-8"))
    sync_dir = DEMO_DATA / "SharePoint-Sync"
    if not sync_dir.exists() or not (sync_dir / "referral-status-log.csv").exists():
        write_sharepoint_sync_files(state, DEMO_DATA)
    return state


def save_state(state: dict) -> None:
    STATE_PATH.write_text(json.dumps(state, indent=2), encoding="utf-8")
    write_sharepoint_sync_files(state, DEMO_DATA)


_PDF_VERSION_RE = re.compile(
    r"^(?P<prefix>.+)-(?P<date>\d{8})-(?P<time>\d{6})-(?P<seq>\d+)\.pdf$",
    re.IGNORECASE,
)


def _pdf_version_sort_key(filename: str) -> tuple[str, str, str, int]:
    match = _PDF_VERSION_RE.match(filename)
    if match:
        return (
            match.group("prefix").lower(),
            match.group("date"),
            match.group("time"),
            int(match.group("seq")),
        )
    stem = Path(filename).stem.lower()
    return (stem, "", "", 0)


def _latest_pdf_documents(pdf_docs: list[dict]) -> list[dict]:
    """Keep one PDF per form type — the newest timestamped export."""
    latest: dict[str, dict] = {}
    latest_keys: dict[str, tuple[str, str, str, int]] = {}
    for doc in pdf_docs:
        name = doc["name"]
        sort_key = _pdf_version_sort_key(name)
        group = sort_key[0]
        prev = latest_keys.get(group)
        if prev is None or sort_key[1:] > prev[1:]:
            latest[group] = doc
            latest_keys[group] = sort_key
    return sorted(latest.values(), key=lambda d: d["name"])


def list_documents(participant_id: str) -> list[dict]:
    folder = participant_folder(participant_id)
    if not folder.exists():
        return []
    docs = []
    for f in folder.iterdir():
        if f.is_file():
            docs.append({
                "name": f.name,
                "path": f"Participants/{participant_id}/{f.name}",
                "kind": f.suffix.lower().lstrip("."),
            })
    word_docs = sorted([d for d in docs if d["kind"] == "docx"], key=lambda d: d["name"])
    pdf_docs = _latest_pdf_documents([d for d in docs if d["kind"] == "pdf"])
    other = sorted([d for d in docs if d["kind"] not in ("docx", "pdf")], key=lambda d: d["name"])
    return word_docs + pdf_docs + other


def _participant_relpath(referral_id: str, filename: str) -> str:
    return f"Participants/{referral_id}/{filename}"


def _form_payload_meta(body: dict | None) -> tuple[dict, str, str]:
    payload = dict(body or {})
    changed_by = str(payload.pop("changedBy", "") or "")
    notes = str(payload.pop("notes", "") or "")
    return payload, changed_by, notes


def _run_document_export(func, /, *args, **kwargs):
    with _document_export_lock:
        if is_windows():
            ensure_windows_com()
        return func(*args, **kwargs)


def _save_participant_form(
    state: dict,
    referral_id: str,
    form_kind: str,
    form: dict,
    *,
    changed_by: str = "",
    notes: str = "",
    action: str = "save",
) -> list[str]:
    folder = participant_folder(referral_id)
    cfg = FORM_EXPORT_CONFIG.get(form_kind)
    if not cfg:
        raise ValueError(f"Unknown form type: {form_kind}")
    if not cfg["needs_filled_check"](form):
        return []

    folder.mkdir(parents=True, exist_ok=True)
    docx_path = folder / cfg["docx"]
    cfg["fill"](form, docx_path)

    warnings: list[str] = []
    pdf_path = None
    try:
        warnings, pdf_path, docx_path = _run_document_export(
            export_participant_form, folder, form_kind, form
        )
    except Exception as exc:
        if docx_path.exists():
            warnings = [f"Word file saved but PDF export failed: {exc}"]
        else:
            raise
    docx_rel = _participant_relpath(referral_id, docx_path.name) if docx_path else ""
    pdf_rel = _participant_relpath(referral_id, pdf_path.name) if pdf_path else ""
    if docx_rel or pdf_rel:
        record_form_change(
            state,
            referral_id,
            form_kind,
            action=action,
            changed_by=changed_by,
            docx_path=docx_rel,
            pdf_path=pdf_rel,
            notes=notes or f"{FORM_TYPE_LABELS.get(form_kind, form_kind)} updated.",
        )
    return warnings


def next_id(state: dict) -> str:
    pid = f"ORC-2026-{state['nextNum']:04d}"
    state["nextNum"] += 1
    return pid


def get_ref(state: dict, referral_id: str) -> dict | None:
    return state.get("referrals", {}).get(referral_id)


def optional_document_forms(ref: dict) -> tuple[dict | None, dict | None, dict | None]:
    intake = ref.get("intakeForm")
    report = ref.get("reportBack")
    privacy = ref.get("privacyForm")
    return (
        intake if intake_is_filled(intake) else None,
        report if report_is_filled(report) else None,
        privacy if privacy_is_filled(privacy) else None,
    )


def regenerate_ref_documents(ref: dict, referral_id: str, *, referral_form=None, **overrides) -> list[str]:
    intake, report, privacy = optional_document_forms(ref)
    if "intakeForm" in overrides:
        intake = overrides["intakeForm"]
    if "reportBack" in overrides:
        report = overrides["reportBack"]
    if "privacyForm" in overrides:
        privacy = overrides["privacyForm"]
    return _run_document_export(
        regenerate_participant_documents,
        participant_folder(referral_id),
        referral_form or ref["referralForm"],
        intake,
        report,
        privacy,
    )


def save_form_response(referral_id: str, warnings: list[str]):
    payload: dict = {"ok": True, "documents": list_documents(referral_id)}
    if warnings:
        payload["warnings"] = warnings
    return jsonify(payload)


@app.get("/")
def index():
    response = send_from_directory(ui_html_path().parent, ui_html_path().name)
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    return response


@app.get("/api/state")
def api_state():
    state = load_state()
    selected = request.args.get("selected")
    if selected and selected in state.get("referrals", {}):
        state["selectedId"] = selected
    elif "selectedId" not in state:
        state["selectedId"] = "ORC-2026-0003"
    state["documents"] = list_documents(state["selectedId"])
    state["dataDirectory"] = str(DEMO_DATA)
    return jsonify(state)


@app.post("/api/inbox/<mail_id>/process")
def process_inbox(mail_id: str):
    state = load_state()
    mail = next((m for m in state["inbox"] if m["id"] == mail_id), None)
    if not mail or mail.get("processed"):
        return jsonify({"error": "Already processed or not found"}), 400

    pid = next_id(state)
    folder = participant_folder(pid)
    folder.mkdir(parents=True, exist_ok=True)

    src = DEMO_DATA / mail["attachment"]
    shutil.copy2(src, folder / "referral-application.docx")
    shutil.copy2(src, folder / Path(mail["attachment"]).name)
    try:
        warnings = _run_document_export(regenerate_participant_documents, folder, DANIEL)
    except Exception as exc:
        shutil.rmtree(folder, ignore_errors=True)
        return jsonify({"error": f"Document generation failed: {exc}"}), 500

    state["referrals"][pid] = {
        "id": pid,
        "dateReceived": date.today().isoformat(),
        "assignedWorker": "",
        "intakeDate": "",
        "legalFirst": DANIEL["legal_first"],
        "legalLast": DANIEL["legal_last"],
        "preferredName": DANIEL["preferred_name"],
        "phone": DANIEL["phone"],
        "releaseStatus": DANIEL["release_status"],
        "priorityServices": DANIEL["priority_services"],
        "referrerName": DANIEL["referrer_name"],
        "adminNotes": "Imported from inbox - verify referral-application.docx",
        "reportBackRequested": False,
        "referralForm": dict(DANIEL),
        "intakeForm": empty_intake_form(
            f"{DANIEL['legal_first']} {DANIEL['legal_last']}"
        ),
        "privacyForm": empty_privacy_notification(
            f"{DANIEL['legal_first']} {DANIEL['legal_last']}"
        ),
        "reportBack": empty_report_back(
            f"{DANIEL['legal_first']} {DANIEL['legal_last']}", pid
        ),
    }
    apply_status_change(
        state,
        pid,
        "New",
        changed_by="Admin Assistant",
        source="import",
        notes=f"Imported from inbox: {mail.get('subject', '')}",
    )
    referral_pdfs = sorted(folder.glob("signed-referral-*.pdf"), key=lambda p: p.name, reverse=True)
    if referral_pdfs:
        record_form_change(
            state,
            pid,
            "referral-form",
            action="import",
            changed_by="Admin Assistant",
            docx_path=_participant_relpath(pid, "referral-application.docx"),
            pdf_path=_participant_relpath(pid, referral_pdfs[0].name),
            notes="Referral imported from inbox.",
        )
    mail["processed"] = True
    mail["linkedId"] = pid
    state["selectedId"] = pid
    save_state(state)
    payload: dict = {"id": pid, "documents": list_documents(pid)}
    if warnings:
        payload["warnings"] = warnings
    return jsonify(payload)


@app.post("/api/referrals/<referral_id>/assign")
def assign_referral(referral_id: str):
    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    body = request.get_json(force=True)
    ref["assignedWorker"] = body.get("worker", "")
    intake_date = body.get("intakeDate", "")
    ref["intakeDate"] = intake_date
    new_status = "Intake Scheduled" if intake_date else "Assigned"
    changed_by = body.get("changedBy") or ref.get("assignedWorker") or "Admin Assistant"
    apply_status_change(
        state,
        referral_id,
        new_status,
        changed_by=changed_by,
        source="assign",
        notes=body.get("notes", f"Worker assigned: {ref['assignedWorker']}"),
    )
    save_state(state)
    return jsonify(ref)


@app.patch("/api/referrals/<referral_id>/status")
def update_referral_status(referral_id: str):
    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    body = request.get_json(force=True)
    status = (body.get("status") or "").strip()
    if status not in REFERRAL_STATUSES:
        return jsonify({"error": f"Invalid status. Choose one of: {', '.join(REFERRAL_STATUSES)}"}), 400
    try:
        entry = apply_status_change(
            state,
            referral_id,
            status,
            changed_by=body.get("changedBy", ""),
            source=body.get("source", "manual"),
            notes=body.get("notes", ""),
        )
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    save_state(state)
    return jsonify({"referral": ref, "logEntry": entry, "statusLog": state.get("statusLog", [])})


FORM_KIND_BY_STATE_KEY = {
    "referralForm": "referral-form",
    "intakeForm": "intake-form",
    "privacyForm": "privacy-form",
    "reportBack": "report-back",
}


def _regenerate_after_upload(
    state: dict,
    ref: dict,
    referral_id: str,
    state_key: str,
    form: dict,
) -> list[str]:
    form_kind = FORM_KIND_BY_STATE_KEY.get(state_key)
    if not form_kind:
        return regenerate_ref_documents(ref, referral_id, **{state_key: form})
    return _save_participant_form(
        state,
        referral_id,
        form_kind,
        form,
        changed_by="Upload",
        notes="Imported from uploaded Word file.",
        action="upload",
    )


@app.post("/api/referrals/<referral_id>/upload/<form_kind>")
def upload_form(referral_id: str, form_kind: str):
    cfg = UPLOAD_FORM_CONFIG.get(form_kind)
    if not cfg:
        return jsonify({"error": "Unknown form type"}), 404

    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404

    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return jsonify({"error": "No file uploaded"}), 400
    if not upload.filename.lower().endswith(".docx"):
        return jsonify({"error": "Upload a Word document (.docx)"}), 400

    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as handle:
            tmp_path = Path(handle.name)
        upload.save(tmp_path)
        form = cfg["parser"](tmp_path)
        folder = participant_folder(referral_id)
        folder.mkdir(parents=True, exist_ok=True)
        shutil.copy2(tmp_path, folder / cfg["dest_name"])
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Could not read form: {exc}"}), 400
    finally:
        if tmp_path and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    state_key = cfg["state_key"]
    ref[state_key] = form
    if cfg.get("sync_queue"):
        sync_queue_from_referral_form(ref, form)

    try:
        warnings = _regenerate_after_upload(state, ref, referral_id, state_key, form)
    except Exception as exc:
        return jsonify({"error": f"Document generation failed: {exc}"}), 500

    save_state(state)
    payload: dict = {"ok": True, "form": form, "documents": list_documents(referral_id)}
    if warnings:
        payload["warnings"] = warnings
    return jsonify(payload)


@app.post("/api/referrals/<referral_id>/referral-form")
def save_referral_form(referral_id: str):
    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    form = request.get_json(force=True)
    form, changed_by, notes = _form_payload_meta(form)
    ref["referralForm"] = form
    sync_queue_from_referral_form(ref, form)
    if request.args.get("adminNotes") is not None:
        ref["adminNotes"] = form.get("admin_notes", ref.get("adminNotes", ""))
    warnings: list[str] = []
    try:
        warnings = _save_participant_form(
            state, referral_id, "referral-form", form, changed_by=changed_by, notes=notes
        )
    except Exception as exc:
        save_state(state)
        return jsonify({"error": f"Document generation failed: {exc}"}), 500
    save_state(state)
    return save_form_response(referral_id, warnings)


@app.post("/api/referrals/<referral_id>/intake-form")
def save_intake_form(referral_id: str):
    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    form = request.get_json(force=True)
    form, changed_by, notes = _form_payload_meta(form)
    ref["intakeForm"] = form
    try:
        warnings = _save_participant_form(
            state, referral_id, "intake-form", form, changed_by=changed_by, notes=notes
        )
    except Exception as exc:
        return jsonify({"error": f"Document generation failed: {exc}"}), 500
    save_state(state)
    return save_form_response(referral_id, warnings)


@app.post("/api/referrals/<referral_id>/report-back")
def save_report_back(referral_id: str):
    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    form = request.get_json(force=True)
    form, changed_by, notes = _form_payload_meta(form)
    ref["reportBack"] = form
    try:
        warnings = _save_participant_form(
            state, referral_id, "report-back", form, changed_by=changed_by, notes=notes
        )
    except Exception as exc:
        return jsonify({"error": f"Document generation failed: {exc}"}), 500
    save_state(state)
    return save_form_response(referral_id, warnings)


@app.post("/api/referrals/<referral_id>/privacy-form")
def save_privacy_form(referral_id: str):
    state = load_state()
    ref = get_ref(state, referral_id)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    form = request.get_json(force=True)
    form, changed_by, notes = _form_payload_meta(form)
    ref["privacyForm"] = form
    try:
        warnings = _save_participant_form(
            state, referral_id, "privacy-form", form, changed_by=changed_by, notes=notes
        )
    except Exception as exc:
        return jsonify({"error": f"Document generation failed: {exc}"}), 500
    save_state(state)
    return save_form_response(referral_id, warnings)


@app.post("/api/meetings")
def add_meeting():
    state = load_state()
    body = request.get_json(force=True)
    pid = body["participantId"]
    ref = get_ref(state, pid)
    if not ref:
        return jsonify({"error": "Not found"}), 404
    state["meetings"].insert(0, body)
    ref["lastContact"] = body.get("date", date.today().isoformat())
    ref["nextAppt"] = body.get("nextAppt", "")
    save_state(state)
    return jsonify(body)


@app.get("/api/export/<table>")
def export_download(table: str):
    fmt = request.args.get("format", "csv")
    state = load_state()
    participant_id = request.args.get("participant")
    try:
        content, filename, mime = export_table(state, table, fmt, participant_id)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    from io import BytesIO
    return send_file(BytesIO(content), mimetype=mime, as_attachment=True, download_name=filename)


@app.get("/project-state")
def project_state_doc():
    doc = ROOT / "STATE-OF-THE-PROJECT.html"
    if not doc.exists():
        return jsonify({"error": "Project state document not found"}), 404
    response = send_from_directory(ROOT, "STATE-OF-THE-PROJECT.html")
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.get("/sharepoint-guide")
def sharepoint_guide_doc():
    doc = ROOT / "SHAREPOINT-INTEGRATION-GUIDE.html"
    if not doc.exists():
        return jsonify({"error": "SharePoint integration guide not found"}), 404
    response = send_from_directory(ROOT, "SHAREPOINT-INTEGRATION-GUIDE.html")
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.post("/api/reset")
def reset_demo():
    rebuild_demo()
    return jsonify({"ok": True})


@app.get("/files/<path:filepath>")
def download_file(filepath: str):
    response = send_from_directory(DEMO_DATA, filepath, as_attachment=False)
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    return response


if __name__ == "__main__":
    ensure_data_dir()
    verify_templates()
    if not STATE_PATH.exists():
        rebuild_demo()
    from app_paths import APP_PORT

    print(f"Otipaymsowin demo running at http://127.0.0.1:{APP_PORT}")
    print("Form editors save to Word templates and export PDFs via Microsoft Word")
    app.run(host="127.0.0.1", port=APP_PORT, debug=False)
