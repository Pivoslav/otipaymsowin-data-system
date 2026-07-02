"""Build the docs/ folder for GitHub Pages (static site + read-only demo)."""

from __future__ import annotations

import json
import re
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DOCS = ROOT / "docs"
DEMO_DATA = ROOT / "demo_data"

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
    latest: dict[str, dict] = {}
    latest_keys: dict[str, tuple[str, str, str, int]] = {}
    for doc in pdf_docs:
        sort_key = _pdf_version_sort_key(doc["name"])
        group = sort_key[0]
        prev = latest_keys.get(group)
        if prev is None or sort_key[1:] > prev[1:]:
            latest[group] = doc
            latest_keys[group] = sort_key
    return sorted(latest.values(), key=lambda d: d["name"])


def list_documents(participant_id: str) -> list[dict]:
    folder = DEMO_DATA / "Participants" / participant_id
    if not folder.exists():
        return []
    docs = []
    for f in folder.iterdir():
        if f.is_file():
            docs.append(
                {
                    "name": f.name,
                    "path": f"Participants/{participant_id}/{f.name}",
                    "kind": f.suffix.lower().lstrip("."),
                }
            )
    word_docs = sorted([d for d in docs if d["kind"] == "docx"], key=lambda d: d["name"])
    pdf_docs = _latest_pdf_documents([d for d in docs if d["kind"] == "pdf"])
    other = sorted([d for d in docs if d["kind"] not in ("docx", "pdf")], key=lambda d: d["name"])
    return word_docs + pdf_docs + other


def export_demo_state() -> dict:
    state_path = DEMO_DATA / "state.json"
    if not state_path.exists():
        raise FileNotFoundError(
            "demo_data/state.json missing — run: python build_demo_documents.py"
        )
    state = json.loads(state_path.read_text(encoding="utf-8"))
    selected = state.get("selectedId") or "ORC-2026-0003"
    if selected not in state.get("referrals", {}):
        selected = sorted(state.get("referrals", {}).keys())[0]
    state["selectedId"] = selected
    state["documents"] = list_documents(selected)
    state["dataDirectory"] = "demo_data (static preview)"
    return state


def _patch_demo_html(html: str) -> str:
    banner = (
        '<div id="static-demo-banner" style="display:none;background:#fff8e8;border-bottom:1px solid #c4a35a;'
        'padding:.55rem 1rem;font-size:.88rem;text-align:center">'
        "<strong>Read-only preview</strong> — browse the workflow and forms. "
        "Saving and file export require the Windows desktop app.</div>\n"
    )
    html = html.replace("<body>", "<body>\n" + banner, 1)

    html = html.replace(
        "  var state = null, currentTab = 'dashboard', currentRole = 'admin', fileVersion = Date.now();",
        "  var STATIC_DEMO = /github\\.io$/i.test(location.hostname) || "
        "location.search.indexOf('static=1') >= 0;\n"
        "  var state = null, currentTab = 'dashboard', currentRole = 'admin', fileVersion = Date.now();\n"
        "  if (STATIC_DEMO) {\n"
        "    var b = document.getElementById('static-demo-banner');\n"
        "    if (b) b.style.display = 'block';\n"
        "  }",
        1,
    )

    html = html.replace(
        """  function fetchState(selected) {
    var url = '/api/state' + (selected ? '?selected=' + encodeURIComponent(selected) : '');
    return fetch(url).then(function (r) { return r.json(); });
  }""",
        """  function fetchState(selected) {
    if (STATIC_DEMO) {
      return fetch('data/state.json').then(function (r) { return r.json(); }).then(function (s) {
        if (selected && s.referrals && s.referrals[selected]) {
          s.selectedId = selected;
          s.documents = s.documentsByParticipant && s.documentsByParticipant[selected]
            ? s.documentsByParticipant[selected] : s.documents;
        }
        return s;
      });
    }
    var url = '/api/state' + (selected ? '?selected=' + encodeURIComponent(selected) : '');
    return fetch(url).then(function (r) { return r.json(); });
  }""",
        1,
    )

    html = html.replace(
        """  function fileLink(path, label) {
    return '<a class="btn btn-sm" href="/files/' + path + '?v=' + fileVersion + '" target="_blank" rel="noopener">' + (label || 'Open') + '</a>';
  }""",
        """  function fileLink(path, label) {
    if (STATIC_DEMO) {
      return '<span class="btn btn-sm" style="opacity:.55;cursor:default" title="Files open in the desktop app">' + (label || 'Open') + '</span>';
    }
    return '<a class="btn btn-sm" href="/files/' + path + '?v=' + fileVersion + '" target="_blank" rel="noopener">' + (label || 'Open') + '</a>';
  }""",
        1,
    )

    html = html.replace(
        """  function exportToolbar(tableId, participantId) {
    var q = participantId ? '?participant=' + encodeURIComponent(participantId) + '&' : '?';
    return '<span class="export-group">Download table: ' +
      '<a class="btn btn-sm" href="/api/export/' + tableId + q + 'format=csv">CSV</a> ' +
      '<a class="btn btn-sm" href="/api/export/' + tableId + q + 'format=xlsx">Excel</a></span>';
  }""",
        """  function exportToolbar(tableId, participantId) {
    if (STATIC_DEMO) {
      return '<span class="doc-meta">Table export available in the desktop app.</span>';
    }
    var q = participantId ? '?participant=' + encodeURIComponent(participantId) + '&' : '?';
    return '<span class="export-group">Download table: ' +
      '<a class="btn btn-sm" href="/api/export/' + tableId + q + 'format=csv">CSV</a> ' +
      '<a class="btn btn-sm" href="/api/export/' + tableId + q + 'format=xlsx">Excel</a></span>';
  }""",
        1,
    )

    html = html.replace(
        "  function saveForm(endpoint, payload, message) {\n    if (!state.selectedId) {",
        "  function saveForm(endpoint, payload, message) {\n"
        "    if (STATIC_DEMO) { toast('Read-only preview — use Run Otipaymsowin.exe to save.'); return Promise.resolve(); }\n"
        "    if (!state.selectedId) {",
        1,
    )

    html = html.replace(
        'href="/sharepoint-guide"',
        'href="../sharepoint-guide.html"',
    )
    html = html.replace(
        'href="/project-state"',
        'href="../project-state.html"',
    )

    html = html.replace(
        "  function uploadForm(formKey, file) {\n    var fd = new FormData();",
        "  function uploadForm(formKey, file) {\n"
        "    if (STATIC_DEMO) { toast('Read-only preview — use Run Otipaymsowin.exe to upload.'); return Promise.resolve(); }\n"
        "    var fd = new FormData();",
        1,
    )

    html = html.replace(
        "  function updateStatus(id, status, notes) {\n    return fetch('/api/referrals/' + id + '/status', {",
        "  function updateStatus(id, status, notes) {\n"
        "    if (STATIC_DEMO) { toast('Read-only preview — status changes require the desktop app.'); return Promise.resolve(); }\n"
        "    return fetch('/api/referrals/' + id + '/status', {",
        1,
    )

    html = html.replace(
        "        fetch('/api/reset', { method:'POST' }).then(function () { toast('Demo reset'); reload(); });",
        "        if (STATIC_DEMO) { toast('Read-only preview — reset is available in the desktop app.'); return; }\n"
        "        fetch('/api/reset', { method:'POST' }).then(function () { toast('Demo reset'); reload(); });",
        1,
    )

    html = html.replace(
        "        fetch('/api/inbox/' + el.getAttribute('data-process') + '/process', { method: 'POST' })",
        "        (STATIC_DEMO ? (toast('Read-only preview — import requires the desktop app.'), Promise.resolve()) : fetch('/api/inbox/' + el.getAttribute('data-process') + '/process', { method: 'POST' }))",
        1,
    )

    return html


def build() -> None:
    if DOCS.exists():
        shutil.rmtree(DOCS)
    DOCS.mkdir()

    copies = {
        "SHAREPOINT-INTEGRATION-GUIDE.html": "sharepoint-guide.html",
        "STATE-OF-THE-PROJECT.html": "project-state.html",
        "PHASE-1-IMPLEMENTATION-PLAN.html": "phase-1-plan.html",
    }
    for src_name, dest_name in copies.items():
        src = ROOT / src_name
        if src.exists():
            shutil.copy2(src, DOCS / dest_name)

    demo_dir = DOCS / "demo"
    demo_dir.mkdir()
    (demo_dir / "data").mkdir()
    demo_html = (ROOT / "Otipaymsowin-Data-System-DEMO.html").read_text(encoding="utf-8")
    (demo_dir / "index.html").write_text(_patch_demo_html(demo_html), encoding="utf-8")

    state = export_demo_state()
    docs_by_participant = {
        pid: list_documents(pid) for pid in state.get("referrals", {})
    }
    state["documentsByParticipant"] = docs_by_participant
    (demo_dir / "data" / "state.json").write_text(
        json.dumps(state, indent=2), encoding="utf-8"
    )

    landing = (ROOT / "github_pages_index.html").read_text(encoding="utf-8")
    (DOCS / "index.html").write_text(landing, encoding="utf-8")
    print(f"GitHub Pages site written to {DOCS}")


if __name__ == "__main__":
    build()
