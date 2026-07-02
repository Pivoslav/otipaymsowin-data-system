"""Resolve install, bundle, and user-data paths (dev tree vs PyInstaller exe)."""

from __future__ import annotations

import json
import os
import shutil
import sys
from pathlib import Path

APP_NAME = "Otipaymsowin"
APP_PORT = 8765

TEMPLATE_FILES = (
    "2026-05-29 Final Referral Form.docx",
    "2026-06-01 New Intake Form.docx",
    "2026-06 Client Privacy Notification.docx",
    "2026-06 Draft Parole- Probation Report Back Form.docx",
)

UI_HTML = "Otipaymsowin-Data-System-DEMO.html"


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def bundle_dir() -> Path:
    """Read-only bundled assets (templates, HTML, Python packages when frozen)."""
    if is_frozen():
        return Path(getattr(sys, "_MEIPASS"))
    return Path(__file__).resolve().parent


def install_dir() -> Path:
    """Directory containing the exe (one-folder build) or project root in dev."""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def data_dir() -> Path:
    """Writable participant folders and state — survives app updates."""
    if is_frozen():
        if sys.platform == "darwin":
            return Path.home() / "Library" / "Application Support" / APP_NAME / "demo_data"
        root = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
        return root / APP_NAME / "demo_data"
    return install_dir() / "demo_data"


def state_path() -> Path:
    return data_dir() / "state.json"


def participants_dir() -> Path:
    return data_dir() / "Participants"


def inbox_dir() -> Path:
    return data_dir() / "Inbox"


def participant_folder(participant_id: str) -> Path:
    return participants_dir() / participant_id


def template_path(filename: str) -> Path:
    bundled = bundle_dir() / "templates" / filename
    if bundled.exists():
        return bundled
    fallback = bundle_dir() / filename
    if fallback.exists():
        return fallback
    dev = install_dir() / "templates" / filename
    if dev.exists():
        return dev
    return bundled


def verify_templates() -> None:
    missing = [name for name in TEMPLATE_FILES if not template_path(name).exists()]
    if missing:
        names = ", ".join(missing)
        raise FileNotFoundError(f"Missing Word templates: {names}")


def ui_html_path() -> Path:
    bundled = bundle_dir() / UI_HTML
    if bundled.exists():
        return bundled
    return install_dir() / UI_HTML


def _seed_data_dir(target: Path) -> None:
    seed = bundle_dir() / "seed" / "demo_data"
    if seed.is_dir():
        shutil.copytree(seed, target, dirs_exist_ok=True)
        return
    from build_demo_documents import main as rebuild_demo

    rebuild_demo()


def _data_dir_needs_seed(target: Path) -> bool:
    if not state_path().exists():
        return True
    if not participants_dir().exists():
        return True
    try:
        state = json.loads(state_path().read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return True
    for pid in state.get("referrals", {}):
        if not participant_folder(pid).is_dir():
            return True
    return False


def ensure_data_dir() -> Path:
    """Create user data folder and seed demo content when missing or incomplete."""
    target = data_dir()
    target.mkdir(parents=True, exist_ok=True)
    participants_dir().mkdir(parents=True, exist_ok=True)
    inbox_dir().mkdir(parents=True, exist_ok=True)

    if _data_dir_needs_seed(target):
        _seed_data_dir(target)

    return target
