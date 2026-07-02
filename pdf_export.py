"""Cross-platform Word document to PDF export."""

from __future__ import annotations

import platform
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
from pathlib import Path
from typing import Callable, TypeVar

T = TypeVar("T")

_com_local = threading.local()
_word_call_queue: queue.Queue | None = None
_word_worker_guard = threading.Lock()


from app_paths import is_frozen


def is_windows() -> bool:
    return sys.platform == "win32"


def is_macos() -> bool:
    return sys.platform == "darwin"


def ensure_windows_com() -> None:
    """Initialize COM once per thread before any Word automation."""
    if not is_windows():
        return
    if getattr(_com_local, "ready", False):
        return
    import pythoncom  # type: ignore

    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    _com_local.ready = True


def quit_word_application(word_app) -> None:
    """Close documents and quit a hidden Word instance opened by this app."""
    if word_app is None:
        return
    try:
        docs = word_app.Documents
        count = int(docs.Count)
        for index in range(count, 0, -1):
            try:
                docs.Item(index).Close(SaveChanges=False)
            except Exception:
                pass
    except Exception:
        pass
    try:
        word_app.Quit()
    except Exception:
        pass


def _word_worker_loop() -> None:
    ensure_windows_com()
    assert _word_call_queue is not None
    while True:
        item = _word_call_queue.get()
        if item is None:
            break
        func, args, kwargs, done, slot = item
        try:
            slot["result"] = func(*args, **kwargs)
            slot["error"] = None
        except Exception as exc:
            slot["result"] = None
            slot["error"] = exc
        finally:
            done.set()


def _ensure_word_worker() -> queue.Queue:
    global _word_call_queue
    if _word_call_queue is not None:
        return _word_call_queue
    with _word_worker_guard:
        if _word_call_queue is None:
            _word_call_queue = queue.Queue()
            thread = threading.Thread(
                target=_word_worker_loop,
                name="otipaymsowin-word",
                daemon=True,
            )
            thread.start()
    return _word_call_queue


def run_in_word_thread(func: Callable[..., T], /, *args, **kwargs) -> T:
    """Run Word/COM work on a single dedicated STA thread."""
    if not is_windows():
        return func(*args, **kwargs)

    call_queue = _ensure_word_worker()
    done = threading.Event()
    slot: dict = {}
    call_queue.put((func, args, kwargs, done, slot))
    if not done.wait(timeout=300):
        raise TimeoutError("Word export timed out after 5 minutes.")
    if slot.get("error") is not None:
        raise slot["error"]
    return slot["result"]


def _docx_to_pdf_mac_word(docx_path: Path, pdf_path: Path) -> tuple[bool, str | None]:
    """Export PDF via Microsoft Word for Mac (AppleScript)."""
    docx_path = docx_path.resolve()
    pdf_path = pdf_path.resolve()
    if not docx_path.exists():
        return False, f"Word file not found: {docx_path.name}"

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except OSError as exc:
            return False, f"Close the open PDF ({pdf_path.name}) and try again."

    docx_posix = str(docx_path).replace('"', '\\"')
    pdf_posix = str(pdf_path).replace('"', '\\"')
    script = f'''
tell application "Microsoft Word"
  set theDoc to open POSIX file "{docx_posix}"
  save as theDoc file name "{pdf_posix}" file format format PDF
  close theDoc saving no
end tell
'''
    try:
        result = subprocess.run(
            ["osascript", "-e", script],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
        if result.returncode != 0:
            detail = (result.stderr or result.stdout or "").strip()
            return False, detail or "Microsoft Word for Mac could not export the PDF."
        if not pdf_path.exists() or pdf_path.stat().st_size == 0:
            return False, "Word did not produce a PDF — is Microsoft Word for Mac installed?"
        return True, None
    except FileNotFoundError:
        return False, "AppleScript is not available on this Mac."
    except subprocess.TimeoutExpired:
        return False, "Word PDF export timed out — close Word and try again."
    except Exception as exc:
        return False, str(exc).strip() or exc.__class__.__name__


def _docx_to_pdf_windows_powershell(
    docx_path: Path, pdf_path: Path
) -> tuple[bool, str | None]:
    """Export PDF via Word in a separate PowerShell process (reliable in PyInstaller)."""
    docx_path = docx_path.resolve()
    pdf_path = pdf_path.resolve()
    if not docx_path.exists():
        return False, f"Word file not found: {docx_path.name}"

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except OSError:
            return False, f"Close the open PDF ({pdf_path.name}) and try again."

    docx_ps = str(docx_path).replace("'", "''")
    pdf_ps = str(pdf_path).replace("'", "''")
    script = f"""
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {{
  $doc = $word.Documents.Open('{docx_ps}')
  $doc.SaveAs([ref]'{pdf_ps}', [ref]17)
  $doc.Close([ref]0)
}} finally {{
  $word.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}}
"""
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
            capture_output=True,
            text=True,
            timeout=180,
            check=False,
        )
        if result.returncode != 0:
            detail = (result.stderr or result.stdout or "").strip()
            return False, detail or "Microsoft Word could not export the PDF."
        if not pdf_path.exists() or pdf_path.stat().st_size == 0:
            return False, "Word did not produce a PDF — is Microsoft Word installed?"
        return True, None
    except subprocess.TimeoutExpired:
        return False, "Word PDF export timed out — close Word and try again."
    except Exception as exc:
        return False, str(exc).strip() or exc.__class__.__name__


def docx_to_pdf_with_error(
    docx_path: Path, pdf_path: Path, *, word=None
) -> tuple[bool, str | None]:
    """Return (success, error_message)."""
    if is_macos():
        return _docx_to_pdf_mac_word(docx_path, pdf_path)
    if not is_windows():
        return False, f"PDF export is not supported on {platform.system()}."
    if word is None and is_frozen():
        return _docx_to_pdf_windows_powershell(docx_path, pdf_path)
    ok, err = _docx_to_pdf_windows(docx_path, pdf_path, word=word)
    if ok or word is not None:
        return ok, err
    return _docx_to_pdf_windows_powershell(docx_path, pdf_path)


def _docx_to_pdf_windows(
    docx_path: Path, pdf_path: Path, *, word=None
) -> tuple[bool, str | None]:
    docx_path = docx_path.resolve()
    pdf_path = pdf_path.resolve()
    if not docx_path.exists():
        return False, f"Word file not found: {docx_path.name}"

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except OSError as exc:
            return False, f"Close the open PDF ({pdf_path.name}) and try again."

    owned_word = word is None
    temp_docx: Path | None = None
    doc = None
    word_app = word
    try:
        ensure_windows_com()
        import win32com.client  # type: ignore

        if word_app is None:
            try:
                word_app = win32com.client.DispatchEx("Word.Application")
            except Exception:
                word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as handle:
            temp_docx = Path(handle.name)
        shutil.copy2(docx_path, temp_docx)

        doc = word_app.Documents.Open(
            str(temp_docx),
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        doc.SaveAs2(str(pdf_path), FileFormat=17)
        doc.Close(SaveChanges=False)
        doc = None

        if not pdf_path.exists() or pdf_path.stat().st_size == 0:
            return False, "Word did not produce a PDF — try closing Word and saving again."
        return True, None
    except Exception as exc:
        return False, str(exc).strip() or exc.__class__.__name__
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if temp_docx is not None:
            try:
                temp_docx.unlink(missing_ok=True)
            except OSError:
                pass
        if owned_word and word_app is not None:
            quit_word_application(word_app)
