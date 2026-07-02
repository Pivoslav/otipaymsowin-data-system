# -*- coding: utf-8 -*-
"""Entry point for the packaged Otipaymsowin desktop app."""

from __future__ import annotations

import sys

if sys.platform == "win32":
    try:
        import pythoncom  # type: ignore

        pythoncom.CoInitialize()
    except Exception:
        pass

import webbrowser
from threading import Timer

from app_paths import APP_PORT, APP_NAME, ensure_data_dir, is_frozen, verify_templates
from pdf_export import ensure_windows_com, is_macos, is_windows


def _open_browser() -> None:
    webbrowser.open(f"http://127.0.0.1:{APP_PORT}/")


def main() -> int:
    ensure_data_dir()
    verify_templates()

    if is_frozen():
        print(f"{APP_NAME} Reintegration Centre — Data System")
        print(f"Opening http://127.0.0.1:{APP_PORT}/ in your browser.")
        print("Close this window to stop the app.")
        if is_windows():
            print("PDF export requires Microsoft Word on this PC.")
        elif is_macos():
            print("PDF export requires Microsoft Word for Mac.")
        else:
            print("PDF export requires Microsoft Word on Windows or macOS.")
    else:
        print(f"{APP_NAME} demo running at http://127.0.0.1:{APP_PORT}")
        if is_windows():
            print("Form editors save to Word templates and export PDFs via Microsoft Word")
        elif is_macos():
            print("Form editors save to Word templates and export PDFs via Microsoft Word for Mac")
        else:
            print("Form editors save Word templates; PDF export needs Windows or macOS with Word")

    Timer(1.0, _open_browser).start()

    if is_windows():
        ensure_windows_com()

    from serve_demo import app

    # Single-user desktop app: one request thread keeps Word COM on the main thread.
    app.run(
        host="127.0.0.1",
        port=APP_PORT,
        debug=False,
        use_reloader=False,
        threaded=False,
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
