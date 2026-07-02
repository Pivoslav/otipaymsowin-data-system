"""PyInstaller runtime hook: initialize COM before any win32com import (Windows)."""

import sys

if sys.platform == "win32":
    try:
        import pythoncom  # type: ignore

        pythoncom.CoInitialize()
    except Exception:
        pass
