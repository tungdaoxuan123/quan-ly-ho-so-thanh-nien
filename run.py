#!/usr/bin/env python3
"""Entry point: puts src/ on the import path, then starts the app."""

import sys
from pathlib import Path

# Redirected Windows consoles can default to an encoding without Vietnamese.
for stream in (sys.stdout, sys.stderr):
    if stream is not None and hasattr(stream, "reconfigure"):
        stream.reconfigure(encoding="utf-8", errors="backslashreplace")

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

if __name__ == "__main__":
    if "--choose-workbook" in sys.argv[1:]:
        from quan_ly_ho_so.workbook.manager import native_workbook_dialog

        selected = native_workbook_dialog()
        if sys.stdout is not None:
            print(selected or "", end="")
    else:
        from quan_ly_ho_so.app import main
        main()
