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
    arguments = sys.argv[1:]
    if arguments and arguments[0] in {"--migrate-legacy", "--backup-data"}:
        import argparse
        import os

        parser = argparse.ArgumentParser(add_help=False)
        parser.add_argument("--data-root", type=Path, required=True)
        options, _ = parser.parse_known_args(arguments)
        os.environ["QLHS_DATA_DIR"] = str(options.data_root.resolve())

        from quan_ly_ho_so.migration import main

        raise SystemExit(main(arguments))
    if arguments and arguments[0] == "--stop-running":
        import argparse
        import os

        parser = argparse.ArgumentParser()
        parser.add_argument("--stop-running", action="store_true")
        parser.add_argument("--data-root", type=Path, required=True)
        parser.add_argument("--expected-exe", type=Path)
        options = parser.parse_args(arguments)
        os.environ["QLHS_DATA_DIR"] = str(options.data_root.resolve())

        from quan_ly_ho_so.utils.process import request_shutdown

        raise SystemExit(request_shutdown(options.data_root, expected_exe=options.expected_exe))
    if "--choose-workbook" in arguments:
        from quan_ly_ho_so.workbook.manager import native_workbook_dialog

        selected = native_workbook_dialog()
        if sys.stdout is not None:
            print(selected or "", end="")
    else:
        from quan_ly_ho_so.utils.process import require_instance_lock

        require_instance_lock()

        from quan_ly_ho_so.app import main
        main()
