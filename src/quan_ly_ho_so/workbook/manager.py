"""High-level workbook lifecycle: persisted settings, load/refresh, file picker."""

import json
import logging
from pathlib import Path

from quan_ly_ho_so.config import DEFAULT_OUTPUT_NAME
from quan_ly_ho_so.state import settings_path, state, state_lock
from quan_ly_ho_so.word.export import cleanup_expired_docx
from quan_ly_ho_so.workbook.cache import (
    cached_workbook_info,
    file_signature,
    sync_workbook_to_database,
    validate_workbook_path,
)


def save_settings(path):
    target = settings_path()
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        settings = json.loads(target.read_text(encoding="utf-8")) if target.exists() else {}
        settings["workbook"] = str(path)
        target.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8")
    except (OSError, ValueError, TypeError) as error:
        logging.warning("Could not save settings: %s", error)


def load_saved_workbook():
    target = settings_path()
    try:
        saved = json.loads(target.read_text(encoding="utf-8")).get("workbook")
    except FileNotFoundError:
        return False
    except (OSError, ValueError) as error:
        logging.warning("Could not read settings: %s", error)
        return False
    if not saved:
        return False
    try:
        set_workbook(Path(saved), persist=False)
    except Exception as error:
        logging.exception("Could not load saved workbook: %s", error)
        state["error"] = str(error)
        return False
    return True


def set_workbook(path, persist=True):
    path = validate_workbook_path(path)
    signature = file_signature(path)
    cached = cached_workbook_info(path, signature)
    if cached is None:
        sheet, headers, record_count, signature, loaded_at = sync_workbook_to_database(path)
    else:
        sheet, headers, record_count, loaded_at = cached
    with state_lock:
        state.update(
            workbook=path,
            sheet=sheet,
            headers=headers,
            record_count=record_count,
            signature=signature,
            loaded_at=loaded_at,
            error=None,
            last_output_dir=None,
        )
    if persist:
        save_settings(path)
    cleanup_expired_docx(path.parent / DEFAULT_OUTPUT_NAME)


def refresh_state(force=False):
    with state_lock:
        path = state["workbook"]
        previous = state["signature"]
    if path is None:
        return False
    try:
        current = file_signature(path)
    except OSError as error:
        state["error"] = f"Không thể đọc tệp Excel: {error}"
        return False
    if not force and previous == current:
        return False
    try:
        sheet, headers, record_count, current, loaded_at = sync_workbook_to_database(path)
    except Exception as error:
        logging.exception("Could not refresh workbook: %s", error)
        state["error"] = f"Không thể làm mới tệp Excel: {error}"
        return False
    with state_lock:
        state.update(
            sheet=sheet,
            headers=headers,
            record_count=record_count,
            signature=current,
            loaded_at=loaded_at,
            error=None,
        )
    return True


def native_workbook_dialog():
    try:
        # Use the Windows common dialog on the calling thread to avoid relaunching the EXE.
        import pywintypes
        import win32con
        import win32gui

        try:
            selected, _, _ = win32gui.GetOpenFileNameW(
                hwndOwner=win32gui.GetForegroundWindow(),
                Title="Chọn tệp Excel",
                Filter="Tệp Excel (*.xlsx;*.xlsm)\0*.xlsx;*.xlsm\0Tất cả tệp\0*.*\0\0",
                Flags=(win32con.OFN_EXPLORER | win32con.OFN_FILEMUSTEXIST
                       | win32con.OFN_PATHMUSTEXIST | win32con.OFN_NOCHANGEDIR),
            )
        except pywintypes.error as error:
            if error.winerror == 0:  # User cancelled the dialog.
                return None
            raise
        return Path(selected) if selected else None
    except Exception as error:
        logging.exception("Native file dialog failed: %s", error)
        return None
