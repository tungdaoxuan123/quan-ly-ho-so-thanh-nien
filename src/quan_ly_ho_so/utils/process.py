"""Process lifecycle helpers: single-instance mutex, PID file, and graceful Waitress shutdown."""

from __future__ import annotations

import atexit
import logging
import os
import signal
import sys
from pathlib import Path
from typing import Any, Optional

from waitress.server import create_server

from quan_ly_ho_so.version import APP_NAME

ERROR_ALREADY_EXISTS = 183
ERROR_ACCESS_DENIED = 5

_mutex_handle: Optional[int] = None
_pid_file_path: Optional[Path] = None


def acquire_instance_lock(mutex_name: Optional[str] = None) -> bool:
    """Acquire a Windows named mutex to prevent multiple server instances running at once.

    Returns True if this process owns the lock (or on non-Windows platforms / when
    QLHS_ALLOW_MULTIPLE_INSTANCES=1 is set), False if another instance is already running.
    """
    global _mutex_handle
    if os.environ.get("QLHS_ALLOW_MULTIPLE_INSTANCES", "").strip().lower() in ("1", "true", "yes"):
        return True
    if sys.platform != "win32":
        return True
    if _mutex_handle is not None:
        return True

    import ctypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p]
    kernel32.CreateMutexW.restype = ctypes.c_void_p
    kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
    kernel32.CloseHandle.restype = ctypes.c_bool

    base_name = mutex_name or f"{APP_NAME}_SingleInstance"
    candidates = [f"Global\\{base_name}", f"Local\\{base_name}"]

    for name in candidates:
        ctypes.set_last_error(0)
        handle = kernel32.CreateMutexW(None, False, name)
        last_error = ctypes.get_last_error()
        if not handle:
            if last_error == ERROR_ACCESS_DENIED:
                continue
            logging.warning("Could not create instance mutex %s (err=%s)", name, last_error)
            return True
        if last_error == ERROR_ALREADY_EXISTS:
            kernel32.CloseHandle(handle)
            return False
        _mutex_handle = int(handle)
        atexit.register(release_instance_lock)
        return True

    return True


def release_instance_lock() -> None:
    """Release the Windows named mutex if held by this process."""
    global _mutex_handle
    if _mutex_handle is None:
        return
    handle = _mutex_handle
    _mutex_handle = None
    if sys.platform == "win32":
        try:
            import ctypes

            kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
            kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
            kernel32.CloseHandle.restype = ctypes.c_bool
            kernel32.CloseHandle(ctypes.c_void_p(handle))
        except Exception:
            pass


def write_pid_file(data_dir: Path) -> Optional[Path]:
    """Write the current process PID to `<data_dir>/server.pid` and clean it up on exit."""
    global _pid_file_path
    try:
        data_dir.mkdir(parents=True, exist_ok=True)
        pid_file = data_dir / "server.pid"
        pid_file.write_text(str(os.getpid()), encoding="utf-8")
        _pid_file_path = pid_file
        atexit.register(remove_pid_file)
        return pid_file
    except OSError as error:
        logging.warning("Could not write PID file in %s: %s", data_dir, error)
        return None


def remove_pid_file() -> None:
    """Remove the PID file created by this process."""
    global _pid_file_path
    if _pid_file_path is None:
        return
    path = _pid_file_path
    _pid_file_path = None
    try:
        if path.is_file() and path.read_text(encoding="utf-8").strip() == str(os.getpid()):
            path.unlink(missing_ok=True)
    except OSError:
        pass


def serve_with_graceful_shutdown(wsgi_app: Any, host: str, port: int) -> None:
    """Run Waitress with clean signal handling so upgrades stop the server promptly."""
    server = create_server(wsgi_app, host=host, port=port)

    def _handle_shutdown(signum, _frame):
        logging.info("Đang dừng máy chủ (tín hiệu %s)...", signum)
        try:
            server.close()
        except Exception:
            pass

    for sig_name in ("SIGINT", "SIGTERM", "SIGBREAK"):
        sig = getattr(signal, sig_name, None)
        if sig is not None:
            try:
                signal.signal(sig, _handle_shutdown)
            except (OSError, ValueError):
                pass

    try:
        server.run()
    except (KeyboardInterrupt, SystemExit):
        logging.info("Máy chủ đã dừng.")
    finally:
        try:
            server.close()
        except Exception:
            pass
