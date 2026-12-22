"""Process lifecycle helpers: single-instance mutex, PID file, and graceful Waitress shutdown."""

from __future__ import annotations

import atexit
import logging
import os
import signal
import sys
import threading
from contextlib import contextmanager, nullcontext
from pathlib import Path
from typing import Optional
from uuid import NAMESPACE_URL, uuid5

from waitress.server import create_server
from werkzeug.serving import make_server
from werkzeug.wrappers import Response
from werkzeug.wsgi import ClosingIterator

from quan_ly_ho_so.version import APP_NAME

ERROR_ALREADY_EXISTS = 183
ERROR_ACCESS_DENIED = 5
ERROR_INVALID_PARAMETER = 87
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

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


def require_instance_lock() -> None:
    if not acquire_instance_lock():
        raise SystemExit(
            "Ứng dụng Quản lý hồ sơ thanh niên đang chạy. "
            "Hãy đóng cửa sổ ứng dụng hiện có trước khi mở lại."
        )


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


def _current_image():
    import win32api
    import win32process

    return Path(win32process.GetModuleFileNameEx(win32api.GetCurrentProcess(), 0))


def _shutdown_event_name(data_dir, image, pid):
    identity = f"{data_dir.resolve()}|{image.resolve()}|{pid}".casefold()
    return f"Global\\{APP_NAME}_Shutdown_{uuid5(NAMESPACE_URL, identity).hex}"


@contextmanager
def _closing_handle(handle):
    try:
        yield handle
    finally:
        handle.Close()


def _create_shutdown_event(data_dir):
    import pywintypes
    import win32api
    import win32con
    import win32event
    import win32security

    with _closing_handle(win32security.OpenProcessToken(win32api.GetCurrentProcess(), win32con.TOKEN_QUERY)) as token:
        user, _ = win32security.GetTokenInformation(token, win32security.TokenUser)
    user_sid = win32security.ConvertSidToStringSid(user)
    attributes = pywintypes.SECURITY_ATTRIBUTES()
    attributes.SECURITY_DESCRIPTOR = win32security.ConvertStringSecurityDescriptorToSecurityDescriptor(
        f"D:P(A;;GA;;;SY)(A;;GA;;;BA)(A;;GA;;;{user_sid})", win32security.SDDL_REVISION_1,
    )
    event_name = _shutdown_event_name(data_dir, _current_image(), os.getpid())
    event = win32event.CreateEvent(attributes, True, False, event_name)
    if win32api.GetLastError() == ERROR_ALREADY_EXISTS:
        event.Close()
        raise OSError("A shutdown event already exists for this instance.")
    return event


def request_shutdown(data_root, timeout_ms=30_000, expected_exe=None):
    """Request a local shutdown of the recorded instance and wait for process exit."""
    if sys.platform != "win32":
        return 1

    import pywintypes
    import win32api
    import win32event
    import win32process

    data_dir = Path(data_root) / "data"
    try:
        pid = int((data_dir / "server.pid").read_text(encoding="utf-8"))
        if not 0 < pid < 2**32 or pid == os.getpid():
            raise ValueError("Invalid process identifier.")
    except FileNotFoundError:
        return 0
    except (ValueError, OSError):
        logging.warning("Không xác định được phiên chạy. Hãy đóng ứng dụng trước khi nâng cấp.")
        return 1

    try:
        process = win32api.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION | win32event.SYNCHRONIZE, False, pid)
    except pywintypes.error as error:
        if error.winerror == ERROR_INVALID_PARAMETER:
            return 0
        logging.warning("Không kiểm tra được tiến trình đã ghi. Hãy đóng ứng dụng trước khi nâng cấp.")
        return 1

    try:
        with _closing_handle(process):
            image = Path(win32process.GetModuleFileNameEx(process, 0))
            expected_image = _current_image() if expected_exe is None else Path(expected_exe)
            if image.resolve() != expected_image.resolve():
                return 0  # A stale PID belongs to a different executable.
            with _closing_handle(win32event.OpenEvent(
                win32event.EVENT_MODIFY_STATE, False, _shutdown_event_name(data_dir, image, pid),
            )) as event:
                win32event.SetEvent(event)
            if win32event.WaitForSingleObject(process, timeout_ms) == win32event.WAIT_OBJECT_0:
                return 0
    except (OSError, pywintypes.error) as error:
        logging.warning("Không gửi được yêu cầu dừng ứng dụng (%s). Hãy đóng ứng dụng trước khi nâng cấp.", error)
        return 1
    logging.warning("Ứng dụng vẫn đang xử lý. Hãy đợi hoàn tất trước khi nâng cấp.")
    return 1


class _TrackedResponse(ClosingIterator):
    def __init__(self, iterable, finished):
        super().__init__(iterable)
        self._finished = finished

    def close(self):
        if self._finished is not None:
            finished, self._finished = self._finished, None
            try:
                super().close()
            finally:
                finished()


class _RequestDrain:
    """Reject new requests while started requests finish, including streamed responses."""

    def __init__(self, app):
        self._app = app
        self._condition = threading.Condition()
        self._active = 0
        self._closing = False

    def __call__(self, environ, start_response):
        with self._condition:
            if self._closing:
                return Response("Ứng dụng đang dừng. Hãy thử lại sau.", status=503)(environ, start_response)
            self._active += 1
        try:
            return _TrackedResponse(self._app(environ, start_response), self._request_finished)
        except BaseException:
            self._request_finished()
            raise

    def _request_finished(self):
        with self._condition:
            self._active -= 1
            self._condition.notify_all()

    def drain(self):
        with self._condition:
            self._closing = True
            self._condition.wait_for(lambda: self._active == 0)


def serve_with_graceful_shutdown(wsgi_app, host, port, data_dir, ssl_context=None):
    """Serve locally over Waitress or reuse the existing Werkzeug TLS server for LAN."""
    requests = _RequestDrain(wsgi_app)
    if ssl_context is None:
        server = create_server(requests, host=host, port=port)
        run, stop, close = server.run, server.close, server.close
    else:
        server = make_server(host, port, requests, threaded=True, ssl_context=ssl_context)
        run, stop, close = server.serve_forever, server.shutdown, server.server_close

    stopping = threading.Event()

    def stop_after_requests():
        requests.drain()
        stop()

    def _handle_shutdown(signum, _frame):
        if not stopping.is_set():
            stopping.set()
            threading.Thread(target=stop_after_requests, daemon=True).start()

    def await_shutdown_event(event, finished):
        import win32event

        if win32event.WaitForMultipleObjects([event, finished], False, win32event.INFINITE) == win32event.WAIT_OBJECT_0:
            _handle_shutdown(None, None)

    signals = {}
    for name in ("SIGINT", "SIGTERM", "SIGBREAK"):
        sig = getattr(signal, name, None)
        if sig is not None and threading.current_thread() is threading.main_thread():
            signals[sig] = signal.signal(sig, _handle_shutdown)

    try:
        event_context = _closing_handle(_create_shutdown_event(data_dir)) if sys.platform == "win32" else nullcontext()
        with event_context as event:
            if event is None:
                run()
                return
            import win32event

            with _closing_handle(win32event.CreateEvent(None, True, False, None)) as finished:
                watcher = threading.Thread(target=await_shutdown_event, args=(event, finished), daemon=True)
                watcher.start()
                try:
                    write_pid_file(data_dir)
                    run()
                finally:
                    win32event.SetEvent(finished)
                    watcher.join()
                    remove_pid_file()
    finally:
        close()
        for sig, handler in signals.items():
            signal.signal(sig, handler)
