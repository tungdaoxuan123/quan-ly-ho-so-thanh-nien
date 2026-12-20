"""Colorful, zero-dependency terminal logging and startup banner helpers."""

from __future__ import annotations

import logging
import os
import re
import sys
from datetime import datetime
from typing import Any, Mapping, Optional, TextIO

ANSI_ESCAPE_RE = re.compile(r"\x1b\[[0-9;]*m")
URL_RE = re.compile(r"https?://[^\s)\]>\"']+")

# Standard ANSI SGR sequences
RESET = "\x1b[0m"
BOLD = "\x1b[1m"
DIM = "\x1b[2m"
UNDERLINE = "\x1b[4m"

RED = "\x1b[31m"
GREEN = "\x1b[32m"
YELLOW = "\x1b[33m"
BLUE = "\x1b[34m"
MAGENTA = "\x1b[35m"
CYAN = "\x1b[36m"
WHITE = "\x1b[37m"
GRAY = "\x1b[90m"

BRIGHT_RED = "\x1b[91m"
BRIGHT_GREEN = "\x1b[92m"
BRIGHT_YELLOW = "\x1b[93m"
BRIGHT_BLUE = "\x1b[94m"
BRIGHT_MAGENTA = "\x1b[95m"
BRIGHT_CYAN = "\x1b[96m"
BRIGHT_WHITE = "\x1b[97m"

BG_RED_WHITE = "\x1b[41;97;1m"

_TRUTHY = {"1", "true", "yes", "on", "always"}
_FALSY = {"0", "false", "no", "off", "never"}


def strip_ansi(text: str) -> str:
    """Remove ANSI SGR escape codes from text."""
    return ANSI_ESCAPE_RE.sub("", text)


def _style(text: str, *codes: str, use_color: bool) -> str:
    if not use_color or not codes:
        return text
    return f"{''.join(codes)}{text}{RESET}"


def _enable_windows_ansi(stream: Any) -> bool:
    """Enable Virtual Terminal Processing on Windows consoles so ANSI codes render."""
    if sys.platform != "win32":
        return True
    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32
        std_handle_id = -12 if stream is sys.stderr else -11
        handle = kernel32.GetStdHandle(std_handle_id)
        if handle in (0, -1):
            return False
        mode = ctypes.c_uint32()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False
        enable_vt = 0x0004
        if mode.value & enable_vt:
            return True
        return bool(kernel32.SetConsoleMode(handle, mode.value | enable_vt))
    except Exception:
        return False


def supports_color(stream: Any = None) -> bool:
    """Return True if ANSI colors should be emitted to ``stream``."""
    target = sys.stderr if stream is None else stream

    override = os.environ.get("QLHS_LOG_COLOR", "").strip().lower()
    if override in _TRUTHY:
        _enable_windows_ansi(target)
        return True
    if override in _FALSY:
        return False

    if os.environ.get("NO_COLOR", "") != "":
        return False

    force = os.environ.get("FORCE_COLOR", "").strip().lower()
    if force and force not in _FALSY:
        _enable_windows_ansi(target)
        return True

    isatty = getattr(target, "isatty", None)
    if not callable(isatty) or not isatty():
        return False

    if sys.platform == "win32":
        vt_ok = _enable_windows_ansi(target)
        if vt_ok:
            return True
        return bool(
            os.environ.get("WT_SESSION")
            or os.environ.get("TERM_PROGRAM") == "vscode"
            or os.environ.get("ANSICON")
            or os.environ.get("ConEmuANSI") == "ON"
            or (os.environ.get("TERM") and os.environ.get("TERM") != "dumb")
        )

    return os.environ.get("TERM", "").lower() != "dumb"


def supports_unicode(stream: Any = None) -> bool:
    """Return True if ``stream`` can safely encode UTF-8 box-drawing characters."""
    target = sys.stderr if stream is None else stream
    encoding = (getattr(target, "encoding", None) or "").lower()
    return "utf" in encoding


def _source_tag(logger_name: str) -> str:
    """Map verbose Python logger names to concise, readable console tags."""
    if not logger_name or logger_name in ("root", "quan_ly_ho_so", "quan_ly_ho_so.app"):
        return "app"
    if logger_name.startswith("quan_ly_ho_so.blueprints."):
        return logger_name.split(".")[-1][:10]
    if logger_name.startswith("quan_ly_ho_so.services."):
        return logger_name.split(".")[-1][:10]
    if logger_name.startswith("quan_ly_ho_so."):
        parts = logger_name.split(".")
        return parts[1][:10]
    if logger_name.startswith("waitress"):
        return "waitress"
    if logger_name.startswith("werkzeug"):
        return "werkzeug"
    return logger_name.split(".")[-1][:10]


def _highlight_urls(text: str, use_color: bool) -> str:
    if not use_color or "http" not in text:
        return text
    return URL_RE.sub(lambda m: f"{BRIGHT_CYAN}{UNDERLINE}{m.group(0)}{RESET}", text)


def format_http_access_log(
    method: str,
    status: int,
    duration_ms: float,
    user: str,
    ip: str,
    path: str,
    *,
    use_color: bool = True,
) -> str:
    """Format the body of an HTTP access log line with color-coded method, status, and latency."""
    method_upper = (method or "GET").upper()
    method_padded = f"{method_upper:<6}"
    if method_upper == "GET":
        method_str = _style(method_padded, BOLD, BRIGHT_CYAN, use_color=use_color)
    elif method_upper == "POST":
        method_str = _style(method_padded, BOLD, BRIGHT_GREEN, use_color=use_color)
    elif method_upper in ("PUT", "PATCH"):
        method_str = _style(method_padded, BOLD, BRIGHT_YELLOW, use_color=use_color)
    elif method_upper == "DELETE":
        method_str = _style(method_padded, BOLD, BRIGHT_RED, use_color=use_color)
    else:
        method_str = _style(method_padded, BOLD, WHITE, use_color=use_color)

    status_text = f"{int(status):>3}"
    if status >= 500:
        status_str = _style(status_text, BG_RED_WHITE, use_color=use_color)
    elif status >= 400:
        status_str = _style(status_text, BOLD, BRIGHT_YELLOW, use_color=use_color)
    elif status >= 300:
        status_str = _style(status_text, BRIGHT_CYAN, use_color=use_color)
    else:
        status_str = _style(status_text, BOLD, BRIGHT_GREEN, use_color=use_color)

    ms_val = max(0, int(round(duration_ms)))
    ms_text = f"{ms_val:>4}ms"
    if ms_val >= 500:
        ms_str = _style(ms_text, BRIGHT_RED, use_color=use_color)
    elif ms_val >= 100:
        ms_str = _style(ms_text, YELLOW, use_color=use_color)
    else:
        ms_str = _style(ms_text, DIM, GREEN, use_color=use_color)

    if user and user != "guest":
        actor_raw = f"@{user}"
        actor_str = _style(f"{actor_raw:<10}", MAGENTA, use_color=use_color)
    else:
        actor_str = _style(f"{'guest':<10}", GRAY, use_color=use_color)

    ip_str = _style(f"{(ip or '-'):<15}", DIM, use_color=use_color)
    path_str = _style(path or "/", BRIGHT_WHITE if status < 400 else WHITE, use_color=use_color)

    return f"{method_str} {status_str} {ms_str}  {actor_str} {ip_str} {path_str}"


class ColoredLogFormatter(logging.Formatter):
    """Readable, color-coded console log formatter with plain-text fallback."""

    LEVEL_BADGES = {
        logging.DEBUG: ("DEBUG", (DIM, CYAN)),
        logging.INFO: ("INFO ", (BOLD, BRIGHT_CYAN)),
        logging.WARNING: ("WARN ", (BOLD, BRIGHT_YELLOW)),
        logging.ERROR: ("ERROR", (BOLD, BRIGHT_RED)),
        logging.CRITICAL: ("CRIT ", (BG_RED_WHITE,)),
    }

    def __init__(self, *, use_color: Optional[bool] = None, stream: Any = None) -> None:
        super().__init__()
        self._stream = stream
        self._use_color_override = use_color

    @property
    def use_color(self) -> bool:
        if self._use_color_override is not None:
            return self._use_color_override
        return supports_color(self._stream)

    def format(self, record: logging.LogRecord) -> str:
        color = self.use_color
        timestamp = datetime.fromtimestamp(record.created).strftime("%H:%M:%S")
        ts_str = _style(timestamp, GRAY, use_color=color)

        http_data = getattr(record, "http_log", None)
        if isinstance(http_data, Mapping):
            badge = _style("HTTP ", BOLD, BRIGHT_BLUE, use_color=color)
            body = format_http_access_log(
                method=str(http_data.get("method", "GET")),
                status=int(http_data.get("status", 200)),
                duration_ms=float(http_data.get("duration_ms", 0.0)),
                user=str(http_data.get("user", "guest")),
                ip=str(http_data.get("ip", "-")),
                path=str(http_data.get("path", "/")),
                use_color=color,
            )
            return f"{ts_str}  {badge}  {body}"

        label, level_codes = self.LEVEL_BADGES.get(
            record.levelno, (f"{record.levelname[:5]:<5}", (WHITE,))
        )
        badge = _style(label, *level_codes, use_color=color)

        tag_raw = f"[{_source_tag(record.name)}]"
        tag_str = _style(f"{tag_raw:<10}", DIM, use_color=color)

        message = record.getMessage()
        if record.levelno >= logging.ERROR:
            msg_str = _style(message, BRIGHT_RED, use_color=color)
        elif record.levelno == logging.WARNING:
            msg_str = _style(message, YELLOW, use_color=color)
        else:
            msg_str = _highlight_urls(message, color)

        formatted = f"{ts_str}  {badge}  {tag_str} {msg_str}"

        if record.exc_info:
            exc_text = self.formatException(record.exc_info)
            if color:
                exc_lines = exc_text.splitlines()
                colored_lines = []
                for idx, line in enumerate(exc_lines):
                    if idx == len(exc_lines) - 1:
                        colored_lines.append(_style(line, BOLD, BRIGHT_RED, use_color=True))
                    else:
                        colored_lines.append(_style(line, DIM, RED, use_color=True))
                exc_text = "\n".join(colored_lines)
            formatted = f"{formatted}\n{exc_text}"

        return formatted


def _resolve_log_level(level: Optional[int | str] = None) -> int:
    if isinstance(level, int):
        return level
    if isinstance(level, str) and level.strip():
        return getattr(logging, level.strip().upper(), logging.INFO)
    env_level = os.environ.get("QLHS_LOG_LEVEL", "").strip().upper()
    if env_level:
        return getattr(logging, env_level, logging.INFO)
    if os.environ.get("FLASK_DEBUG", "0").strip().lower() in ("1", "true", "yes"):
        return logging.DEBUG
    return logging.INFO


def setup_logging(
    level: Optional[int | str] = None,
    stream: Optional[TextIO] = None,
    *,
    use_color: Optional[bool] = None,
) -> logging.Logger:
    """Configure the root logger with ``ColoredLogFormatter`` (idempotent and assertLogs-safe)."""
    target_stream = sys.stderr if stream is None else stream
    resolved_level = _resolve_log_level(level)

    root = logging.getLogger()
    root.setLevel(resolved_level)

    formatter = ColoredLogFormatter(use_color=use_color, stream=target_stream)

    existing = None
    for handler in list(root.handlers):
        if getattr(handler, "_qlhs_console_handler", False):
            existing = handler
        elif type(handler) is logging.StreamHandler:
            # Replace plain default StreamHandlers (e.g. from basicConfig) without
            # touching unittest._CapturingHandler or custom file handlers.
            root.removeHandler(handler)

    if existing is not None:
        existing.setStream(target_stream)
        existing.setLevel(resolved_level)
        existing.setFormatter(formatter)
    else:
        handler = logging.StreamHandler(target_stream)
        handler._qlhs_console_handler = True  # type: ignore[attr-defined]
        handler.setLevel(resolved_level)
        handler.setFormatter(formatter)
        root.addHandler(handler)

    return root


def print_startup_banner(
    *,
    host: str,
    port: int,
    mode: str,
    engine: str,
    debug: bool = False,
    lan_ip: Optional[str] = None,
    workbook_name: Optional[str] = None,
    record_count: Optional[int] = None,
    stream: Optional[TextIO] = None,
    use_color: Optional[bool] = None,
    use_unicode: Optional[bool] = None,
) -> None:
    """Print a compact, colorful startup summary box to the console."""
    target = sys.stderr if stream is None else stream
    if target is None:
        return
    color = supports_color(target) if use_color is None else use_color
    unicode_ok = supports_unicode(target) if use_unicode is None else use_unicode

    mode_upper = mode.upper()
    if mode_upper == "ONLINE":
        mode_badge = _style("ONLINE MODE", BOLD, BRIGHT_MAGENTA, use_color=color)
    elif mode_upper == "LAN":
        mode_badge = _style("LAN MODE", BOLD, BRIGHT_GREEN, use_color=color)
    else:
        mode_badge = _style("LOCAL MODE", BOLD, BRIGHT_CYAN, use_color=color)

    sep_dot = " · " if unicode_ok else " | "
    title_parts = [
        _style("Quản lý hồ sơ thanh niên", BOLD, BRIGHT_WHITE, use_color=color),
        mode_badge,
        _style(engine, DIM, WHITE, use_color=color),
    ]
    if debug:
        title_parts.append(_style("DEBUG", BOLD, BRIGHT_YELLOW, use_color=color))
    header_line = _style(sep_dot, GRAY, use_color=color).join(title_parts)

    rows: list[str] = []
    local_host = "127.0.0.1" if host in ("0.0.0.0", "::", "") else host
    local_url = f"http://{local_host}:{port}"
    rows.append(
        f"{_style('Local   :', DIM, WHITE, use_color=color)} "
        f"{_style(local_url, BRIGHT_CYAN, UNDERLINE, use_color=color)}"
    )

    if lan_ip and not lan_ip.startswith("<"):
        ip_url = f"http://{lan_ip}:{port}"
        rows.append(
            f"{_style('LAN     :', DIM, WHITE, use_color=color)} "
            f"{_style(ip_url, BRIGHT_CYAN, UNDERLINE, use_color=color)}"
        )

    if workbook_name:
        count_suffix = ""
        if record_count is not None:
            count_suffix = " " + _style(f"({record_count} hồ sơ)", BRIGHT_GREEN, use_color=color)
        rows.append(
            f"{_style('Workbook:', DIM, WHITE, use_color=color)} "
            f"{_style(workbook_name, WHITE, use_color=color)}{count_suffix}"
        )
    else:
        rows.append(
            f"{_style('Workbook:', DIM, WHITE, use_color=color)} "
            f"{_style('Chưa chọn file Excel', YELLOW, use_color=color)}"
        )

    all_lines = [header_line, *rows]
    inner_width = max(62, *(len(strip_ansi(line)) for line in all_lines))

    if unicode_ok:
        tl, tr, bl, br, h, v, ml, mr = "╭", "╮", "╰", "╯", "─", "│", "├", "┤"
    else:
        tl, tr, bl, br, h, v, ml, mr = "+", "+", "+", "+", "-", "|", "+", "+"

    border = lambda text: _style(text, BLUE, use_color=color)

    def _box_row(content: str) -> str:
        pad = inner_width - len(strip_ansi(content))
        return f"{border(v)}  {content}{' ' * pad}  {border(v)}"

    bar = h * (inner_width + 4)
    lines = [
        "",
        border(f"{tl}{bar}{tr}"),
        _box_row(header_line),
        border(f"{ml}{bar}{mr}"),
        *(_box_row(row) for row in rows),
        border(f"{bl}{bar}{br}"),
        "",
    ]
    target.write("\n".join(lines))
    target.flush()
