"""Unit tests for colorful terminal logging, HTTP access logs, and startup banner."""

from __future__ import annotations

import io
import logging
import os
import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from quan_ly_ho_so import create_app
from quan_ly_ho_so.utils.console_log import (
    ANSI_ESCAPE_RE,
    ColoredLogFormatter,
    format_http_access_log,
    print_startup_banner,
    setup_logging,
    strip_ansi,
    supports_color,
)


class _DummyTTY(io.StringIO):
    def __init__(self, tty: bool = True, encoding: str = "utf-8") -> None:
        super().__init__()
        self._tty = tty
        self._encoding = encoding

    @property
    def encoding(self) -> str:
        return self._encoding

    def isatty(self) -> bool:
        return self._tty


class ConsoleLogTests(unittest.TestCase):
    def setUp(self) -> None:
        self._env_backup = {
            key: os.environ.get(key)
            for key in ("NO_COLOR", "FORCE_COLOR", "QLHS_LOG_COLOR", "QLHS_LOG_LEVEL", "FLASK_DEBUG")
        }
        for key in self._env_backup:
            os.environ.pop(key, None)

    def tearDown(self) -> None:
        for key, value in self._env_backup.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
        setup_logging(level=logging.INFO)

    def test_supports_color_respects_env_and_tty(self) -> None:
        non_tty = _DummyTTY(tty=False)
        self.assertFalse(supports_color(non_tty))

        os.environ["QLHS_LOG_COLOR"] = "1"
        self.assertTrue(supports_color(non_tty))

        os.environ["QLHS_LOG_COLOR"] = "0"
        self.assertFalse(supports_color(_DummyTTY(tty=True)))

        os.environ.pop("QLHS_LOG_COLOR")
        os.environ["NO_COLOR"] = "1"
        self.assertFalse(supports_color(_DummyTTY(tty=True)))

        os.environ.pop("NO_COLOR")
        os.environ["FORCE_COLOR"] = "1"
        self.assertTrue(supports_color(non_tty))

    def test_colored_formatter_levels_urls_and_plain_fallback(self) -> None:
        record = logging.LogRecord(
            name="quan_ly_ho_so.workbook.cache",
            level=logging.INFO,
            pathname=__file__,
            lineno=1,
            msg="Open http://127.0.0.1:3000 now",
            args=(),
            exc_info=None,
        )

        colored = ColoredLogFormatter(use_color=True).format(record)
        self.assertRegex(colored, ANSI_ESCAPE_RE)
        plain_from_colored = strip_ansi(colored)
        self.assertRegex(plain_from_colored, r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}  ")
        self.assertIn("INFO", plain_from_colored)
        self.assertIn("[workbook]", plain_from_colored)
        self.assertIn("http://127.0.0.1:3000", plain_from_colored)

        plain = ColoredLogFormatter(use_color=False).format(record)
        self.assertNotRegex(plain, ANSI_ESCAPE_RE)
        self.assertEqual(plain, plain_from_colored)

    def test_colored_formatter_formats_exception_traceback(self) -> None:
        try:
            raise ValueError("boom")
        except ValueError:
            exc_info = sys.exc_info()

        record = logging.LogRecord(
            name="quan_ly_ho_so.blueprints.exports",
            level=logging.ERROR,
            pathname=__file__,
            lineno=1,
            msg="Export failed",
            args=(),
            exc_info=exc_info,
        )
        colored = ColoredLogFormatter(use_color=True).format(record)
        self.assertRegex(colored, ANSI_ESCAPE_RE)
        stripped = strip_ansi(colored)
        self.assertIn("ERROR", stripped)
        self.assertIn("[exports]", stripped)
        self.assertIn("ValueError: boom", stripped)

    def test_http_access_log_formatting(self) -> None:
        colored = format_http_access_log(
            method="POST",
            status=201,
            duration_ms=42.4,
            user="admin",
            path="/records/new",
            use_color=True,
        )
        self.assertRegex(colored, ANSI_ESCAPE_RE)
        plain = strip_ansi(colored)
        self.assertIn("POST", plain)
        self.assertIn("201", plain)
        self.assertIn("42ms", plain)
        self.assertIn("@admin", plain)
        self.assertIn("/records/new", plain)

        guest_plain = format_http_access_log(
            method="DELETE",
            status=500,
            duration_ms=610,
            user="guest",
            path="/api/item",
            use_color=False,
        )
        self.assertNotRegex(guest_plain, ANSI_ESCAPE_RE)
        self.assertIn("DELETE", guest_plain)
        self.assertIn("500", guest_plain)
        self.assertIn("610ms", guest_plain)
        self.assertIn("guest", guest_plain)
        self.assertIn("/api/item", guest_plain)

    def test_startup_banner_unicode_and_ascii_fallback(self) -> None:
        buf_unicode = _DummyTTY(tty=True, encoding="utf-8")
        print_startup_banner(
            host="0.0.0.0",
            port=3000,
            mode="LAN",
            engine="Waitress",
            lan_ip="192.168.1.15",
            workbook_name="Danh_Sach_Thanh_Nien.xlsx",
            record_count=142,
            stream=buf_unicode,
            use_color=True,
            use_unicode=True,
        )
        out = buf_unicode.getvalue()
        self.assertIn("╭", out)
        self.assertRegex(out, ANSI_ESCAPE_RE)
        stripped = strip_ansi(out)
        self.assertIn("Quản lý hồ sơ thanh niên", stripped)
        self.assertIn("LAN MODE", stripped)
        self.assertIn("http://127.0.0.1:3000", stripped)
        self.assertIn("http://192.168.1.15:3000", stripped)
        self.assertNotIn(".local", stripped)
        self.assertIn("Danh_Sach_Thanh_Nien.xlsx (142 hồ sơ)", stripped)

        buf_ascii = _DummyTTY(tty=False, encoding="cp1252")
        print_startup_banner(
            host="127.0.0.1",
            port=3000,
            mode="LOCAL",
            engine="Flask Dev",
            debug=True,
            stream=buf_ascii,
            use_color=False,
            use_unicode=False,
        )
        ascii_out = buf_ascii.getvalue()
        self.assertNotRegex(ascii_out, ANSI_ESCAPE_RE)
        self.assertIn("+", ascii_out)
        self.assertIn("LOCAL MODE", ascii_out)
        self.assertIn("DEBUG", ascii_out)
        self.assertIn("Chưa chọn file Excel", ascii_out)

    def test_http_middleware_logs_non_static_and_filters_static_2xx(self) -> None:
        app = create_app({"TESTING": False})
        client = app.test_client()

        stream = _DummyTTY(tty=False)
        setup_logging(level=logging.INFO, stream=stream, use_color=False)

        with mock.patch("quan_ly_ho_so.is_local_network", return_value=True):
            res_login = client.get("/login")
            self.assertEqual(res_login.status_code, 200)

            res_static = client.get("/static/css/base.css")
            self.assertEqual(res_static.status_code, 200)

            res_404 = client.get("/khong-ton-tai-123")
            self.assertEqual(res_404.status_code, 404)

        output = stream.getvalue()
        self.assertIn("HTTP", output)
        self.assertIn("/login", output)
        self.assertIn("200", output)
        self.assertNotIn("127.0.0.1", output)
        self.assertNotIn("/static/css/base.css", output)
        self.assertIn("/khong-ton-tai-123", output)
        self.assertIn("404", output)

    def test_create_app_preserves_assert_logs(self) -> None:
        with self.assertLogs(level="ERROR") as captured:
            create_app({"TESTING": True})
            logging.error("Simulated failure")
        self.assertTrue(any("Simulated failure" in msg for msg in captured.output))


if __name__ == "__main__":
    unittest.main()
