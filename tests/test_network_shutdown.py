import os
import socket
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.request import urlopen

from quan_ly_ho_so import create_app
from quan_ly_ho_so.tls import lan_certificate
from quan_ly_ho_so.utils.process import _current_image, request_shutdown


_SERVER_SCRIPT = """
import sys
import time
from pathlib import Path

from quan_ly_ho_so.tls import lan_certificate, lan_ssl_context
from quan_ly_ho_so.utils.process import serve_with_graceful_shutdown

root, raw_port, mode = sys.argv[1:]
root = Path(root)

def app(environ, start_response):
    if environ['PATH_INFO'] == '/save':
        (root / 'save-entered').touch()
        deadline = time.monotonic() + 10
        while not (root / 'allow-save').is_file() and time.monotonic() < deadline:
            time.sleep(0.02)
        (root / 'save-finished').touch()
    start_response('200 OK', [('Content-Type', 'text/plain')])
    return [b'OK']

ssl_context = (
    lan_ssl_context(*lan_certificate(root / 'HTTPS', '127.0.0.1', 'test.local'))
    if mode == 'https' else None
)
serve_with_graceful_shutdown(app, '127.0.0.1', int(raw_port), root / 'data', ssl_context)
"""


class NetworkAndShutdownTests(unittest.TestCase):
    def test_lan_certificate_keeps_existing_ca_on_address_change(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            certificate_path, _ = lan_certificate(root, "192.168.1.15", "test.local")
            before = certificate_path.read_bytes()
            trusted_ca = (root / "ca.pem").read_bytes()
            lan_certificate(root, "192.168.1.19", "test.local")
            self.assertEqual((root / "ca.pem").read_bytes(), trusted_ca)
            self.assertNotEqual(certificate_path.read_bytes(), before)

    def test_lan_ca_route_serves_only_public_certificate(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            lan_certificate(root / "HTTPS", "127.0.0.1", "test.local")
            with patch("quan_ly_ho_so.STORAGE_DIR", root):
                web_app = create_app({"TESTING": True})
                with web_app.test_client() as client:
                    self.assertEqual(client.get("/chung-chi").status_code, 404)
                    web_app.config["LAN_HTTPS"] = True
                    with client.get("/chung-chi") as response:
                        self.assertEqual(response.status_code, 200)
                        self.assertEqual(response.data, (root / "HTTPS" / "ca.pem").read_bytes())

    @unittest.skipUnless(sys.platform == "win32", "Windows shutdown event")
    def test_upgrade_waits_for_request_for_both_servers(self):
        for mode in ("http", "https"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as temp:
                self._check_graceful_shutdown(Path(temp), mode)

    def _check_graceful_shutdown(self, root, mode):
        with socket.socket() as probe:
            probe.bind(("127.0.0.1", 0))
            port = probe.getsockname()[1]

        env = os.environ.copy()
        src = str(Path(__file__).resolve().parents[1] / "src")
        env["PYTHONPATH"] = os.pathsep.join(filter(None, (src, env.get("PYTHONPATH"))))
        env["QLHS_DATA_DIR"] = str(root)
        log_path = root / "server.log"
        with log_path.open("w", encoding="utf-8") as log:
            with subprocess.Popen(
                [sys.executable, "-B", "-c", _SERVER_SCRIPT, str(root), str(port), mode],
                env=env, stdout=log, stderr=subprocess.STDOUT, creationflags=subprocess.CREATE_NO_WINDOW,
            ) as server:
                try:
                    self._wait_for_file(root / "data" / "server.pid", log_path)
                    context = ssl.create_default_context(cafile=str(root / "HTTPS" / "ca.pem")) if mode == "https" else None
                    response_body = []

                    def save():
                        with urlopen(f"{mode}://127.0.0.1:{port}/save", context=context, timeout=8) as response:
                            response_body.append(response.read())

                    request_thread = threading.Thread(target=save, daemon=True)
                    request_thread.start()
                    self._wait_for_file(root / "save-entered", log_path)
                    self.assertEqual(request_shutdown(root, expected_exe=root / "other.exe"), 0)
                    self.assertEqual(
                        request_shutdown(root, timeout_ms=250, expected_exe=_current_image()),
                        1,
                        log_path.read_text(encoding="utf-8"),
                    )
                    self.assertIsNone(server.poll(), log_path.read_text(encoding="utf-8"))
                    with self.assertRaises(HTTPError) as closed:
                        urlopen(f"{mode}://127.0.0.1:{port}/", context=context, timeout=3)
                    with closed.exception as response:
                        self.assertEqual(response.code, 503)
                    (root / "allow-save").touch()
                    request_thread.join(timeout=8)
                    self.assertEqual(response_body, [b"OK"], log_path.read_text(encoding="utf-8"))
                    self.assertEqual(server.wait(timeout=8), 0, log_path.read_text(encoding="utf-8"))
                    self.assertTrue((root / "save-finished").is_file())
                    self.assertFalse((root / "data" / "server.pid").exists())
                finally:
                    if server.poll() is None:
                        (root / "allow-save").touch()
                        server.terminate()

    def _wait_for_file(self, target, log_path):
        deadline = time.monotonic() + 8
        while not target.is_file() and time.monotonic() < deadline:
            time.sleep(0.02)
        self.assertTrue(target.is_file(), log_path.read_text(encoding="utf-8"))
