"""End-to-end regression suite against the packaged EXE, with disposable data only.

Run with .venv/Scripts/python.exe tests/check_live_features.py [clean package directory].
The server binds only to loopback. No requests touch the user's running server.
"""
import http.cookiejar
import http.client
import io
import json
import os
from pathlib import Path
import re
import shutil
import socket
import ssl
import sqlite3
import subprocess
import sys
import tempfile
import time
import unittest
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor
from threading import Barrier
from html.parser import HTMLParser

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from tests.test_quan_ly_ho_so import create_test_workbook
from openpyxl import Workbook, load_workbook
from PIL import Image
from docx import Document


TEST_ADMIN_PASSWORD = "LiveAdmin123!"


class Form(HTMLParser):
    def __init__(self, html):
        super().__init__()
        self.values = {}
        self.area = None
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "input" and a.get("name"):
            if a.get("type") not in ("checkbox", "radio", "file", "submit"):
                self.values[a["name"]] = a.get("value", "")
        if tag == "textarea" and a.get("name"):
            self.area = a["name"]
            self.values[self.area] = ""

    def handle_data(self, data):
        if self.area:
            self.values[self.area] += data

    def handle_endtag(self, tag):
        if tag == "textarea":
            self.area = None


class Client:
    paths = set()

    def __init__(self, base):
        self.base = base
        self.cookies = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(self.cookies), urllib.request.ProxyHandler({}))

    def request(self, path, data=None, files=None, headers=None):
        headers = dict(headers or {})
        self.paths.add(("POST" if data is not None or files else "GET", path.split("?")[0]))
        if files:
            boundary = "LiveFeatureBoundary"
            chunks = []
            for key, value in (data or {}).items():
                for item in value if isinstance(value, list) else [value]:
                    chunks.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"\r\n\r\n{item}\r\n'.encode())
            for key, filename, content in files:
                chunks.extend([f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"; filename="{filename}"\r\nContent-Type: application/octet-stream\r\n\r\n'.encode(), content, b"\r\n"])
            chunks.append(f"--{boundary}--\r\n".encode())
            data = b"".join(chunks)
            headers["Content-Type"] = f"multipart/form-data; boundary={boundary}"
        elif isinstance(data, dict):
            data = urllib.parse.urlencode(data, doseq=True).encode()
        try:
            response = self.opener.open(urllib.request.Request(self.base + path, data, headers), timeout=90)
        except urllib.error.HTTPError as error:
            response = error
        with response:
            body = response.read()
            return response.status, response.url, body, response.headers

    def page(self, path, data=None, files=None):
        status, url, body, _ = self.request(path, data, files)
        if status != 200:
            raise AssertionError(f"{path}: HTTP {status}: {body[:160]!r}")
        return body.decode("utf-8")

    def token(self, path="/"):
        return Form(self.page(path)).values["csrf_token"]

    def post(self, path, data=None, files=None, token=None):
        return self.page(path, {"csrf_token": token or self.token(), **(data or {})}, files)

    def login(self, username="admin", password=TEST_ADMIN_PASSWORD):
        return self.post("/login", {"username": username, "password": password}, token=self.token("/login"))


class LiveFeatures(unittest.TestCase):
    package = None

    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix="qlhs-live-features-")
        cls.root = Path(cls.temp.name)
        cls.folder = cls.root / "QuanLyHoSoThanhNien"
        cls.storage = cls.root / "runtime"
        cls.data = cls.storage / "data"
        shutil.copytree(cls.package, cls.folder)
        for name in ("users.db", "cache.sqlite3", "audit.sqlite3", "settings.json"):
            if (cls.folder / name).exists():
                raise AssertionError("Use a clean build, not a package containing user data")
        cls.fixture = cls.root / "records.xlsx"
        create_test_workbook(cls.fixture)
        wb = load_workbook(cls.fixture)
        cls.columns = {str(cell.value): cell.column for cell in wb.active[1] if cell.value}
        wb.close()
        with socket.socket() as sock:
            sock.bind(("127.0.0.1", 0))
            cls.port = sock.getsockname()[1]
        cls.base = f"http://127.0.0.1:{cls.port}"
        cls.env = {k: v for k, v in os.environ.items() if not k.startswith(("QLHS_", "FLASK_", "PYTHON", "DEFAULT_", "AUTH_DB", "SECRET_KEY"))}
        cls.env.update(
            OPEN_BROWSER="0", FLASK_RUN_PORT=str(cls.port), QLHS_HOST="127.0.0.1",
            QLHS_DATA_DIR=str(cls.storage),
        )
        cls.log = (cls.root / "server.log").open("ab")
        cls.start()
        cls.admin = Client(cls.base)
        cls.admin.login(password="admin123")
        status, url, _, _ = cls.admin.request("/")
        if status != 200 or not url.endswith("/force-change-password"):
            raise AssertionError("Fresh admin was not required to change its default password")
        cls.admin.post(
            "/force-change-password",
            {"new_password": TEST_ADMIN_PASSWORD, "confirm_password": TEST_ADMIN_PASSWORD},
            token=cls.admin.token("/force-change-password"),
        )
        if cls.admin.request("/admin")[1] != cls.base + "/admin":
            raise AssertionError("Fresh admin could not sign in after changing its password")

    @classmethod
    def start(cls):
        cls.process = subprocess.Popen([str(cls.folder / "QuanLyHoSoThanhNien.exe")], cwd=cls.root,
                                       env=cls.env, stdout=cls.log, stderr=cls.log,
                                       creationflags=subprocess.CREATE_NO_WINDOW)
        for _ in range(150):
            if cls.process.poll() is not None:
                raise AssertionError((cls.root / "server.log").read_text(encoding="utf-8", errors="replace")[-2000:])
            try:
                if Client(cls.base).request("/login")[0] == 200:
                    return
            except OSError:
                time.sleep(0.1)
        raise AssertionError("EXE did not become ready")

    @classmethod
    def stop(cls):
        cls.process.terminate()
        cls.process.wait(timeout=15)

    @classmethod
    def tearDownClass(cls):
        cls.stop()
        cls.log.close()
        evidence = Path(os.environ.get("LIVE_EVIDENCE_DIR", "build/live-features"))
        evidence.mkdir(parents=True, exist_ok=True)
        shutil.copy2(cls.root / "server.log", evidence / "server.log")
        (evidence / "http-paths.json").write_text(json.dumps(sorted(Client.paths), ensure_ascii=False, indent=2), encoding="utf-8")
        cls.temp.cleanup()

    def setUp(self):
        self.assertIn("Đã tải bản sao", self.admin.post("/load", files=[("workbook", "records.xlsx", self.fixture.read_bytes())]))
        self.guest = Client(self.base)

    @property
    def source(self):
        return Path(json.loads((self.data / "settings.json").read_text(encoding="utf-8"))["workbook"])

    def field(self, header):
        return f"column_{self.columns[header]}"

    def record(self, stt="1"):
        wb = load_workbook(self.source)
        try:
            for row in wb.active.iter_rows(min_row=3, values_only=True):
                if str(row[0]) == stt:
                    return {header: row[col - 1] for header, col in self.columns.items()}
        finally:
            wb.close()

    def edit(self, stt="1", **changes):
        data = Form(self.admin.page(f"/person/{stt}/edit")).values
        data.update({self.field(header): value for header, value in changes.items()})
        return self.admin.page("/person/save", data)

    def create_staff(self, username, permissions):
        html = self.admin.post("/admin/users/create", {"username": username, **{f"can_{p}": "1" for p in permissions}})
        self.assertIn("Đã tạo người dùng", html)
        with sqlite3.connect(self.data / "users.db") as db:
            uid = db.execute("SELECT id FROM users WHERE username=?", (username,)).fetchone()[0]
        user = Client(self.base)
        html = user.login(username, "123456")
        self.assertIn("force-change-password", user.request("/")[1])
        html = user.post("/force-change-password", {"new_password": "TestLive123!", "confirm_password": "TestLive123!"}, token=user.token("/force-change-password"))
        self.assertNotIn("force-change-password", user.request("/")[1])
        return uid, user

    def test_01_start_login_logout(self):
        self.assertIn("tra-cuu", self.guest.request("/")[1])
        self.assertIn("login", self.guest.request("/admin")[1])
        self.assertNotIn("admin123", self.guest.page("/login"))
        self.assertIn("không chính xác", self.guest.login(password="wrong"))
        self.assertIn("Đăng nhập thành công", self.guest.login())
        self.assertIn("login", self.guest.request("/logout")[1])

    def test_02_login_csrf_throttle_redirect(self):
        self.assertIn("hết hạn", self.guest.page("/login", {"csrf_token": "bad", "username": "admin", "password": "admin123"}))
        for _ in range(5):
            self.guest.login("does_not_exist", "wrong")
        status, _, _, _ = self.guest.request("/login", {"csrf_token": self.guest.token("/login"), "username": "does_not_exist", "password": "wrong"})
        self.assertEqual(status, 429)
        self.guest.post("/login", {"username": "admin", "password": TEST_ADMIN_PASSWORD, "next": "//example.invalid/"}, token=self.guest.token("/login"))
        self.assertIn(self.base, self.guest.request("/")[1])

    def test_03_user_lifecycle(self):
        uid, user = self.create_staff("live_lifecycle", ["read"])
        self.assertIn("Không thể tạo", self.admin.post("/admin/users/create", {"username": "live_lifecycle"}))
        self.assertIn("Không thể tạo", self.admin.post("/admin/users/create", {"username": "!"}))
        self.assertIn("không chính xác", user.post("/profile/change-password", {"current_password": "wrong", "new_password": "OtherLive123!", "confirm_password": "OtherLive123!"}, token=user.token("/profile")))
        self.assertIn("Đổi mật khẩu thành công", user.post("/profile/change-password", {"current_password": "TestLive123!", "new_password": "OtherLive123!", "confirm_password": "OtherLive123!"}, token=user.token("/profile")))
        self.assertIn("Đã cập nhật quyền", self.admin.post(f"/admin/users/{uid}/update", {"can_read": "1", "can_export": "1"}, token=self.admin.token("/admin")))
        self.assertIn("Đã đặt lại mật khẩu", self.admin.post(f"/admin/users/{uid}/reset-password", token=self.admin.token("/admin")))
        user.page("/logout")
        self.assertIn("cài đặt mật khẩu mới", user.login("live_lifecycle", "123456"))
        self.assertIn("Đã xóa người dùng", self.admin.post(f"/admin/users/{uid}/delete", token=self.admin.token("/admin")))
        self.assertIn("Không thể xóa", self.admin.post("/admin/users/1/delete", token=self.admin.token("/admin")))

    def test_04_readonly_permission_enforcement(self):
        _, user = self.create_staff("live_reader", ["read"])
        self.assertIn("NGUYỄN VĂN AN", user.page("/person/1/preview"))
        for path in ("/admin", "/admin/approvals", "/admin/audit-log", "/person/new", "/person/1/edit"):
            with self.subTest(path=path):
                self.assertIn("quyền", user.page(path))
        data = Form(self.admin.page("/person/1/edit")).values
        data["csrf_token"] = user.token()
        data[self.field("TÊN THƯỜNG DÙNG")] = "FORBIDDEN"
        before = self.source.read_bytes()
        for path, values in (("/person/save", data), ("/bulk/delete", {"stt": "1"}),
                             ("/bulk/dien", {"stt": "1", "bulk_dien": "DAN_QUAN"}),
                             ("/export/batch", {"stt": "1"}), ("/import/ca/confirm", {})):
            with self.subTest(path=path):
                self.assertIn("quyền", user.post(path, values))
        self.assertEqual(self.source.read_bytes(), before)
        status, _, content, _ = user.request("/generate/1", {"csrf_token": user.token()})
        self.assertEqual(status, 200)
        self.assertTrue(zipfile.is_zipfile(io.BytesIO(content)))

    def test_05_readonly_cannot_replace_global_workbook(self):
        _, user = self.create_staff("live_reader_source", ["read"])
        original = self.source
        user.post("/load", files=[("workbook", "unauthorized.xlsx", self.fixture.read_bytes())])
        self.assertEqual(self.source, original, "Read-only user replaced the global workbook")

    def test_06_excel_upload_errors_and_collision(self):
        first, before = self.source, self.source.read_bytes()
        self.admin.post("/load", files=[("workbook", "records.xlsx", b"broken")])
        self.assertEqual(self.source, first)
        self.assertEqual(first.read_bytes(), before)
        self.assertIn("Hãy chọn tệp Excel", self.admin.post("/load"))
        self.assertIn("đuôi", self.admin.post("/load", files=[("workbook", "records.txt", b"x")]))
        self.assertIn("hết hạn", self.admin.post("/load", files=[("workbook", "bad.xlsx", b"x")], token="bad"))
        self.admin.post("/load", files=[("workbook", "Hồ sơ 2027.xlsx", before)])
        self.assertEqual(first.read_bytes(), before)
        self.assertIn("flask_secret_key", json.loads((self.data / "settings.json").read_text(encoding="utf-8")))

    def test_07_search_filters_page_edges(self):
        for query, name in (("nguyen", "Nguyễn Văn An"), ("trần thị", "Trần Thị Bình"), ("001203000003", "Phan Trần Gia Huy")):
            self.assertIn(name, self.admin.page("/?" + urllib.parse.urlencode({"q": query})))
        self.assertIn("Không tìm thấy hồ sơ", self.admin.page("/?q=notfound999"))
        self.assertIn("tổng số 1 hồ sơ phù hợp", self.admin.page("/?birth_year=2005"))
        self.assertIn("tổng số 2 hồ sơ phù hợp", self.admin.page("/?birth_year=2005&birth_year=2004"))
        self.assertIn("tổng số 2 hồ sơ phù hợp", self.admin.page("/?occupation=Sinh+vien"))
        for page in ("-1", "bad", "999999"):
            self.assertIn("Nguyễn Văn An", self.admin.page("/?page=" + page))
        self.assertEqual(json.loads(self.admin.page("/api/status"))["record_count"], 3)

    def test_08_create_edit_manual_backup_validation(self):
        pattern = f"{self.source.stem}.backup-*.xlsx"
        self.assertIn("Đã lưu hồ sơ", self.edit(**{"Nghề nghiệp": "Kỹ sư TEST LIVE"}))
        self.assertEqual(self.record()["Nghề nghiệp"], "Kỹ sư TEST LIVE")
        self.assertFalse(list(self.source.parent.glob(pattern)))
        self.assertIn("Đã sao lưu Excel", self.admin.post("/backup-excel"))
        backup, = self.source.parent.glob(pattern)
        self.assertEqual(backup.read_bytes(), self.source.read_bytes())
        for changes, message in (({"TÊN THƯỜNG DÙNG": ""}, "bắt buộc"), ({"Căn cước": "123"}, "12 chữ số"),
                                 ({"Căn cước": "001204000002"}, "hồ sơ khác"), ({"Năm sinh": "-1"}, "không âm")):
            with self.subTest(changes=changes):
                old = self.source.read_bytes()
                self.assertIn(message, self.edit(**changes))
                self.assertEqual(self.source.read_bytes(), old)
        data = Form(self.admin.page("/person/new")).values
        data.update({self.field("TÊN THƯỜNG DÙNG"): "HỒ SƠ MỚI TEST", self.field("Căn cước"): "001206000004"})
        self.assertIn("Đã lưu hồ sơ STT 4", self.admin.page("/person/save", data))
        self.assertEqual(self.record("4")["TÊN THƯỜNG DÙNG"], "Hồ Sơ Mới Test")

    def test_09_external_change_stale_form_and_lock(self):
        data = Form(self.admin.page("/person/1/edit")).values
        wb = load_workbook(self.source)
        wb.active.cell(3, self.columns["Nghề nghiệp"], "Sửa bên ngoài")
        wb.save(self.source)
        wb.close()
        before = self.source.read_bytes()
        self.assertIn("thay đổi", self.admin.page("/person/save", data))
        self.assertEqual(self.source.read_bytes(), before)
        self.assertIn("Sửa bên ngoài", self.admin.page("/refresh"))
        lock = self.source.with_name("~$" + self.source.name)
        lock.write_text("lock", encoding="utf-8")
        try:
            self.assertIn("đang được mở", self.edit(**{"Nghề nghiệp": "Không được ghi"}))
            self.assertEqual(self.source.read_bytes(), before)
        finally:
            lock.unlink()

    def test_10_bulk_fields_soft_delete_restore(self):
        before = self.source.read_bytes()
        self.assertIn("cho 2 hồ sơ", self.admin.post("/bulk/dien", {"stt": ["1", "2"], "bulk_dien": "DAN_QUAN"}))
        self.assertIn("Khu phố 7", self.admin.post("/bulk/khu-pho", {"stt": ["1", "2"], "bulk_quarter": "Khu phố 7"}))
        self.assertIn("không hợp lệ", self.admin.post("/bulk/dien", {"stt": "1", "bulk_dien": "BAD"}))
        self.assertIn("không hợp lệ", self.admin.post("/bulk/khu-pho", {"stt": "1", "bulk_quarter": "BAD"}))
        self.assertIn("ít nhất", self.admin.post("/bulk/dien", {"bulk_dien": "DAN_QUAN"}))
        self.assertIn("Đã xóa", self.admin.post("/bulk/delete", {"stt": ["1", "2"]}))
        self.assertNotIn("Nguyễn Văn An", self.admin.page("/"))
        self.assertIn("Nguyễn Văn An", self.admin.page("/?deleted=1"))
        self.assertIn("Đã khôi phục", self.admin.post("/bulk/restore", {"stt": ["1", "2"]}))
        self.assertIn("Nguyễn Văn An", self.admin.page("/"))
        self.assertEqual(self.source.read_bytes(), before)

    def test_11_word_single_batch_booklet(self):
        for path, values in (("/generate/1", {}), ("/generate/batch", {"stt": ["1", "2"]}),
                             ("/generate/batch", {"stt": ["1", "2"], "booklet": "1"})):
            with self.subTest(path=path, values=values):
                status, _, content, headers = self.admin.request(path, {"csrf_token": self.admin.token(), **values})
                self.assertEqual(status, 200)
                with zipfile.ZipFile(io.BytesIO(content)) as doc:
                    self.assertIn("word/document.xml", doc.namelist())
                    self.assertIn("NGUYỄN", doc.read("word/document.xml").decode())
                self.assertIn("attachment", headers.get("Content-Disposition", ""))
        self.assertIn("ít nhất", self.admin.post("/generate/batch"))
        self.assertIn("Không tìm thấy", self.admin.post("/generate/99999"))

    def test_12_excel_export_batch_and_all_dien_templates(self):
        from quan_ly_ho_so.workbook.dien_export import DIEN_TEMPLATES
        status, url, content, _ = self.admin.request("/export/batch", {"csrf_token": self.admin.token(), "stt": ["1", "2"]})
        self.assertEqual(status, 200)
        wb = load_workbook(io.BytesIO(content))
        self.assertIn("Nguyễn Văn An", str(list(wb.active.values)))
        wb.close()
        self.__class__.export_path = urllib.parse.urlparse(url).path
        for code in DIEN_TEMPLATES:
            with self.subTest(code=code):
                self.admin.post("/bulk/dien", {"stt": "1", "bulk_dien": code})
                status, _, content, _ = self.admin.request("/export/dien", {"csrf_token": self.admin.token(), "export_dien": code})
                self.assertEqual(status, 200)
                wb = load_workbook(io.BytesIO(content))
                self.assertIn("NGUYỄN VĂN AN", str(list(wb.active.values)))
                wb.close()
        self.admin.post("/bulk/dien", {"stt": "1", "bulk_dien": "DAN_QUAN"})
        self.admin.post("/bulk/dien", {"stt": "2", "bulk_dien": "DU_DIEU_KIEN"})
        _, _, content, _ = self.admin.request("/export/dien", {"csrf_token": self.admin.token(), "export_dien": ["DAN_QUAN", "DU_DIEU_KIEN"]})
        with zipfile.ZipFile(io.BytesIO(content)) as bundle:
            self.assertEqual(len(bundle.namelist()), 2)
        self.assertIn("ít nhất", self.admin.post("/export/batch"))
        self.assertIn("ít nhất", self.admin.post("/export/dien", {"export_dien": "BAD"}))

    def test_13_attachment_images_pdf_retrieve_delete(self):
        png = io.BytesIO()
        Image.new("RGB", (700, 500), "navy").save(png, "PNG")
        pdf = io.BytesIO()
        Image.new("RGB", (400, 300), "white").save(pdf, "PDF")
        for name, content in (("ảnh thử.png", png.getvalue()), ("tài liệu.pdf", pdf.getvalue())):
            with self.subTest(name=name):
                html = self.admin.post("/person/1/files", files=[("document", name, content)])
                self.assertIn("Đã thêm tài liệu", html)
                path = "/person/1/documents/" + urllib.parse.quote(name)
                status, _, body, headers = self.admin.request(path)
                self.assertEqual(status, 200)
                self.assertEqual(body, content)
                self.assertIn("no-cache", headers.get("Cache-Control"))
                status, _, thumb, _ = self.admin.request(path + "?size=thumb")
                self.assertEqual(status, 200)
                self.assertLessEqual(max(Image.open(io.BytesIO(thumb)).size), 360)
                self.assertIn("attachment", self.admin.request(path + "?download=1")[3].get("Content-Disposition"))
                self.assertIn("Đã xóa tài liệu", self.admin.post(path + "/delete"))
                self.assertEqual(self.admin.request(path)[0], 404)
        for name, content in (("bad.png", b"bad"), ("bad.pdf", b"bad"), ("bad.exe", b"bad"), ("empty.png", b"")):
            self.assertNotIn("Đã thêm tài liệu", self.admin.post("/person/1/files", files=[("document", name, content)]))
        self.assertEqual(self.admin.request("/person/1/files/99999")[0], 404)
        self.assertIn("Không tìm thấy", self.admin.post("/person/1/files/99999/delete"))

    def test_14_word_to_pdf_real_converter(self):
        doc = Document()
        doc.add_paragraph("LIVE TEST - synthetic document")
        content = io.BytesIO()
        doc.save(content)
        html = self.admin.post("/person/1/files", files=[("document", "live-word.docx", content.getvalue())])
        if "Đã thêm tài liệu" not in html:
            self.assertIn("Hãy lưu tệp thành PDF", html)
            reason = re.search(r"Không mở được tệp Word.*?Hãy lưu tệp thành PDF", html)
            self.skipTest(reason.group(0) if reason else "Word conversion unavailable; graceful fallback verified")
        status, _, pdf, _ = self.admin.request("/person/1/documents/live-word.pdf")
        self.assertEqual(status, 200)
        self.assertTrue(pdf.startswith(b"%PDF"))

    @staticmethod
    def ca_content():
        wb = Workbook()
        s = wb.active
        s.append(["Họ, tên khai sinh\nNgày, tháng, năm sinh", "CCCD", "Nghề nghiệp", "Thường trú", "Khu phố mới"])
        s.append(["NGUYỄN VĂN AN", "001205000001", "Kỹ sư CA", None, 7])
        s.append(["HỒ SƠ CA MỚI", "001207000007", "Sinh viên", "KP 8", 8])
        s.append(["TRÙNG", "001207000007", None, None, None])
        s.append(["SAI CCCD", "123", None, None, None])
        content = io.BytesIO()
        wb.save(content)
        wb.close()
        return content.getvalue()

    def test_15_ca_preview_cancel_confirm(self):
        before = self.source.read_bytes()
        html = self.admin.post("/import/ca", files=[("ca_files", "ca.xlsx", self.ca_content())])
        self.assertIn("sẽ được thêm", html)
        self.assertEqual(self.source.read_bytes(), before)
        self.admin.post("/import/ca/cancel")
        self.assertEqual(self.source.read_bytes(), before)
        self.admin.post("/import/ca", files=[("ca_files", "ca.xlsx", self.ca_content())])
        self.admin.post("/import/ca/confirm")
        self.assertIn("Hồ Sơ Ca Mới", self.admin.page("/"))
        self.assertEqual(self.record()["Nghề nghiệp"], "Kỹ sư CA")
        self.assertEqual(self.record()["Thường trú"], "Hà Nội")
        self.assertEqual(json.loads(self.admin.page("/api/status"))["record_count"], 4)

    def test_16_ca_only_add_and_invalid_file(self):
        self.admin.post("/import/ca", files=[("ca_files", "ca.xlsx", self.ca_content())])
        self.admin.post("/import/ca/confirm", {"only_add": "1"})
        self.assertIn("Hồ Sơ Ca Mới", self.admin.page("/"))
        self.assertEqual(self.record()["Nghề nghiệp"], "Sinh viên")
        before = self.source.read_bytes()
        html = self.admin.post("/import/ca", files=[("ca_files", "broken.xlsx", b"bad")])
        self.assertEqual(self.source.read_bytes(), before)
        self.assertNotIn("500 Internal Server Error", html)

    def test_17_guest_lookup_create_duplicate_and_identity(self):
        token = self.guest.token("/tra-cuu")
        self.assertIn("12 chữ số", self.guest.post("/tra-cuu", {"cccd": "123"}, token=token))
        html = self.guest.post("/tra-cuu", {"cccd": "001205000001"}, token=token)
        self.assertIn("Trường định danh", html)
        html = self.guest.post("/tra-cuu/them", {"cccd": "001208000008"}, token=token)
        data = Form(html).values
        data.update({self.field("TÊN THƯỜNG DÙNG"): "KHÁCH TỰ KHAI TEST", self.field("Căn cước"): "001208000008", "cccd": "001208000008"})
        self.assertIn("Đã tạo hồ sơ thành công", self.guest.page("/tra-cuu/save", data))
        before = self.source.read_bytes()
        self.assertIn("đã tồn tại", self.guest.page("/tra-cuu/save", data))
        self.assertEqual(self.source.read_bytes(), before)

    def submit_update(self, new_job):
        token = self.guest.token("/tra-cuu")
        html = self.guest.post("/tra-cuu/cap-nhat", {"cccd": "001205000001", self.field("Nghề nghiệp"): new_job,
                                                   self.field("TÊN THƯỜNG DÙNG"): "TAMPER"}, token=token)
        self.assertIn("đã được gửi thành công", html)
        queue = self.admin.page("/admin/approvals")
        return re.search(r'/admin/requests/(\d+)/review', queue).group(1)

    def test_18_approval_accept_and_reject(self):
        before = self.source.read_bytes()
        original_name = self.record()["TÊN THƯỜNG DÙNG"]
        rid = self.submit_update("Công việc đã duyệt")
        self.assertEqual(self.source.read_bytes(), before)
        token = self.guest.token("/tra-cuu")
        self.assertIn("tạm thời", self.guest.post("/tra-cuu/update", {"cccd": "001205000001", self.field("Nghề nghiệp"): "Spam"}, token=token))
        self.assertIn("PHÊ DUYỆT", self.admin.post(f"/admin/requests/{rid}/review", {"action": "approve"}))
        self.assertEqual(self.record()["Nghề nghiệp"], "Công việc đã duyệt")
        self.assertEqual(self.record()["TÊN THƯỜNG DÙNG"], original_name)
        rid = self.submit_update("Phải từ chối")
        before = self.source.read_bytes()
        self.assertIn("TỪ CHỐI", self.admin.post(f"/admin/requests/{rid}/review", {"action": "reject", "note": "Test only"}))
        self.assertEqual(self.source.read_bytes(), before)

    def test_19_audit_filter_missing_routes(self):
        self.edit(**{"Nghề nghiệp": "Audit TEST"})
        for path in ("/admin/audit-log", "/audit-log", "/admin/audit-log?q=Audit", "/admin/audit-log?action=update",
                     "/admin/audit-log?page=bad", "/admin/approvals?status=all", "/admin/requests?q=none&page=-1"):
            self.assertNotIn("Internal Server Error", self.admin.page(path))
        self.assertIn("Audit TEST", self.admin.page("/admin/audit-log"))
        self.assertEqual(self.admin.request("/no-such-page")[0], 404)
        self.assertIn("Không tìm thấy", self.admin.page("/person/9999/edit"))
        self.assertIn("Không tìm thấy", self.admin.page("/person/9999/preview"))
        self.assertEqual(self.admin.request("/downloads/not-there.docx")[0], 200)  # No output directory yet: useful flash.

    def test_20_csrf_guards(self):
        before = self.source.read_bytes()
        for path, data in (("/person/save", {}), ("/bulk/delete", {"stt": "1"}), ("/bulk/restore", {"stt": "1"}),
                           ("/bulk/dien", {"stt": "1", "bulk_dien": "DAN_QUAN"}), ("/bulk/khu-pho", {"stt": "1", "bulk_quarter": "Khu phố 1"}),
                           ("/generate/1", {}), ("/generate/batch", {}), ("/export/batch", {}), ("/export/dien", {}),
                           ("/import/ca", {}), ("/import/ca/confirm", {}), ("/admin/users/create", {"username": "csrf_bad"}),
                           ("/person/1/files", {}), ("/person/1/documents/missing.pdf/delete", {})):
            with self.subTest(path=path):
                self.assertIn("hết hạn", self.admin.page(path, {"csrf_token": "bad", **data}))
        self.assertEqual(self.source.read_bytes(), before)

    def test_21_xlsm_readonly(self):
        self.admin.post("/load", files=[("workbook", "readonly.xlsm", self.fixture.read_bytes())])
        self.assertIn("Nguyễn Văn An", self.admin.page("/"))
        before = self.source.read_bytes()
        self.assertIn("không hỗ trợ lưu", self.edit(**{"Nghề nghiệp": "No write"}))
        self.assertEqual(self.source.read_bytes(), before)

    def test_22_restart_persists_source_and_session(self):
        source = self.source
        settings_before = json.loads((self.data / "settings.json").read_text(encoding="utf-8"))
        self.stop()
        self.start()
        self.assertIn("Xin chào", self.admin.page("/"))
        self.assertIn("Nguyễn Văn An", self.admin.page("/"))
        self.assertEqual(self.source, source)
        settings_after = json.loads((self.data / "settings.json").read_text(encoding="utf-8"))
        self.assertEqual(settings_before["flask_secret_key"], settings_after["flask_secret_key"])

    def test_23_guest_cannot_create_different_citizen_id_from_lookup(self):
        token = self.guest.token("/tra-cuu")
        html = self.guest.post("/tra-cuu/them", {"cccd": "001208000009"}, token=token)
        data = Form(html).values
        data.update({self.field("TÊN THƯỜNG DÙNG"): "GUEST CONTEXT TEST", self.field("Căn cước"): "001208000010", "cccd": "001208000009"})
        self.guest.page("/tra-cuu/save", data)
        self.assertNotIn("001208000010", str(self.record("4")), "A tampered CCCD escaped the guest's lookup context")

    def test_24_api_unauthenticated_returns_json(self):
        status, _, content, headers = self.guest.request("/api/status")
        self.assertEqual(status, 401)
        self.assertIn("application/json", headers.get("Content-Type"))
        self.assertEqual(json.loads(content)["error"], "Unauthorized")

    def test_25_each_permission_independently(self):
        _, creator = self.create_staff("live_creator", ["create"])
        data = Form(creator.page("/person/new")).values
        data.update({self.field("TÊN THƯỜNG DÙNG"): "CREATOR TEST", self.field("Căn cước"): "001209000025"})
        self.assertIn("Đã lưu hồ sơ", creator.page("/person/save", data))
        self.assertIn("quyền", creator.page("/person/1/preview"))
        _, updater = self.create_staff("live_updater", ["read", "update"])
        data = Form(updater.page("/person/1/edit")).values
        data[self.field("Nghề nghiệp")] = "UPDATER TEST"
        self.assertIn("Đã lưu hồ sơ", updater.page("/person/save", data))
        self.assertIn("quyền", updater.post("/bulk/delete", {"stt": "1"}))
        _, exporter = self.create_staff("live_exporter", ["read", "export"])
        status, _, data, _ = exporter.request("/export/batch", {"csrf_token": exporter.token(), "stt": "1"})
        self.assertEqual(status, 200)
        self.assertTrue(zipfile.is_zipfile(io.BytesIO(data)))

    def test_26_corrupted_excel_retains_cache_and_recovers(self):
        before = self.source.read_bytes()
        self.source.write_bytes(b"corrupt workbook")
        self.assertIn("Nguyễn Văn An", self.admin.page("/refresh"))
        self.source.write_bytes(before)
        self.assertIn("Đã làm mới", self.admin.page("/refresh"))

    def test_27_large_list_pagination(self):
        wb = load_workbook(self.fixture)
        s = wb.active
        for index in range(4, 504):
            row = [None] * len(self.columns)
            row[0] = index
            row[self.columns["TÊN THƯỜNG DÙNG"] - 1] = f"TEST PERSON {index}"
            row[self.columns["Căn cước"] - 1] = f"001205{index:06d}"
            s.append(row)
        content = io.BytesIO()
        wb.save(content)
        wb.close()
        self.admin.post("/load", files=[("workbook", "large.xlsx", content.getvalue())])
        html = self.admin.page("/?page=2")
        self.assertIn("Hiển thị 51–100", html)
        self.assertEqual(len(re.findall(r'class="row-select"', html)), 50)
        self.assertIn("Hiển thị 501–503", self.admin.page("/?page=999999"))

    def test_28_approval_conflict_is_atomic(self):
        rid = self.submit_update("Pending conflict TEST")
        self.edit(**{"Nghề nghiệp": "Newer TEST"})
        before = self.source.read_bytes()
        html = self.admin.post(f"/admin/requests/{rid}/review", {"action": "approve"})
        self.assertIn("Lỗi khi xét duyệt", html)
        self.assertEqual(self.source.read_bytes(), before)
        self.admin.post(f"/admin/requests/{rid}/review", {"action": "reject"})

    def test_29_missing_templates_and_download_paths(self):
        template = self.folder / "resources" / "Mau_Ho_So_Thanh_Nien.docx"
        backup = template.with_suffix(".docx.test-backup")
        template.rename(backup)
        try:
            self.assertIn("Không thể tạo", self.admin.post("/generate/1"))
        finally:
            backup.rename(template)
        self.admin.request("/generate/1", {"csrf_token": self.admin.token()})
        self.assertEqual(self.admin.request("/downloads/no-such-file.docx")[0], 404)
        self.assertNotEqual(self.admin.request("/downloads/../settings.json")[0], 500)

    def test_30_ca_stale_preview_never_overwrites_newer_edits(self):
        self.admin.post("/import/ca", files=[("ca_files", "ca.xlsx", self.ca_content())])
        self.edit(**{"Nghề nghiệp": "Newer after preview TEST"})
        before = self.source.read_bytes()
        html = self.admin.post("/import/ca/confirm")
        self.assertIn("thay đổi", html)
        self.assertEqual(self.source.read_bytes(), before)

    def test_31_oversized_upload_does_not_replace_source(self):
        source = self.source
        self.admin.post("/load", files=[("workbook", "huge.xlsx", b"x" * (21 * 1024 * 1024))])
        self.assertEqual(self.source, source)

    def test_32_concurrent_saves_reject_one_stale_form(self):
        one, two = Client(self.base), Client(self.base)
        one.login()
        two.login()
        payloads = [Form(one.page("/person/1/edit")).values, Form(two.page("/person/2/edit")).values]
        payloads[0][self.field("Nghề nghiệp")] = "Concurrent A"
        payloads[1][self.field("Nghề nghiệp")] = "Concurrent B"
        barrier = Barrier(2)

        def save(client, data):
            barrier.wait(timeout=10)
            return client.page("/person/save", data)

        with ThreadPoolExecutor(max_workers=2) as pool:
            futures = [pool.submit(save, client, data) for client, data in zip((one, two), payloads)]
            results = [future.result(timeout=30) for future in futures]
        self.assertEqual(sum("Đã lưu hồ sơ" in html for html in results), 1,
                         "Two stale forms were both accepted: one update can be silently lost")
        self.assertTrue(any("thay đổi" in html for html in results))

    def test_33_ca_previews_are_isolated_between_sessions(self):
        second = Client(self.base)
        second.login()
        self.admin.post("/import/ca", files=[("ca_files", "first.xlsx", self.ca_content())])
        second.post("/import/ca", files=[("ca_files", "second.xlsx", self.ca_content())])
        second.post("/import/ca/cancel")
        html = self.admin.page("/")
        self.assertIn("first.xlsx", html)
        self.assertNotIn("second.xlsx", html)
        self.assertIn("sẽ được thêm", html)
        self.admin.post("/import/ca/confirm")
        self.assertEqual(json.loads(self.admin.page("/api/status"))["record_count"], 4)

    def test_34_ca_create_permission_does_not_grant_update_permission(self):
        _, creator = self.create_staff("live_ca_creator", ["create", "read"])
        creator.post("/import/ca", files=[("ca_files", "ca.xlsx", self.ca_content())])
        before = self.source.read_bytes()
        self.assertIn("không có quyền chỉnh sửa", creator.post("/import/ca/confirm"))
        self.assertEqual(self.source.read_bytes(), before)
        creator.post("/import/ca/confirm", {"only_add": "1"})
        self.assertEqual(self.record()["Nghề nghiệp"], "Sinh viên")
        self.assertEqual(json.loads(self.admin.page("/api/status"))["record_count"], 4)

    def test_35_ca_preview_cannot_be_applied_to_another_source(self):
        self.admin.post("/import/ca", files=[("ca_files", "ca.xlsx", self.ca_content())])
        self.admin.post("/load", files=[("workbook", "other-source.xlsx", self.fixture.read_bytes())])
        before = self.source.read_bytes()
        self.assertIn("đã thay đổi từ lúc xem trước", self.admin.post("/import/ca/confirm"))
        self.assertEqual(self.source.read_bytes(), before)

    def test_36_packaged_lan_serves_https_and_exports_its_ca(self):
        self.stop()
        self.env["QLHS_HOST"] = "0.0.0.0"
        cls = self.__class__
        cls.process = subprocess.Popen([str(self.folder / "QuanLyHoSoThanhNien.exe")], cwd=self.root,
                                       env=self.env, stdout=self.log, stderr=self.log,
                                       creationflags=subprocess.CREATE_NO_WINDOW)
        try:
            ca = self.storage / "HTTPS" / "ca.pem"
            for _ in range(150):
                self.assertIsNone(cls.process.poll(), "HTTPS server exited")
                try:
                    with socket.create_connection(("127.0.0.2", self.port), timeout=2):
                        self.assertTrue(ca.is_file())
                        break
                except OSError:
                    time.sleep(0.1)
            else:
                self.fail("HTTPS server failed to listen on 0.0.0.0")
            context = ssl.create_default_context(cafile=str(ca))
            conn = http.client.HTTPSConnection("127.0.0.1", self.port, timeout=5, context=context)
            try:
                conn.request("GET", "/login")
                response = conn.getresponse()
                body = response.read()
                self.assertEqual(response.status, 200)
                self.assertIn(b"csrf_token", body)
                conn.request("GET", "/chung-chi")
                cert_resp = conn.getresponse()
                self.assertEqual(cert_resp.status, 200)
                self.assertEqual(cert_resp.read(), ca.read_bytes())
            finally:
                conn.close()
            plain = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
            try:
                with self.assertRaises((ConnectionError, http.client.RemoteDisconnected)):
                    plain.request("GET", "/login")
                    plain.getresponse()
            finally:
                plain.close()
        finally:
            self.stop()
            self.env["QLHS_HOST"] = "127.0.0.1"
            self.start()


if __name__ == "__main__":
    LiveFeatures.package = Path(sys.argv[1] if len(sys.argv) > 1 else "dist/QuanLyHoSoThanhNien").resolve()
    unittest.main(argv=[sys.argv[0], *sys.argv[2:]], verbosity=2)
