import re
import tempfile
import unittest
from pathlib import Path

import quan_ly_ho_so.app as app
from quan_ly_ho_so.auth import (
    DEFAULT_ADMIN_PASSWORD,
    DEFAULT_ADMIN_USERNAME,
    DEFAULT_USER_PASSWORD,
    auth_database_connection,
    create_user,
    set_auth_database_path,
    update_user,
)
from quan_ly_ho_so.services.approvals import create_profile_edit_request
from tests.test_quan_ly_ho_so import create_test_workbook


def _extract_menu_html(page_html: str) -> str:
    match = re.search(r'<div id="site-menu"[^>]*>(.*?)</div>\s*</nav>', page_html, re.DOTALL)
    return match.group(1) if match else ""


class HeaderNavigationTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.workbook_path = Path(self.temp_dir.name) / "records.xlsx"
        self.previous_database = app.state["database"]
        app.state["database"] = Path(self.temp_dir.name) / "cache.sqlite3"
        set_auth_database_path(Path(self.temp_dir.name) / "users.db")
        create_test_workbook(self.workbook_path)
        app.set_workbook(self.workbook_path, persist=False)
        conn = auth_database_connection()
        conn.close()
        self.client = app.app.test_client()

    def tearDown(self):
        set_auth_database_path(None)
        app.state.update(
            workbook=None,
            sheet=None,
            headers={},
            database=self.previous_database,
            record_count=0,
            signature=None,
            loaded_at=None,
            error=None,
            last_output_dir=None,
        )
        self.temp_dir.cleanup()

    def _login(self, client, username, password):
        login_page = client.get("/login")
        csrf = re.search(r'name="csrf_token" value="([^"]+)"', login_page.get_data(as_text=True)).group(1)
        resp = client.post(
            "/login",
            data={"username": username, "password": password, "csrf_token": csrf},
            follow_redirects=True,
        )
        if username == DEFAULT_ADMIN_USERNAME:
            from quan_ly_ho_so.auth import get_user_by_username

            admin = get_user_by_username(DEFAULT_ADMIN_USERNAME)
            if admin and admin.get("must_change_password"):
                update_user(admin["id"], must_change_password=False)
                with client.session_transaction() as sess:
                    sess["must_change_password"] = False
        return resp

    def _assert_has_shared_header(self, html: str):
        self.assertIn('<header class="topbar">', html)
        self.assertIn('popovertarget="site-menu"', html)
        self.assertIn('id="site-menu"', html)
        self.assertIn('static/js/header.js', html)

    def test_admin_pages_render_header_menu_and_active_tab(self):
        self._login(self.client, DEFAULT_ADMIN_USERNAME, DEFAULT_ADMIN_PASSWORD)

        routes_and_active_labels = [
            ("/", "Danh sách hồ sơ"),
            ("/person/new", "Thêm hồ sơ"),
            ("/person/1/edit", "Danh sách hồ sơ"),
            ("/person/1/preview", "Danh sách hồ sơ"),
            ("/admin/approvals", "Duyệt yêu cầu"),
            ("/admin", "Quản trị người dùng"),
            ("/admin/audit-log", "Nhật ký hoạt động"),
            ("/profile", "Tài khoản &amp; quyền"),
            ("/tra-cuu", "Tra cứu công dân"),
        ]

        for path, expected_active in routes_and_active_labels:
            with self.subTest(path=path):
                resp = self.client.get(path)
                self.assertEqual(resp.status_code, 200)
                html = resp.get_data(as_text=True)
                self._assert_has_shared_header(html)
                menu_html = _extract_menu_html(html)
                for label in (
                    "Danh sách hồ sơ",
                    "Thêm hồ sơ",
                    "Duyệt yêu cầu",
                    "Quản trị người dùng",
                    "Nhật ký hoạt động",
                    "Tra cứu công dân",
                    "Tài khoản &amp; quyền",
                    "Đăng xuất",
                ):
                    self.assertIn(label, menu_html)
                active_match = re.search(r'<a[^>]*aria-current="page"[^>]*>(.*?)</a>', menu_html, re.DOTALL)
                self.assertIsNotNone(active_match, f"Expected active tab on {path}")
                self.assertIn(expected_active, active_match.group(1))

    def test_readonly_user_only_sees_permitted_tabs(self):
        user = create_user("viewer1", can_create=False, can_read=True, can_update=False, can_delete=False, can_export=False)
        update_user(user["id"], password="secret99", must_change_password=False)

        client = app.app.test_client()
        self._login(client, "viewer1", "secret99")
        resp = client.get("/")
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self._assert_has_shared_header(html)
        menu_html = _extract_menu_html(html)

        self.assertIn("Danh sách hồ sơ", menu_html)
        self.assertIn("Tra cứu công dân", menu_html)
        self.assertIn("Tài khoản &amp; quyền", menu_html)
        self.assertIn("Đăng xuất", menu_html)

        self.assertNotIn("Thêm hồ sơ", menu_html)
        self.assertNotIn("Duyệt yêu cầu", menu_html)
        self.assertNotIn("Quản trị người dùng", menu_html)
        self.assertNotIn("Nhật ký hoạt động", menu_html)

    def test_update_user_sees_approvals_tab_and_pending_badge(self):
        user = create_user("editor1", can_create=False, can_read=True, can_update=True, can_delete=False, can_export=False)
        update_user(user["id"], password="secret99", must_change_password=False)
        create_profile_edit_request(
            cccd="079205000001",
            stt="1",
            record_name="Nguyễn Văn A",
            submitted_values={"Nghề nghiệp": "Kỹ sư"},
            original_values={"Nghề nghiệp": "Sinh viên"},
            changes=[{"field": "Nghề nghiệp", "from": "Sinh viên", "to": "Kỹ sư"}],
        )

        client = app.app.test_client()
        self._login(client, "editor1", "secret99")
        resp = client.get("/")
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self._assert_has_shared_header(html)
        self.assertIn('class="menu-badge"', html)

        menu_html = _extract_menu_html(html)
        self.assertIn("Duyệt yêu cầu", menu_html)
        self.assertIn('class="menu-item-badge">1<', menu_html)
        self.assertNotIn("Quản trị người dùng", menu_html)
        self.assertNotIn("Nhật ký hoạt động", menu_html)

    def test_guest_and_login_pages_render_direct_header_action(self):
        lookup_resp = self.client.get("/tra-cuu")
        self.assertEqual(lookup_resp.status_code, 200)
        lookup_html = lookup_resp.get_data(as_text=True)
        self.assertIn('<header class="topbar">', lookup_html)
        self.assertIn('<a class="header-action-link" href="/login">Đăng nhập</a>', lookup_html)
        self.assertNotIn("Cán bộ đăng nhập", lookup_html)
        self.assertNotIn('id="site-menu"', lookup_html)

        login_resp = self.client.get("/login")
        self.assertEqual(login_resp.status_code, 200)
        login_html = login_resp.get_data(as_text=True)
        self.assertIn('<header class="topbar">', login_html)
        self.assertIn('<a class="header-action-link" href="/tra-cuu">Tra cứu</a>', login_html)
        self.assertNotIn('id="site-menu"', login_html)

    def test_force_change_password_restricts_header_menu_tabs(self):
        create_user("newstaff", can_create=True, can_read=True, can_update=True, can_delete=False, can_export=False)
        client = app.app.test_client()
        resp = self._login(client, "newstaff", DEFAULT_USER_PASSWORD)
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self._assert_has_shared_header(html)
        menu_html = _extract_menu_html(html)

        self.assertIn("Đổi mật khẩu bắt buộc", menu_html)
        self.assertIn("Đăng xuất", menu_html)
        self.assertNotIn("Danh sách hồ sơ", menu_html)
        self.assertNotIn("Thêm hồ sơ", menu_html)
        self.assertNotIn("Duyệt yêu cầu", menu_html)
        self.assertNotIn("Tài khoản &amp; quyền", menu_html)

        active_match = re.search(r'<a[^>]*aria-current="page"[^>]*>(.*?)</a>', menu_html, re.DOTALL)
        self.assertIsNotNone(active_match)
        self.assertIn("Đổi mật khẩu bắt buộc", active_match.group(1))

    def test_favicon_and_header_brand_logo(self):
        with self.client.get("/favicon.ico") as resp:
            self.assertEqual(resp.status_code, 200)
            self.assertGreater(len(resp.data), 0)

        login_html = self.client.get("/login").get_data(as_text=True)
        self.assertIn('rel="icon"', login_html)
        self.assertIn('/static/img/favicon.ico', login_html)
        self.assertIn('class="brand-mark-img"', login_html)


if __name__ == "__main__":
    unittest.main()
