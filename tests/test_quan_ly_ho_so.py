import tests
import io
import json
import re
import tempfile
import unittest
from unittest import mock
from pathlib import Path

from openpyxl import Workbook, load_workbook

import quan_ly_ho_so.app as app
from quan_ly_ho_so.config import DEFAULT_OUTPUT_NAME
from quan_ly_ho_so.services.audit import get_audit_logs
from quan_ly_ho_so.auth import set_auth_database_path
from quan_ly_ho_so.word.export import build_document, combine_booklet, generate_document



TEMPLATE = Path(__file__).resolve().parent.parent / "resources" / "Mau_Ho_So_Thanh_Nien.docx"


def create_test_workbook(path):
    headers = ["STT"]
    for _, section_headers in app.FORM_GROUPS:
        for header in section_headers:
            if header not in headers:
                headers.append(header)
    records = [
        {
            "STT": 1,
            "TÊN THƯỜNG DÙNG": "NGUYỄN VĂN AN",
            "Tên khai sinh": "Nguyễn Văn An",
            "Năm sinh": 2005,
            "Căn cước": "001205000001",
            "Nghề nghiệp": "Sinh viên",
            "Văn hóa": "12/12",
            "Dân tộc": "Kinh",
            "Tôn giáo": "Không",
            "Thường trú": "Hà Nội",
        },
        {
            "STT": 2,
            "TÊN THƯỜNG DÙNG": "TRẦN THỊ BÌNH",
            "Năm sinh": 2004,
            "Căn cước": "001204000002",
            "Nghề nghiệp": "Nông dân",
            "Văn hóa": "12/12",
            "Dân tộc": "kinh",
            "Tôn giáo": "không",
            "Nơi ở hiện nay": "Đà Nẵng",
        },
        {
            "STT": 3,
            "TÊN THƯỜNG DÙNG": "PHAN TRẦN GIA HUY",
            "Năm sinh": 2003,
            "Căn cước": "001203000003",
            "Nghề nghiệp": "SINH VIÊN",
            "Văn hóa": "Đại học",
            "Dân tộc": "KINH",
            "Tôn giáo": "Không",
            "Thường trú": "TP Hồ Chí Minh",
        },
    ]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Hồ sơ"
    sheet.append(headers)
    sheet.append([])
    for record in records:
        sheet.append([record.get(header) for header in headers])
    workbook.save(path)
    workbook.close()
    return len(headers)


class QuanLyHoSoTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.workbook_path = Path(self.temp_dir.name) / "records.xlsx"
        self.previous_database = app.state["database"]
        app.state["database"] = Path(self.temp_dir.name) / "cache.sqlite3"
        set_auth_database_path(Path(self.temp_dir.name) / "users.db")
        self.header_count = create_test_workbook(self.workbook_path)
        app.set_workbook(self.workbook_path, persist=False)

    def admin_client(self):
        """A test client already signed in as the administrator (every route needs an account now)."""
        client = app.app.test_client()
        with client.session_transaction() as session:
            session.update(user_id=1, username="admin", role="admin", permissions={}, must_change_password=False)
        return client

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

    def test_reads_records_and_accent_insensitive_search(self):
        self.assertEqual(app.state["record_count"], 3)
        self.assertNotIn("records", app.state)
        matches, count = app.query_records("nguyen", {}, limit=50, offset=0)
        self.assertEqual(count, 1)
        self.assertEqual([record["stt"] for record in matches], ["1"])

        accented_matches, accented_count = app.query_records("Nguyễn", {}, limit=50, offset=0)
        self.assertEqual(accented_count, 1)
        self.assertEqual([record["stt"] for record in accented_matches], ["1"])

    def test_switch_workbook_by_upload_preserves_existing_file_and_settings(self):
        from quan_ly_ho_so.blueprints import main as main_bp
        from quan_ly_ho_so.workbook import manager

        client = self.admin_client()
        upload_dir = Path(self.temp_dir.name) / "uploads"
        settings = Path(self.temp_dir.name) / "settings.json"
        settings.write_text(json.dumps({"flask_secret_key": "keep-this"}), encoding="utf-8")
        with mock.patch.object(main_bp, "UPLOAD_DIR", upload_dir), mock.patch.object(manager, "settings_path", return_value=settings):
            page = client.get("/").get_data(as_text=True)
            self.assertIn("Hoặc đổi bằng cách tải lên bản sao Excel", page)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', page).group(1)
            source = self.workbook_path.read_bytes()

            def upload(token):
                return client.post("/load", data={"csrf_token": token, "workbook": (io.BytesIO(source), "records.xlsx")}, follow_redirects=True)

            self.assertEqual(upload("invalid").status_code, 200)
            self.assertFalse(upload_dir.exists())
            self.assertIn("Đã tải bản sao", upload(csrf).get_data(as_text=True))
            first = app.state["workbook"]
            self.assertEqual(first.read_bytes(), source)
            self.assertIn("Đã tải bản sao", upload(csrf).get_data(as_text=True))
            self.assertNotEqual(app.state["workbook"], first)
            self.assertEqual(first.read_bytes(), source)
            saved = json.loads(settings.read_text(encoding="utf-8"))
            self.assertEqual(saved["flask_secret_key"], "keep-this")
            self.assertEqual(saved["workbook"], str(app.state["workbook"]))

    def test_quick_search_does_not_match_unrelated_profile_fields(self):
        matches, count = app.query_records("Ha Noi", {}, limit=50, offset=0)
        self.assertEqual(count, 0)
        self.assertEqual(matches, [])

    def test_filters_ignore_case_and_accents(self):
        occupation = app.query_filter_options("occupation")[0]
        exact_matches, exact_count = app.query_records("", {"occupation": [occupation]}, limit=500, offset=0)
        normalized_matches, normalized_count = app.query_records(
            "", {"occupation": [app.fold(occupation)]}, limit=500, offset=0
        )
        self.assertGreater(exact_count, 0)
        self.assertEqual(exact_count, normalized_count)
        self.assertEqual([record["stt"] for record in exact_matches], [record["stt"] for record in normalized_matches])

    def test_filters_accept_several_values_and_match_any(self):
        _, one = app.query_records("", {"occupation": ["Sinh viên"]}, limit=500, offset=0)
        _, other = app.query_records("", {"occupation": ["Nông dân"]}, limit=500, offset=0)
        matches, both = app.query_records("", {"occupation": ["Sinh viên", "Nông dân"]}, limit=500, offset=0)
        self.assertGreater(other, 0)
        self.assertEqual(both, one + other)
        _, narrowed = app.query_records("", {"occupation": ["Sinh viên", "Nông dân"], "dien": ["__none__"]}, limit=500, offset=0)
        self.assertEqual(narrowed, both)

    def test_index_page_keeps_several_selected_filter_values(self):
        response = self.admin_client().get("/?occupation=Sinh viên&occupation=Nông dân")
        html = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(html.count('name="occupation" value="Sinh viên" checked'), 1)
        self.assertEqual(html.count('name="occupation" value="Nông dân" checked'), 1)

    def test_quarter_filter_combines_selections_and_other_filters(self):
        client = self.admin_client()
        page = client.get("/").get_data(as_text=True)
        csrf = re.search(r'name="csrf_token" value="([^"]+)"', page).group(1)
        for stt, quarter in (("1", "Khu phố 1"), ("2", "Khu phố 10")):
            response = client.post("/bulk/khu-pho", data={"csrf_token": csrf, "stt": stt, "bulk_quarter": quarter})
            self.assertEqual(response.status_code, 302)

        def matches(**filters):
            html = client.get("/", query_string=filters).get_data(as_text=True)
            return re.findall(r'class="stt">(\d+)</td>', html), html

        rows, html = matches(quarter="khu pho 1")
        self.assertEqual(rows, ["1"])
        self.assertRegex(html, r'name="quarter" value="Khu phố 1"\s+checked')
        self.assertEqual(matches(quarter=["Khu phố 1", "Khu phố 10"])[0], ["1", "2"])
        self.assertEqual(matches(quarter=["Khu phố 1", "Khu phố 10"], birth_year="2004")[0], ["2"])
        self.assertEqual(matches(quarter="__none__")[0], ["3"])

    def test_list_export_appends_quarter_before_dien(self):
        from quan_ly_ho_so.workbook.list_export import build_list_workbook

        records, _ = app.query_records("", {}, limit=1, offset=0)
        records[0]["quarter"], records[0]["dien"] = "Khu phố 7", "Dân Quân"
        sheet = build_list_workbook(records, app.LIST_TEMPLATE).active
        headings = {cell.value: cell.column for cell in sheet[1] if cell.value}
        self.assertEqual(headings["Diện"], headings["Khu phố"] + 1)
        self.assertEqual(max(headings.values()), headings["Diện"])
        self.assertEqual([sheet.cell(2, headings["Khu phố"]).value, sheet.cell(2, headings["Diện"]).value], ["Khu phố 7", "Dân Quân"])

    def test_related_documents_are_kept_as_files_and_word_becomes_pdf(self):
        import io
        from unittest import mock

        from PIL import Image

        from quan_ly_ho_so.services import attachments, documents

        picture = io.BytesIO()
        Image.new("RGB", (40, 30), "red").save(picture, "PNG")
        pdf = io.BytesIO()
        Image.new("RGB", (40, 30), "blue").save(pdf, "PDF")

        def fake_word_to_pdf(source, target):
            target.write_bytes(pdf.getvalue())

        def upload(client, csrf, name, content):
            return client.post(
                "/person/1/files",
                data={"csrf_token": csrf, "document": (io.BytesIO(content), name)},
                content_type="multipart/form-data",
            )

        folder = Path(self.temp_dir.name) / "Tài liệu liên quan"
        client = self.admin_client()
        with client, mock.patch.object(attachments, "_word_to_pdf", fake_word_to_pdf), \
                mock.patch.object(documents, "DOCUMENT_DIR", folder):
            form_text = client.get("/person/1/edit").get_data(as_text=True)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', form_text).group(1)
            for name, content in (("ảnh.png", picture), ("đơn.pdf", pdf), ("giấy tờ.docx", io.BytesIO(b"word")), ("ảnh.png", picture)):
                self.assertEqual(upload(client, csrf, name, content.getvalue()).status_code, 302)
            owner = folder / "001205000001"
            self.assertEqual(
                {path.name for path in owner.iterdir()}, {"giấy tờ.pdf", "ảnh (2).png", "ảnh.png", "đơn.pdf"}
            )
            self.assertEqual((owner / "ảnh.png").read_bytes(), picture.getvalue())
            self.assertEqual((owner / "đơn.pdf").read_bytes(), pdf.getvalue())
            self.assertEqual((owner / "giấy tờ.pdf").read_bytes(), pdf.getvalue())
            self.assertEqual(client.get("/person/1/documents/ảnh.png").data, picture.getvalue())
            thumbnail = client.get("/person/1/documents/đơn.pdf?size=thumb")
            self.assertEqual(thumbnail.mimetype, "image/jpeg")
            self.assertTrue(thumbnail.data.startswith(b"\xff\xd8"))
            self.assertIn("attachment", client.get("/person/1/documents/ảnh.png?download=1").headers["Content-Disposition"])
            self.assertIn("đơn.pdf", client.get("/person/1/edit").get_data(as_text=True))
            self.assertEqual(client.get("/person/2/documents/ảnh.png").status_code, 404)
            self.assertEqual(client.get("/person/1/documents/..%2F..%2Fsettings.json").status_code, 404)
            client.post("/person/1/documents/ảnh.png/delete", data={"csrf_token": csrf})
            self.assertFalse((owner / "ảnh.png").exists())
            self.assertEqual(upload(client, csrf, "hỏng.png", b"not an image").status_code, 302)
            self.assertFalse((owner / "hỏng.png").exists())
            documents.move_documents("001205000001", "001205000009")
            self.assertFalse(owner.exists())
            self.assertEqual(len(list((folder / "001205000009").iterdir())), 3)

    def test_created_and_updated_dates_track_changes_and_filter(self):
        import sqlite3
        from datetime import date, timedelta

        today = date.today().isoformat()
        yesterday = (date.today() - timedelta(days=1)).isoformat()
        records, count = app.query_records("", {"created_from": today, "created_to": today}, limit=50, offset=0)
        self.assertEqual(count, 3)
        self.assertTrue(all(record["created_at"] and record["updated_at"] for record in records))
        self.assertEqual(app.query_records("", {"created_to": yesterday}, limit=50, offset=0)[1], 0)

        # Pretend everyone was last touched long ago, then change one row from outside the app.
        connection = sqlite3.connect(app.state["database"])
        with connection:
            connection.execute("UPDATE record_meta SET created_at = '2000-01-01T00:00:00', updated_at = '2000-01-01T00:00:00'")
        connection.close()
        workbook = load_workbook(self.workbook_path)
        workbook.active.cell(3, app.state["headers"]["TÊN THƯỜNG DÙNG"]).value = "UPDATED OUTSIDE APP"
        workbook.save(self.workbook_path)
        workbook.close()
        app.refresh_state(force=True)
        recent, recent_count = app.query_records("", {"updated_from": today}, limit=50, offset=0)
        self.assertEqual([record["stt"] for record in recent], ["1"])
        self.assertEqual(app.query_records("", {"created_to": "2000-01-01"}, limit=50, offset=0)[1], 3)

        # Setting a Diện counts as an update; setting the same one again does not.
        app.set_record_type(app.state["workbook"], "001204000002", "DAN_QUAN")
        app.refresh_state(force=True)
        self.assertEqual(app.query_records("", {"updated_from": today}, limit=50, offset=0)[1], 2)

    def test_bulk_delete_hides_records_and_restore_brings_them_back(self):
        client = self.admin_client()
        with client:
            form_text = client.get("/person/1/edit").get_data(as_text=True)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', form_text).group(1)
            response = client.post("/bulk/delete", data={"csrf_token": csrf, "stt": ["1", "2"]})
            self.assertEqual(response.status_code, 302)
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 1)
            self.assertEqual(app.database_record_count(), 1)
            hidden, hidden_count = app.query_records("", {"deleted": "1"}, limit=50, offset=0)
            self.assertEqual((hidden_count, [record["stt"] for record in hidden]), (2, ["1", "2"]))
            self.assertEqual(app.query_filter_options("occupation"), ["SINH VIÊN"])
            # The workbook still holds the rows, and a resync keeps them hidden.
            app.refresh_state(force=True)
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 1)
            self.assertEqual(app.state["record_count"], 1)
            page = client.get("/").get_data(as_text=True)
            self.assertIn('action="/bulk/delete"', page)
            self.assertNotIn('action="/bulk/restore"', page.split("<tbody>")[1])
            page = client.get("/?deleted=1").get_data(as_text=True)
            self.assertIn("Khôi phục", page)
            self.assertIn('action="/bulk/restore"', page.split("<tbody>")[1])
            self.assertNotIn("Xóa hàng loạt", page)
            client.post("/bulk/restore", data={"csrf_token": csrf, "stt": ["1"]})
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 2)
            self.assertEqual(client.post("/bulk/delete", data={"csrf_token": "wrong", "stt": ["3"]}).status_code, 302)
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 2)

    def test_ca_lists_add_only_new_people_by_citizen_id(self):
        import io

        from quan_ly_ho_so.workbook.ca_import import OTHER_INFO

        ca = Workbook()
        sheet = ca.active
        sheet.append([
            "Số TT", "STT\ntheo diện", "Họ, tên khai sinh\nNgày, tháng, năm sinh", "CCCD", "Nghề nghiệp;\nNơi làm việc",
            "Nơi đăng ký thường trú;\nNơi ở hiện nay của bản thân (tạm trú)", "Dân tộc;\nTôn giáo",
            "Học vấn; Chuyên môn kỹ thuật",
            "Họ tên cha; năm sinh, nghề nghiệp\nHọ tên mẹ; năm sinh, nghề nghiệp\nHọ tên vợ (chồng); năm sinh, nghề nghiệp",
            "Ghi chú", "Khu phố mới", "Khu phố cũ",
        ])
        sheet.append(["3. VẮNG MẶT ĐỊA PHƯƠNG"])
        sheet.append([1, 1, "Lê Văn Mới\n02/11/2002", "079202000111", "Thợ hàn\nCông ty A", "1 Phố A, KP 1\n2 Phố B", "Kinh\nKhông",
                      "12/12\nTrung cấp\nHàn", "Lê Văn Cha 1970,\nNông dân\nTrần Thị Mẹ 1972,\nBuôn bán", "Sức khỏe tốt", 7, 27])
        sheet.append([2, 2, "Trần Đã Có\n01/01/2001", "001205000001", None, None, "Kinh\nKhông", None, None, None, 8, 28])
        sheet.append([3, 3, "Không Có Căn Cước\n05/05/2003", None, None, "3 Phố C", None, None, None, None, 9, 29])
        sheet.append([4, 4, "Phạm Trùng Lặp\n03/03/2000", "079200000222", "Sinh viên", None, None, "12/12", "Phạm Một Mình 1960,\nHưu trí", None, 10, 30])
        sheet.append([5, 5, "Phạm Trùng Lặp\n03/03/2000", "079200000222", None, None, None, None, None, None, 10, 30])
        content = io.BytesIO()
        ca.save(content)

        client = self.admin_client()
        job_before = app.find_record("1")["data"]["Nghề nghiệp"]
        with client:
            form_text = client.get("/person/1/edit").get_data(as_text=True)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', form_text).group(1)
            response = client.post(
                "/import/ca",
                data={"csrf_token": csrf, "ca_files": (io.BytesIO(content.getvalue()), "kp7.xlsx")},
                content_type="multipart/form-data",
            )
            self.assertEqual(response.status_code, 302)
            # Step one only reads the file: nothing is written until the manager confirms.
            preview = client.get("/").get_data(as_text=True)
            self.assertIn("chưa thêm gì vào Excel tổng", preview)
            self.assertIn("2 sẽ được thêm mới", preview)
            self.assertIn("1 sẽ được cập nhật", preview)
            self.assertIn("Thêm 2 mới và cập nhật 1 người", preview)
            # The person already held (matched by CCCD) is shown with what would change, old -> new.
            update_section = preview.split("Sẽ được cập nhật theo file CA")[1].split("</details>")[0]
            self.assertIn("TÊN THƯỜNG DÙNG: <s>Nguyễn Văn An</s> → <strong>Trần Đã Có</strong>", update_section)
            self.assertIn("Khu phố: <strong>Khu phố 8</strong>", update_section)
            # Two of the three people already in Excel are not in the file: listed in the preview, no popup.
            self.assertNotIn('id="missing-ca-dialog"', preview)
            self.assertIn("2 người trong Excel tổng không có trong file CA", preview)
            missing_section = preview.split("không có trong file CA (2)")[1].split("</details>")[0]
            self.assertIn("Trần Thị Bình", missing_section)
            self.assertIn("Phan Trần Gia Huy", missing_section)
            self.assertNotIn("Nguyễn Văn An", missing_section)
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 3)
            self.assertEqual(list(self.workbook_path.parent.glob("records.backup-*.xlsx")), [])
            client.post("/import/ca/cancel", data={"csrf_token": csrf})
            self.assertNotIn("chưa thêm gì", client.get("/").get_data(as_text=True))
            self.assertEqual(client.post("/import/ca/confirm", data={"csrf_token": csrf}).status_code, 302)
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 3)

            client.post(
                "/import/ca",
                data={"csrf_token": csrf, "ca_files": (io.BytesIO(content.getvalue()), "kp7.xlsx")},
                content_type="multipart/form-data",
            )
            self.assertEqual(client.post("/import/ca/confirm", data={"csrf_token": csrf}).status_code, 302)
            page = client.get("/").get_data(as_text=True)
            self.assertIn("2 thêm mới", page)
            self.assertIn("1 cập nhật", page)
            self.assertIn("Đã cập nhật theo file CA (1)", page)
            self.assertIn("Không Có Căn Cước", page)
            self.assertNotIn("Kết quả nhập file CA", client.get("/").get_data(as_text=True))

        self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 5)
        added = app.query_records("", {"created_from": "2000-01-01"}, limit=50, offset=0)[0][-2:]
        first, second = added
        self.assertEqual((first["stt"], first["name"], first["citizen_id"], first["quarter"]), ("4", "Lê Văn Mới", "079202000111", "Khu phố 7"))
        self.assertEqual(first["data"]["Tên khai sinh"], "LÊ VĂN MỚI")
        self.assertEqual((first["data"]["Ngày sinh"], first["data"]["Tháng sinh"], first["data"]["Năm sinh"]), ("2", "11", "2002"))
        self.assertEqual((first["data"]["Nghề nghiệp"], first["data"]["Nơi làm việc, học tập"]), ("Thợ hàn", "Công ty A"))
        self.assertEqual((first["data"]["Thường trú"], first["data"]["Nơi ở hiện nay"]), ("1 Phố A, KP 1", "2 Phố B"))
        self.assertEqual((first["data"]["Văn hóa"], first["data"]["Chuyên môn"], first["data"]["Ngành đào tạo"]), ("12/12", "Trung cấp", "Hàn"))
        self.assertEqual((first["data"]["Tên cha"], first["data"]["năm sinh cha"], first["data"]["Nghề nghiệp cha"]), ("Lê Văn Cha", "1970", "Nông dân"))
        self.assertEqual((first["data"]["Tên mẹ"], first["data"]["Năm sinh mẹ"]), ("Trần Thị Mẹ", "1972"))
        # A single parent line cannot be told apart, so it stays as written instead of being guessed.
        self.assertEqual(second["data"].get("Tên cha", ""), "")
        self.assertIn("Phạm Một Mình 1960,", second["data"].get(OTHER_INFO, ""))
        self.assertEqual(app.find_record("2")["name"], "Trần Thị Bình")  # not in the file: untouched
        # The person in the file was brought up to date; a blank cell in the file erased nothing.
        updated = app.find_record("1")
        self.assertEqual(updated["name"], "Trần Đã Có")
        self.assertEqual((updated["data"]["Dân tộc"], updated["data"]["Tôn giáo"]), ("Kinh", "Không"))
        self.assertEqual(updated["data"]["Nghề nghiệp"], job_before)
        self.assertEqual(updated["quarter"], "Khu phố 8")
        logs, _ = get_audit_logs()
        update_log = next(entry for entry in logs if entry["action"] == "update" and entry["stt"] == "1")
        self.assertIn("file CA", update_log["details"]["reason"])
        self.assertIn("TÊN THƯỜNG DÙNG", [change["field"] for change in update_log["details"]["changes"]])

        # Importing the same file again finds nothing left to change.
        with client:
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', client.get("/person/1/edit").get_data(as_text=True)).group(1)
            client.post(
                "/import/ca",
                data={"csrf_token": csrf, "ca_files": (io.BytesIO(content.getvalue()), "kp7.xlsx")},
                content_type="multipart/form-data",
            )
            again = client.get("/").get_data(as_text=True)
            self.assertIn("0 sẽ được thêm mới", again)
            self.assertIn("0 sẽ được cập nhật", again)
            self.assertNotIn("Cập nhật 0", again)
        self.assertEqual(list(self.workbook_path.parent.glob("records.backup-*.xlsx")), [])

    def test_ca_preview_is_session_scoped_and_rejects_newer_workbook(self):
        from tests.check_live_features import LiveFeatures

        clients = [self.admin_client(), self.admin_client()]
        tokens = [re.search(r'name="csrf_token" value="([^"]+)"', c.get("/").get_data(as_text=True)).group(1) for c in clients]
        for client, csrf in zip(clients, tokens):
            client.post("/import/ca", data={"csrf_token": csrf, "ca_files": (io.BytesIO(LiveFeatures.ca_content()), "ca.xlsx")})
        clients[1].post("/import/ca/cancel", data={"csrf_token": tokens[1]})
        self.assertIn("chưa thêm gì", clients[0].get("/").get_data(as_text=True))
        workbook = load_workbook(self.workbook_path)
        workbook.active.cell(3, app.state["headers"]["Nghề nghiệp"], "NEWER TEST")
        workbook.save(self.workbook_path)
        workbook.close()
        before = self.workbook_path.read_bytes()
        result = clients[0].post("/import/ca/confirm", data={"csrf_token": tokens[0]}, follow_redirects=True)
        self.assertIn("đã thay đổi từ lúc xem trước", result.get_data(as_text=True))
        self.assertEqual(self.workbook_path.read_bytes(), before)

    def test_access_is_limited_to_the_local_network_and_needs_an_account(self):
        client = app.app.test_client()
        self.assertEqual(client.get("/", environ_overrides={"REMOTE_ADDR": "8.8.8.8"}).status_code, 403)
        self.assertEqual(client.get("/login", environ_overrides={"REMOTE_ADDR": "8.8.8.8"}).status_code, 403)
        self.assertEqual(client.get("/tra-cuu", environ_overrides={"REMOTE_ADDR": "::ffff:8.8.8.8"}).status_code, 403)
        self.assertEqual(client.get("/login", environ_overrides={"REMOTE_ADDR": "192.168.1.20"}).status_code, 200)
        self.assertEqual(client.get("/tra-cuu", environ_overrides={"REMOTE_ADDR": "192.168.1.20"}).status_code, 200)
        locked = client.get("/person/1/edit")
        self.assertEqual(locked.status_code, 302)
        self.assertIn("/login", locked.headers["Location"])
        self.assertEqual(self.admin_client().get("/").status_code, 200)

    def test_citizen_id_must_be_exactly_twelve_digits_when_typed_in(self):
        from quan_ly_ho_so.forms.fields import CITIZEN_ID_ERROR

        guest = app.app.test_client()
        with guest:
            page = guest.get("/tra-cuu").get_data(as_text=True)
            self.assertIn('maxlength="12"', page)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', page).group(1)
            for bad in ("12345678901", "1234567890123", "00120500000a", "001205 00001"):
                for url in ("/tra-cuu", "/tra-cuu/them", "/tra-cuu/save"):
                    response = guest.post(url, data={"csrf_token": csrf, "cccd": bad}, follow_redirects=True)
                    self.assertIn(CITIZEN_ID_ERROR, response.get_data(as_text=True), (url, bad))
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 3)

        staff = self.admin_client()
        with staff:
            form = staff.get("/person/new").get_data(as_text=True)
            self.assertIn('maxlength="12"', form)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', form).group(1)
            signature = re.search(r'name="signature" value="([^"]*)"', form).group(1)
            name_column, cccd_column = app.state["headers"]["TÊN THƯỜNG DÙNG"], app.state["headers"]["Căn cước"]

            def save(original_stt, name, cccd):
                data = {"csrf_token": csrf, "signature": signature, f"column_{name_column}": name, f"column_{cccd_column}": cccd}
                if original_stt:
                    data["original_stt"] = original_stt
                return staff.post("/person/save", data=data).get_data(as_text=True)

            self.assertIn(CITIZEN_ID_ERROR, save("", "NGƯỜI MỚI", "12345"))
            self.assertEqual(app.query_records("", {}, limit=50, offset=0)[1], 3)
            # A CCCD already in the workbook that is not 12 digits does not stop the record being edited...
            connection = __import__("sqlite3").connect(app.state["database"])
            connection.execute("UPDATE records SET citizen_id = '12345' WHERE stt = '1'")
            connection.commit()
            connection.close()
            self.assertNotIn(CITIZEN_ID_ERROR, save("1", "NGUYỄN VĂN AN SỬA", "12345"))
            # ...but changing it to something else that is not 12 digits does.
            self.assertIn(CITIZEN_ID_ERROR, save("1", "NGUYỄN VĂN AN", "123456"))

    def test_filter_options_group_case_variations(self):
        options = app.query_filter_options("ethnicity")
        kinh_options = [value for value in options if app.fold(value) == "kinh"]
        self.assertEqual(len(kinh_options), 1)

    def test_external_excel_change_is_synchronized(self):
        workbook = load_workbook(self.workbook_path)
        name_column = app.state["headers"]["TÊN THƯỜNG DÙNG"]
        workbook.active.cell(3, name_column).value = "UPDATED OUTSIDE APP"
        workbook.save(self.workbook_path)
        workbook.close()

        self.assertTrue(app.refresh_state())
        self.assertEqual(app.find_record("1")["name"], "Updated Outside App")

    def test_failed_sync_keeps_previous_sqlite_data(self):
        self.workbook_path.write_bytes(b"not an Excel workbook")
        self.assertFalse(app.refresh_state(force=True))
        self.assertEqual(app.database_record_count(), 3)
        self.assertIsNotNone(app.find_record("1"))

    def test_edit_and_add_preserve_workbook_shape(self):
        signature = app.signature_token(app.state["signature"])
        name_column = app.state["headers"]["TÊN THƯỜNG DÙNG"]
        row, stt = app.save_person(
            self.workbook_path, app.state["sheet"], {name_column: "EDITED TEST"}, signature, original_stt="1"
        )
        self.assertEqual((row, stt), (3, "1"))

        app.set_workbook(self.workbook_path, persist=False)
        signature = app.signature_token(app.state["signature"])
        row, stt = app.save_person(
            self.workbook_path, app.state["sheet"], {name_column: "ADDED TEST"}, signature
        )
        self.assertEqual((row, stt), (6, "4"))
        self.assertEqual(list(self.workbook_path.parent.glob("records.backup-*.xlsx")), [])
        workbook = load_workbook(self.workbook_path, read_only=True, data_only=False)
        sheet = workbook.active
        self.assertEqual(sheet.cell(3, name_column).value, "Edited Test")
        self.assertEqual(sheet.cell(6, name_column).value, "Added Test")
        self.assertEqual(sheet.cell(6, app.state["headers"]["STT"]).value, 4)
        self.assertEqual(sheet.max_column, self.header_count)
        workbook.close()

    def test_manual_backup_copies_active_workbook_without_switching(self):
        client = self.admin_client()
        before = self.workbook_path.read_bytes()
        page = client.get("/").get_data(as_text=True)
        form = re.search(r'action="/backup-excel" method="post"><input type="hidden" name="csrf_token" value="([^"]+)"', page)
        self.assertIsNotNone(form)
        client.post("/backup-excel", data={"csrf_token": "bad"})
        self.assertEqual(list(self.workbook_path.parent.glob("records.backup-*.xlsx")), [])
        for _ in range(2):
            result = client.post("/backup-excel", data={"csrf_token": form[1]}, follow_redirects=True)
            self.assertIn("Đã sao lưu Excel", result.get_data(as_text=True))
        backups = list(self.workbook_path.parent.glob("records.backup-*.xlsx"))
        self.assertEqual(len(backups), 2)
        self.assertTrue(all(backup.read_bytes() == before for backup in backups))
        self.assertEqual(app.state["workbook"], self.workbook_path.resolve())
        self.assertEqual(self.workbook_path.read_bytes(), before)

    def test_stale_form_is_rejected(self):
        signature = app.signature_token(app.state["signature"])
        workbook = load_workbook(self.workbook_path)
        workbook.active["C3"] = "CHANGED OUTSIDE APP"
        workbook.save(self.workbook_path)
        workbook.close()
        with self.assertRaises(app.StaleWorkbookError):
            app.save_person(
                self.workbook_path,
                app.state["sheet"],
                {app.state["headers"]["TÊN THƯỜNG DÙNG"]: "STALE EDIT"},
                signature,
                original_stt="1",
            )

    def test_workbook_changed_after_staging_is_not_overwritten(self):
        signature = app.signature_token(app.state["signature"])
        name_column = app.state["headers"]["TÊN THƯỜNG DÙNG"]
        updated_name = "NAME FROM A SAVE THAT FINISHED FIRST"

        def load_staged_workbook(path, **options):
            if options["read_only"]:
                current = load_workbook(self.workbook_path)
                current.active.cell(3, name_column).value = updated_name
                current.save(self.workbook_path)
                current.close()
            return load_workbook(path, **options)

        with mock.patch("quan_ly_ho_so.workbook.writer.load_workbook", side_effect=load_staged_workbook):
            with self.assertRaises(app.StaleWorkbookError):
                app.save_person(
                    self.workbook_path, app.state["sheet"], {name_column: "STALE EDIT"}, signature, original_stt="1",
                )

        saved = load_workbook(self.workbook_path)
        try:
            self.assertEqual(saved.active.cell(3, name_column).value, updated_name)
        finally:
            saved.close()

    def test_inserted_word_values_are_bold_in_single_document_and_booklet(self):
        first, _ = build_document(self.workbook_path, app.state["sheet"], 3, TEMPLATE)
        second, _ = build_document(self.workbook_path, app.state["sheet"], 4, TEMPLATE)
        for doc in (first, combine_booklet([first, second], TEMPLATE)):
            birth_name = next(p for p in doc.paragraphs if p.text.startswith("Họ, chữ đệm và tên khai sinh"))
            self.assertIn("NGUYỄN VĂN AN", birth_name.text)
            common_name = next(p for p in doc.paragraphs if p.text.startswith("Họ, chữ đệm và tên thường dùng:"))
            self.assertTrue(common_name.text.startswith("Họ, chữ đệm và tên thường dùng: Nguyễn Văn An"))
            self.assertFalse(common_name.runs[0].bold)
            self.assertTrue(any(run.bold and run.text == "Nguyễn Văn An" for run in common_name.runs))
            birth = next(p for p in doc.paragraphs if p.text.startswith("Sinh ngày:") and "2005" in p.text)
            self.assertTrue(any(run.bold and run.text == "2005" for run in birth.runs))
            self.assertTrue(any("Giới tính" in run.text and not run.bold for run in birth.runs))
            self.assertNotIn("{{", "\n".join(p.text for p in doc.paragraphs))

    def test_browser_routes_and_word_generation(self):
        client = app.app.test_client()
        with client:
            unauth = client.get("/person/1/edit")
            self.assertEqual(unauth.status_code, 302)
            self.assertIn("/login", unauth.headers.get("Location", ""))

            login_page = client.get("/login")
            self.assertEqual(login_page.status_code, 200)
            csrf_login = re.search(r'name="csrf_token" value="([^"]+)"', login_page.get_data(as_text=True)).group(1)
            login_resp = client.post("/login", data={"username": "admin", "password": "admin123", "csrf_token": csrf_login})
            self.assertEqual(login_resp.status_code, 302)
            self.assertIn("/force-change-password", login_resp.headers.get("Location", ""))
            with client.session_transaction() as sess:
                sess["must_change_password"] = False

            response = client.get("/")
            self.assertEqual(response.status_code, 200)
            self.assertIn("Phan Trần Gia Huy".encode("utf-8"), response.data)
            page = response.get_data(as_text=True)
            self.assertIn("Tìm kiếm hồ sơ", page)
            self.assertIn("Bộ lọc nâng cao", page)
            self.assertIn("Thêm hồ sơ", page)
            response = client.get("/?q=nguyen&birth_year=2005")
            self.assertEqual(response.status_code, 200)
            self.assertIn('<details class="advanced" open>', response.get_data(as_text=True))
            form = client.get("/person/1/edit")
            self.assertEqual(form.status_code, 200)
            form_text = form.get_data(as_text=True)
            self.assertIn("Cập nhật hồ sơ", form_text)
            self.assertIn("Thông tin cá nhân", form_text)
            self.assertIn('<button type="submit">Lưu</button>', form_text)
            self.assertIn(">Xem trước</a>", form_text)
            self.assertNotIn("Quay lại danh sách", form_text)
            self.assertIn("justify-content: center;", form_text)
            self.assertIn('<details class="section-card" open>', form_text)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', form_text).group(1)
            response = client.post("/generate/1", data={"csrf_token": csrf}, follow_redirects=False)
            self.assertEqual(response.status_code, 302)
        output_dir = self.workbook_path.parent / DEFAULT_OUTPUT_NAME
        first = generate_document(self.workbook_path, app.state["sheet"], 3, TEMPLATE, output_dir)
        second = generate_document(self.workbook_path, app.state["sheet"], 3, TEMPLATE, output_dir)
        self.assertTrue(first.is_file())
        self.assertTrue(second.is_file())
        self.assertNotEqual(first, second)

    def test_name_casing_rules_across_cache_save_and_exports(self):
        from quan_ly_ho_so.workbook.dien_export import build_dien_workbook
        from quan_ly_ho_so.workbook.list_export import build_list_workbook

        # Existing workbook rows are normalized on sync: Tên khai sinh -> UPPER, TÊN THƯỜNG DÙNG -> Title Case.
        record = app.find_record("1")
        self.assertEqual(record["name"], "Nguyễn Văn An")
        self.assertEqual(record["data"]["TÊN THƯỜNG DÙNG"], "Nguyễn Văn An")
        self.assertEqual(record["data"]["Tên khai sinh"], "NGUYỄN VĂN AN")

        # Saving mixed/lowercase/uppercase inputs normalizes both in Excel and in cache.
        client = self.admin_client()
        with client:
            form_html = client.get("/person/new").get_data(as_text=True)
            self.assertIn('data-format="upper"', form_html)
            self.assertIn('data-format="title"', form_html)
            csrf = re.search(r'name="csrf_token" value="([^"]+)"', form_html).group(1)
            signature = re.search(r'name="signature" value="([^"]*)"', form_html).group(1)
            common_col = app.state["headers"]["TÊN THƯỜNG DÙNG"]
            birth_col = app.state["headers"]["Tên khai sinh"]
            cccd_col = app.state["headers"]["Căn cước"]
            resp = client.post(
                "/person/save",
                data={
                    "csrf_token": csrf,
                    "signature": signature,
                    f"column_{common_col}": "nguyễn ĐỨC huy",
                    f"column_{birth_col}": "nguyễn đức huy",
                    f"column_{cccd_col}": "001206000099",
                },
                follow_redirects=False,
            )
            self.assertEqual(resp.status_code, 302)

        saved_record = app.find_record("4")
        self.assertEqual(saved_record["name"], "Nguyễn Đức Huy")
        self.assertEqual(saved_record["data"]["TÊN THƯỜNG DÙNG"], "Nguyễn Đức Huy")
        self.assertEqual(saved_record["data"]["Tên khai sinh"], "NGUYỄN ĐỨC HUY")

        wb = load_workbook(self.workbook_path, read_only=True, data_only=False)
        try:
            sheet = wb.active
            self.assertEqual(sheet.cell(6, common_col).value, "Nguyễn Đức Huy")
            self.assertEqual(sheet.cell(6, birth_col).value, "NGUYỄN ĐỨC HUY")
        finally:
            wb.close()

        # List export and Diện export preserve the rules.
        list_sheet = build_list_workbook([saved_record], app.LIST_TEMPLATE).active
        list_headers = {cell.value: cell.column for cell in list_sheet[1] if cell.value}
        self.assertEqual(list_sheet.cell(2, list_headers["TÊN THƯỜNG DÙNG"]).value, "Nguyễn Đức Huy")
        self.assertEqual(list_sheet.cell(2, list_headers["Tên khai sinh"]).value, "NGUYỄN ĐỨC HUY")

        from quan_ly_ho_so.config import DIEN_TEMPLATE_DIR
        dien_template = DIEN_TEMPLATE_DIR / "Mau_Dan_Quan.xlsx"
        dien_sheet = build_dien_workbook([saved_record], dien_template).active
        self.assertIn("NGUYỄN ĐỨC HUY", str(list(dien_sheet.values)))



if __name__ == "__main__":
    unittest.main()
