import contextlib
import io
import json
import os
from pathlib import Path
import sqlite3
import tempfile
import unittest
from unittest import mock

from quan_ly_ho_so.migration import MigrationError, backup_installed, main, migrate_legacy


class LegacyMigrationTests(unittest.TestCase):
    def setUp(self):
        sandbox = tempfile.TemporaryDirectory()
        self.addCleanup(sandbox.cleanup)
        self.root = Path(sandbox.name)
        self.portable = self.root / "Bản cũ"
        self.portable.mkdir()
        self.destination = self.root / "ProgramData"
        self.local_data = self.root / "LocalAppData"
        env = mock.patch.dict(os.environ, {"LOCALAPPDATA": str(self.local_data)})
        env.start()
        self.addCleanup(env.stop)

    def sqlite(self, path, script):
        path.parent.mkdir(parents=True, exist_ok=True)
        with contextlib.closing(sqlite3.connect(path)) as db:
            db.executescript(script)
            db.commit()

    def rows(self, path, statement):
        with contextlib.closing(sqlite3.connect(path)) as db:
            return db.execute(statement).fetchall()

    def users(self, path=None):
        path = path or self.portable / "users.db"
        self.sqlite(path, "CREATE TABLE users (username TEXT, role TEXT); INSERT INTO users VALUES ('legacy', 'admin');")
        return path

    def settings(self, folder, workbook=None):
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / "settings.json"
        settings = {"flask_secret_key": "synthetic-session-key"}
        if workbook is not None:
            settings["workbook"] = str(workbook)
        path.write_text(json.dumps(settings, ensure_ascii=False), encoding="utf-8")
        return path

    def test_migrates_external_workbook_without_changing_source_or_account(self):
        auth_path = self.users()
        external_workbook = self.root / "Bảng thật.xlsx"
        original = self.settings(self.portable, external_workbook)
        (self.portable / "Tài liệu liên quan").mkdir()
        (self.portable / "Tài liệu liên quan" / "Hồ sơ.pdf").write_bytes(b"synthetic attachment")
        (self.portable / "HTTPS").mkdir()
        (self.portable / "HTTPS" / "ca.pem").write_bytes(b"synthetic certificate fixture")
        self.destination.mkdir()

        migrate_legacy(self.portable, self.destination)

        target_settings = self.destination / "data" / "settings.json"
        self.assertEqual(json.loads(target_settings.read_text(encoding="utf-8")), json.loads(original.read_text(encoding="utf-8")))
        target_auth = self.destination / "data" / "users.db"
        self.assertEqual(self.rows(target_auth, "SELECT * FROM users"), self.rows(auth_path, "SELECT * FROM users"))
        self.assertEqual((self.destination / "Tài liệu liên quan" / "Hồ sơ.pdf").read_bytes(), b"synthetic attachment")
        self.assertEqual((self.destination / "HTTPS" / "ca.pem").read_bytes(), b"synthetic certificate fixture")
        with self.assertRaises(MigrationError):
            migrate_legacy(self.portable, self.destination)
        self.assertEqual(self.rows(target_auth, "SELECT * FROM users"), [("legacy", "admin")])

    def test_relocates_active_upload_and_its_sqlite_metadata_only(self):
        self.users()
        uploaded = self.portable / "uploads" / "Đang dùng.xlsx"
        uploaded.parent.mkdir()
        uploaded.write_bytes(b"old upload fixture")
        original_settings = self.settings(self.portable, uploaded)
        old_cache = self.portable / "cache.sqlite3"
        self.sqlite(old_cache, """
            CREATE TABLE record_types (workbook TEXT, citizen_id TEXT, type TEXT, quarter TEXT, PRIMARY KEY (workbook, citizen_id));
            CREATE TABLE record_meta (workbook TEXT, citizen_id TEXT, is_deleted INTEGER);
            CREATE TABLE record_files (workbook TEXT, citizen_id TEXT, image BLOB);
            CREATE TABLE cache_metadata (key TEXT PRIMARY KEY, value TEXT);
            INSERT INTO cache_metadata VALUES ('signature', 'old-signature');
        """)
        old_audit = self.portable / "audit.sqlite3"
        self.sqlite(old_audit, "CREATE TABLE profile_edit_requests (workbook TEXT, status TEXT);")
        with contextlib.closing(sqlite3.connect(old_cache)) as db, db:
            db.execute("INSERT INTO record_types VALUES (?, '000000000001', 'Diện test', 'Khu phố test')", (str(uploaded),))
            db.execute("INSERT INTO record_types VALUES ('other workbook', '000000000001', 'Unrelated', NULL)")
            db.execute("INSERT INTO record_meta VALUES (?, '000000000001', 1)", (str(uploaded),))
            db.execute("INSERT INTO record_files VALUES (?, '000000000001', 'image')", (str(uploaded),))
            db.execute("INSERT INTO cache_metadata VALUES ('workbook', ?)", (str(uploaded),))
        with contextlib.closing(sqlite3.connect(old_audit)) as db, db:
            db.execute("INSERT INTO profile_edit_requests VALUES (?, 'pending')", (str(uploaded),))

        migrate_legacy(self.portable, self.destination)

        new_upload = self.destination / "uploads" / uploaded.name
        new_data = self.destination / "data"
        self.assertEqual(new_upload.read_bytes(), uploaded.read_bytes())
        self.assertEqual(json.loads(original_settings.read_text(encoding="utf-8"))["workbook"], str(uploaded))
        self.assertEqual(json.loads((new_data / "settings.json").read_text(encoding="utf-8"))["workbook"], str(new_upload))
        new_cache = new_data / "cache.sqlite3"
        self.assertCountEqual(self.rows(new_cache, "SELECT workbook, type, quarter FROM record_types"), [
            (str(new_upload), "Diện test", "Khu phố test"), ("other workbook", "Unrelated", None),
        ])
        self.assertEqual(self.rows(new_cache, "SELECT workbook, is_deleted FROM record_meta"), [(str(new_upload), 1)])
        self.assertEqual(self.rows(new_cache, "SELECT workbook, image FROM record_files"), [(str(new_upload), "image")])
        self.assertEqual(self.rows(new_cache, "SELECT key, value FROM cache_metadata"), [("workbook", str(new_upload))])
        self.assertEqual(self.rows(new_data / "audit.sqlite3", "SELECT * FROM profile_edit_requests"), [(str(new_upload), "pending")])
        self.assertEqual(self.rows(old_audit, "SELECT * FROM profile_edit_requests"), [(str(uploaded), "pending")])

    def test_uses_legacy_auth_override_and_localappdata_storage(self):
        self.users(self.portable / "custom account" / "authentication.sqlite3")
        (self.portable / "QuanLyHoSoThanhNien.exe").write_bytes(b"marker")
        (self.portable / ".env").write_text(
            'AUTH_DB_PATH="custom account/authentication.sqlite3" # historical config\nSECRET_KEY=synthetic-overridden-key\n',
            encoding="utf-8",
        )
        fallback = self.local_data / "Quan_Ly_Ho_So_Thanh_Nien"
        fallback_settings = self.settings(fallback, self.root / "records.xlsx")

        migrate_legacy(self.portable, self.destination)

        new_settings = json.loads((self.destination / "data" / "settings.json").read_text(encoding="utf-8"))
        self.assertEqual(new_settings["flask_secret_key"], "synthetic-overridden-key")
        self.assertEqual(new_settings["workbook"], json.loads(fallback_settings.read_text(encoding="utf-8"))["workbook"])
        self.assertFalse((self.destination / ".env").exists())

    def test_backup_includes_committed_wal_and_ignores_runtime_pid(self):
        data_dir = self.destination / "data"
        auth_path = self.users(data_dir / "users.db")
        self.settings(data_dir)
        (data_dir / "server.pid").write_text("0", encoding="utf-8")
        with contextlib.closing(sqlite3.connect(auth_path)) as db:
            db.execute("PRAGMA journal_mode = WAL")
            db.execute("INSERT INTO users VALUES ('second user', 'staff')")
            db.commit()
            self.assertTrue(auth_path.with_name("users.db-wal").is_file())
            snapshot = backup_installed(self.destination)

        self.assertEqual(snapshot.parent, self.destination / "backups")
        self.assertCountEqual(self.rows(snapshot / "data" / "users.db", "SELECT * FROM users"), [("legacy", "admin"), ("second user", "staff")])
        self.assertFalse((snapshot / "data" / "server.pid").exists())

    def test_corrupted_database_does_not_publish_and_can_retry(self):
        auth_path = self.portable / "users.db"
        auth_path.write_bytes(b"not a database")
        self.destination.mkdir()

        with self.assertRaises(MigrationError):
            migrate_legacy(self.portable, self.destination)
        self.assertFalse(any(self.destination.iterdir()))
        self.assertEqual(auth_path.read_bytes(), b"not a database")
        auth_path.unlink()
        self.users()
        migrate_legacy(self.portable, self.destination)
        self.assertTrue((self.destination / "data" / "users.db").is_file())

    def test_refuses_ambiguous_data_layout_or_missing_user_database(self):
        self.settings(self.portable)
        self.settings(self.portable / "data")
        with self.assertRaisesRegex(MigrationError, "nhiều bộ"):
            migrate_legacy(self.portable, self.destination)
        (self.portable / "settings.json").unlink()
        with self.assertRaisesRegex(MigrationError, "tài khoản"):
            migrate_legacy(self.portable, self.destination)
        self.assertFalse(self.destination.exists())

    def test_refuses_migration_if_original_active_upload_is_missing(self):
        self.users()
        self.settings(self.portable, self.portable / "uploads" / "missing.xlsx")

        with self.assertRaisesRegex(MigrationError, "Excel đã tải lên"):
            migrate_legacy(self.portable, self.destination)
        self.assertFalse(self.destination.exists())

    def test_refuses_overlapping_paths_and_links(self):
        self.users()
        with self.assertRaisesRegex(MigrationError, "tách riêng"):
            migrate_legacy(self.portable, self.portable / "new data")
        source = self.portable / "data"
        source.mkdir()
        outside = self.settings(self.root)
        os.link(outside, source / "settings.json")
        with self.assertRaisesRegex(MigrationError, "liên kết"):
            migrate_legacy(self.portable, self.destination)
        self.assertFalse(self.destination.exists())

    def test_cli_reports_failure_without_secret_or_data_path(self):
        cli_error = io.StringIO()
        with contextlib.redirect_stderr(cli_error):
            result = main(["--migrate-legacy", str(self.portable), "--data-root", str(self.destination)])

        self.assertEqual(result, 1)
        self.assertNotIn(str(self.root), cli_error.getvalue())
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(main(["--backup-data", "--data-root", str(self.destination)]), 0)
