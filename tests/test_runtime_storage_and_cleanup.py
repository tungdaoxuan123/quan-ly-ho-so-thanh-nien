"""Tests for runtime data directory (data/) and 1-day cached .docx cleanup."""

from __future__ import annotations

import os
import re
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

import quan_ly_ho_so.app as app_module
from quan_ly_ho_so import config as config_module
from quan_ly_ho_so import state as state_module
from quan_ly_ho_so.auth import config as auth_config
from quan_ly_ho_so.config import DEFAULT_OUTPUT_NAME
from quan_ly_ho_so.services.audit import _audit_database_path
from quan_ly_ho_so.utils import process as process_module
from quan_ly_ho_so.version import APP_NAME
from tests.test_quan_ly_ho_so import create_test_workbook


class RuntimeStorageTests(unittest.TestCase):
    def test_runtime_files_default_to_data_folder(self):
        with tempfile.TemporaryDirectory() as temp:
            data_dir = Path(temp) / "data"
            with (
                mock.patch.object(state_module, "DATA_DIR", data_dir),
                mock.patch.object(state_module, "_settings_file", None),
                mock.patch.dict(state_module.state, {"database": None}),
                mock.patch.object(auth_config, "_auth_database_override", None),
            ):
                settings = state_module.settings_path()
                cache_db = state_module.default_database_path()
                audit_db = _audit_database_path()
                users_db = auth_config.auth_database_path()

                self.assertTrue(data_dir.is_dir())
                self.assertEqual(settings, data_dir / "settings.json")
                self.assertEqual(cache_db, data_dir / "cache.sqlite3")
                self.assertEqual(audit_db, data_dir / "audit.sqlite3")
                self.assertEqual(users_db, (data_dir / "users.db").resolve())

    def test_storage_root_uses_programdata_when_frozen(self):
        with tempfile.TemporaryDirectory() as temp:
            program_data = Path(temp) / "ProgramData"
            local_app_data = Path(temp) / "LocalAppData"
            with (
                mock.patch.object(config_module.sys, "frozen", True, create=True),
                mock.patch.dict(
                    os.environ,
                    {
                        "QLHS_DATA_DIR": "",
                        "PROGRAMDATA": str(program_data),
                        "LOCALAPPDATA": str(local_app_data),
                    },
                    clear=False,
                ),
            ):
                resolved = config_module.storage_root()
                self.assertEqual(resolved, program_data / APP_NAME)
                self.assertTrue(resolved.is_dir())

    def test_storage_root_falls_back_to_localappdata_when_programdata_unwritable(self):
        with tempfile.TemporaryDirectory() as temp:
            program_data = Path(temp) / "ProgramData"
            local_app_data = Path(temp) / "LocalAppData"

            def fake_writable(candidate: Path) -> bool:
                if candidate == program_data / APP_NAME:
                    return False
                candidate.mkdir(parents=True, exist_ok=True)
                return True

            with (
                mock.patch.object(config_module.sys, "frozen", True, create=True),
                mock.patch.object(config_module, "_is_writable_dir", side_effect=fake_writable),
                mock.patch.dict(
                    os.environ,
                    {
                        "QLHS_DATA_DIR": "",
                        "PROGRAMDATA": str(program_data),
                        "LOCALAPPDATA": str(local_app_data),
                    },
                    clear=False,
                ),
            ):
                resolved = config_module.storage_root()
                self.assertEqual(resolved, local_app_data / APP_NAME)

    def test_storage_root_honors_qlhs_data_dir_override(self):
        with tempfile.TemporaryDirectory() as temp:
            custom_dir = Path(temp) / "custom-storage"
            with mock.patch.dict(os.environ, {"QLHS_DATA_DIR": str(custom_dir)}, clear=False):
                self.assertEqual(config_module.storage_root(), custom_dir.resolve())

    def test_pid_file_and_single_instance_mutex(self):
        with tempfile.TemporaryDirectory() as temp:
            data_dir = Path(temp) / "data"
            pid_file = process_module.write_pid_file(data_dir)
            self.assertIsNotNone(pid_file)
            self.assertTrue(pid_file.is_file())
            self.assertEqual(pid_file.read_text(encoding="utf-8").strip(), str(os.getpid()))
            process_module.remove_pid_file()
            self.assertFalse(pid_file.exists())

            mutex_name = f"{APP_NAME}_UnitTest_{os.getpid()}"
            with mock.patch.dict(os.environ, {"QLHS_ALLOW_MULTIPLE_INSTANCES": ""}, clear=False):
                process_module.release_instance_lock()
                try:
                    self.assertTrue(process_module.acquire_instance_lock(mutex_name))
                finally:
                    process_module.release_instance_lock()


class DocxCacheCleanupTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.workbook_path = self.root / "records.xlsx"
        self.previous_database = app_module.state["database"]
        app_module.state["database"] = self.root / "data" / "cache.sqlite3"
        auth_config.set_auth_database_path(self.root / "data" / "users.db")
        create_test_workbook(self.workbook_path)
        app_module.set_workbook(self.workbook_path, persist=False)

    def tearDown(self):
        auth_config.set_auth_database_path(None)
        app_module.state.update(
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

    def test_selecting_workbook_and_exporting_keep_preexisting_word_documents(self):
        output_dir = self.root / DEFAULT_OUTPUT_NAME
        output_dir.mkdir(parents=True, exist_ok=True)
        saved_docx = output_dir / "old-export.docx"
        saved_docx.write_bytes(b"previous export")
        old_mtime = time.time() - 2 * 24 * 60 * 60
        os.utime(saved_docx, (old_mtime, old_mtime))
        app_module.set_workbook(self.workbook_path, persist=False)
        self.assertEqual(saved_docx.read_bytes(), b"previous export")

        client = app_module.app.test_client()
        with client.session_transaction() as session:
            session.update(
                user_id=1,
                username="admin",
                role="admin",
                permissions={},
                must_change_password=False,
            )

        page = client.get("/person/1/edit").get_data(as_text=True)
        csrf = re.search(r'name="csrf_token" value="([^"]+)"', page).group(1)

        response = client.post("/generate/1", data={"csrf_token": csrf}, follow_redirects=False)
        self.assertEqual(response.status_code, 302)
        self.assertEqual(saved_docx.read_bytes(), b"previous export")
        self.assertEqual(len(list(output_dir.glob("*.docx"))), 2)


if __name__ == "__main__":
    unittest.main()
