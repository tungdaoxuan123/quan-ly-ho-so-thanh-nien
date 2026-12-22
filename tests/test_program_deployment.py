import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from quan_ly_ho_so.deployment import (
    APP_EXE, LEGACY_DIRECTORY, MANIFEST, archive_flat_entrypoints, publish_program, restore_flat_entrypoints, retire_program,
)


class ProgramDeploymentTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.payload = self.root / "payload"
        self.install = self.root / "installed"
        self.payload.mkdir()
        (self.payload / APP_EXE).write_bytes(b"example executable")
        (self.payload / "library").mkdir()
        (self.payload / "library" / "runtime.dll").write_bytes(b"example library")

    def test_new_generation_keeps_previous_program_and_unknown_files(self):
        first = publish_program(self.payload, self.install, "1.0.1")
        extra = self.install / "legacy-settings.json"
        extra.write_text("legacy data")
        (self.payload / APP_EXE).write_bytes(b"updated executable")
        second = publish_program(self.payload, self.install, "1.0.1")
        self.assertNotEqual(first, second)
        self.assertEqual((first / APP_EXE).read_bytes(), b"example executable")
        self.assertEqual((second / APP_EXE).read_bytes(), b"updated executable")
        self.assertEqual(extra.read_text(), "legacy data")

    def test_retirement_preserves_unknown_and_changed_files(self):
        program = publish_program(self.payload, self.install, "1.0.1")
        extra = program / "report.xlsx"
        extra.write_bytes(b"personal report")
        library = program / "library" / "runtime.dll"
        library.write_bytes(b"changed outside the installer")
        self.assertFalse(retire_program(self.install, program))
        self.assertFalse((program / APP_EXE).exists())
        self.assertEqual(extra.read_bytes(), b"personal report")
        self.assertEqual(library.read_bytes(), b"changed outside the installer")

    def test_locked_file_rolls_back_all_moves(self):
        program = publish_program(self.payload, self.install, "1.0.1")
        original_rename = Path.rename

        def rename(source, destination):
            if source.name == "runtime.dll" and program in source.parents:
                raise PermissionError("locked")
            return original_rename(source, destination)

        with patch.object(Path, "rename", rename):
            with self.assertRaises(PermissionError):
                retire_program(self.install, program)
        self.assertTrue((program / APP_EXE).is_file())
        self.assertTrue((program / MANIFEST).is_file())
        self.assertTrue((program / "library" / "runtime.dll").is_file())

    def test_invalid_manifest_path_cannot_retire_legacy_data(self):
        program = publish_program(self.payload, self.install, "1.0.1")
        extra = self.install / "keep.txt"
        extra.write_text("legacy data")
        manifest = program / MANIFEST
        inventory = json.loads(manifest.read_text(encoding="utf-8"))
        inventory["../keep.txt"] = inventory[APP_EXE]
        manifest.write_text(json.dumps(inventory), encoding="utf-8")
        with self.assertRaises(ValueError):
            retire_program(self.install, program)
        self.assertEqual(extra.read_text(), "legacy data")
        self.assertTrue((program / APP_EXE).is_file())

    def test_flat_install_archives_only_its_launchers_and_can_restore_them(self):
        self.install.mkdir()
        (self.install / APP_EXE).write_bytes(b"legacy app")
        (self.install / "Uninstall.exe").write_bytes(b"legacy uninstall")
        unrelated = self.install / "settings.json"
        unrelated.write_text("preserve")
        archive_flat_entrypoints(self.install)
        archive_flat_entrypoints(self.install)
        self.assertFalse((self.install / APP_EXE).exists())
        self.assertFalse((self.install / "Uninstall.exe").exists())
        self.assertEqual((self.install / LEGACY_DIRECTORY / "Uninstall.exe.disabled").read_bytes(), b"legacy uninstall")
        self.assertEqual(unrelated.read_text(), "preserve")
        restore_flat_entrypoints(self.install)
        self.assertEqual((self.install / APP_EXE).read_bytes(), b"legacy app")
        self.assertEqual((self.install / "Uninstall.exe").read_bytes(), b"legacy uninstall")
        self.assertFalse((self.install / LEGACY_DIRECTORY).exists())

    def test_locked_flat_uninstaller_leaves_the_old_app_enabled(self):
        self.install.mkdir()
        (self.install / APP_EXE).write_bytes(b"legacy app")
        (self.install / "Uninstall.exe").write_bytes(b"legacy uninstall")
        old_rename = Path.rename

        def rename(source, destination):
            if source.name == "Uninstall.exe":
                raise PermissionError("uninstaller is open")
            return old_rename(source, destination)

        with patch.object(Path, "rename", rename):
            with self.assertRaises(PermissionError):
                archive_flat_entrypoints(self.install)
        self.assertTrue((self.install / APP_EXE).is_file())
        self.assertTrue((self.install / "Uninstall.exe").is_file())
        self.assertFalse((self.install / LEGACY_DIRECTORY).exists())
