import tests
import sys
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from quan_ly_ho_so.workbook.manager import native_workbook_dialog


class DialogError(Exception):
    def __init__(self, code):
        self.winerror = code


class WindowsFilePickerTests(unittest.TestCase):
    def setUp(self):
        self.dialog = Mock(return_value=("C:/Hồ sơ thanh niên/Danh sách 2027.xlsx", "", 0))
        self.modules = {
            "win32gui": SimpleNamespace(GetOpenFileNameW=self.dialog, GetForegroundWindow=lambda: 42),
            "win32con": SimpleNamespace(OFN_EXPLORER=0x80000, OFN_FILEMUSTEXIST=0x1000,
                                        OFN_PATHMUSTEXIST=0x800, OFN_NOCHANGEDIR=8),
            "pywintypes": SimpleNamespace(error=DialogError),
        }

    def pick(self):
        with patch.dict(sys.modules, self.modules), patch("sys.platform", "win32"):
            return native_workbook_dialog()

    def test_windows_picker_from_web_worker_preserves_unicode_path(self):
        with ThreadPoolExecutor(max_workers=1) as worker:
            self.assertEqual(worker.submit(self.pick).result(), Path(self.dialog.return_value[0]))
        options = self.dialog.call_args.kwargs
        self.assertEqual(options["hwndOwner"], 42)
        self.assertTrue(options["Flags"] & 8)

    def test_cancel_does_not_select_a_workbook(self):
        self.dialog.side_effect = DialogError(0)
        self.assertIsNone(self.pick())

    def test_packaged_picker_does_not_relaunch_exe(self):
        with patch("sys.frozen", True, create=True), patch("subprocess.run") as run:
            self.assertIsNotNone(self.pick())
            run.assert_not_called()

    def test_dialog_failure_is_handled(self):
        self.dialog.side_effect = DialogError(123)
        with self.assertLogs(level="ERROR"):
            self.assertIsNone(self.pick())
