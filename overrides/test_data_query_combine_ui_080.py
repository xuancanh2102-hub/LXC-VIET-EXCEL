import pathlib
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import Mock

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_data_query_combine_ui_080.py" if (HERE / "patch_data_query_combine_ui_080.py").exists() else HERE.parent / "patch_data_query_combine_ui_080.py"

class LXCQueryCombineUiPatchTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = pathlib.Path(self.tmp.name)
        self.app = self.root / "app.py"
        self.app.write_text(
            "class SpreadsheetApp:\n"
            "    def __init__(self):\n"
            "        self._lxc_ribbon_commands_v049 = {'Dữ liệu': []}\n"
            "        self._lxc_refresh_ribbon_bar_v049 = lambda: None\n"
            "if __name__ == '__main__': pass\n",
            encoding="utf-8",
        )
        # The UI patch requires the marker from the preceding Query Studio patch.
        original = self.app.read_text(encoding="utf-8").replace(
            "if __name__ == '__main__': pass",
            "# LXC_DATA_QUERY_079\nif __name__ == '__main__': pass",
        )
        self.app.write_text(original, encoding="utf-8")
        subprocess.run([sys.executable, str(PATCH)], cwd=self.root, check=True, capture_output=True, text=True)
        self.ns = {"__name__": "test_app"}
        exec(compile(self.app.read_text(encoding="utf-8"), str(self.app), "exec"), self.ns)

    def tearDown(self):
        self.tmp.cleanup()

    def test_patch_compiles_and_attaches_dialog(self):
        cls = self.ns["SpreadsheetApp"]
        self.assertTrue(callable(getattr(cls, "_lxc_query_combine_dialog_080", None)))

    def test_init_adds_ribbon_command_once(self):
        obj = self.ns["SpreadsheetApp"]()
        labels = [item[1] for item in obj._lxc_ribbon_commands_v049["Dữ liệu"]]
        self.assertIn("Nối / Gộp bảng", labels)
        self.assertEqual(labels.count("Nối / Gộp bảng"), 1)

    def test_patch_is_idempotent(self):
        before = self.app.read_text(encoding="utf-8")
        subprocess.run([sys.executable, str(PATCH)], cwd=self.root, check=True, capture_output=True, text=True)
        self.assertEqual(before, self.app.read_text(encoding="utf-8"))

    def test_requires_query_studio_dependency(self):
        bad = self.root / "bad"
        bad.mkdir()
        (bad / "app.py").write_text("class SpreadsheetApp: pass\nif __name__ == '__main__': pass\n", encoding="utf-8")
        proc = subprocess.run([sys.executable, str(PATCH)], cwd=bad, capture_output=True, text=True)
        self.assertNotEqual(proc.returncode, 0)

if __name__ == "__main__":
    unittest.main()
