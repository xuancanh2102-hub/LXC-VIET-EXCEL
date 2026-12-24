import pathlib
import subprocess
import sys
import tempfile
import unittest

PATCH = pathlib.Path(__file__).parent / "patch_ribbon_tools.py"
if not PATCH.exists():
    PATCH = pathlib.Path(__file__).resolve().parents[1] / "patch_ribbon_tools.py"

class RibbonToolsPatchTests(unittest.TestCase):
    def test_adds_existing_managers_to_correct_ribbon_groups(self):
        with tempfile.TemporaryDirectory() as temp:
            root=pathlib.Path(temp)
            app=root/"app.py"
            app.write_text(
                "class SpreadsheetApp:\n"
                "    def __init__(self):\n"
                "        self._lxc_ribbon_commands_v049={'Công thức':[], 'Dữ liệu':[]}\n"
                "    def _lxc_refresh_ribbon_bar_v049(self):\n"
                "        self.refreshed=True\n"
                "    def name_manager(self): pass\n"
                "    def data_validation_manager(self): pass\n"
                "if __name__ == '__main__':\n"
                "    pass\n",encoding="utf-8")
            subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
            namespace={"__name__":"ribbon_test"}
            exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),namespace)
            instance=namespace["SpreadsheetApp"]()
            formula=instance._lxc_ribbon_commands_v049["Công thức"]
            data=instance._lxc_ribbon_commands_v049["Dữ liệu"]
            self.assertEqual([item[1] for item in formula],["Quản lý vùng tên"])
            self.assertEqual([item[1] for item in data],["Kiểm soát dữ liệu"])
            self.assertIs(formula[0][2],instance.name_manager)
            self.assertIs(data[0][2],instance.data_validation_manager)
            self.assertTrue(instance.refreshed)

    def test_is_idempotent_guarded(self):
        with tempfile.TemporaryDirectory() as temp:
            root=pathlib.Path(temp)
            app=root/"app.py"
            app.write_text(
                "class SpreadsheetApp:\n"
                "    def __init__(self): pass\n"
                "if __name__ == '__main__':\n"
                "    pass\n",encoding="utf-8")
            subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
            result=subprocess.run([sys.executable,str(PATCH)],cwd=root,capture_output=True,text=True)
            self.assertNotEqual(result.returncode,0)
            self.assertIn("already applied",result.stdout+result.stderr)

if __name__ == "__main__":
    unittest.main()
