import ast
import unittest
from pathlib import Path


class CalcEntryPointTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.source = Path("app.py").read_text(encoding="utf-8")
        cls.tree = ast.parse(cls.source)
        cls.methods = {
            node.name: node
            for node in ast.walk(cls.tree)
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        }

    def _self_method_refs(self, method_name):
        method = self.methods[method_name]
        return {
            node.attr
            for node in ast.walk(method)
            if isinstance(node, ast.Attribute)
            and isinstance(node.value, ast.Name)
            and node.value.id == "self"
        }

    def test_embedded_calc_method_is_exposed_in_file_menu_and_ribbon(self):
        self.assertIn("open_in_calc", self.methods)
        refs = self._self_method_refs("_refresh_menus") | self._self_method_refs("_build_ui")
        self.assertIn("open_in_calc", refs)

    def test_direct_calc_open_method_is_exposed_in_file_menu_and_ribbon(self):
        self.assertIn("open_file_directly_in_calc", self.methods)
        refs = self._self_method_refs("_refresh_menus") | self._self_method_refs("_build_ui")
        self.assertIn("open_file_directly_in_calc", refs)

    def test_calc_actions_are_available_in_all_supported_languages(self):
        for key in ('"calc_engine"', '"calc_open_file"'):
            self.assertGreaterEqual(self.source.count(key), 3)

    def test_restore_grid_uses_valid_sibling_pack_anchors(self):
        method = self.methods["_restore_lxc_grid"]
        expected = {"formula_frame", "grid_frame", "tabs"}
        found = set()
        for node in ast.walk(method):
            if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Attribute):
                continue
            if node.func.attr != "pack" or not isinstance(node.func.value, ast.Attribute):
                continue
            receiver = node.func.value
            if not (isinstance(receiver.value, ast.Name) and receiver.value.id == "self"):
                continue
            before = next((kw.value for kw in node.keywords if kw.arg == "before"), None)
            if isinstance(before, ast.Attribute) and isinstance(before.value, ast.Name) and before.value.id == "self":
                if receiver.attr in expected and before.attr == "status_frame":
                    found.add(receiver.attr)
        self.assertEqual(found, expected, "worksheet widgets must pack before their sibling status_frame")

    def test_calc_host_uses_valid_sibling_pack_anchor(self):
        method = self.methods["_show_calc_host"]
        found = False
        for node in ast.walk(method):
            if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Attribute):
                continue
            if node.func.attr != "pack" or not isinstance(node.func.value, ast.Attribute):
                continue
            receiver = node.func.value
            if not (isinstance(receiver.value, ast.Name) and receiver.value.id == "self" and receiver.attr == "calc_host"):
                continue
            before = next((kw.value for kw in node.keywords if kw.arg == "before"), None)
            found = (isinstance(before, ast.Attribute) and isinstance(before.value, ast.Name)
                     and before.value.id == "self" and before.attr == "status_frame")
        self.assertTrue(found, "Calc host must pack before sibling status_frame")

if __name__ == "__main__":
    unittest.main()
