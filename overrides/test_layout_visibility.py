import ast
import unittest
from pathlib import Path


class WorksheetLayoutVisibilityTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.source = Path("app.py").read_text(encoding="utf-8")
        cls.tree = ast.parse(cls.source)
        cls.app_class = next(
            node for node in cls.tree.body
            if isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp"
        )
        cls.build_ui = next(
            node for node in cls.app_class.body
            if isinstance(node, ast.FunctionDef) and node.name == "_build_ui"
        )

    def test_status_bar_uses_fixed_bottom_overlay_and_grid_reserves_space(self):
        status_place = next(
            node for node in ast.walk(self.build_ui)
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
            and node.func.attr == "place" and isinstance(node.func.value, ast.Attribute)
            and isinstance(node.func.value.value, ast.Name)
            and node.func.value.value.id == "self" and node.func.value.attr == "status_frame"
        )
        place_args = {kw.arg: kw.value for kw in status_place.keywords}
        self.assertIn("relwidth", place_args)
        self.assertIn("height", place_args)
        self.assertIn("rely", place_args)
        grid_pack = next(
            node for node in ast.walk(self.build_ui)
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
            and node.func.attr == "pack" and isinstance(node.func.value, ast.Attribute)
            and isinstance(node.func.value.value, ast.Name)
            and node.func.value.value.id == "self" and node.func.value.attr == "grid_frame"
        )
        pady = next((kw.value for kw in grid_pack.keywords if kw.arg == "pady"), None)
        self.assertIsNotNone(pady, "worksheet must reserve space for the fixed status bar")
        self.assertFalse(any(kw.arg == "before" for kw in grid_pack.keywords))

    def test_grid_frame_has_only_one_initial_pack_call(self):
        calls = []
        for node in ast.walk(self.build_ui):
            if (isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
                    and node.func.attr == "pack" and isinstance(node.func.value, ast.Attribute)
                    and isinstance(node.func.value.value, ast.Name)
                    and node.func.value.value.id == "self"
                    and node.func.value.attr == "grid_frame"):
                calls.append(node)
        self.assertEqual(len(calls), 1)


if __name__ == "__main__":
    unittest.main()
