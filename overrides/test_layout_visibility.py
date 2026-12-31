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

    def test_fixed_bottom_bars_are_packed_before_expanding_grid(self):
        positions = {}
        for node in ast.walk(self.build_ui):
            if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Attribute):
                continue
            if node.func.attr != "pack" or not isinstance(node.func.value, ast.Attribute):
                continue
            receiver = node.func.value
            if not (isinstance(receiver.value, ast.Name) and receiver.value.id == "self"):
                continue
            if receiver.attr in {"grid_frame", "status_frame", "tabs"}:
                positions.setdefault(receiver.attr, node.lineno)
        self.assertIn("status_frame", positions)
        self.assertIn("grid_frame", positions)
        self.assertIn("tabs", positions)
        self.assertLess(positions["tabs"], positions["status_frame"])
        self.assertLess(positions["status_frame"], positions["grid_frame"],
                        "expanding grid must be packed after fixed bottom bars")
        grid_pack = next(
            node for node in ast.walk(self.build_ui)
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
            and node.func.attr == "pack" and isinstance(node.func.value, ast.Attribute)
            and isinstance(node.func.value.value, ast.Name)
            and node.func.value.value.id == "self" and node.func.value.attr == "grid_frame"
        )
        self.assertFalse(
            any(keyword.arg == "before" for keyword in grid_pack.keywords),
            "expanding grid must not be packed before the fixed bottom status bar",
        )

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
