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

    @staticmethod
    def _widget_pack_calls(function, widget_name):
        return [
            node for node in ast.walk(function)
            if isinstance(node, ast.Call)
            and isinstance(node.func, ast.Attribute)
            and node.func.attr == "pack"
            and isinstance(node.func.value, ast.Attribute)
            and isinstance(node.func.value.value, ast.Name)
            and node.func.value.value.id == "self"
            and node.func.value.attr == widget_name
        ]

    def test_status_bar_is_packed_at_bottom_before_expanding_grid(self):
        status_calls = self._widget_pack_calls(self.build_ui, "status_frame")
        grid_calls = self._widget_pack_calls(self.build_ui, "grid_frame")
        self.assertEqual(len(status_calls), 1, "Status Bar must have one initial pack call")
        self.assertEqual(len(grid_calls), 1, "worksheet grid must have one initial pack call")

        status_pack = status_calls[0]
        grid_pack = grid_calls[0]
        self.assertLess(status_pack.lineno, grid_pack.lineno,
                        "Status Bar must be packed before the expanding worksheet grid")

        status_args = {kw.arg: kw.value for kw in status_pack.keywords}
        self.assertIn("side", status_args)
        self.assertIsInstance(status_args["side"], ast.Constant)
        self.assertEqual(status_args["side"].value, "bottom")
        self.assertIn("fill", status_args)
        self.assertIsInstance(status_args["fill"], ast.Constant)
        self.assertEqual(status_args["fill"].value, "x")
        self.assertIn("before", status_args)
        before = status_args["before"]
        self.assertIsInstance(before, ast.Attribute)
        self.assertIsInstance(before.value, ast.Name)
        self.assertEqual(before.value.id, "self")
        self.assertEqual(before.attr, "grid_frame")

        grid_args = {kw.arg: kw.value for kw in grid_pack.keywords}
        self.assertIn("expand", grid_args)
        self.assertIsInstance(grid_args["expand"], ast.Constant)
        self.assertTrue(grid_args["expand"].value)

    def test_grid_frame_has_only_one_initial_pack_call(self):
        self.assertEqual(len(self._widget_pack_calls(self.build_ui, "grid_frame")), 1)


if __name__ == "__main__":
    unittest.main()
