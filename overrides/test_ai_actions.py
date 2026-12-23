import unittest
from unittest.mock import Mock

from openpyxl import Workbook

import ai_plan_engine


class AIPlanEngineTests(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.active.title = "Data"
        self.workbook["Data"]["A1"] = 10
        self.workbook["Data"]["B1"] = "old"
        self.sheet_names = self.workbook.sheetnames

    def test_validate_accepts_safe_value_formula_and_clear_operations(self):
        raw = {
            "summary": "Update three cells",
            "operations": [
                {"type": "set_cell", "cell": "C2", "value": 25},
                {"type": "set_formula", "cell": "D2", "formula": "=C2*2"},
                {"type": "clear_cell", "cell": "B1"},
            ],
        }
        plan = ai_plan_engine.validate_plan(raw, "Data", self.sheet_names)
        self.assertEqual(len(plan["operations"]), 3)
        self.assertEqual(plan["operations"][0]["cell"], "C2")
        self.assertEqual(plan["operations"][1]["formula"], "=C2*2")

    def test_validate_accepts_fenced_json(self):
        fence = chr(96) * 3
        raw = fence + 'json\n{"summary":"x","operations":[{"type":"set_cell","cell":"A2","value":1}]}\n' + fence
        plan = ai_plan_engine.validate_plan(raw, "Data", self.sheet_names)
        self.assertEqual(plan["operations"][0]["value"], 1)

    def test_validate_rejects_invalid_json(self):
        with self.assertRaises(ValueError):
            ai_plan_engine.validate_plan("{not-json", "Data", self.sheet_names)

    def test_validate_rejects_other_worksheet(self):
        self.workbook.create_sheet("Other")
        raw = {"operations": [{"type": "set_cell", "sheet": "Other", "cell": "A1", "value": 1}]}
        with self.assertRaisesRegex(ValueError, "currently active"):
            ai_plan_engine.validate_plan(raw, "Data", self.workbook.sheetnames)

    def test_validate_rejects_invalid_or_duplicate_addresses(self):
        cases = [
            [{"type": "set_cell", "cell": "A0", "value": 1}],
            [
                {"type": "set_cell", "cell": "A1", "value": 1},
                {"type": "clear_cell", "cell": "a1"},
            ],
            [{"type": "set_cell", "cell": "XFE1", "value": 1}],
        ]
        for operations in cases:
            with self.subTest(operations=operations):
                with self.assertRaises(ValueError):
                    ai_plan_engine.validate_plan({"operations": operations}, "Data", self.sheet_names)

    def test_validate_rejects_unsafe_or_unsupported_values(self):
        invalid = [
            {"type": "set_cell", "cell": "A2", "value": "=1+1"},
            {"type": "set_cell", "cell": "A2", "value": {"nested": "object"}},
            {"type": "set_formula", "cell": "A2", "formula": "SUM(A1:A2)"},
            {"type": "run_code", "cell": "A2"},
        ]
        for operation in invalid:
            with self.subTest(operation=operation):
                with self.assertRaises(ValueError):
                    ai_plan_engine.validate_plan({"operations": [operation]}, "Data", self.sheet_names)

    def test_validate_enforces_operation_limit(self):
        operations = [
            {"type": "clear_cell", "cell": "A" + str(row)}
            for row in range(1, ai_plan_engine.MAX_OPERATIONS + 2)
        ]
        with self.assertRaisesRegex(ValueError, "at most"):
            ai_plan_engine.validate_plan({"operations": operations}, "Data", self.sheet_names)

    def test_preview_reports_before_and_after_without_mutation(self):
        plan = ai_plan_engine.validate_plan(
            {"operations": [{"type": "set_cell", "cell": "B1", "value": "new"}]},
            "Data", self.sheet_names
        )
        preview = ai_plan_engine.preview_changes(self.workbook, "Data", plan)
        self.assertEqual(preview[0]["before"], "old")
        self.assertEqual(preview[0]["after"], "new")
        self.assertEqual(self.workbook["Data"]["B1"].value, "old")

    def test_apply_plan_is_one_history_transaction(self):
        plan = ai_plan_engine.validate_plan(
            {"operations": [
                {"type": "set_cell", "cell": "A1", "value": 99},
                {"type": "set_formula", "cell": "C1", "formula": "=A1*2"},
            ]},
            "Data", self.sheet_names
        )
        history_push = Mock()
        count = ai_plan_engine.apply_plan(self.workbook, "Data", plan, history_push)
        self.assertEqual(count, 2)
        self.assertEqual(self.workbook["Data"]["A1"].value, 99)
        self.assertEqual(self.workbook["Data"]["C1"].value, "=A1*2")
        history_push.assert_called_once_with()

    def test_empty_plan_does_not_push_history_or_mutate(self):
        plan = ai_plan_engine.validate_plan({"summary": "No changes", "operations": []}, "Data", self.sheet_names)
        history_push = Mock()
        self.assertEqual(ai_plan_engine.apply_plan(self.workbook, "Data", plan, history_push), 0)
        history_push.assert_not_called()
        self.assertEqual(self.workbook["Data"]["A1"].value, 10)


if __name__ == "__main__":
    unittest.main()
