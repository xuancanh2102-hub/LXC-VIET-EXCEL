import json
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook

import ai_plan_engine
import app as lxc_app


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

    def test_fill_range_translates_relative_formulas(self):
        plan = ai_plan_engine.validate_plan(
            {"operations": [{"type": "fill_range", "range": "C2:C4", "formula": "=A2*B2"}]},
            "Data", self.sheet_names
        )
        formulas = [operation["formula"] for operation in plan["operations"]]
        self.assertEqual(formulas, ["=A2*B2", "=A3*B3", "=A4*B4"])

    def test_fill_range_repeats_literal_value(self):
        plan = ai_plan_engine.validate_plan(
            {"operations": [{"type": "fill_range", "range": "D2:D4", "value": "Ready"}]},
            "Data", self.sheet_names
        )
        self.assertEqual([operation["value"] for operation in plan["operations"]], ["Ready"] * 3)

    def test_fill_range_enforces_total_cell_limit_and_overlap(self):
        too_large = {"operations": [{"type": "fill_range", "range": "A1:Z100", "value": 1}]}
        with self.assertRaisesRegex(ValueError, "at most"):
            ai_plan_engine.validate_plan(too_large, "Data", self.sheet_names)
        overlap = {"operations": [
            {"type": "fill_range", "range": "A1:A3", "value": 1},
            {"type": "set_cell", "cell": "A2", "value": 2},
        ]}
        with self.assertRaisesRegex(ValueError, "duplicate"):
            ai_plan_engine.validate_plan(overlap, "Data", self.sheet_names)


    def test_fill_range_rejects_reversed_boundaries(self):
        plan = {"operations": [{"type": "fill_range", "range": "C4:A2", "value": 1}]}
        with self.assertRaisesRegex(ValueError, "end must not precede"):
            ai_plan_engine.validate_plan(plan, "Data", self.sheet_names)

    def test_fill_range_applies_all_cells_in_one_transaction(self):
        plan = ai_plan_engine.validate_plan(
            {"operations": [{"type": "fill_range", "range": "C1:C3", "value": 7}]},
            "Data", self.sheet_names
        )
        history_push = Mock()
        count = ai_plan_engine.apply_plan(self.workbook, "Data", plan, history_push)
        self.assertEqual(count, 3)
        self.assertEqual([self.workbook["Data"][f"C{row}"].value for row in range(1, 4)], [7, 7, 7])
        history_push.assert_called_once_with()

    def test_preview_rejects_merged_cell_placeholders(self):
        self.workbook["Data"].merge_cells("A1:B1")
        plan = ai_plan_engine.validate_plan(
            {"operations": [{"type": "set_cell", "cell": "B1", "value": "x"}]},
            "Data", self.workbook.sheetnames
        )
        with self.assertRaisesRegex(ValueError, "merged-cell"):
            ai_plan_engine.preview_changes(self.workbook, "Data", plan)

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
            {"type": "set_formula", "cell": "A2", "formula": "=[Other.xlsx]Sheet1!A1"},
            {"type": "set_formula", "cell": "A2", "formula": '=HYPERLINK("https://example.com")'},
            {"type": "set_formula", "cell": "A2", "formula": '=WEBSERVICE("https://example.com")'},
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


    def test_apply_plan_rolls_back_partial_changes_on_unexpected_operation(self):
        plan = {"operations": [
            {"type": "set_cell", "cell": "A1", "value": 99},
            {"type": "unexpected", "cell": "B1"},
        ]}
        history_push = Mock()
        with self.assertRaises(ValueError):
            ai_plan_engine.apply_plan(self.workbook, "Data", plan, history_push)
        self.assertEqual(self.workbook["Data"]["A1"].value, 10)
        self.assertEqual(self.workbook["Data"]["B1"].value, "old")
        history_push.assert_called_once_with()

    def test_empty_plan_does_not_push_history_or_mutate(self):
        plan = ai_plan_engine.validate_plan({"summary": "No changes", "operations": []}, "Data", self.sheet_names)
        history_push = Mock()
        self.assertEqual(ai_plan_engine.apply_plan(self.workbook, "Data", plan, history_push), 0)
        history_push.assert_not_called()
        self.assertEqual(self.workbook["Data"]["A1"].value, 10)


class _FakeRoot:
    def winfo_exists(self):
        return True


class _FakeButton:
    def __init__(self):
        self.states = []

    def configure(self, **kwargs):
        self.states.append(kwargs)


class AIPlanApprovalTests(unittest.TestCase):
    def make_app(self):
        instance = lxc_app.SpreadsheetApp.__new__(lxc_app.SpreadsheetApp)
        instance.wb = Workbook()
        instance.wb.active.title = "Data"
        instance.wb["Data"]["A1"] = 10
        instance.current_sheet = "Data"
        instance.path = None
        instance._dirty = False
        instance.root = _FakeRoot()
        instance.status = Mock()
        instance._ai_send_button = _FakeButton()
        instance._ai_plan_button = _FakeButton()
        instance._ai_mode = "spreadsheet"
        instance._ai_append = Mock()
        instance._ai_confirm_plan = Mock(return_value=False)
        instance._lxc_history_push = Mock()
        instance.render_sheet = Mock()
        return instance

    def test_cancelled_plan_does_not_change_workbook(self):
        instance = self.make_app()
        answer = json.dumps({
            "summary": "Set A1 to 20",
            "operations": [{"type": "set_cell", "cell": "A1", "value": 20}],
        })
        instance._ai_confirm_plan.return_value = False
        instance._ai_plan_result(answer, None, "Data", instance.wb, None)
        instance._ai_confirm_plan.assert_called_once()
        self.assertEqual(instance.wb["Data"]["A1"].value, 10)
        instance._lxc_history_push.assert_not_called()

    def test_confirmed_plan_applies_as_one_undoable_transaction(self):
        instance = self.make_app()
        answer = json.dumps({
            "summary": "Set A1 to 20",
            "operations": [{"type": "set_cell", "cell": "A1", "value": 20}],
        })
        instance._ai_confirm_plan.return_value = True
        instance._ai_plan_result(answer, None, "Data", instance.wb, None)
        instance._ai_confirm_plan.assert_called_once()
        self.assertEqual(instance.wb["Data"]["A1"].value, 20)
        instance._lxc_history_push.assert_called_once_with()
        self.assertTrue(instance._dirty)


    def test_plan_is_rejected_if_cad_mode_selected_during_request(self):
        instance = self.make_app()
        instance._ai_mode = "cad"
        answer = json.dumps({
            "summary": "Set A1",
            "operations": [{"type": "set_cell", "cell": "A1", "value": 20}],
        })
        instance._ai_confirm_plan.return_value = True
        instance._ai_plan_result(answer, None, "Data", instance.wb, None)
        instance._ai_confirm_plan.assert_not_called()
        self.assertEqual(instance.wb["Data"]["A1"].value, 10)
        instance._lxc_history_push.assert_not_called()

    def test_plan_is_rejected_if_sheet_changed_during_request(self):
        instance = self.make_app()
        instance.wb.create_sheet("Other")
        instance.current_sheet = "Other"
        answer = json.dumps({
            "summary": "Set A1",
            "operations": [{"type": "set_cell", "cell": "A1", "value": 20}],
        })
        instance._ai_confirm_plan.return_value = True
        instance._ai_plan_result(answer, None, "Data", instance.wb, None)
        instance._ai_confirm_plan.assert_not_called()
        self.assertEqual(instance.wb["Data"]["A1"].value, 10)
        instance._lxc_history_push.assert_not_called()


if __name__ == "__main__":
    unittest.main()
