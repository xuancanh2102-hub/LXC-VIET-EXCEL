import os
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
import app


class NamedRangeFormulaResolutionTests(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "Sheet"
        self.ws["A1"] = 0.15
        self.ws["A2"] = 0.20
        self.ws["A3"] = 0.30
        self.ws["B1"] = "=TaxRate*100"
        self.values = {cell.coordinate: cell.value for cell in self.ws._cells.values()}

    def calc(self, formula, sheet="Sheet"):
        values = {cell.coordinate: cell.value for cell in self.wb[sheet]._cells.values()}
        return app.safe_eval_formula(
            formula, values, _workbook=self.wb, _sheet_name=sheet
        )

    def test_workbook_scoped_name_resolves_to_single_cell(self):
        app._lxc_nm_add_056(self, "TaxRate", "Sheet!$A$1")
        self.assertEqual(self.calc("=TaxRate*100"), "15")

    def test_sheet_scoped_name_overrides_workbook_name(self):
        app._lxc_nm_add_056(self, "Rate", "Sheet!$A$1", "Workbook")
        app._lxc_nm_add_056(self, "Rate", "Sheet!$A$2", "Sheet")
        self.assertEqual(self.calc("=Rate*100"), "20")

    def test_named_range_can_be_used_by_aggregate_function(self):
        app._lxc_nm_add_056(self, "Sales", "Sheet!$A$1:$A$3")
        self.assertEqual(self.calc("=SUM(Sales)"), "0.65")

    def test_named_reference_can_target_another_sheet(self):
        other = self.wb.create_sheet("Data Sheet")
        other["C4"] = 42
        app._lxc_nm_add_056(self, "ExternalValue", "'Data Sheet'!$C$4")
        self.assertEqual(self.calc("=ExternalValue*2"), "84")

    def test_constant_names_are_supported(self):
        app._lxc_nm_add_056(self, "Markup", "0.125")
        self.assertEqual(self.calc("=Markup*8"), "1")

    def test_missing_name_keeps_name_error(self):
        self.assertEqual(self.calc("=UnknownRate*2"), "#NAME?")

    def test_circular_defined_name_returns_reference_error(self):
        app._lxc_nm_add_056(self, "LoopName", "LoopName")
        self.assertEqual(self.calc("=LoopName"), "#REF!")

    def test_named_range_resolves_after_xlsx_roundtrip(self):
        app._lxc_nm_add_056(self, "Sales", "Sheet!$A$1:$A$3")
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "named-range.xlsx")
            self.wb.save(path)
            loaded = load_workbook(path)
            values = {cell.coordinate: cell.value for cell in loaded["Sheet"]._cells.values()}
            self.assertEqual(
                app.safe_eval_formula(
                    "=SUM(Sales)", values,
                    _workbook=loaded, _sheet_name="Sheet"
                ),
                "0.65",
            )


if __name__ == "__main__":
    unittest.main()
