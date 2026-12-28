import tempfile
import unittest
from pathlib import Path
import app


class AutoFilterSearch082Tests(unittest.TestCase):
    def test_search_is_case_insensitive_substring_match(self):
        values = ["Kính cường lực", "Máy mài", "Kính dán", "Máy cắt"]
        self.assertEqual(
            app._lxc_filter_value_search_082(values, "KÍNH"),
            ["Kính cường lực", "Kính dán"]
        )

    def test_blank_search_returns_all_values_in_original_order(self):
        values = ["C", "A", "B"]
        self.assertEqual(app._lxc_filter_value_search_082(values, "  "), values)

    def test_search_supports_numeric_and_empty_values(self):
        values = ["", "1200", "800", "12000"]
        self.assertEqual(app._lxc_filter_value_search_082(values, "120"), ["1200", "12000"])
        self.assertEqual(app._lxc_filter_value_search_082(values, ""), values)

    def test_filter_dialog_replaces_existing_ribbon_callback(self):
        self.assertTrue(callable(app.SpreadsheetApp._lxc_filter_dialog_061))
        self.assertTrue(callable(app.SpreadsheetApp._lxc_filter_dialog_082))
        self.assertIs(
            app.SpreadsheetApp._lxc_filter_dialog_061,
            app.SpreadsheetApp._lxc_filter_dialog_082
        )

    def test_helper_handles_empty_input(self):
        self.assertEqual(app._lxc_filter_value_search_082([], "x"), [])


if __name__ == "__main__":
    unittest.main()
