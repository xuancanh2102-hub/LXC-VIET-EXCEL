import unittest
import unicodedata
import app


class CsvCompatibilityTests(unittest.TestCase):
    def test_utf32_bom_is_checked_before_utf16(self):
        raw = "Mã;Tên\n001;Kính\n".encode("utf-32")
        rows, encoding, delimiter = app._lxc_csv_parse(raw)
        self.assertEqual(encoding, "utf-32")
        self.assertEqual(delimiter, ";")
        self.assertEqual(rows[1], ["001", "Kính"])

    def test_utf16_little_endian_bom_and_tab(self):
        raw = "Name\tAmount\nCửa kính\t250\n".encode("utf-16")
        rows, encoding, delimiter = app._lxc_csv_parse(raw)
        self.assertEqual(encoding, "utf-16")
        self.assertEqual(delimiter, "\t")
        self.assertEqual(rows[1], ["Cửa kính", "250"])

    def test_utf8_bom_and_pipe_delimiter(self):
        raw = "Code|Description\n001|Máy mài\n".encode("utf-8-sig")
        rows, encoding, delimiter = app._lxc_csv_parse(raw)
        self.assertEqual(encoding, "utf-8-sig")
        self.assertEqual(delimiter, "|")
        self.assertEqual(rows[1], ["001", "Máy mài"])

    def test_quoted_delimiter_and_embedded_newline_are_preserved(self):
        raw = 'Name;Note\r\nGlass;"first line; second line\ncontinued"\r\n'.encode("utf-8")
        rows, _, delimiter = app._lxc_csv_parse(raw)
        self.assertEqual(delimiter, ";")
        self.assertEqual(rows[1], ["Glass", "first line; second line\ncontinued"])

    def test_cp1258_vietnamese_legacy_export(self):
        text = unicodedata.normalize("NFD", "Tên;Ghi chú\nKính;Hàng mẫu\n")
        raw = text.encode("cp1258")
        rows, _, delimiter = app._lxc_csv_parse(raw)
        self.assertEqual(delimiter, ";")
        self.assertEqual(rows[1][0], "Kính")
        self.assertEqual(rows[1][1], "Hàng mẫu")

    def test_empty_file_returns_empty_rows(self):
        rows, _, _ = app._lxc_csv_parse(b"")
        self.assertEqual(rows, [])


if __name__ == "__main__":
    unittest.main()
