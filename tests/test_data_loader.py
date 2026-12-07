import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from excel_bot.data_loader import build_tasks, list_worksheets, load_table


class DataLoaderTests(unittest.TestCase):
    def setUp(self):
        self.tempdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tempdir.name)

    def tearDown(self):
        self.tempdir.cleanup()

    def test_csv_loads_rows_and_preserves_blank_positions(self):
        path = self.root / "input.csv"
        with path.open("w", newline="", encoding="utf-8") as stream:
            csv.writer(stream).writerows([["Name", "", "Age"], ["Ada", "", "36"]])
        rows = load_table(path)
        tasks = build_tasks(rows, "Data", "B2")
        self.assertEqual(rows[0], ["Name", "", "Age"])
        self.assertEqual([(task.coordinate, task.value) for task in tasks], [
            ("B2", "Name"), ("D2", "Age"), ("B3", "Ada"), ("D3", "36")
        ])

    def test_txt_supports_single_column_and_tab_delimited_rows(self):
        path = self.root / "input.txt"
        path.write_text("one\ntwo\tthree\n", encoding="utf-8")
        self.assertEqual(load_table(path), [["one"], ["two", "three"]])

    def test_xlsx_selects_requested_worksheet(self):
        path = self.root / "input.xlsx"
        workbook = Workbook()
        workbook.active.title = "First"
        workbook.create_sheet("Second")["A1"] = 42
        workbook.save(path)
        self.assertEqual(list_worksheets(path), ["First", "Second"])
        self.assertEqual(load_table(path, "Second")[0][0], 42)

    def test_rejects_invalid_start_cell(self):
        with self.assertRaises(ValueError):
            build_tasks([["x"]], "Data", "0A")


if __name__ == "__main__":
    unittest.main()
