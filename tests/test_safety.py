import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from excel_bot.safety import inspect_destination, inspect_recovery_cells
from excel_bot.task import CellTask


class SafetyTests(unittest.TestCase):
    def test_detects_occupied_destination_and_missing_sheet(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "target.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Data"
            sheet["A1"] = "existing"
            workbook.save(path)
            occupied = inspect_destination(path, [CellTask("Data", "A1", "new")])
            self.assertEqual(len(occupied), 1)
            self.assertEqual(inspect_destination(path, [CellTask("Data", "A2", "new")]), [])
            matching, conflicting = inspect_recovery_cells(
                path, [CellTask("Data", "A1", "existing"), CellTask("Data", "A2", "new")]
            )
            self.assertEqual(matching, {("Data", "A1")})
            self.assertEqual(conflicting, [])
            matching, conflicting = inspect_recovery_cells(path, [CellTask("Data", "A1", "different")])
            self.assertEqual(matching, set())
            self.assertEqual(len(conflicting), 1)
            with self.assertRaisesRegex(ValueError, "worksheet not found"):
                inspect_destination(path, [CellTask("Missing", "A1", "new")])


if __name__ == "__main__":
    unittest.main()
