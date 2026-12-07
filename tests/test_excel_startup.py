import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from excel_bot.automation import activate_excel_workbook, find_excel_executable, open_workbook_in_excel


class FakeWindow:
    title = "sample_output.xlsx - Excel"
    isMinimized = False

    def activate(self):
        pass


class ExcelStartupTests(unittest.TestCase):
    def test_excel_installation_is_registered(self):
        executable = find_excel_executable()
        self.assertTrue(executable.is_file())
        self.assertEqual(executable.name.lower(), "excel.exe")

    def test_waits_until_workbook_window_is_available(self):
        workbook = Path("C:/data/sample_output.xlsx")
        window = FakeWindow()
        with patch(
            "excel_bot.automation.pyautogui.getWindowsWithTitle",
            side_effect=[[], [window]],
        ), patch("excel_bot.automation.pyautogui.sleep"), patch(
            "excel_bot.automation.pyautogui.getActiveWindowTitle",
            return_value="sample_output.xlsx - Excel",
        ), patch("excel_bot.automation.time.sleep"):
            activate_excel_workbook(workbook, timeout=3)

    def test_opens_workbook_with_registered_excel_program(self):
        with tempfile.TemporaryDirectory() as folder:
            workbook = Path(folder) / "input.xlsx"
            workbook.write_bytes(b"placeholder")
            excel = Path(folder) / "EXCEL.EXE"
            excel.write_bytes(b"placeholder executable")
            with patch("excel_bot.automation.find_excel_executable", return_value=excel), patch(
                "excel_bot.automation.subprocess.Popen"
            ) as launch:
                open_workbook_in_excel(workbook)
            launch.assert_called_once_with([str(excel), str(workbook)], close_fds=True)


if __name__ == "__main__":
    unittest.main()
