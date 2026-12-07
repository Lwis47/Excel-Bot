import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import call, patch

from excel_bot.automation import DesktopRunner, RunSettings
from excel_bot.task import CellTask


class AutomationTests(unittest.TestCase):
    def setUp(self):
        foreground = patch("excel_bot.automation.DesktopRunner._excel_is_foreground", return_value=True)
        foreground.start()
        self.addCleanup(foreground.stop)

    def test_focus_guard_waits_for_excel_and_logs_automatic_resume(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            messages = []
            pause = threading.Event()
            pause.set()
            runner = DesktopRunner(
                RunSettings(), pause, threading.Event(), threading.Event(),
                lambda *_args: None, messages.append, lambda *_args: None,
                output, folder, opened_workbook_path=output, source_row_count=1,
            )
            with patch.object(runner, "_excel_is_foreground", side_effect=[False, True]):
                self.assertTrue(runner._wait_for_excel_foreground())
            self.assertEqual(len(messages), 2)
            self.assertIn("Paused because Excel", messages[0])
            self.assertIn("resuming", messages[1])

    def test_cell_is_restarted_after_focus_is_lost_mid_entry(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            pause = threading.Event()
            pause.set()
            stop = threading.Event()
            active = {"value": True}
            writes = []
            runner = DesktopRunner(
                RunSettings(typing_interval=0), pause, stop, threading.Event(),
                lambda *_args: None, lambda _message: None, lambda *_args: None,
                output, folder, opened_workbook_path=output, source_row_count=1,
            )
            def type_character(char, **_kwargs):
                writes.append(char)
                if len(writes) == 1:
                    active["value"] = False

            def return_focus(_timeout):
                active["value"] = True
                return False

            with patch.object(runner, "_excel_is_foreground", side_effect=lambda: active["value"]), \
                 patch.object(stop, "wait", side_effect=return_focus), \
                 patch("excel_bot.automation.pyautogui.write", side_effect=type_character), \
                 patch("excel_bot.automation.pyautogui.press"), \
                 patch("excel_bot.automation.pyautogui.hotkey"), \
                 patch("excel_bot.automation.pyautogui.sleep"), \
                 patch("excel_bot.automation.pyperclip.paste", return_value=""), \
                 patch("excel_bot.automation.pyperclip.copy"), \
                 patch("excel_bot.automation.DesktopRunner._wait_for_active_title", return_value=True):
                self.assertTrue(runner._type_cell_safely(CellTask("Data", "A1", "ab", source_row=1), "ab"))

            self.assertEqual("".join(writes), "aab")

    def test_goto_pastes_qualified_cell_reference(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            output.write_bytes(b"saved workbook")
            pause = threading.Event()
            pause.set()
            runner = DesktopRunner(
                RunSettings(), pause, threading.Event(), threading.Event(),
                lambda *_args: None, lambda _message: None, lambda *_args: None,
                output, folder, opened_workbook_path=output, source_row_count=1,
            )
            with patch("excel_bot.automation.activate_excel_workbook"), \
                 patch("excel_bot.automation.pyperclip.paste", return_value="prior clipboard"), \
                 patch("excel_bot.automation.pyperclip.copy") as copy_clipboard, \
                 patch("excel_bot.automation.pyautogui.hotkey") as hotkey, \
                 patch("excel_bot.automation.pyautogui.press"), \
                 patch("excel_bot.automation.pyautogui.sleep"), \
                 patch("excel_bot.automation.DesktopRunner._wait_for_active_title", return_value=True):
                runner._goto(CellTask("Sales Data", "C7", "value", source_row=1))

            self.assertEqual(copy_clipboard.call_args_list, [call("'Sales Data'!C7"), call("prior clipboard")])
            self.assertEqual(hotkey.call_args_list, [call("ctrl", "g"), call("ctrl", "a"), call("ctrl", "v")])

    def test_corner_failsafe_pauses_and_retries_current_cell(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            output.write_bytes(b"saved workbook")
            pause = threading.Event()
            pause.set()
            stop = threading.Event()
            messages = []
            runner = DesktopRunner(
                RunSettings(typing_interval=0, delay_min=0, delay_max=0),
                pause,
                stop,
                threading.Event(),
                lambda *_args: None,
                lambda message: (messages.append(message), pause.set()),
                lambda *_args: None,
                output,
                folder,
                opened_workbook_path=output,
                source_row_count=1,
            )
            task = CellTask("Data", "A1", "complete value", source_row=1)
            fail_safe = __import__("pyautogui").FailSafeException("corner")
            with patch("excel_bot.automation.activate_excel_workbook"), \
                 patch("excel_bot.automation.pyautogui.press", side_effect=[fail_safe, None, None, None]), \
                 patch("excel_bot.automation.pyautogui.hotkey"), \
                 patch("excel_bot.automation.pyautogui.write") as type_text, \
                 patch("excel_bot.automation.pyautogui.sleep"), \
                 patch("excel_bot.automation.pyperclip.paste", return_value=""), \
                 patch("excel_bot.automation.pyperclip.copy"), \
                 patch("excel_bot.automation.random.uniform", return_value=0), \
                 patch("excel_bot.automation.DesktopRunner._wait_for_active_title", return_value=True), \
                 patch("excel_bot.automation.DesktopRunner._verify_row", return_value=[]):
                completed = runner.run([task], total_rows=1)

            self.assertEqual(completed, 1)
            self.assertEqual("".join(item.args[0] for item in type_text.call_args_list), "'complete value")
            self.assertTrue(all(item.kwargs == {"interval": 0} for item in type_text.call_args_list))
            self.assertIn("Move it away from the corner", messages[0])

    def test_checkpoints_each_row_and_tracks_blank_rows(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            output.write_bytes(b"saved workbook")
            pause = threading.Event()
            pause.set()
            stop = threading.Event()
            save = threading.Event()
            checkpoints = []
            progress = []
            runner = DesktopRunner(
                RunSettings(typing_interval=0, delay_min=0, delay_max=0),
                pause,
                stop,
                save,
                lambda count, task, state: progress.append((count, task.coordinate, state)),
                lambda _message: None,
                lambda row, cell, count, digest: checkpoints.append((row, cell, count, digest)),
                output,
                folder,
                opened_workbook_path=output,
                source_row_count=3,
            )
            tasks = [
                CellTask("Data", "A1", "one", source_row=1),
                CellTask("Data", "B1", "two", source_row=1),
                CellTask("Data", "A2", "three", source_row=2),
            ]
            with patch("excel_bot.automation.pyautogui.hotkey"), \
                 patch("excel_bot.automation.pyautogui.write"), \
                 patch("excel_bot.automation.pyautogui.press"), \
                 patch("excel_bot.automation.pyautogui.sleep"), \
                 patch("excel_bot.automation.activate_excel_workbook"), \
                 patch("excel_bot.automation.pyperclip.paste", return_value=""), \
                 patch("excel_bot.automation.pyperclip.copy"), \
                 patch("excel_bot.automation.random.uniform", return_value=0), \
                 patch("excel_bot.automation.DesktopRunner._wait_for_active_title", return_value=True), \
                 patch("excel_bot.automation.DesktopRunner._verify_row", return_value=[]):
                completed = runner.run(tasks, total_rows=3)

            self.assertEqual(completed, 3)
            self.assertEqual([item[0] for item in checkpoints], [1, 2, 3])
            self.assertEqual([item[2] for item in checkpoints], [2, 3, 3])
            self.assertEqual(len(list((Path(folder) / "ExcelBotBackups").glob("*.xlsx"))), 2)
            self.assertEqual(progress[-1][0], 3)

    def test_resume_skips_checkpointed_rows_and_matching_cells(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            output.write_bytes(b"saved workbook")
            pause = threading.Event()
            pause.set()
            stop = threading.Event()
            save = threading.Event()
            checkpointed = []
            progress = []
            runner = DesktopRunner(
                RunSettings(typing_interval=0, delay_min=0, delay_max=0),
                pause,
                stop,
                save,
                lambda count, task, state: progress.append((count, task.coordinate, state)),
                lambda _message: None,
                lambda row, cell, count, digest: checkpointed.append(row),
                output,
                folder,
                opened_workbook_path=output,
                source_row_count=2,
                resume_row=1,
                already_written={("Data", "A2")},
            )
            tasks = [
                CellTask("Data", "A1", "one", source_row=1),
                CellTask("Data", "A2", "two", source_row=2),
            ]
            with patch("excel_bot.automation.activate_excel_workbook"), \
                 patch("excel_bot.automation.pyautogui.hotkey"), \
                 patch("excel_bot.automation.pyautogui.write") as type_text, \
                 patch("excel_bot.automation.pyautogui.press"), \
                 patch("excel_bot.automation.pyautogui.sleep"), \
                 patch("excel_bot.automation.random.uniform", return_value=0), \
                 patch("excel_bot.automation.DesktopRunner._wait_for_active_title", return_value=True), \
                 patch("excel_bot.automation.DesktopRunner._verify_row", return_value=[]):
                completed = runner.run(tasks, total_rows=2)

            self.assertEqual(completed, 2)
            self.assertEqual(type_text.call_count, 0)
            self.assertEqual(checkpointed, [2])
            self.assertEqual([item[2] for item in progress], ["Recovered", "Recovered"])

    def test_row_verification_detects_missing_excel_cell(self):
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            workbook = Workbook()
            workbook.active.title = "Data"
            workbook.active["A1"] = "written"
            workbook.save(output)
            runner = DesktopRunner(
                RunSettings(), threading.Event(), threading.Event(), threading.Event(),
                lambda *_args: None, lambda _message: None, lambda *_args: None,
                output, folder, opened_workbook_path=output, source_row_count=1,
            )
            tasks = [
                CellTask("Data", "A1", "written", source_row=1),
                CellTask("Data", "B1", "missing", source_row=1),
            ]
            self.assertEqual(runner._verify_row(tasks), [tasks[1]])

    def test_runner_retries_a_cell_when_saved_row_verification_fails(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            output.write_bytes(b"saved workbook")
            pause = threading.Event()
            pause.set()
            task = CellTask("Data", "A1", "text", source_row=1)
            runner = DesktopRunner(
                RunSettings(typing_interval=0, delay_min=0, delay_max=0),
                pause, threading.Event(), threading.Event(),
                lambda *_args: None, lambda _message: None, lambda *_args: None,
                output, folder, opened_workbook_path=output, source_row_count=1,
            )
            with patch.object(runner, "_type_cell_safely", return_value=True) as type_cell, \
                 patch.object(runner, "_save_and_backup", return_value="digest"), \
                 patch.object(runner, "_verify_row", side_effect=[[task], []]), \
                 patch("excel_bot.automation.random.uniform", return_value=0):
                completed = runner.run([task], total_rows=1)

            self.assertEqual(completed, 1)
            self.assertEqual(type_cell.call_count, 2)
            self.assertEqual(type_cell.call_args_list[-1].kwargs["typing_interval"], 0.05)

    def test_row_verification_preserves_date_like_source_text(self):
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            workbook = Workbook()
            workbook.active.title = "Data"
            workbook.active["A1"] = "15/10/2017"
            workbook.save(output)
            runner = DesktopRunner(
                RunSettings(), threading.Event(), threading.Event(), threading.Event(),
                lambda *_args: None, lambda _message: None, lambda *_args: None,
                output, folder, opened_workbook_path=output, source_row_count=1,
            )
            task = CellTask("Data", "A1", "15/10/2017", source_row=1)
            self.assertEqual(runner._verify_row([task]), [])


if __name__ == "__main__":
    unittest.main()
