import tempfile
import unittest
from pathlib import Path

from excel_bot.recovery import RecoveryCheckpoint, RecoveryStore


class RecoveryTests(unittest.TestCase):
    def test_clear_incomplete_removes_abandoned_current_and_history_only(self):
        with tempfile.TemporaryDirectory() as folder:
            store = RecoveryStore(folder)
            unfinished = RecoveryCheckpoint(
                session_id="unfinished",
                input_path="input.csv",
                input_sheet=None,
                workbook_name="unfinished.xlsx",
                workbook_path="unfinished.xlsx",
                worksheet="Data",
                start_cell="A1",
                source_rows=2,
                total_tasks=2,
                remaining_rows=2,
            )
            finished = RecoveryCheckpoint(
                session_id="finished",
                input_path="input.csv",
                input_sheet=None,
                workbook_name="finished.xlsx",
                workbook_path="finished.xlsx",
                worksheet="Data",
                start_cell="A1",
                source_rows=2,
                total_tasks=2,
                completed=True,
            )
            store.save(unfinished)
            store.save(finished)

            self.assertEqual(store.clear_incomplete(), 1)
            self.assertIsNone(store.latest_incomplete())
            self.assertEqual([item.session_id for item in store.history()], ["finished"])

    def test_checkpoint_is_loadable_and_each_save_is_in_history(self):
        with tempfile.TemporaryDirectory() as folder:
            store = RecoveryStore(folder)
            checkpoint = RecoveryCheckpoint(
                session_id="session-1",
                input_path="input.csv",
                input_sheet=None,
                workbook_name="result.xlsx",
                workbook_path="result.xlsx",
                worksheet="Data",
                start_cell="A1",
                source_rows=4,
                total_tasks=8,
                remaining_rows=4,
                settings={"typing_interval": 0.08, "delay_min": 3.0, "delay_max": 5.0, "autosave_minutes": 5.0},
            )
            store.save(checkpoint)
            checkpoint.last_completed_row = 2
            checkpoint.last_completed_cell = "Data!B2"
            checkpoint.completed_rows = 2
            checkpoint.remaining_rows = 2
            store.save(checkpoint)

            loaded = store.load("session-1")
            self.assertEqual(loaded.last_completed_row, 2)
            self.assertEqual(loaded.remaining_rows, 2)
            self.assertEqual(store.latest_incomplete().session_id, "session-1")
            self.assertEqual(len(store.history()), 2)
            self.assertFalse(list(Path(folder).glob("*.tmp")))


if __name__ == "__main__":
    unittest.main()
