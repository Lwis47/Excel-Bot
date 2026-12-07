import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock, Mock, patch

from excel_bot.gui import ExcelBotApp


class Value:
    def __init__(self, value=""):
        self.value = value

    def set(self, value):
        self.value = value


class ResetSelectionTests(unittest.TestCase):
    def make_app(self, running=False):
        app = object.__new__(ExcelBotApp)
        app.controller = SimpleNamespace(running=running)
        app._pending_start = None
        for name in (
            "source_path", "target_path", "output_dir", "output_filename",
            "source_sheet", "target_sheet",
        ):
            setattr(app, name, Value("selected"))
        app.start_cell = Value("C7")
        app.source_combo = MagicMock()
        app.target_combo = MagicMock()
        app.root = Mock()
        app._update_save_location = Mock()
        app._set_status = Mock()
        app._append_log = Mock()
        return app

    def test_reset_clears_file_and_sheet_choices_and_preserves_task_state(self):
        app = self.make_app()

        app._reset_selections()

        for name in (
            "source_path", "target_path", "output_dir", "output_filename",
            "source_sheet", "target_sheet",
        ):
            self.assertEqual(getattr(app, name).value, "")
        self.assertEqual(app.start_cell.value, "A1")
        app.source_combo.__setitem__.assert_called_once_with("values", [])
        app.target_combo.__setitem__.assert_called_once_with("values", [])
        app.target_combo.configure.assert_called_once_with(state="readonly")
        app._set_status.assert_called_once_with("Selections cleared")
        self.assertIn("recovery checkpoints were kept", app._append_log.call_args.args[0])

    def test_reset_is_blocked_while_automation_is_running(self):
        app = self.make_app(running=True)
        with patch("excel_bot.gui.messagebox.showwarning") as warning:
            app._reset_selections()

        self.assertEqual(app.source_path.value, "selected")
        warning.assert_called_once()
        app._append_log.assert_not_called()


if __name__ == "__main__":
    unittest.main()
