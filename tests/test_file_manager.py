import tempfile
import unittest
from pathlib import Path

from excel_bot.file_manager import create_backup, ensure_output_path, workbook_fingerprint


class FileManagerTests(unittest.TestCase):
    def test_backup_has_timestamp_and_matches_saved_workbook(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            workbook = root / "result.xlsx"
            workbook.write_bytes(b"saved workbook bytes")
            backup = create_backup(workbook, root)
            self.assertTrue(backup.is_file())
            self.assertIn("result_", backup.name)
            self.assertEqual(backup.read_bytes(), workbook.read_bytes())
            self.assertEqual(workbook_fingerprint(backup), workbook_fingerprint(workbook))

    def test_output_collision_requires_permission(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "result.xlsx"
            path.write_bytes(b"existing")
            with self.assertRaises(FileExistsError):
                ensure_output_path(path, allow_existing=False)
            self.assertEqual(ensure_output_path(path, allow_existing=True), path)


if __name__ == "__main__":
    unittest.main()
