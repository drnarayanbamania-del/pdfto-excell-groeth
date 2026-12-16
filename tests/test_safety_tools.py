import tempfile
import unittest
from pathlib import Path
from datetime import datetime

from openpyxl import Workbook, load_workbook

from safety_tools import preview_update, apply_update


class SafeWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.source = self.root / "growth.xlsx"
        self.screening = self.root / "screening.xlsx"
        self.output = self.root / "updated.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.append(["Child Name", "Mother Name", "Father Name", "DOB", "Weight", "Height"])
        ws.append(["Asha", "Sita", "Ramesh", datetime(2015, 1, 2), 14.5, 102])
        wb.save(self.source)

        wb = Workbook()
        ws = wb.active
        ws.title = "Students"
        ws.append(["SN", "Child Name", "DOB", "Mother Name", "Father Name", "Weight", "Height"])
        ws.append([1, "Asha", datetime(2015, 1, 2), "Sita", "Ramesh", 13.0, 98])
        ws.append([2, "Ravi", datetime(2014, 3, 4), "Gita", "Mahesh", None, None])
        wb.save(self.screening)

    def tearDown(self):
        self.temp.cleanup()

    def test_preview_reports_proposed_changes_without_modifying_screening(self):
        result = preview_update("Excel", str(self.source), str(self.screening))
        self.assertEqual(result["matched"], 1)
        self.assertEqual(result["skipped"], 1)
        self.assertEqual(len(result["changes"]), 1)
        self.assertEqual(result["changes"][0]["old_weight"], 13)
        self.assertEqual(result["changes"][0]["new_weight"], 14.5)
        original = load_workbook(self.screening, data_only=True)
        self.assertEqual(original["Students"]["F2"].value, 13)
        self.assertEqual(original["Students"]["G2"].value, 98)
        original.close()

    def test_apply_creates_backup_and_separate_output(self):
        result = apply_update("Excel", str(self.source), str(self.screening), str(self.output))
        self.assertTrue(Path(result["backup"]).is_file())
        self.assertTrue(self.output.is_file())
        output = load_workbook(self.output, data_only=True)
        self.assertEqual(output["Students"]["F2"].value, 14.5)
        self.assertEqual(output["Students"]["G2"].value, 102)
        output.close()
        original = load_workbook(self.screening, data_only=True)
        self.assertEqual(original["Students"]["F2"].value, 13)
        original.close()

    def test_apply_refuses_existing_output(self):
        self.output.write_text("keep me", encoding="utf-8")
        with self.assertRaises(FileExistsError):
            apply_update("Excel", str(self.source), str(self.screening), str(self.output))
        self.assertEqual(self.output.read_text(encoding="utf-8"), "keep me")


if __name__ == "__main__":
    unittest.main()
