import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from excel_tools import merge_workbooks, update_workbook, convert_workbook


class ExcelToolsTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def make_book(self, name, headers, rows, sheet="Sheet1"):
        path = self.root / name
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        ws.append(headers)
        for row in rows:
            ws.append(row)
        wb.save(path)
        return path

    def test_merge_flexible_headers_and_duplicate_report(self):
        first = self.make_book("one.xlsx", ["Student ID", "Name"], [[1, "Asha"], [2, "Ravi"]])
        second = self.make_book("two.xlsx", ["Name", "Student ID", "Weight"], [["Asha", 1, 12.5], ["Mohan", 3, 14]])
        output = self.root / "merged.xlsx"
        result = merge_workbooks([first, second], output)
        wb = load_workbook(output, data_only=True)
        ws = wb["Merged"]
        self.assertEqual(ws.max_row, 5)
        self.assertIn("Weight", [c.value for c in ws[1]])
        self.assertEqual(result["rows"], 4)
        self.assertEqual(result["duplicates"], 1)
        self.assertEqual(wb["Merge Report"].max_row, 2)
        self.assertTrue(first.exists() and second.exists())

    def test_update_matches_and_appends_without_touching_inputs(self):
        source = self.make_book("source.xlsx", ["Student ID", "Name", "Weight"], [[1, "Asha New", 13], [2, "Ravi", 15]])
        target = self.make_book("target.xlsx", ["Student ID", "Name", "Weight"], [[1, "Asha", 11]])
        output = self.root / "updated.xlsx"
        result = update_workbook(source, target, output, "Student ID")
        wb = load_workbook(output, data_only=True)
        ws = wb["Sheet1"]
        self.assertEqual(ws["B2"].value, "Asha New")
        self.assertEqual(ws["C2"].value, 13)
        self.assertEqual(ws["A3"].value, 2)
        self.assertEqual(result["updated"], 1)
        self.assertEqual(result["appended"], 1)
        self.assertEqual(load_workbook(target, data_only=True)["Sheet1"]["B2"].value, "Asha")

    def test_convert_with_custom_mapping(self):
        source = self.make_book("source.xlsx", ["Student Name", "DOB"], [["Asha", "2015-01-02"]])
        template = self.make_book("template.xlsx", ["Name", "Date of Birth"], [])
        output = self.root / "converted.xlsx"
        result = convert_workbook(source, template, output, {"Name": "Student Name", "Date of Birth": "DOB"})
        wb = load_workbook(output, data_only=True)
        self.assertEqual(wb["Sheet1"]["A2"].value, "Asha")
        self.assertEqual(wb["Sheet1"]["B2"].value, "2015-01-02")
        self.assertEqual(result["rows"], 1)

    def test_output_cannot_overwrite_input(self):
        source = self.make_book("source.xlsx", ["ID"], [[1]])
        other = self.make_book("other.xlsx", ["ID"], [[2]])
        with self.assertRaises(ValueError):
            merge_workbooks([source, other], source)


    def test_step1_excel_source_updates_screening_like_pdf(self):
        from datetime import datetime
        from pdf_to_excel_standalone import parse_excel_growth_records, update_excel_with_excel_data

        source = self.make_book(
            "growth_source.xlsx",
            ["Student Name", "Mother Name", "DOB", "Weight (kg)", "Height (cm)"],
            [["Asha", "Sita", datetime(2015, 1, 2), 14.5, 102.0]],
        )
        screening = self.make_book(
            "screening.xlsx",
            ["SN", "Child Name", "DOB", "Mother Name", "Weight", "Height"],
            [[1, "Asha", datetime(2015, 1, 2), "Sita", None, None]],
            sheet="Students",
        )
        parsed = parse_excel_growth_records(source)
        self.assertEqual(len(parsed), 1)
        self.assertEqual(parsed[0]["dob_iso"], "2015-01-02")
        output = self.root / "screening_updated.xlsx"
        out, matched, not_matched = update_excel_with_excel_data(source, screening, output)
        self.assertEqual(matched, 1)
        self.assertEqual(not_matched, [])
        wb = load_workbook(out, data_only=True)
        ws = wb["Students"]
        self.assertEqual(ws["E2"].value, 14.5)
        self.assertEqual(ws["F2"].value, 102.0)
        self.assertIsNone(load_workbook(screening, data_only=True)["Students"]["E2"].value)

    def test_step1_excel_source_requires_dob_weight_height_headers(self):
        from pdf_to_excel_standalone import parse_excel_growth_records

        source = self.make_book("bad_growth.xlsx", ["Student Name", "Weight"], [["Asha", 12]])
        with self.assertRaisesRegex(ValueError, "DOB"):
            parse_excel_growth_records(source)


if __name__ == "__main__":
    unittest.main()
