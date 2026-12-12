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
            ["Student Name", "Mother Name", "Father Name", "DOB", "Weight (kg)", "Height (cm)"],
            [["Asha", "Sita", "Ramesh", datetime(2015, 1, 2), 14.5, 102.0]],
        )
        screening = self.make_book(
            "screening.xlsx",
            ["SN", "Child Name", "DOB", "Mother Name", "Father Name", "Weight", "Height"],
            [[1, "Asha", datetime(2015, 1, 2), "Sita", "Ramesh", None, None]],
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
        self.assertEqual(ws["F2"].value, 14.5)
        self.assertEqual(ws["G2"].value, 102.0)
        self.assertEqual(load_workbook(screening, data_only=True)["Students"]["E2"].value, "Ramesh")
        self.assertIsNone(load_workbook(screening, data_only=True)["Students"]["F2"].value)
        self.assertIsNone(load_workbook(screening, data_only=True)["Students"]["G2"].value)

    def test_step1_excel_source_requires_dob_weight_height_headers(self):
        from pdf_to_excel_standalone import parse_excel_growth_records

        source = self.make_book("bad_growth.xlsx", ["Student Name", "Weight"], [["Asha", 12]])
        with self.assertRaisesRegex(ValueError, "required source columns"):
            parse_excel_growth_records(source)


    def test_same_dob_requires_exact_child_identity(self):
        from datetime import datetime
        from pdf_to_excel_standalone import update_excel_with_excel_data

        source = self.make_book(
            "same_dob_source.xlsx",
            ["Child Name", "Mother Name", "Father Name", "DOB", "Weight", "Height"],
            [["Asha", "Sita", "Ramesh", datetime(2015, 1, 2), 14.5, 102],
             ["Ravi", "Gita", "Mahesh", datetime(2015, 1, 2), 16.0, 108]],
        )
        screening = self.make_book(
            "same_dob_screening.xlsx",
            ["SN", "Child Name", "DOB", "Mother Name", "Father Name", "Weight", "Height"],
            [[1, "Asha", datetime(2015, 1, 2), "Sita", "Ramesh", None, None],
             [2, "Mohan", datetime(2015, 1, 2), "Radha", "Wrong Father", None, None]],
        )
        output = self.root / "same_dob_updated.xlsx"
        _, matched, not_matched = update_excel_with_excel_data(source, screening, output)
        wb = load_workbook(output, data_only=True)
        ws = wb["Sheet1"]
        self.assertEqual(matched, 1)
        self.assertEqual(ws["F2"].value, 14.5)
        self.assertIsNone(ws["F3"].value)
        self.assertEqual(len(not_matched), 1)
        self.assertIn("identity", not_matched[0]["reason"].lower())

    def test_source_header_can_follow_title_row(self):
        from datetime import datetime
        from pdf_to_excel_standalone import parse_excel_growth_records

        path = self.root / "titled_source.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["Monthly Growth Report"])
        ws.append(["Child Name", "Mother Name", "Father Name", "DOB", "Weight", "Height"])
        ws.append(["Asha", "Sita", "Ramesh", datetime(2015, 1, 2), 14.5, 102])
        wb.save(path)
        records = parse_excel_growth_records(path)
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["name"], "Asha")

    def test_screening_headers_are_required_instead_of_hardcoded_columns(self):
        from datetime import datetime
        from pdf_to_excel_standalone import update_excel_with_growth_records

        screening = self.make_book(
            "missing_screening_headers.xlsx",
            ["SN", "Pupil", "DOB", "Other", "Weight", "Height"],
            [[1, "Asha", datetime(2015, 1, 2), "keep", None, None]],
        )
        records = [{"name": "Asha", "mother": "", "dob_iso": "2015-01-02",
                    "weight": 14.5, "height": 102}]
        with self.assertRaisesRegex(ValueError, "Could not find all required screening headers"):
            update_excel_with_growth_records(records, screening, self.root / "should_not_exist.xlsx")
        self.assertFalse((self.root / "should_not_exist.xlsx").exists())


    def test_father_name_is_included_in_exact_identity_matching(self):
        from datetime import datetime
        from pdf_to_excel_standalone import parse_excel_growth_records, update_excel_with_excel_data

        source = self.make_book(
            "father_source.xlsx",
            ["Child Name", "Mother Name", "Father Name", "DOB", "Weight", "Height"],
            [["Asha", "Sita", "Ramesh", datetime(2015, 1, 2), 14.5, 102],
             ["Asha", "Sita", "Mahesh", datetime(2015, 1, 2), 16.0, 108]],
        )
        screening = self.make_book(
            "father_screening.xlsx",
            ["SN", "Child Name", "Mother Name", "Father Name", "DOB", "Weight", "Height"],
            [[1, "Asha", "Sita", "Ramesh", datetime(2015, 1, 2), None, None],
             [2, "Asha", "Sita", "Wrong Father", datetime(2015, 1, 2), None, None]],
        )
        parsed = parse_excel_growth_records(source)
        self.assertEqual(parsed[0]["father"], "Ramesh")
        output = self.root / "father_updated.xlsx"
        _, matched, not_matched = update_excel_with_excel_data(source, screening, output)
        wb = load_workbook(output, data_only=True)
        ws = wb["Sheet1"]
        self.assertEqual(matched, 1)
        self.assertEqual(ws["F2"].value, 14.5)
        self.assertIsNone(ws["F3"].value)
        self.assertEqual(len(not_matched), 1)
        self.assertEqual(not_matched[0]["father"], "Wrong Father")

    def test_measurements_are_not_updated_when_any_identity_name_is_missing(self):
        from datetime import datetime
        from pdf_to_excel_standalone import update_excel_with_growth_records

        screening = self.make_book(
            "missing_identity_screening.xlsx",
            ["Child Name", "Father Name", "Mother Name", "DOB", "Weight", "Height"],
            [["Asha", "Ramesh", "Sita", datetime(2015, 1, 2), None, None]],
        )
        records = [{
            "name": "Asha", "father": "Ramesh", "mother": "",
            "dob_iso": "2015-01-02", "weight": 14.5, "height": 102,
        }]
        output = self.root / "missing_identity_output.xlsx"
        _, matched, not_matched = update_excel_with_growth_records(records, screening, output)
        ws = load_workbook(output, data_only=True)["Sheet1"]
        self.assertEqual(matched, 0)
        self.assertIsNone(ws["E2"].value)
        self.assertIsNone(ws["F2"].value)
        self.assertEqual(not_matched[0]["reason"], "No exact identity match")

    def test_source_excel_requires_all_three_identity_columns(self):
        from pdf_to_excel_standalone import parse_excel_growth_records

        source = self.make_book(
            "missing_father_column.xlsx",
            ["Child Name", "Mother Name", "DOB", "Weight", "Height"],
            [["Asha", "Sita", "2015-01-02", 14.5, 102]],
        )
        with self.assertRaisesRegex(ValueError, "(?i)father"):
            parse_excel_growth_records(source)

    def test_screening_row_with_blank_parent_name_is_reported_and_not_updated(self):
        from datetime import datetime
        from pdf_to_excel_standalone import update_excel_with_growth_records

        screening = self.make_book(
            "blank_parent_screening.xlsx",
            ["Child Name", "Father Name", "Mother Name", "DOB", "Weight", "Height"],
            [["Asha", "", "Sita", datetime(2015, 1, 2), None, None]],
        )
        records = [{
            "name": "Asha", "father": "Ramesh", "mother": "Sita",
            "dob_iso": "2015-01-02", "weight": 14.5, "height": 102,
        }]
        output = self.root / "blank_parent_output.xlsx"
        _, matched, not_matched = update_excel_with_growth_records(records, screening, output)
        ws = load_workbook(output, data_only=True)["Sheet1"]
        self.assertEqual(matched, 0)
        self.assertIsNone(ws["E2"].value)
        self.assertIsNone(ws["F2"].value)
        self.assertIn("Missing", not_matched[0]["reason"])


    def test_pdf_matches_exact_child_mother_and_dob_without_father_column(self):
        from datetime import datetime
        from unittest.mock import patch
        import pdf_to_excel_standalone as app

        class FakePage:
            def extract_text(self):
                return "1 Asha Children(0-5) Sita 02/01/2015 F A 14.5 102 02/01/2026"

        class FakePdf:
            pages = [FakePage()]
            def __enter__(self):
                return self
            def __exit__(self, *args):
                return False

        class FakePdfPlumber:
            @staticmethod
            def open(_path):
                return FakePdf()

        screening = self.make_book(
            "pdf_screening.xlsx",
            ["Child Name", "Mother Name", "DOB", "Weight", "Height"],
            [["Asha", "Sita", datetime(2015, 1, 2), None, None]],
        )
        output = self.root / "pdf_updated.xlsx"
        with patch.object(app, "pdfplumber", FakePdfPlumber):
            pdf_records = app.parse_pdf_growth_records("sample.pdf")
            _, matched, not_matched = app.update_excel_with_pdf_data(
                "sample.pdf", screening, output
            )

        self.assertEqual(len(pdf_records), 1)
        self.assertEqual(pdf_records[0]["name"], "Asha")
        self.assertEqual(pdf_records[0]["mother"], "Sita")
        self.assertEqual(pdf_records[0]["dob_iso"], "2015-01-02")
        ws = load_workbook(output, data_only=True)["Sheet1"]
        self.assertEqual(matched, 1)
        self.assertEqual(not_matched, [])
        self.assertEqual(ws["D2"].value, 14.5)
        self.assertEqual(ws["E2"].value, 102)

    def test_pdf_does_not_update_when_child_or_mother_or_dob_differs(self):
        from datetime import datetime
        from pdf_to_excel_standalone import update_excel_with_growth_records

        screening = self.make_book(
            "pdf_mismatch_screening.xlsx",
            ["Child Name", "Mother Name", "DOB", "Weight", "Height"],
            [
                ["Wrong Child", "Sita", datetime(2015, 1, 2), None, None],
                ["Asha", "Wrong Mother", datetime(2015, 1, 2), None, None],
                ["Asha", "Sita", datetime(2015, 1, 3), None, None],
            ],
        )
        records = [{
            "name": "Asha", "mother": "Sita", "father": "",
            "dob_iso": "2015-01-02", "weight": 14.5, "height": 102,
        }]
        output = self.root / "pdf_mismatch_output.xlsx"
        _, matched, not_matched = update_excel_with_growth_records(
            records, screening, output, identity_fields=("name", "mother")
        )
        ws = load_workbook(output, data_only=True)["Sheet1"]
        self.assertEqual(matched, 0)
        self.assertEqual(len(not_matched), 3)
        for row in range(2, 5):
            self.assertIsNone(ws.cell(row=row, column=4).value)
            self.assertIsNone(ws.cell(row=row, column=5).value)



if __name__ == "__main__":
    unittest.main()
