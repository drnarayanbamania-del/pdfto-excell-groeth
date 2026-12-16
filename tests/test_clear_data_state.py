import unittest

from pdf_to_excel_standalone import reset_selection_state


class ClearDataStateTests(unittest.TestCase):
    def test_reset_clears_only_gui_selections(self):
        pdf_path = ["growth.pdf"]
        source_excel_path = ["source.xlsx"]
        source_type = ["Excel"]
        screening_path = ["screening.xlsx"]
        output_path = ["updated.xlsx"]

        reset_selection_state(
            pdf_path, source_excel_path, source_type, screening_path, output_path
        )

        self.assertEqual(pdf_path, [None])
        self.assertEqual(source_excel_path, [None])
        self.assertEqual(source_type, ["PDF"])
        self.assertEqual(screening_path, [None])
        self.assertEqual(output_path, [None])


if __name__ == "__main__":
    unittest.main()
