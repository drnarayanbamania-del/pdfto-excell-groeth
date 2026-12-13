from datetime import date

from openpyxl import Workbook, load_workbook

from pdf_to_excel_standalone import update_excel_with_growth_records


def test_screening_headers_accept_mothers_name_and_height_length(tmp_path):
    source = tmp_path / "screening.xlsx"
    output = tmp_path / "screening_updated.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "School Students"
    ws["A1"] = "School Screening Register"
    ws["A4"] = "Name"
    ws["B4"] = "Mother's Name"
    ws["C4"] = "Date of Birth"
    ws["D4"] = "Weight (kg) *"
    ws["E4"] = "Height/Length (cm) *"
    ws.append([])  # data row starts after the header row
    ws.append(["Aarohi", "Rina", date(2021, 12, 23), 12.0, 89.0])
    wb.save(source)
    wb.close()

    growth_records = [{
        "name": "Aarohi",
        "mother": "Rina",
        "dob_iso": "2021-12-23",
        "weight": 12.6,
        "height": 90.3,
    }]

    _, matched, not_matched = update_excel_with_growth_records(
        growth_records,
        str(source),
        str(output),
        identity_fields=("name", "mother"),
    )

    assert matched == 1
    assert not_matched == []
    result = load_workbook(output, data_only=True)
    try:
        updated = result["School Students"]
        assert updated["D6"].value == 12.6
        assert updated["E6"].value == 90.3
    finally:
        result.close()
