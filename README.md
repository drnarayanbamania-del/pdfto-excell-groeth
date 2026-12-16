# PDF to Excel Updater

A Windows desktop utility for updating growth-record Excel workbooks from PDF data, with additional Excel-to-Excel tools.

## Features

### TECH BAMANIA Pro dashboard (Phase 1)
- New navy-and-gold dashboard is launched by default; the existing legacy GUI code remains in the project for compatibility.
- Preview runs the existing matching engine against a temporary copy of the screening workbook, so the selected screening file is not modified during analysis.
- Shows proposed Weight/Height changes, matched count, skipped count, and rejection reasons before applying.
- Apply requires a prior preview, creates a timestamped backup in `TECH_BAMANIA_Backups`, and refuses to overwrite an existing output file.
- Existing PDF/Excel identity matching rules and the Excel Tools (Update / Merge / Convert) remain available.


### Existing PDF workflow
- Extracts child growth records (name, mother, DOB, gender, category, weight and height) from supported text-based PDF reports.
- **PDF matching rule:** updates an existing screening workbook only when Child Name, Mother Name and DOB all match exactly.
- Father Name is not present in the supported PDF report format, so it is intentionally not used for PDF matching.
- Missing, mismatched or ambiguous Child Name / Mother Name / DOB data is skipped and reported; Weight and Height are never updated on a partial match.
- **Excel-to-Excel matching remains stricter:** Child Name, Father Name, Mother Name and DOB must all match exactly.
- Saves the result to a separate output workbook.

### Excel tools
Open **Excel Tools (Update / Merge / Convert)** from the desktop application.

- **Excel Merge:** merge two or more `.xlsx` workbooks. Flexible header matching combines different column layouts. Choose the first worksheet or all worksheets (worksheets with the same title are grouped). Exact duplicate rows are retained and listed in the Merge Report.
- **Excel Update:** match source and target rows using a user-provided key column. Matching target rows are updated, new source rows are appended, and ambiguous duplicate keys are skipped and reported.
- **Excel Convert:** copy source data into a target `.xlsx` template. Matching headers are mapped automatically; optional custom mappings use `Target Header = Source Header`, one per line.

All operations write to a separate output file and refuse to overwrite an input workbook.

## Supported formats and limitations

- Input and output: `.xlsx` only for the new Excel tools.
- The first worksheet is used for Update and Convert.
- Merge can process the first worksheet or all worksheets.
- Data values are transferred; this initial version does not promise preservation of source workbook charts, macros, external links, or complex worksheet formatting during Merge/Update.
- Convert retains the selected template workbook and its formatting where the template already provides it.
- Password-protected and encrypted workbooks are not supported.
- PDF extraction expects selectable text in the report; scanned image-only PDFs require OCR and are not handled by the current parser.

## Run from source

Install Python 3.10 or later, then:

```powershell
python -m pip install pdfplumber openpyxl
python pdf_to_excel_standalone.py
```

## Run tests

```powershell
python -m unittest discover -s tests -v
```

## Build Windows EXE

The GitHub Actions workflow **Build Windows EXE** runs regression tests and packages the application with PyInstaller on a Windows runner. Run it from the Actions tab or create a version tag/release after validating the build.

## Safety

The application reads source workbooks and saves results to a new output path. It does not intentionally modify the selected source files. Always review the output and Merge/Update reports before using the results operationally.
