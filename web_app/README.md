# TECH BAMANIA PDF to Excel Updater — Web App

This isolated web app is on branch web-app-isolated-phase1 in the web_app folder. It does not replace or edit the Windows desktop application files.

## Run locally from repository root

    python -m venv .venv
    # Windows: .venv\\Scripts\\activate
    # macOS/Linux: source .venv/bin/activate
    pip install -r web_app/requirements.txt
    uvicorn web_app.main:app --reload

Open http://127.0.0.1:8000

## Phase 1 scope

- PDF or Excel growth source upload and screening workbook upload (.xlsx)
- Preview uses the existing safety_tools.preview_update and original matching engine
- Explicit confirmation before apply
- Apply returns a ZIP containing updated workbook and original screening backup
- Temporary upload files are removed after processing
- 25 MB per-file upload limit

Matching rules preserved:
- PDF: Child Name + Mother Name + DOB
- Excel: Child Name + Father Name + Mother Name + DOB

Scanned image-only PDFs remain unsupported by the current parser. Excel Tools (Merge / Update / Convert) are not in this first web milestone.

Before production deployment, configure HTTPS, private access controls, server-side upload limits, and review the hosting provider's retention/privacy settings. Do not use real child records on an unreviewed public deployment.
