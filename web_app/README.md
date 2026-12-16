# TECH BAMANIA Cloud — Web App

This web app lives only on the `web-app-isolated-phase1` branch in `web_app/`. The existing Windows desktop application files and EXE workflow are not modified.

## Cloud foundation (created 16 Dec 2026)

Supabase project: `TECH BAMANIA Cloud`
- Project ref: `tmmauaydzhhfxkgqlzhe`
- Region: `ap-south-1`
- Project status at setup: `ACTIVE_HEALTHY`
- Frontend-safe publishable key is configured separately as an environment variable; never commit secrets.

Database objects created and verified:
- `public.profiles` — one profile per authenticated user, RLS enabled.
- `public.processing_history` — per-user processing metadata and private object paths, RLS enabled.
- Private Storage bucket: `tech-bamania-private` — 25 MiB per-file limit; PDF, XLSX and ZIP MIME types only.
- Storage policies scope all objects to the authenticated user's UUID folder.

## Environment

Set these variables in the web hosting environment (do not commit real values):

- `SUPABASE_URL=https://tmmauaydzhhfxkgqlzhe.supabase.co`
- `SUPABASE_PUBLISHABLE_KEY=<your Supabase publishable key>`

For local development, copy `.env.example` to `.env` and fill in the publishable key.

## Run locally from repository root

    python -m venv .venv
    # Windows: .venv\\Scripts\\activate
    # macOS/Linux: source .venv/bin/activate
    pip install -r web_app/requirements.txt
    uvicorn web_app.main:app --reload

Open http://127.0.0.1:8000

## Current processing milestone

- PDF or Excel growth source upload and screening workbook upload (.xlsx)
- Preview uses existing `safety_tools.preview_update` and original matching engine
- Explicit confirmation before apply
- Apply returns a ZIP containing updated workbook and original screening backup
- Temporary upload files are removed after processing
- 25 MB per-file upload limit

Matching rules preserved:
- PDF: Child Name + Mother Name + DOB
- Excel: Child Name + Father Name + Mother Name + DOB

Scanned image-only PDFs remain unsupported by the current parser. Excel Tools (Merge / Update / Convert) are not in this first web milestone.

## Security and release gate

Public registration is the intended access model. User data must remain private: each user's history and stored files must be isolated by RLS. Do not deploy for real child records until app-side sign-up/login, email verification, authenticated API enforcement, private file persistence, retention/deletion controls, HTTPS, and end-to-end tests are implemented and verified.

Do not use real child records on an unreviewed public deployment. Configure Auth redirect URLs and email confirmation in Supabase before production.
