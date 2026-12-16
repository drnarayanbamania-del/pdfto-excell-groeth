from pathlib import Path
import shutil, sys, tempfile, zipfile
from typing import Literal
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from starlette.background import BackgroundTask

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
from safety_tools import preview_update, apply_update

app = FastAPI(title="TECH BAMANIA PDF to Excel Updater", version="1.0.0")
MAX_BYTES = 25 * 1024 * 1024

@app.get("/", response_class=HTMLResponse)
def home():
    return (Path(__file__).parent / "static" / "index.html").read_text(encoding="utf-8")

@app.get("/api/health")
def health():
    return {"status": "ok"}

async def save_upload(upload: UploadFile, destination: Path, allowed: set[str]):
    suffix = Path(upload.filename or "").suffix.lower()
    if suffix not in allowed:
        raise HTTPException(400, f"Unsupported file type: {suffix or 'unknown'}")
    total = 0
    with destination.open("wb") as out:
        while chunk := await upload.read(1024 * 1024):
            total += len(chunk)
            if total > MAX_BYTES:
                raise HTTPException(413, "Each upload must be 25 MB or smaller.")
            out.write(chunk)

@app.post("/api/preview")
async def preview(source_type: Literal["PDF", "Excel"] = Form(...),
                  source_file: UploadFile = File(...), screening_file: UploadFile = File(...)):
    with tempfile.TemporaryDirectory(prefix="tb_web_preview_") as temp:
        work = Path(temp)
        ext = ".pdf" if source_type == "PDF" else ".xlsx"
        source = work / ("growth_source" + ext)
        screening = work / "screening.xlsx"
        await save_upload(source_file, source, {ext})
        await save_upload(screening_file, screening, {".xlsx"})
        try:
            return preview_update(source_type, str(source), str(screening))
        except Exception as exc:
            raise HTTPException(400, str(exc)) from exc

@app.post("/api/apply")
async def apply(source_type: Literal["PDF", "Excel"] = Form(...),
                source_file: UploadFile = File(...), screening_file: UploadFile = File(...)):
    temp = tempfile.mkdtemp(prefix="tb_web_apply_")
    work = Path(temp)
    ext = ".pdf" if source_type == "PDF" else ".xlsx"
    source, screening, output = work / ("growth_source" + ext), work / "screening.xlsx", work / "Screening_Updated.xlsx"
    try:
        await save_upload(source_file, source, {ext})
        await save_upload(screening_file, screening, {".xlsx"})
        result = apply_update(source_type, str(source), str(screening), str(output), create_backup=True)
        bundle = work / "TECH_BAMANIA_Updated_and_Backup.zip"
        with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as archive:
            archive.write(output, "Screening_Updated.xlsx")
            if result.get("backup") and Path(result["backup"]).exists():
                archive.write(result["backup"], "Original_Screening_Backup.xlsx")
        return FileResponse(bundle, media_type="application/zip",
            filename=bundle.name, background=BackgroundTask(shutil.rmtree, temp, ignore_errors=True))
    except HTTPException:
        shutil.rmtree(temp, ignore_errors=True)
        raise
    except Exception as exc:
        shutil.rmtree(temp, ignore_errors=True)
        raise HTTPException(400, str(exc)) from exc
