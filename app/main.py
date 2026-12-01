"""FastAPI application entry point for CO-PO-PSO Excel Blueprint Generator."""

import os
from pathlib import Path
import re
import tempfile

from fastapi import BackgroundTasks, FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from app.config import MAX_UPLOAD_BYTES, PO_LABELS, REFERENCE_WEIGHTS, STATIC_DIR, TEMPLATES_DIR
from app.excel_generator import generate_blueprint_workbook
from app.models import BlueprintConfig
from app.student_parser import parse_student_file
from app.validators import validate_blueprint_config

app = FastAPI(
    title="CO-PO-PSO Excel Blueprint Generator",
    description="Automated blank Excel blueprint generator based on the GTU CO-PO-PSO workbook.",
    version="1.0.0",
)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
templates = Jinja2Templates(directory=str(TEMPLATES_DIR))


def _remove_file_silently(path: str) -> None:
    try:
        os.unlink(path)
    except OSError:
        pass


def _safe_download_filename(subject_code: str, subject_name: str) -> str:
    raw = f"{subject_code}_{subject_name}_CO_PO_Blueprint".strip()
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", raw).strip("_")
    cleaned = cleaned[:80] or "CO_PO_PSO_Blueprint"
    return f"{cleaned}.xlsx"


@app.get("/health")
async def health_check() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/", response_class=HTMLResponse)
async def home_page(request: Request) -> HTMLResponse:
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context={"active_nav": "dashboard"},
    )


@app.get("/create", response_class=HTMLResponse)
async def create_blueprint_page(request: Request) -> HTMLResponse:
    return templates.TemplateResponse(
        request=request,
        name="create_blueprint.html",
        context={
            "active_nav": "create",
            "po_labels": PO_LABELS,
            "reference_weights": REFERENCE_WEIGHTS,
        },
    )


@app.post("/api/validate")
async def validate_blueprint(cfg: BlueprintConfig) -> JSONResponse:
    report = validate_blueprint_config(cfg)
    return JSONResponse(
        status_code=200,
        content={
            "valid": report.is_valid,
            "errors": report.errors,
            "warnings": report.warnings,
        },
    )


@app.post("/api/parse-students")
async def parse_students_upload(file: UploadFile = File(...)) -> JSONResponse:
    if not file.filename:
        raise HTTPException(status_code=400, detail="No file provided.")

    content = await file.read(MAX_UPLOAD_BYTES + 1)
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="Uploaded file exceeds the 2 MB size limit.")

    try:
        parsed = parse_student_file(file.filename, content)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail="Could not parse the uploaded file.") from exc

    return JSONResponse(status_code=200, content=parsed)


@app.post("/api/generate")
async def generate_blueprint(cfg: BlueprintConfig, background_tasks: BackgroundTasks) -> FileResponse:
    report = validate_blueprint_config(cfg)
    if not report.is_valid:
        raise HTTPException(
            status_code=422,
            detail={"errors": report.errors, "warnings": report.warnings},
        )

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", prefix="copo_blueprint_")
    os.close(fd)

    try:
        generate_blueprint_workbook(cfg, Path(tmp_path))
    except Exception as exc:
        _remove_file_silently(tmp_path)
        raise HTTPException(status_code=500, detail="Failed to generate Excel blueprint.") from exc

    download_name = _safe_download_filename(cfg.subject.subject_code, cfg.subject.subject_name)
    background_tasks.add_task(_remove_file_silently, tmp_path)

    return FileResponse(
        path=tmp_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=download_name,
        background=background_tasks,
    )
