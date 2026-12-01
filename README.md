# CO-PO-PSO Excel Blueprint Generator

A lightweight web application that generates blank, formula-preserving 11-sheet CO-PO-PSO attainment Excel workbooks (`.xlsx`) from a protected master template (`master_templates/reference_master.xlsx`).

## Tech Stack
- **Backend:** Python 3.11+, FastAPI, Uvicorn, Pydantic v2, openpyxl
- **Frontend:** HTML5, CSS3, Vanilla JavaScript, Jinja2 templates
- **Testing:** Pytest, HTTPX

## Project Structure
- `app/main.py` — FastAPI routes (`/`, `/create`, `/health`, `/api/validate`, `/api/parse-students`, `/api/generate`)
- `app/config.py` — Application paths, limits, and reference constants
- `app/models.py` — Pydantic v2 configuration schemas
- `app/validators.py` — Academic validation rules and non-blocking warnings
- `app/template_manager.py` — Read-only master workbook loader and style cloning utilities
- `app/formula_builder.py` — Dynamic Excel A1 formula helpers
- `app/excel_generator.py` — 11-sheet workbook transformation engine
- `app/student_parser.py` — Safe CSV/XLSX student enrollment parser
- `app/templates/` & `app/static/` — 7-step responsive wizard UI
- `master_templates/reference_master.xlsx` — Protected master Excel workbook template
- `tests/` — Automated pytest suite (`test_api.py`, `test_excel_generator.py`, `test_validators.py`)

## Running Locally
1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Start the server:
   ```bash
   uvicorn app.main:app --host 127.0.0.1 --port 8000
   ```
3. Open `http://127.0.0.1:8000` in your browser.

## Deployment
Start command for cloud platforms (Render, Railway, Fly.io, etc.):
```bash
uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-8000}
```
Health check endpoint: `GET /health` -> `{"status": "ok"}`

## Running Tests
```bash
pytest -v
```
