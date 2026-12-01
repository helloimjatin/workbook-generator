"""Application configuration and constants."""

from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
MASTER_TEMPLATE_PATH = BASE_DIR / "master_templates" / "reference_master.xlsx"
TEMPLATES_DIR = BASE_DIR / "app" / "templates"
STATIC_DIR = BASE_DIR / "app" / "static"

MAX_UPLOAD_BYTES = 2 * 1024 * 1024  # 2 MB limit for student CSV/XLSX imports
ALLOWED_UPLOAD_EXTENSIONS = {".csv", ".xlsx"}
MAX_CO_COUNT = 6
MIN_CO_COUNT = 1
DEFAULT_STUDENT_CAPACITY = 180
MAX_STUDENTS = 1000
MAX_TOPICS = 200
MAX_MIDSEM_QUESTIONS = 20
MAX_LAB_EXPERIMENTS = 25

REFERENCE_WEIGHTS = {
    "midsem": 30.0,
    "assignment": 0.0,
    "lab_tw": 20.0,
    "viva": 30.0,
    "univ_exam": 70.0,
}

EXPECTED_SHEET_NAMES = [
    "INSTRUCTIONS",
    "Student List",
    "Subject Details",
    "Midsem(30)",
    "Assignmets-other(0)",
    "Viva(30)",
    "LabTW(20)",
    "UnivExam(70)",
    "CO_attainment",
    "CO_PO_PSO_attainment",
    "GTU Grade",
]

PO_LABELS = [
    ("PO1", "Engg. Knowledge"),
    ("PO2", "Problem analysis"),
    ("PO3", "Design/develop solution"),
    ("PO4", "Conduct complex problem investigation"),
    ("PO5", "Modern tool"),
    ("PO6", "Engg. and Society"),
    ("PO7", "Env."),
    ("PO8", "Ethics"),
    ("PO9", "Team work"),
    ("PO10", "Commu."),
    ("PO11", "Proj Mgt. Fic."),
    ("PO12", "LL learning"),
]
