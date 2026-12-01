"""FastAPI endpoint tests for CO-PO-PSO Excel Blueprint Generator."""

from io import BytesIO
import openpyxl
from fastapi.testclient import TestClient

from app.config import EXPECTED_SHEET_NAMES
from app.main import app

client = TestClient(app)


def sample_payload() -> dict:
    return {
        "subject": {
            "instructor_name": "Prof. K. Shah",
            "subject_name": "COMPUTER NETWORKS",
            "subject_code": "3150710",
            "academic_term": "ODD",
            "academic_year": "2025-26",
            "pso_names": ["Network Sec", "Cloud", "IoT"],
        },
        "num_cos": 4,
        "course_outcomes": [
            {"co_number": 1, "description": "Understand OSI and TCP/IP layers.", "justification": ""},
            {"co_number": 2, "description": "Analyze data link protocols.", "justification": ""},
            {"co_number": 3, "description": "Design IPv4/IPv6 subnetting.", "justification": ""},
            {"co_number": 4, "description": "Evaluate transport & app protocols.", "justification": ""},
        ],
        "mapping": {"mode": "syllabus_hours", "direct_matrix": {}},
        "syllabus_topics": [
            {
                "unit_or_subunit": "1.1",
                "topic_title": "OSI Model",
                "load_type": "Th",
                "hours": 4,
                "is_unit_header": False,
                "co_flags": [1, 0, 0, 0, 0, 0],
                "po_pso_flags": [1, 1] + [0] * 13,
            }
        ],
        "weightage": {"midsem": 30, "assignment": 0, "lab_tw": 20, "viva": 30, "univ_exam": 70},
        "midsem_questions": [
            {"label": "Q.1", "max_marks": 7.5, "bloom_level": "Understand", "mapped_co": 1},
            {"label": "Q.2", "max_marks": 7.5, "bloom_level": "Apply", "mapped_co": 2},
            {"label": "Q.3", "max_marks": 7.5, "bloom_level": "Analyze", "mapped_co": 3},
            {"label": "Q.4", "max_marks": 7.5, "bloom_level": "Evaluate", "mapped_co": 4},
        ],
        "assignment": {"tool_name": "GroupAssignment", "activity_name": "Activity", "max_marks": 0, "co_percentages": [25, 25, 25, 25, 0, 0]},
        "lab_experiments": [{"label": "EXP1", "max_marks": 10, "mapped_co": 1}],
        "viva_co_percentages": [25, 25, 25, 25, 0, 0],
        "univ_co_percentages": [25, 25, 25, 25, 0, 0],
        "target_attainment": 60,
        "skip_students": False,
        "student_enrollments": ["230130107001", "230130107002"],
    }


def test_pages_render():
    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "CO-PO-PSO Excel Blueprint Generator" in r_home.text

    r_create = client.get("/create")
    assert r_create.status_code == 200
    assert "Step 1 — Subject Information" in r_create.text


def test_validate_endpoint():
    r = client.post("/api/validate", json=sample_payload())
    assert r.status_code == 200
    assert r.json()["valid"] is True


def test_parse_students_csv():
    csv_bytes = b"Sr.No,Enrollment Numbers\n1,230130107001\n2,230130107002\n3,230130107001\n"
    r = client.post(
        "/api/parse-students",
        files={"file": ("students.csv", csv_bytes, "text/csv")},
    )
    assert r.status_code == 200
    data = r.json()
    assert data["enrollments"] == ["230130107001", "230130107002"]
    assert data["duplicates_removed"] == 1


def test_parse_students_rejects_bad_extension():
    r = client.post(
        "/api/parse-students",
        files={"file": ("bad.exe", b"MZ", "application/octet-stream")},
    )
    assert r.status_code == 400


def test_generate_downloads_valid_xlsx():
    r = client.post("/api/generate", json=sample_payload())
    assert r.status_code == 200
    assert "attachment;" in r.headers["content-disposition"]
    wb = openpyxl.load_workbook(BytesIO(r.content), data_only=False)
    assert wb.sheetnames == EXPECTED_SHEET_NAMES
    assert wb["Subject Details"]["C2"].value == "COMPUTER NETWORKS"
    assert str(wb["Student List"]["B9"].value) == "230130107001"
