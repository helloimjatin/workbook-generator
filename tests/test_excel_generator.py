"""Automated tests 1-12 for CO-PO-PSO Excel Blueprint Generator."""

from pathlib import Path
import re
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.utils import column_index_from_string

from app.config import EXPECTED_SHEET_NAMES
from app.excel_generator import generate_blueprint_workbook
from app.models import (
    AssessmentWeightage,
    AssignmentConfig,
    BlueprintConfig,
    CourseOutcomeItem,
    LabExperiment,
    MappingConfig,
    MidsemQuestion,
    SubjectInfo,
    SyllabusTopicItem,
)

SAMPLE_STUDENT_IDS = {"210130107090", "220130107001", "220130107196"}
SAMPLE_SUBJECT_TEXT = "ENGINEERING GRAPHICS & DESIGN"
SHEET_CELL_REF_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Z]{1,3})\$?(\d+)")


def build_config(
    num_cos: int = 6,
    students: list[str] | None = None,
    skip_students: bool = True,
    weightage: AssessmentWeightage | None = None,
    topics: list[SyllabusTopicItem] | None = None,
    mapping_mode: str = "syllabus_hours",
) -> BlueprintConfig:
    cos = [
        CourseOutcomeItem(
            co_number=i,
            description=f"Custom CO{i} outcome statement for Software Engineering.",
            justification=f"Custom CO{i} justification.",
        )
        for i in range(1, num_cos + 1)
    ]
    w = weightage or AssessmentWeightage()
    pcts = [round(100.0 / num_cos, 2) if i < num_cos - 1 else 0.0 for i in range(6)]
    pcts[num_cos - 1] = round(100.0 - sum(pcts[: num_cos - 1]), 2)

    default_topics = topics or [
        SyllabusTopicItem(unit_or_subunit="Unit 1", is_unit_header=True),
        SyllabusTopicItem(
            unit_or_subunit="1.1",
            topic_title="SDLC & Process Models",
            load_type="Th",
            hours=8,
            co_flags=[1 if i == 0 else 0 for i in range(6)],
            po_pso_flags=[1, 1, 1] + [0] * 12,
        ),
        SyllabusTopicItem(
            unit_or_subunit="Pr.1",
            topic_title="Requirement Modeling Lab",
            load_type="Pr",
            hours=4,
            co_flags=[1 if i == num_cos - 1 else 0 for i in range(6)],
            po_pso_flags=[1, 0, 1, 0, 1] + [0] * 10,
        ),
    ]

    direct_mat = {}
    if mapping_mode == "direct":
        for i in range(1, num_cos + 1):
            direct_mat[f"CO{i}"] = [2, 1, 3, 0, 1, 0, 0, 0, 1, 1, 0, 2, 1, 0, 0]

    return BlueprintConfig(
        subject=SubjectInfo(
            instructor_name="Prof. R. K. Sharma",
            subject_name="SOFTWARE ENGINEERING",
            subject_code="3150711",
            academic_term="ODD",
            academic_year="2026-27",
            pso_names=["Agile Dev", "Cloud Ops", "Research"],
        ),
        num_cos=num_cos,
        course_outcomes=cos,
        mapping=MappingConfig(mode=mapping_mode, direct_matrix=direct_mat),
        syllabus_topics=default_topics,
        weightage=w,
        midsem_questions=[
            MidsemQuestion(
                label=f"Q.{i}",
                max_marks=round(w.midsem / num_cos, 2),
                bloom_level="Apply",
                mapped_co=i,
            )
            for i in range(1, num_cos + 1)
        ],
        assignment=AssignmentConfig(
            tool_name="CaseStudy",
            activity_name="SRS Document",
            max_marks=w.assignment,
            co_percentages=pcts,
        ),
        lab_experiments=[
            LabExperiment(
                label=f"EXP{i}",
                max_marks=10.0,
                mapped_co=((i - 1) % num_cos) + 1,
            )
            for i in range(1, 11)
        ],
        viva_co_percentages=pcts,
        univ_co_percentages=pcts,
        target_attainment=65.0,
        skip_students=skip_students,
        student_enrollments=students or [],
    )


def assert_workbook_valid_ooxml_and_refs(xlsx_path: Path) -> openpyxl.Workbook:
    """Tests 7, 8, 9, 10, 11, 12 structural & formula checks."""
    # TEST 12: Valid zip/XML OOXML structure without repair triggers
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        bad = zf.testzip()
        assert bad is None, f"Corrupt zip entry: {bad}"
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(zf.read(name))

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)

    # TEST 7: Exact 11 sheets in exact order
    assert wb.sheetnames == EXPECTED_SHEET_NAMES

    # Calculation properties preserved
    assert wb.calculation.fullCalcOnLoad is True

    # TEST 9: Original sample data absent
    ws_sl = wb["Student List"]
    for r in range(9, ws_sl.max_row + 1):
        val = str(ws_sl.cell(r, 2).value or "")
        assert val not in SAMPLE_STUDENT_IDS, f"Sample student ID leaked at row {r}: {val}"
        for col in range(3, 7):
            assert ws_sl.cell(r, col).value is None, f"Sample grade leaked in Student List col {col} row {r}"

    ws_sd = wb["Subject Details"]
    assert ws_sd["C2"].value != SAMPLE_SUBJECT_TEXT
    assert str(ws_sd["C3"].value) != "3110013"

    # TEST 8 & 11: Formulas present and zero broken references across every sheet
    total_formulas = 0
    for sname in wb.sheetnames:
        ws = wb[sname]
        for (r, c), cell in ws._cells.items():
            val = cell.value
            if isinstance(val, str) and val.startswith("="):
                total_formulas += 1
                for err_tok in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A"):
                    assert err_tok not in val, f"Error token {err_tok} in {sname}!R{r}C{c}: {val}"
                for m in SHEET_CELL_REF_RE.finditer(val):
                    target_sheet = m.group(1) or m.group(2)
                    col_str = m.group(3)
                    row_num = int(m.group(4))
                    assert target_sheet in wb.sheetnames, f"Missing sheet {target_sheet} in {sname}!R{r}C{c}"
                    t_ws = wb[target_sheet]
                    assert 1 <= row_num <= t_ws.max_row + 50
                    assert 1 <= column_index_from_string(col_str) <= 200
    assert total_formulas > 3000

    # TEST 10: Formatting and merged cells retained
    assert len(ws_sd.merged_cells.ranges) >= 40
    assert ws_sd["B9"].fill.fgColor.rgb == "FFB8CCE4"
    assert len(wb["INSTRUCTIONS"].merged_cells.ranges) == 7
    assert len(wb["CO_attainment"].merged_cells.ranges) == 2
    assert len(wb["CO_PO_PSO_attainment"].merged_cells.ranges) == 3

    return wb


def test_1_six_cos_no_students(tmp_path: Path):
    out = tmp_path / "test1.xlsx"
    cfg = build_config(num_cos=6, skip_students=True)
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    assert wb["Student List"]["B9"].value is None
    assert wb["Subject Details"]["B34"].value == "=SUM(B28:B33)"
    assert wb["Subject Details"]["B45"].value == '=IFERROR(AVERAGE(B39:B44),"")'
    assert wb["CO_attainment"]["C205"].value == "=AVERAGE(C199:C204)"
    assert wb["CO_attainment"]["D199"].value == 65.0
    assert wb["GTU Grade"]["A188"].value == "='Student List'!B188"


def test_2_three_cos_no_students(tmp_path: Path):
    out = tmp_path / "test2.xlsx"
    cfg = build_config(num_cos=3, skip_students=True)
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    ws_sd = wb["Subject Details"]
    assert ws_sd.row_dimensions[20].hidden is False
    assert ws_sd.row_dimensions[21].hidden is True
    assert ws_sd["B21"].value is None
    assert ws_sd["B34"].value == "=SUM(B28:B30)"
    assert ws_sd["B45"].value == '=IFERROR(AVERAGE(B39:B41),"")'
    assert wb["CO_attainment"]["C205"].value == "=AVERAGE(C199:C201)"
    assert wb["Midsem(30)"].column_dimensions["M"].hidden is True  # CO4 hidden


def test_3_six_cos_10_students(tmp_path: Path):
    out = tmp_path / "test3.xlsx"
    students = [f"240130107{i:03d}" for i in range(1, 11)]
    cfg = build_config(num_cos=6, students=students, skip_students=False)
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    ws_sl = wb["Student List"]
    assert str(ws_sl["B9"].value) == "240130107001"
    assert str(ws_sl["B18"].value) == "240130107010"
    assert ws_sl["B19"].value is None
    # Blank row guard prevents 0s from dragging down averages
    assert wb["CO_attainment"]["A6"].value == "=IF('Student List'!B9=\"\",\"\",'Student List'!B9)"
    assert wb["CO_attainment"]["C6"].value.startswith('=IF(OR($A6="",$A6=0),"",')


def test_3b_four_cos_3_students_fixes(tmp_path: Path):
    out = tmp_path / "test_4co_3stu.xlsx"
    cfg = build_config(
        num_cos=4,
        students=["240130107001", "240130107002", "240130107003"],
        skip_students=False,
    )
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    # Fix 1: Blank student rows return "" rather than 0 in CO_attainment
    ws_ca = wb["CO_attainment"]
    assert ws_ca["A9"].value == "=IF('Student List'!B12=\"\",\"\",'Student List'!B12)"
    assert ws_ca["C9"].value.startswith('=IF(OR($A9="",$A9=0),"",')

    # Fix 2: Assignmets-other(0) layout, stale H8 cleared, row 49+ styles from row 10
    ws_ag = wb["Assignmets-other(0)"]
    assert ws_ag["H8"].value is None
    assert ws_ag["F7"].value is None and ws_ag["G7"].value is None
    assert ws_ag["F8"].value is None and ws_ag["G8"].value is None
    assert ws_ag.row_dimensions[49].height == 15.75
    assert ws_ag["H48"].border.top.style == "thin"
    assert ws_ag["H49"].border.top.style == "thin"
    assert ws_ag.column_dimensions["H"].width == 7.63
    assert all(ws_ag.column_dimensions[col].width == 10.13 for col in ("J", "K", "L", "M", "N", "O"))

    # Fix 3: Subject Details hyperlinks cleared (A68)
    ws_sd = wb["Subject Details"]
    assert ws_sd["A68"].value is None
    assert ws_sd["A68"].hyperlink is None
    for row in ws_sd.iter_rows():
        for cell in row:
            assert cell.hyperlink is None

    # Fix 4: Visible columns do not get spurious width=13.0 entries
    assert "AA" not in ws_sd.column_dimensions
    assert "E" not in wb["Midsem(30)"].column_dimensions
    assert "D" not in wb["LabTW(20)"].column_dimensions

    # Fix 5: GRV / GRE title suffixes restored
    assert wb["Viva(30)"]["A3"].value.endswith("GRV")
    assert wb["UnivExam(70)"]["A3"].value.endswith("GRE")

    # Priority 3 & 4 fixes: GTU Grade row 140 inner border & row 188 bottom border; UnivExam row 181 blue fill
    ws_gtu = wb["GTU Grade"]
    assert ws_gtu["B140"].border.bottom.style == "thin"
    assert ws_gtu["B188"].border.bottom.style == "medium"
    assert wb["UnivExam(70)"]["B181"].fill.fgColor.rgb == "FF95B3D7"


def test_4_two_cos_100_students(tmp_path: Path):
    out = tmp_path / "test4.xlsx"
    students = [f"240130108{i:03d}" for i in range(1, 101)]
    cfg = build_config(num_cos=2, students=students, skip_students=False)
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    ws_sl = wb["Student List"]
    assert str(ws_sl["B108"].value) == "240130108100"
    assert ws_sl["B109"].value is None
    assert wb["Subject Details"]["B34"].value == "=SUM(B28:B29)"
    assert wb["CO_attainment"]["C205"].value == "=AVERAGE(C199:C200)"


def test_4b_expansion_beyond_180_students(tmp_path: Path):
    out = tmp_path / "test_200_students.xlsx"
    students = [f"240130109{i:03d}" for i in range(1, 201)]
    cfg = build_config(num_cos=5, students=students, skip_students=False)
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    assert str(wb["Student List"]["B208"].value) == "240130109200"
    assert wb["Midsem(30)"]["A208"].value == "='Student List'!B208"
    assert wb["GTU Grade"]["A208"].value == "='Student List'!B208"
    # Summary shifted down by +20 rows: 186 -> 206, 199 -> 219, 205 -> 225
    assert "AVERAGE(C6:C205)" in wb["CO_attainment"]["C206"].value
    assert wb["CO_attainment"]["C225"].value == "=AVERAGE(C219:C223)"
    assert "CO_attainment!$D$225" in wb["CO_PO_PSO_attainment"]["C4"].value


def test_5_custom_assessment_weightage(tmp_path: Path):
    out = tmp_path / "test5.xlsx"
    custom_w = AssessmentWeightage(midsem=25, assignment=15, lab_tw=20, viva=20, univ_exam=70)
    cfg = build_config(num_cos=4, weightage=custom_w)
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    ws_sd = wb["Subject Details"]
    assert ws_sd["B9"].value == 25
    assert ws_sd["B10"].value == 15
    assert ws_sd["B11"].value == 20
    assert ws_sd["B12"].value == 20
    assert ws_sd["B13"].value == 70
    assert wb["Viva(30)"]["C8"].value == 20
    assert wb["Assignmets-other(0)"]["H7"].value == 15
    assert "'Assignmets-other(0)'!J9" in wb["CO_attainment"]["C6"].value


def test_6_custom_syllabus_topics_and_direct_mapping(tmp_path: Path):
    out = tmp_path / "test6.xlsx"
    many_topics = []
    for i in range(1, 28):
        many_topics.append(
            SyllabusTopicItem(
                unit_or_subunit=f"T.{i}",
                topic_title=f"Extended Topic {i}",
                load_type="Th" if i % 2 else "Pr",
                hours=2.0,
                co_flags=[1 if j == (i % 5) else 0 for j in range(6)],
                po_pso_flags=[1, 1, 0, 0, 1] + [0] * 10,
            )
        )
    cfg = build_config(num_cos=5, topics=many_topics, mapping_mode="direct")
    generate_blueprint_workbook(cfg, out)
    wb = assert_workbook_valid_ooxml_and_refs(out)

    ws_sd = wb["Subject Details"]
    # 27 topics => rows 54..80
    assert ws_sd["D53"].value == "=SUM(D54:D80)"
    assert ws_sd["AA80"].value == "=$D80*$E80*K80"
    # Direct matrix applied to B39:P43
    assert ws_sd["B39"].value == 2
    assert ws_sd["D39"].value == 3
    assert ws_sd["E39"].value is None  # 0 stored as blank
