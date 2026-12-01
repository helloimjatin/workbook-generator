"""Excel Blueprint Generator engine built on top of the protected master template."""

from copy import copy
from pathlib import Path
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.config import DEFAULT_STUDENT_CAPACITY, MASTER_TEMPLATE_PATH
from app.formula_builder import (
    SUBJECT_DETAILS_CO_BLOCK_STARTS,
    co_attainment_direct_pct_formula,
    co_attainment_external_formula,
    co_attainment_internal_formula,
    co_po_mapped_avg_formula,
    counta_range_formula,
    countif_co_formula,
    gtu_lookup_formula,
    midsem_row_total_formula,
    student_ref_formula,
    subject_details_threshold_formula,
    sum_range_formula,
    sumif_co_formula,
    syllabus_hour_product_formula,
)
from app.models import BlueprintConfig, LabExperiment, MidsemQuestion
from app.template_manager import (
    clone_col_styles,
    clone_row_styles,
    load_working_workbook,
    set_col_hidden,
)


def _parse_enrollment_value(val: str) -> int | str:
    s = val.strip()
    if s.isdigit() and not s.startswith("0") and len(s) <= 15:
        return int(s)
    return s


def _capture_row_styles(ws: Worksheet, row: int, max_col: int) -> tuple[float | None, list]:
    height = ws.row_dimensions[row].height if row in ws.row_dimensions else None
    styles = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        styles.append(copy(cell._style) if cell.has_style else None)
    return height, styles


def _apply_row_styles(ws: Worksheet, row: int, height: float | None, styles: list) -> None:
    if height is not None:
        ws.row_dimensions[row].height = height
    for col, st in enumerate(styles, start=1):
        if st is not None:
            ws.cell(row, col)._style = copy(st)


def _update_student_list(wb: Workbook, cfg: BlueprintConfig, student_capacity: int) -> None:
    ws = wb["Student List"]
    # Update assessment weights header row 6 (GRI, GRE, GRM, GRV)
    ws["C6"] = cfg.weightage.lab_tw
    ws["D6"] = cfg.weightage.univ_exam
    ws["E6"] = cfg.weightage.midsem
    ws["F6"] = cfg.weightage.viva

    # Clone formatting from row 9 (blue enrollment/grade style) if capacity > 180
    for r in range(9, 9 + student_capacity):
        if r > 188:
            clone_row_styles(ws, 180, r, 6)
        ws.cell(r, 1).value = r - 8  # Sr.No 1..student_capacity
        idx = r - 9
        if idx < len(cfg.student_enrollments):
            ws.cell(r, 2).value = _parse_enrollment_value(cfg.student_enrollments[idx])
        else:
            ws.cell(r, 2).value = None
        # Clear sample grades GRI, GRE, GRM, GRV
        for col in range(3, 7):
            ws.cell(r, col).value = None


def _update_subject_details(wb: Workbook, cfg: BlueprintConfig) -> None:
    ws = wb["Subject Details"]
    k = cfg.num_cos

    # 1. Subject metadata
    ws["C1"] = cfg.subject.instructor_name or None
    ws["C2"] = cfg.subject.subject_name
    ws["C3"] = int(cfg.subject.subject_code) if cfg.subject.subject_code.isdigit() else cfg.subject.subject_code
    term_str = f"{cfg.subject.academic_year} ({cfg.subject.academic_term})"
    ws["C4"] = term_str

    # 2. Assessment weightages
    ws["B9"] = cfg.weightage.midsem
    ws["B10"] = cfg.weightage.assignment
    ws["B11"] = cfg.weightage.lab_tw
    ws["B12"] = cfg.weightage.viva
    ws["B13"] = cfg.weightage.univ_exam
    ws["B14"] = "=SUM(B9:B13)"

    # 3. Course outcomes (rows 18..23)
    co_map = {co.co_number: co for co in cfg.course_outcomes}
    for i in range(1, 7):
        r = 17 + i
        if i <= k:
            co = co_map[i]
            ws.cell(r, 1).value = f"CO{i}"
            ws.cell(r, 2).value = co.description
            ws.cell(r, 17).value = f"CO{i}"
            ws.cell(r, 18).value = co.justification or co.description
            ws.row_dimensions[r].hidden = False
        else:
            ws.cell(r, 2).value = None
            ws.cell(r, 18).value = None
            ws.row_dimensions[r].hidden = True

    # 4. PSO labels (N24:P24 and W51:Y51)
    for idx, pso_name in enumerate(cfg.subject.pso_names):
        ws.cell(24, 14 + idx).value = pso_name
        ws.cell(51, 23 + idx).value = pso_name

    # 5. Total Hours table (rows 28..34)
    for i in range(1, 7):
        r = 27 + i
        if i <= k:
            ws.row_dimensions[r].hidden = False
        else:
            ws.row_dimensions[r].hidden = True
    for col_idx in range(2, 17):
        col_letter = get_column_letter(col_idx)
        ws.cell(34, col_idx).value = sum_range_formula(col_letter, 28, 27 + k)

    # 6. CO-PO/PSO mapping matrix (rows 39..45)
    for i in range(1, 7):
        r = 38 + i
        if i <= k:
            ws.row_dimensions[r].hidden = False
            if cfg.mapping.mode == "direct":
                row_vals = cfg.mapping.direct_matrix.get(f"CO{i}", [0] * 15)
                for po_idx in range(15):
                    v = row_vals[po_idx]
                    ws.cell(r, 2 + po_idx).value = v if v > 0 else None
            else:
                for col_idx in range(2, 17):
                    col_letter = get_column_letter(col_idx)
                    ws.cell(r, col_idx).value = subject_details_threshold_formula(col_letter, 27 + i, 34)
        else:
            for col_idx in range(2, 17):
                ws.cell(r, col_idx).value = None
            ws.row_dimensions[r].hidden = True

    for col_idx in range(2, 17):
        col_letter = get_column_letter(col_idx)
        ws.cell(45, col_idx).value = f'=IFERROR(AVERAGE({col_letter}39:{col_letter}{38 + k}),"")'

    # 7. Syllabus & Topic Mapping table (rows 50..last_syllabus_row)
    unit_height, unit_styles = _capture_row_styles(ws, 54, 121)
    topic_height, topic_styles = _capture_row_styles(ws, 55, 121)
    _, bottom_styles = _capture_row_styles(ws, 75, 121)
    bottom_borders = [copy(ws.cell(75, c).border) for c in range(1, 26)]

    topics = cfg.syllabus_topics
    last_syllabus_row = max(75, 53 + len(topics))

    # Clear rows 54..last_syllabus_row and rebuild cleanly
    for r in range(54, last_syllabus_row + 1):
        for c in range(1, 26):
            ws.cell(r, c).hyperlink = None
        idx = r - 54
        if idx < len(topics):
            item = topics[idx]
            if item.is_unit_header:
                _apply_row_styles(ws, r, unit_height, unit_styles)
                ws.cell(r, 1).value = item.unit_or_subunit
                ws.cell(r, 2).value = item.topic_title or None
                ws.cell(r, 3).value = None
                ws.cell(r, 4).value = None
                for c in range(5, 26):
                    ws.cell(r, c).value = None
            else:
                _apply_row_styles(ws, r, topic_height, topic_styles)
                ws.cell(r, 1).value = item.unit_or_subunit
                ws.cell(r, 2).value = item.topic_title or None
                ws.cell(r, 3).value = item.load_type or None
                ws.cell(r, 4).value = item.hours
                for co_idx in range(6):
                    flag = item.co_flags[co_idx] if co_idx < k else 0
                    ws.cell(r, 5 + co_idx).value = 1 if flag == 1 else None
                for po_idx in range(15):
                    ws.cell(r, 11 + po_idx).value = 1 if item.po_pso_flags[po_idx] == 1 else None
        else:
            # Blank trailing template row preserving topic styles & bottom medium border
            style_to_use = bottom_styles if r == last_syllabus_row else topic_styles
            _apply_row_styles(ws, r, topic_height, style_to_use)
            for c in range(1, 26):
                ws.cell(r, c).value = None

        # Ensure bottom border on last row when expanded beyond 75
        if r == last_syllabus_row and len(topics) >= 22:
            for c in range(1, 26):
                ws.cell(r, c).border = copy(bottom_borders[c - 1])

        # Populate all 6 x 15 CO-PO/PSO hour-product formulas
        for co_num, start_col in SUBJECT_DETAILS_CO_BLOCK_STARTS.items():
            for po_offset in range(15):
                ws.cell(r, start_col + po_offset).value = syllabus_hour_product_formula(r, co_num, po_offset)

    # Update row 53 summary totals
    ws["D53"] = sum_range_formula("D", 54, last_syllabus_row)
    for col_idx in range(5, 26):
        col_letter = get_column_letter(col_idx)
        ws.cell(53, col_idx).value = counta_range_formula(col_letter, 54, last_syllabus_row)
    for co_num, start_col in SUBJECT_DETAILS_CO_BLOCK_STARTS.items():
        for po_offset in range(15):
            col_idx = start_col + po_offset
            col_letter = get_column_letter(col_idx)
            ws.cell(53, col_idx).value = sum_range_formula(col_letter, 54, last_syllabus_row)

    # Hide unused CO columns in syllabus matrix (E..J and AA..DQ blocks)
    for co_num in range(1, 7):
        hidden = co_num > k
        set_col_hidden(ws, get_column_letter(4 + co_num), hidden)
        start_col = SUBJECT_DETAILS_CO_BLOCK_STARTS[co_num]
        for offset in range(15):
            set_col_hidden(ws, get_column_letter(start_col + offset), hidden)

    # Extend DataValidation sqref for Load Type ("Th,Pr,Oth")
    for dv in ws.data_validations.dataValidation:
        if dv.type == "list" and "Th" in (dv.formula1 or ""):
            dv.sqref = f"C25 C54:C{max(78, last_syllabus_row)}"


def _update_midsem(wb: Workbook, cfg: BlueprintConfig, student_capacity: int) -> list[str]:
    ws = wb["Midsem(30)"]
    k = cfg.num_cos
    questions = cfg.midsem_questions or [
        MidsemQuestion(label="Q.1", max_marks=cfg.weightage.midsem, bloom_level="", mapped_co=1)
    ]
    n_q = len(questions)
    last_row = 8 + student_capacity

    # Layout columns: B..(1+n_q) questions; Total at col >= 8; spacer; CO1..CO6
    total_col_idx = max(8, 2 + n_q)
    spacer_col_idx = total_col_idx + 1
    co_start_idx = total_col_idx + 2

    if n_q > 6:
        # Capture reference styles from cols G (7), H (8), I (9), J..O (10..15) before shifting
        def _cap_col(c_idx: int) -> list[dict]:
            return [
                {
                    "font": copy(ws.cell(r, c_idx).font),
                    "fill": copy(ws.cell(r, c_idx).fill),
                    "border": copy(ws.cell(r, c_idx).border),
                    "alignment": copy(ws.cell(r, c_idx).alignment),
                    "number_format": ws.cell(r, c_idx).number_format,
                }
                for r in range(1, 189)
            ]

        total_styles = _cap_col(8)
        spacer_styles = _cap_col(9)
        co_styles_list = [_cap_col(10 + idx) for idx in range(6)]
        # Clear old H..O area rows 1..188 before writing shifted cols
        for r in range(1, 189):
            for c in range(8, 16):
                ws.cell(r, c).value = None
        for q_col in range(8, 2 + n_q):
            clone_col_styles(ws, 7, q_col, 188)
        ws.column_dimensions[get_column_letter(total_col_idx)].width = 13.0
        ws.column_dimensions[get_column_letter(spacer_col_idx)].width = 4.0
        for r in range(1, 189):
            for col_target, st in ((total_col_idx, total_styles[r - 1]), (spacer_col_idx, spacer_styles[r - 1])):
                cell = ws.cell(r, col_target)
                cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = (
                    st["font"], st["fill"], st["border"], st["alignment"], st["number_format"]
                )
        for idx in range(6):
            dst_c = co_start_idx + idx
            ws.column_dimensions[get_column_letter(dst_c)].width = 13.0
            for r in range(1, 189):
                st = co_styles_list[idx][r - 1]
                cell = ws.cell(r, dst_c)
                cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = (
                    st["font"], st["fill"], st["border"], st["alignment"], st["number_format"]
                )

    last_q_col = get_column_letter(1 + n_q)

    # Configure question columns (active + unused up to col 7)
    for col_idx in range(2, 2 + max(n_q, 6)):
        q_idx = col_idx - 2
        col_letter = get_column_letter(col_idx)
        if q_idx < n_q:
            q = questions[q_idx]
            set_col_hidden(ws, col_letter, False)
            ws.cell(4, col_idx).value = q.label
            ws.cell(5, col_idx).value = q.bloom_level or None
            ws.cell(6, col_idx).value = q.mapped_co
            ws.cell(7, col_idx).value = q.max_marks
        else:
            ws.cell(4, col_idx).value = None
            ws.cell(5, col_idx).value = None
            ws.cell(6, col_idx).value = None
            ws.cell(7, col_idx).value = None
            set_col_hidden(ws, col_letter, True)

    # Total header
    ws.cell(4, total_col_idx).value = f"Total ({cfg.weightage.midsem:g})"
    ws.cell(6, total_col_idx).value = f"Max{cfg.weightage.midsem:g}"
    ws.cell(7, total_col_idx).value = f"=SUM(B7:{last_q_col}7)"

    # CO summary headers and row 8 max marks via SUMIF
    co_cols: list[str] = []
    for co_num in range(1, 7):
        col_idx = co_start_idx + (co_num - 1)
        col_letter = get_column_letter(col_idx)
        co_cols.append(col_letter)
        if co_num <= k:
            set_col_hidden(ws, col_letter, False)
            ws.cell(6, col_idx).value = f"total CO{co_num}"
            ws.cell(7, col_idx).value = f"sum of marks mapped to CO{co_num}"
            ws.cell(8, col_idx).value = sumif_co_formula(f"$B$6:${last_q_col}$6", co_num, f"$B$7:${last_q_col}$7")
        else:
            ws.cell(6, col_idx).value = None
            ws.cell(7, col_idx).value = None
            ws.cell(8, col_idx).value = None
            set_col_hidden(ws, col_letter, True)

    # Student rows 9..last_row
    for r in range(9, last_row + 1):
        if r > 188:
            clone_row_styles(ws, 180, r, co_start_idx + 5)
        ws.cell(r, 1).value = student_ref_formula(r)
        for col_idx in range(2, 2 + max(n_q, 6)):
            ws.cell(r, col_idx).value = None
        ws.cell(r, total_col_idx).value = midsem_row_total_formula(r, last_q_col)
        for co_num in range(1, 7):
            col_idx = co_start_idx + (co_num - 1)
            if co_num <= k:
                ws.cell(r, col_idx).value = sumif_co_formula(f"$B$6:${last_q_col}$6", co_num, f"B{r}:{last_q_col}{r}")
            else:
                ws.cell(r, col_idx).value = None

    return co_cols


def _update_assignments(wb: Workbook, cfg: BlueprintConfig, student_capacity: int) -> list[str]:
    ws = wb["Assignmets-other(0)"]
    k = cfg.num_cos
    last_row = 8 + student_capacity

    # Reference uses B..D (CO1..CO3), E (Total), F (spacer), G..I (CO1..CO3 summary).
    # If k <= 3, preserve exact columns B..I; if k > 3, expand cleanly to B..G (CO1..CO6), H (Total), I (spacer), J..O (CO1..CO6 summary).
    if k <= 3:
        n_co_cols = 3
        total_col_idx = 5  # E
        co_sum_start_idx = 7  # G
    else:
        n_co_cols = 6
        total_col_idx = 8  # H
        co_sum_start_idx = 10  # J
        # Snapshot styles before expanding so E..I are not overwritten prematurely
        def _cap_assgn_col(c_idx: int) -> list[dict]:
            return [
                {
                    "font": copy(ws.cell(r, c_idx).font),
                    "fill": copy(ws.cell(r, c_idx).fill),
                    "border": copy(ws.cell(r, c_idx).border),
                    "alignment": copy(ws.cell(r, c_idx).alignment),
                    "number_format": ws.cell(r, c_idx).number_format,
                }
                for r in range(1, 66)
            ]

        orig_total_width = ws.column_dimensions["E"].width or 7.63
        if "E" in ws.column_dimensions:
            # Break REF's min=5..max=9 shared range so E..I have clean per-column dimensions
            ws.column_dimensions["E"].min = 5
            ws.column_dimensions["E"].max = 5
        total_styles = _cap_assgn_col(5)
        spacer_styles = _cap_assgn_col(6)
        co_sum_styles = [_cap_assgn_col(7 + (idx % 3)) for idx in range(6)]

        co_input_width = ws.column_dimensions["D"].width or 10.13
        for new_c in range(5, 8):
            clone_col_styles(ws, 4, new_c, 65)
            ws.column_dimensions[get_column_letter(new_c)].width = co_input_width
        for r in range(1, 66):
            for col_target, st in ((total_col_idx, total_styles[r - 1]), (9, spacer_styles[r - 1])):
                cell = ws.cell(r, col_target)
                cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = (
                    st["font"], st["fill"], st["border"], st["alignment"], st["number_format"]
                )
            for idx in range(6):
                cell = ws.cell(r, co_sum_start_idx + idx)
                st = co_sum_styles[idx][r - 1]
                cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = (
                    st["font"], st["fill"], st["border"], st["alignment"], st["number_format"]
                )
        ws.column_dimensions[get_column_letter(total_col_idx)].width = orig_total_width
        ws.column_dimensions["I"].width = orig_total_width
        for idx in range(6):
            ws.column_dimensions[get_column_letter(co_sum_start_idx + idx)].width = co_input_width
        # Normalize student inner row 10..65 styles cleanly across B..O (preserving row 9 thick/medium header transition)
        row10_co_style = copy(ws.cell(10, 4)._style)
        row10_sum_style = copy(ws.cell(10, 10)._style)
        row10_spacer_style = copy(ws.cell(10, 9)._style)
        ws.cell(10, total_col_idx).font = copy(ws.cell(9, total_col_idx).font)
        ws.cell(10, total_col_idx).alignment = copy(ws.cell(9, total_col_idx).alignment)
        ws.cell(10, total_col_idx).border = copy(ws.cell(10, 4).border)
        ws.cell(10, total_col_idx).number_format = "0"
        row10_total_style = copy(ws.cell(10, total_col_idx)._style)
        for r in range(10, 66):
            for c_co in range(2, 8):
                ws.cell(r, c_co)._style = copy(row10_co_style)
            ws.cell(r, total_col_idx)._style = copy(row10_total_style)
            ws.cell(r, 9)._style = copy(row10_spacer_style)
            for c_sum in range(co_sum_start_idx, co_sum_start_idx + 6):
                ws.cell(r, c_sum)._style = copy(row10_sum_style)
        # Clear spacer col I values and stale total_col row 8 formula copied from REF H8
        for r in range(1, 66):
            ws.cell(r, 9).value = None
        ws.cell(8, total_col_idx).value = None

    total_col_letter = get_column_letter(total_col_idx)

    # Clear all old #REF! and sample rows 9..265 first
    for r in range(9, max(266, last_row + 1)):
        for c in range(1, co_sum_start_idx + n_co_cols):
            ws.cell(r, c).value = None

    # Tool metadata labels
    ws["A4"] = f"({cfg.assignment.tool_name})"
    ws["A5"] = cfg.assignment.activity_name
    ws.cell(6, total_col_idx).value = f"Max{cfg.weightage.assignment:g}"
    ws.cell(7, total_col_idx).value = cfg.assignment.max_marks
    ws.cell(8, total_col_idx).value = None

    co_sum_cols: list[str] = []
    for co_num in range(1, n_co_cols + 1):
        in_col_idx = 1 + co_num
        in_col_letter = get_column_letter(in_col_idx)
        out_col_idx = co_sum_start_idx + (co_num - 1)
        out_col_letter = get_column_letter(out_col_idx)
        co_sum_cols.append(out_col_letter)

        if co_num <= k:
            pct = cfg.assignment.co_percentages[co_num - 1] / 100.0
            set_col_hidden(ws, in_col_letter, False)
            set_col_hidden(ws, out_col_letter, False)
            ws.cell(6, in_col_idx).value = f"total CO{co_num}"
            ws.cell(7, in_col_idx).value = f"={total_col_letter}7*{in_col_letter}$8"
            ws.cell(8, in_col_idx).value = pct
            ws.cell(6, out_col_idx).value = f"total CO{co_num}"
            ws.cell(7, out_col_idx).value = f"sum of marks mapped to CO{co_num}"
            ws.cell(8, out_col_idx).value = f"={in_col_letter}7"
        else:
            ws.cell(6, in_col_idx).value = None
            ws.cell(7, in_col_idx).value = None
            ws.cell(8, in_col_idx).value = None
            ws.cell(6, out_col_idx).value = None
            ws.cell(7, out_col_idx).value = None
            ws.cell(8, out_col_idx).value = None
            set_col_hidden(ws, in_col_letter, True)
            set_col_hidden(ws, out_col_letter, True)

    # Ensure 6 entries in co_sum_cols for caller convenience
    while len(co_sum_cols) < 6:
        co_sum_cols.append(get_column_letter(co_sum_start_idx + len(co_sum_cols)))

    for r in range(9, last_row + 1):
        if r > 48:
            clone_row_styles(ws, 10, r, co_sum_start_idx + n_co_cols - 1)
        ws.cell(r, 1).value = student_ref_formula(r)
        ws.cell(r, total_col_idx).value = None
        for co_num in range(1, n_co_cols + 1):
            in_col_idx = 1 + co_num
            in_col_letter = get_column_letter(in_col_idx)
            out_col_idx = co_sum_start_idx + (co_num - 1)
            if co_num <= k:
                ws.cell(r, in_col_idx).value = f"={total_col_letter}{r}*{in_col_letter}$8"
                ws.cell(r, out_col_idx).value = f"={in_col_letter}{r}"
            else:
                ws.cell(r, in_col_idx).value = None
                ws.cell(r, out_col_idx).value = None

    return co_sum_cols


def _update_grade_exam_sheet(
    ws: Worksheet,
    title_prefix: str,
    title_suffix: str,
    weightage: float,
    co_percentages: list[float],
    num_cos: int,
    student_capacity: int,
) -> list[str]:
    ws["A3"] = f"{title_prefix} {weightage:g} {title_suffix}".strip()
    ws["C8"] = weightage
    ws["Q10"] = "=C8"
    for lookup_row in range(11, 19):
        ws.cell(lookup_row, 17).value = f"=ROUND(P{lookup_row}*($C$8/100),0)"

    co_cols: list[str] = []
    for co_num in range(1, 7):
        col_idx = 3 + co_num  # D(4)..I(9)
        col_letter = get_column_letter(col_idx)
        co_cols.append(col_letter)
        if co_num <= num_cos:
            set_col_hidden(ws, col_letter, False)
            ws.cell(7, col_idx).value = co_percentages[co_num - 1] / 100.0
            ws.cell(8, col_idx).value = f"=C8*{col_letter}$7"
        else:
            ws.cell(7, col_idx).value = None
            ws.cell(8, col_idx).value = None
            set_col_hidden(ws, col_letter, True)

    last_row = 8 + student_capacity
    for r in range(9, last_row + 1):
        if r > 180:
            clone_row_styles(ws, 9, r, 9)
        ws.cell(r, 1).value = student_ref_formula(r)
        ws.cell(r, 2).value = None  # Clear sample letter grade
        ws.cell(r, 3).value = gtu_lookup_formula(f"B{r}", 10, 18, "N", "Q")
        for co_num in range(1, 7):
            col_idx = 3 + co_num
            col_letter = get_column_letter(col_idx)
            if co_num <= num_cos:
                ws.cell(r, col_idx).value = f"=C{r}*{col_letter}$7"
            else:
                ws.cell(r, col_idx).value = None

    return co_cols


def _update_lab_tw(wb: Workbook, cfg: BlueprintConfig, student_capacity: int) -> list[str]:
    ws = wb["LabTW(20)"]
    k = cfg.num_cos
    exps = cfg.lab_experiments or [LabExperiment(label="EXP1", max_marks=10.0, mapped_co=1)]
    n_e = len(exps)
    last_row = 8 + student_capacity

    total_col_idx = max(12, 2 + n_e)       # L(12) when n_e <= 10
    scaled_col_idx = total_col_idx + 1     # M(13)
    co_start_idx = total_col_idx + 3       # O(15)..T(20)
    shift = total_col_idx - 12

    if shift > 0:
        # Unmerge U9:W14 and B4:L4, L5:L6 before shifting right
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        # Capture L..AA (cols 12..27) across rows 1..188
        saved_block = []
        for c in range(12, 28):
            col_cells = []
            for r in range(1, 189):
                cell = ws.cell(r, c)
                col_cells.append(
                    (
                        cell.value,
                        copy(cell.font) if cell.has_style else None,
                        copy(cell.fill) if cell.has_style else None,
                        copy(cell.border) if cell.has_style else None,
                        copy(cell.alignment) if cell.has_style else None,
                        cell.number_format,
                    )
                )
            saved_block.append(col_cells)
        for c in range(12, 28):
            for r in range(1, 189):
                ws.cell(r, c).value = None
        for c in range(12, 2 + n_e):
            clone_col_styles(ws, 11, c, 188)
        for offset, col_cells in enumerate(saved_block):
            dst_c = total_col_idx + offset
            for r, (val, fnt, fl, brd, aln, nf) in enumerate(col_cells, start=1):
                dst = ws.cell(r, dst_c)
                dst.value = val
                if fnt:
                    dst.font = fnt
                if fl:
                    dst.fill = fl
                if brd:
                    dst.border = brd
                if aln:
                    dst.alignment = aln
                if nf:
                    dst.number_format = nf
        ws.merge_cells(f"B4:{get_column_letter(total_col_idx)}4")
        ws.merge_cells(f"{get_column_letter(total_col_idx)}5:{get_column_letter(total_col_idx)}6")
        inst_start = get_column_letter(co_start_idx + 6)
        inst_end = get_column_letter(co_start_idx + 8)
        ws.merge_cells(f"{inst_start}9:{inst_end}14")

    last_exp_col = get_column_letter(1 + n_e)
    total_col_letter = get_column_letter(total_col_idx)
    scaled_col_letter = get_column_letter(scaled_col_idx)

    # Experiment headers & max marks
    for col_idx in range(2, 2 + max(n_e, 10)):
        exp_idx = col_idx - 2
        col_letter = get_column_letter(col_idx)
        if exp_idx < n_e:
            exp = exps[exp_idx]
            set_col_hidden(ws, col_letter, False)
            ws.cell(5, col_idx).value = exp.label
            ws.cell(6, col_idx).value = exp.mapped_co
            ws.cell(7, col_idx).value = exp.max_marks
        else:
            ws.cell(5, col_idx).value = None
            ws.cell(6, col_idx).value = None
            ws.cell(7, col_idx).value = None
            set_col_hidden(ws, col_letter, True)

    ws.cell(7, total_col_idx).value = f"=SUM(B7:{last_exp_col}7)"
    ws.cell(5, scaled_col_idx).value = f"I ({cfg.weightage.lab_tw:g})"
    ws.cell(6, scaled_col_idx).value = f"Max{cfg.weightage.lab_tw:g}"
    ws.cell(7, scaled_col_idx).value = cfg.weightage.lab_tw

    co_cols: list[str] = []
    for co_num in range(1, 7):
        col_idx = co_start_idx + (co_num - 1)
        col_letter = get_column_letter(col_idx)
        co_cols.append(col_letter)
        if co_num <= k:
            set_col_hidden(ws, col_letter, False)
            ws.cell(5, col_idx).value = countif_co_formula(f"$B$6:${last_exp_col}$6", co_num)
            ws.cell(6, col_idx).value = f"total CO{co_num}"
            ws.cell(7, col_idx).value = f"sum of marks mapped to CO{co_num}"
            ws.cell(8, col_idx).value = (
                f"=IF(${total_col_letter}$7>0,"
                f"SUMIF($B$6:${last_exp_col}$6,{co_num},$B$7:${last_exp_col}$7)*${scaled_col_letter}$7/${total_col_letter}$7,0)"
            )
        else:
            ws.cell(5, col_idx).value = None
            ws.cell(6, col_idx).value = None
            ws.cell(7, col_idx).value = None
            ws.cell(8, col_idx).value = None
            set_col_hidden(ws, col_letter, True)

    for r in range(9, last_row + 1):
        if r > 188:
            clone_row_styles(ws, 180, r, co_start_idx + 5)
        ws.cell(r, 1).value = student_ref_formula(r)
        for col_idx in range(2, 2 + max(n_e, 10)):
            ws.cell(r, col_idx).value = None
        ws.cell(r, total_col_idx).value = f"=SUM(B{r}:{last_exp_col}{r})"
        ws.cell(r, scaled_col_idx).value = (
            f"=IF(${total_col_letter}$7>0,{total_col_letter}{r}*${scaled_col_letter}$7/${total_col_letter}$7,0)"
        )
        for co_num in range(1, 7):
            col_idx = co_start_idx + (co_num - 1)
            if co_num <= k:
                ws.cell(r, col_idx).value = (
                    f"=IF(${total_col_letter}$7>0,"
                    f"SUMIF($B$6:${last_exp_col}$6,{co_num},B{r}:{last_exp_col}{r})*${scaled_col_letter}$7/${total_col_letter}$7,0)"
                )
            else:
                ws.cell(r, col_idx).value = None

    return co_cols


def _update_co_attainment(
    wb: Workbook,
    cfg: BlueprintConfig,
    student_capacity: int,
    midsem_cols: list[str],
    assgn_cols: list[str],
    lab_cols: list[str],
    viva_cols: list[str],
    univ_cols: list[str],
) -> tuple[int, int]:
    """Update CO_attainment sheet; returns (final_summary_start_row, final_avg_row)."""
    ws = wb["CO_attainment"]
    k = cfg.num_cos
    avg_row = 6 + student_capacity
    delta = avg_row - 186

    if delta > 0:
        # Capture and shift summary rows 186..205 down by delta
        summary_block = []
        for r in range(186, 206):
            h, st = _capture_row_styles(ws, r, 15)
            vals = [ws.cell(r, c).value for c in range(1, 16)]
            summary_block.append((h, st, vals))
        # Clear 178..205 (including red note O179:W185) before rewriting
        blank_fill = copy(ws.cell(187, 1).fill)
        blank_border = copy(ws.cell(187, 1).border)
        for r in range(178, 206):
            for c in range(1, 24):
                ws.cell(r, c).value = None
                if r >= 186 or c >= 15:
                    ws.cell(r, c).fill = copy(blank_fill)
                    ws.cell(r, c).border = copy(blank_border)
        for r in range(186, avg_row):
            clone_row_styles(ws, 6, r, 14)
        for offset, (h, st, vals) in enumerate(summary_block):
            dst_r = avg_row + offset
            _apply_row_styles(ws, dst_r, h, st)
            for c_idx, val in enumerate(vals, start=1):
                ws.cell(dst_r, c_idx).value = val

    # Clear red note O179:W185 in all cases when shifted or keep clean in 179? Keep O179 intact if delta==0
    # Max marks row 5
    for co_idx in range(6):
        int_col_idx = 3 + co_idx  # C..H
        ext_col_idx = 9 + co_idx  # I..N
        int_col_letter = get_column_letter(int_col_idx)
        ext_col_letter = get_column_letter(ext_col_idx)

        if co_idx < k:
            set_col_hidden(ws, int_col_letter, False)
            set_col_hidden(ws, ext_col_letter, False)
            ws.cell(5, int_col_idx).value = (
                f"='Midsem(30)'!{midsem_cols[co_idx]}8"
                f"+'Assignmets-other(0)'!{assgn_cols[co_idx]}8"
                f"+'LabTW(20)'!{lab_cols[co_idx]}8"
            )
            ws.cell(5, ext_col_idx).value = (
                f"='Viva(30)'!{viva_cols[co_idx]}8"
                f"+'UnivExam(70)'!{univ_cols[co_idx]}8"
            )
        else:
            ws.cell(5, int_col_idx).value = None
            ws.cell(5, ext_col_idx).value = None
            set_col_hidden(ws, int_col_letter, True)
            set_col_hidden(ws, ext_col_letter, True)

    # Student rows 6..(avg_row - 1)
    _, row6_styles = _capture_row_styles(ws, 6, 14)
    for r in range(6, avg_row):
        if r >= 178:
            _apply_row_styles(ws, r, None, row6_styles)
        ws.cell(r, 1).value = f"=IF('Student List'!B{r + 3}=\"\",\"\",'Student List'!B{r + 3})"
        for co_idx in range(6):
            int_col_idx = 3 + co_idx
            ext_col_idx = 9 + co_idx
            if co_idx < k:
                ws.cell(r, int_col_idx).value = co_attainment_internal_formula(
                    r, midsem_cols[co_idx], assgn_cols[co_idx], lab_cols[co_idx], guard_blank=True
                )
                ws.cell(r, ext_col_idx).value = co_attainment_external_formula(
                    r, viva_cols[co_idx], univ_cols[co_idx], guard_blank=True
                )
            else:
                ws.cell(r, int_col_idx).value = None
                ws.cell(r, ext_col_idx).value = None

    # Class average row (avg_row)
    for co_idx in range(6):
        int_col_idx = 3 + co_idx
        ext_col_idx = 9 + co_idx
        int_col_letter = get_column_letter(int_col_idx)
        ext_col_letter = get_column_letter(ext_col_idx)
        if co_idx < k:
            ws.cell(avg_row, int_col_idx).value = f'=IFERROR(AVERAGE({int_col_letter}6:{int_col_letter}{avg_row - 1}),0)'
            ws.cell(avg_row, ext_col_idx).value = f'=IFERROR(AVERAGE({ext_col_letter}6:{ext_col_letter}{avg_row - 1}),0)'
        else:
            ws.cell(avg_row, int_col_idx).value = None
            ws.cell(avg_row, ext_col_idx).value = None

    # Direct CO attainment % rows (avg_row + 4 .. avg_row + 9)
    direct_start = avg_row + 4
    for co_idx in range(6):
        r = direct_start + co_idx
        co_num = co_idx + 1
        if co_idx < k:
            int_col_letter = get_column_letter(3 + co_idx)
            ext_col_letter = get_column_letter(9 + co_idx)
            ws.row_dimensions[r].hidden = False
            ws.cell(r, 2).value = f"CO{co_num} = (1/3) InternalCO{co_num}%+(2/3)ExternalCO{co_num}%"
            ws.cell(r, 5).value = co_attainment_direct_pct_formula(
                f"{int_col_letter}{avg_row}",
                f"{int_col_letter}$5",
                f"{ext_col_letter}{avg_row}",
                f"{ext_col_letter}$5",
            )
        else:
            ws.cell(r, 2).value = None
            ws.cell(r, 5).value = None
            ws.row_dimensions[r].hidden = True

    # Final CO attainment table (avg_row + 13 .. avg_row + 18, avg at avg_row + 19)
    final_start = avg_row + 13
    final_avg_row = final_start + 6
    for co_idx in range(6):
        r = final_start + co_idx
        co_num = co_idx + 1
        if co_idx < k:
            ws.row_dimensions[r].hidden = False
            ws.cell(r, 2).value = f"CO{co_num}"
            ws.cell(r, 3).value = f"=E{direct_start + co_idx}"
            ws.cell(r, 4).value = cfg.target_attainment
            ws.cell(r, 5).value = f"=D{r}-C{r}"
            ws.cell(r, 6).value = None
        else:
            ws.cell(r, 2).value = None
            ws.cell(r, 3).value = None
            ws.cell(r, 4).value = None
            ws.cell(r, 5).value = None
            ws.cell(r, 6).value = None
            ws.row_dimensions[r].hidden = True

    ws.cell(final_avg_row, 3).value = f"=AVERAGE(C{final_start}:C{final_start + k - 1})"
    ws.cell(final_avg_row, 4).value = f"=AVERAGE(D{final_start}:D{final_start + k - 1})"
    return final_start, final_avg_row


def _update_co_po_pso_attainment(
    wb: Workbook,
    cfg: BlueprintConfig,
    co_att_final_start: int,
    co_att_final_avg: int,
) -> None:
    ws = wb["CO_PO_PSO_attainment"]
    k = cfg.num_cos

    # Rows 2..4: CO attainment % and 0..3 attainment values (do NOT hide columns 3..8 since PO1..PO6 share them!)
    for co_idx in range(6):
        col_idx = 3 + co_idx
        col_letter = get_column_letter(col_idx)
        if co_idx < k:
            ws.cell(2, col_idx).value = f"CO{co_idx + 1}"
            ws.cell(3, col_idx).value = f"=CO_attainment!C{co_att_final_start + co_idx}"
            ws.cell(4, col_idx).value = f"=MIN({col_letter}3*3/CO_attainment!$D${co_att_final_avg},3)"
        else:
            ws.cell(2, col_idx).value = None
            ws.cell(3, col_idx).value = None
            ws.cell(4, col_idx).value = None

    # Rows 10..13: Mapping strength, CO avg, Attainment(%), Attainment_value (PO1..PSO3 -> C..Q)
    for po_idx in range(15):
        att_col_idx = 3 + po_idx
        att_col_letter = get_column_letter(att_col_idx)
        sd_col_letter = get_column_letter(2 + po_idx)  # B..P in Subject Details

        ws.cell(10, att_col_idx).value = f"='Subject Details'!{sd_col_letter}45"
        ws.cell(11, att_col_idx).value = co_po_mapped_avg_formula(sd_col_letter, k, co_att_final_start)
        ws.cell(12, att_col_idx).value = f'=IFERROR({att_col_letter}10*{att_col_letter}11/3,"")'
        ws.cell(13, att_col_idx).value = f'=IFERROR({att_col_letter}10*{att_col_letter}11/CO_attainment!$D${co_att_final_avg}," ")'


def _update_gtu_grade(wb: Workbook, cfg: BlueprintConfig, student_capacity: int) -> None:
    ws = wb["GTU Grade"]
    last_row = 8 + student_capacity

    lab_scale = cfg.weightage.lab_tw / 30.0
    mid_scale = cfg.weightage.midsem / 30.0
    viva_scale = cfg.weightage.viva / 30.0

    bottom_borders = [copy(ws.cell(140, c).border) for c in range(1, 10)]

    for r in range(9, last_row + 1):
        if r >= 140:
            clone_row_styles(ws, 9, r, 9)
        if r == last_row:
            for c in range(1, 10):
                ws.cell(r, c).border = copy(bottom_borders[c - 1])
        ws.cell(r, 1).value = student_ref_formula(r, "B")
        ws.cell(r, 2).value = student_ref_formula(r, "C")
        ws.cell(r, 3).value = (
            f"=IF(B{r}=0,0,LOOKUP(B{r},$O$11:$O$18,$R$11:$R$18))*{lab_scale:.6g}"
            if abs(lab_scale - (2.0 / 3.0)) > 1e-6
            else f"=IF(B{r}=0,0,LOOKUP(B{r},$O$11:$O$18,$R$11:$R$18))*2/3"
        )
        ws.cell(r, 4).value = student_ref_formula(r, "E")
        ws.cell(r, 5).value = (
            f"=IF(D{r}=0,0,LOOKUP(D{r},$O$11:$O$18,$R$11:$R$18))"
            if abs(mid_scale - 1.0) < 1e-6
            else f"=IF(D{r}=0,0,LOOKUP(D{r},$O$11:$O$18,$R$11:$R$18))*{mid_scale:.6g}"
        )
        ws.cell(r, 6).value = student_ref_formula(r, "D")
        ws.cell(r, 7).value = None
        ws.cell(r, 8).value = student_ref_formula(r, "F")
        ws.cell(r, 9).value = (
            f"=IF(H{r}=0,0,LOOKUP(H{r},$O$11:$O$18,$R$11:$R$18))"
            if abs(viva_scale - 1.0) < 1e-6
            else f"=IF(H{r}=0,0,LOOKUP(H{r},$O$11:$O$18,$R$11:$R$18))*{viva_scale:.6g}"
        )


def generate_blueprint_workbook(
    cfg: BlueprintConfig,
    output_path: Path,
    template_path: Path = MASTER_TEMPLATE_PATH,
) -> Path:
    """
    Generate a customized blank CO-PO-PSO Excel blueprint from the protected master template.
    """
    wb = load_working_workbook(template_path)
    student_capacity = max(DEFAULT_STUDENT_CAPACITY, len(cfg.student_enrollments))

    _update_student_list(wb, cfg, student_capacity)
    _update_subject_details(wb, cfg)
    midsem_cols = _update_midsem(wb, cfg, student_capacity)
    assgn_cols = _update_assignments(wb, cfg, student_capacity)
    viva_cols = _update_grade_exam_sheet(
        wb["Viva(30)"],
        "Viva (Univesity)",
        "GRV",
        cfg.weightage.viva,
        cfg.viva_co_percentages,
        cfg.num_cos,
        student_capacity,
    )
    lab_cols = _update_lab_tw(wb, cfg, student_capacity)
    univ_cols = _update_grade_exam_sheet(
        wb["UnivExam(70)"],
        "EndSemExam(University)",
        "GRE",
        cfg.weightage.univ_exam,
        cfg.univ_co_percentages,
        cfg.num_cos,
        student_capacity,
    )
    final_start, final_avg = _update_co_attainment(
        wb, cfg, student_capacity, midsem_cols, assgn_cols, lab_cols, viva_cols, univ_cols
    )
    _update_co_po_pso_attainment(wb, cfg, final_start, final_avg)
    _update_gtu_grade(wb, cfg, student_capacity)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
