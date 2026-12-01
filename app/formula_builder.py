"""Excel A1 formula builders for CO-PO-PSO Blueprint generation."""

from openpyxl.utils import get_column_letter


# Exact starting column indices for the 6 CO-PO/PSO hour-product blocks in 'Subject Details'
# Each block has 15 columns (12 POs + 3 PSOs) separated by 1 spacer column.
SUBJECT_DETAILS_CO_BLOCK_STARTS = {
    1: 27,   # AA..AO
    2: 43,   # AQ..BE
    3: 59,   # BG..BU
    4: 75,   # BW..CK
    5: 91,   # CM..DA
    6: 107,  # DC..DQ
}

# CO flag columns in 'Subject Details' syllabus table (E..J -> cols 5..10)
SUBJECT_DETAILS_CO_FLAG_COLS = {1: "E", 2: "F", 3: "G", 4: "H", 5: "I", 6: "J"}


def syllabus_hour_product_formula(row: int, co_num: int, po_offset: int) -> str:
    """Return =$D{row}*${co_col}{row}*{po_col}{row} for a syllabus topic row."""
    co_col = SUBJECT_DETAILS_CO_FLAG_COLS[co_num]
    po_col = get_column_letter(11 + po_offset)  # K(11)..Y(25)
    return f"=$D{row}*${co_col}{row}*{po_col}{row}"


def subject_details_threshold_formula(col_letter: str, co_row: int, total_row: int = 34) -> str:
    """Return threshold mapping formula (>50%->3, >25%->2, >5%->1, else blank)."""
    return (
        f'=IF({col_letter}${total_row}>0,'
        f'IF(({col_letter}{co_row}/{col_letter}${total_row}*100)>50,3,'
        f'IF(({col_letter}{co_row}/{col_letter}${total_row}*100)>25,2,'
        f'IF(({col_letter}{co_row}/{col_letter}${total_row}*100)>5,1,""))),"")'
    )


def sum_range_formula(col_letter: str, start_row: int, end_row: int) -> str:
    return f"=SUM({col_letter}{start_row}:{col_letter}{end_row})"


def counta_range_formula(col_letter: str, start_row: int, end_row: int) -> str:
    return f"=COUNTA({col_letter}{start_row}:{col_letter}{end_row})"


def student_ref_formula(student_row: int, col_letter: str = "B") -> str:
    return f"='Student List'!{col_letter}{student_row}"


def midsem_row_total_formula(row: int, last_q_col: str) -> str:
    return f'=IF(COUNT(B{row}:{last_q_col}{row})=0,"",SUM(B{row}:{last_q_col}{row}))'


def sumif_co_formula(criteria_range: str, co_num: int, sum_range: str) -> str:
    return f"=SUMIF({criteria_range},{co_num},{sum_range})"


def countif_co_formula(criteria_range: str, co_num: int) -> str:
    return f"=COUNTIF({criteria_range},{co_num})"


def gtu_lookup_formula(grade_cell: str, lookup_start_row: int, lookup_end_row: int, grade_col: str = "N", marks_col: str = "Q") -> str:
    return (
        f"=IF({grade_cell}=0,0,"
        f"LOOKUP({grade_cell},${grade_col}${lookup_start_row}:${grade_col}${lookup_end_row},"
        f"${marks_col}${lookup_start_row}:${marks_col}${lookup_end_row}))"
    )


def co_attainment_internal_formula(
    co_row_student: int,
    midsem_col: str,
    assgn_col: str,
    lab_col: str,
    guard_blank: bool = True,
) -> str:
    student_sheet_row = co_row_student + 3
    expr = (
        f"'Midsem(30)'!{midsem_col}{student_sheet_row}"
        f"+'Assignmets-other(0)'!{assgn_col}{student_sheet_row}"
        f"+'LabTW(20)'!{lab_col}{student_sheet_row}"
    )
    if guard_blank:
        return f'=IF(OR($A{co_row_student}="",$A{co_row_student}=0),"",{expr})'
    return f"={expr}"


def co_attainment_external_formula(
    co_row_student: int,
    viva_col: str,
    univ_col: str,
    guard_blank: bool = True,
) -> str:
    student_sheet_row = co_row_student + 3
    expr = f"'Viva(30)'!{viva_col}{student_sheet_row}+'UnivExam(70)'!{univ_col}{student_sheet_row}"
    if guard_blank:
        return f'=IF(OR($A{co_row_student}="",$A{co_row_student}=0),"",{expr})'
    return f"={expr}"


def co_attainment_direct_pct_formula(
    internal_avg_cell: str,
    internal_max_cell: str,
    external_avg_cell: str,
    external_max_cell: str,
) -> str:
    return (
        f"=IFERROR(100*((1/3)*IF({internal_max_cell}>0,{internal_avg_cell}/{internal_max_cell},0)"
        f"+(2/3)*IF({external_max_cell}>0,{external_avg_cell}/{external_max_cell},0)),0)"
    )


def co_po_mapped_avg_formula(
    sd_col_letter: str,
    num_cos: int,
    co_att_summary_start_row: int,
) -> str:
    """
    Non-array Excel-97..365 & LibreOffice compatible average of active CO %
    where Subject Details mapping strength > 0.
    Uses CO_attainment!$C${start}:$C${end} (vertical) aligned with 'Subject Details'!{col}$39:{col}${38+K} (vertical).
    """
    sd_end = 38 + num_cos
    ca_end = co_att_summary_start_row + num_cos - 1
    sd_range = f"'Subject Details'!{sd_col_letter}$39:{sd_col_letter}${sd_end}"
    ca_range = f"CO_attainment!$C${co_att_summary_start_row}:$C${ca_end}"
    return f'=IFERROR(SUMIF({sd_range},">0",{ca_range})/COUNTIF({sd_range},">0"),"")'
