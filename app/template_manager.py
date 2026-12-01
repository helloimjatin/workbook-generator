"""Protected master template loader and workbook initialization."""

from copy import copy
from pathlib import Path
import shutil
import tempfile
import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.config import EXPECTED_SHEET_NAMES, MASTER_TEMPLATE_PATH


def load_working_workbook(template_path: Path = MASTER_TEMPLATE_PATH) -> Workbook:
    """
    Load a fresh working copy of the protected master Excel template.

    Never opens the master file in write mode; copies to a temporary file first
    and loads with data_only=False to preserve every formula, style, and property.
    """
    if not template_path.exists():
        raise FileNotFoundError(f"Master template not found at {template_path}")

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_copy = Path(tmp_dir) / "working_master.xlsx"
        shutil.copy2(template_path, tmp_copy)
        wb = openpyxl.load_workbook(tmp_copy, data_only=False)

    if wb.sheetnames != EXPECTED_SHEET_NAMES:
        raise ValueError(
            f"Master template sheet structure mismatch. Expected {EXPECTED_SHEET_NAMES}, got {wb.sheetnames}"
        )

    # Ensure Excel / LibreOffice performs full automatic recalculation on open
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    return wb


def copy_cell_style(src: Cell, dst: Cell) -> None:
    """Copy full cell style (font, fill, border, alignment, number_format) via StyleArray."""
    if src.has_style:
        dst._style = copy(src._style)


def clone_row_styles(ws: Worksheet, src_row: int, dst_row: int, max_col: int) -> None:
    """Clone cell styles and row height from src_row to dst_row across 1..max_col."""
    src_dim = ws.row_dimensions.get(src_row)
    if src_dim and src_dim.height is not None:
        ws.row_dimensions[dst_row].height = src_dim.height
    for col in range(1, max_col + 1):
        copy_cell_style(ws.cell(src_row, col), ws.cell(dst_row, col))


def clone_col_styles(ws: Worksheet, src_col: int, dst_col: int, max_row: int) -> None:
    """Clone cell styles and column width from src_col to dst_col across 1..max_row."""
    src_letter = openpyxl.utils.get_column_letter(src_col)
    dst_letter = openpyxl.utils.get_column_letter(dst_col)
    src_dim = ws.column_dimensions.get(src_letter)
    if src_dim and src_dim.width is not None:
        ws.column_dimensions[dst_letter].width = src_dim.width
    for row in range(1, max_row + 1):
        copy_cell_style(ws.cell(row, src_col), ws.cell(row, dst_col))


def set_col_hidden(ws: Worksheet, col_letter: str, hidden: bool) -> None:
    """Toggle column hidden state without creating spurious ColumnDimension widths for visible columns."""
    if hidden:
        if col_letter in ws.column_dimensions:
            ws.column_dimensions[col_letter].hidden = True
        else:
            ws.column_dimensions[col_letter].hidden = True
            ws.column_dimensions[col_letter].width = ws.sheet_format.defaultColWidth or 8.43
    else:
        dim = ws.column_dimensions.get(col_letter)
        if dim is not None and dim.hidden:
            dim.hidden = False
