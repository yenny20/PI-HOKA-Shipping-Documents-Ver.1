"""
Low-level openpyxl helpers used by the document generator.

These helpers exist for one reason: we must reproduce the customer's
existing Excel templates EXACTLY (fonts, colors, borders, column widths,
number formats, Vietnamese text) while only changing the data cells, and
we must keep formulas as live formulas (never bake them down to static
values).
"""
from copy import copy
import re

from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.worksheet import Worksheet


def _copy_cell_style(src_cell, dst_cell):
    """Copy a cell's visual style by VALUE (font/border/fill/alignment/
    number_format/protection objects), not by raw style-array index.

    ``cell._style`` is just a tuple of indexes into the owning workbook's
    shared style tables (fonts[], borders[], fills[], ...). Copying that
    tuple across workbooks (or even within one, after rows have shifted)
    can point at an index that does not exist in the destination's
    tables. Going through the public descriptors (``cell.font =
    copy(other.font)`` etc.) makes openpyxl register the style properly
    in the destination workbook instead.
    """
    dst_cell.font = copy(src_cell.font)
    dst_cell.border = copy(src_cell.border)
    dst_cell.fill = copy(src_cell.fill)
    dst_cell.number_format = src_cell.number_format
    dst_cell.protection = copy(src_cell.protection)
    dst_cell.alignment = copy(src_cell.alignment)


def copy_sheet_into(src_ws: Worksheet, dst_wb, title: str = None) -> Worksheet:
    """Clone a worksheet from one workbook into another, preserving
    values/formulas, styles, column widths, row heights, merged cells and
    print setup. This is needed because openpyxl cannot move a sheet
    object between workbooks directly.
    """
    dst_ws = dst_wb.create_sheet(title=title or src_ws.title)

    # column widths / hidden state
    for key, dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[key].width = dim.width
        dst_ws.column_dimensions[key].hidden = dim.hidden
        if dim.outline_level:
            dst_ws.column_dimensions[key].outline_level = dim.outline_level

    # row heights / hidden state
    for key, dim in src_ws.row_dimensions.items():
        dst_ws.row_dimensions[key].height = dim.height
        dst_ws.row_dimensions[key].hidden = dim.hidden

    # cell values/formulas + styles
    for row in src_ws.iter_rows():
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            new_cell = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                _copy_cell_style(cell, new_cell)

    # merged cells
    for mc in list(src_ws.merged_cells.ranges):
        dst_ws.merge_cells(str(mc))

    # misc sheet-level settings
    dst_ws.sheet_format = copy(src_ws.sheet_format)
    dst_ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines
    dst_ws.sheet_view.zoomScale = src_ws.sheet_view.zoomScale
    try:
        dst_ws.freeze_panes = src_ws.freeze_panes
    except Exception:
        pass
    try:
        dst_ws.page_setup = copy(src_ws.page_setup)
        dst_ws.page_margins = copy(src_ws.page_margins)
        dst_ws.print_options = copy(src_ws.print_options)
        dst_ws.print_area = src_ws.print_area
    except Exception:
        pass

    return dst_ws


_EXTERNAL_REF_RE = re.compile(r"\[\d+\]")


def clean_external_refs(ws: Worksheet):
    """Remove stale external-workbook reference markers such as
    ``[1]CI!A1`` -> ``CI!A1``.

    The source templates were produced by repeatedly "Save As"-ing a
    master file on a shared drive, so some formulas still point at that
    external file (and even leak its local folder / username in the
    workbook's external-link metadata). Since every sheet we need is
    actually inside the ONE workbook we generate, these references are
    rewritten to plain same-workbook references. This does not change
    what the formula calculates -- it removes a dangling link that would
    otherwise make Excel show a "this workbook contains links to other
    files" warning for a file the recipient does not have.
    """
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("=") and "[" in cell.value:
                cell.value = _EXTERNAL_REF_RE.sub("", cell.value)


def snapshot_row_style(ws: Worksheet, row: int, col_start: int = 1, col_end: int = 20):
    """Capture a row's per-cell styling (independent of row position) so it
    can be re-applied later, e.g. after rows have shifted due to
    insert/delete. Returns an opaque list to pass to paint_row_style."""
    out = []
    for col in range(col_start, col_end + 1):
        c = ws.cell(row=row, column=col)
        out.append(
            dict(
                font=copy(c.font), border=copy(c.border), fill=copy(c.fill),
                number_format=c.number_format, protection=copy(c.protection),
                alignment=copy(c.alignment),
            )
            if c.has_style
            else None
        )
    height = ws.row_dimensions[row].height if row in ws.row_dimensions else None
    return {"cells": out, "col_start": col_start, "height": height}


def paint_row_style(ws: Worksheet, row: int, snapshot):
    for idx, st in enumerate(snapshot["cells"]):
        if st is None:
            continue
        col = snapshot["col_start"] + idx
        d = ws.cell(row=row, column=col)
        d.font = copy(st["font"])
        d.border = copy(st["border"])
        d.fill = copy(st["fill"])
        d.number_format = st["number_format"]
        d.protection = copy(st["protection"])
        d.alignment = copy(st["alignment"])
    if snapshot["height"]:
        ws.row_dimensions[row].height = snapshot["height"]


def clear_row_values(ws: Worksheet, row: int, col_start: int = 1, col_end: int = 20):
    # NOTE: ws.cell(row, col, value=None) does NOT clear an existing value --
    # openpyxl's cell() only assigns when value is not None, so None here
    # means "no value given", not "set to blank". Direct attribute
    # assignment is required to actually clear a cell.
    for col in range(col_start, col_end + 1):
        ws.cell(row=row, column=col).value = None


def clone_row_style(ws: Worksheet, src_row: int, dst_row: int, col_start: int = 1, col_end: int = 20):
    """Copy cell styling (font/fill/border/number format/alignment) and
    row height from src_row to dst_row, for columns col_start..col_end.
    Does NOT touch cell values/formulas.
    """
    for col in range(col_start, col_end + 1):
        s = ws.cell(row=src_row, column=col)
        d = ws.cell(row=dst_row, column=col)
        if s.has_style:
            _copy_cell_style(s, d)
    if src_row in ws.row_dimensions and ws.row_dimensions[src_row].height:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def shift_formula_rows(formula: str, delta: int, min_row: int) -> str:
    """Shift bare row numbers inside cell references of a formula by
    ``delta``, for references at or after ``min_row``. Very small helper
    used only for the fixed set of SUM(...) footer formulas we manage
    ourselves -- not a general formula parser.
    """
    def repl(m):
        col, row = m.group(1), int(m.group(2))
        if row >= min_row:
            row += delta
        return f"{col}{row}"

    return re.sub(r"(\$?[A-Z]{1,3})(\d+)", repl, formula)


def insert_rows_with_style(ws: Worksheet, at_row: int, amount: int, style_source_row: int, col_start: int = 1, col_end: int = 20):
    """Insert `amount` blank rows at `at_row` (pushing existing rows
    including merged cells down), then paint each new row with the
    styling of `style_source_row` (captured BEFORE the insert)."""
    if amount <= 0:
        return
    # capture style of the template row first (row numbers below shift after insert)
    src_cells = []
    for col in range(col_start, col_end + 1):
        c = ws.cell(row=style_source_row, column=col)
        src_cells.append(
            dict(
                font=copy(c.font), border=copy(c.border), fill=copy(c.fill),
                number_format=c.number_format, protection=copy(c.protection),
                alignment=copy(c.alignment),
            )
            if c.has_style
            else None
        )
    src_height = ws.row_dimensions[style_source_row].height if style_source_row in ws.row_dimensions else None

    ws.insert_rows(at_row, amount)

    for i in range(amount):
        r = at_row + i
        for idx, col in enumerate(range(col_start, col_end + 1)):
            st = src_cells[idx]
            if st is not None:
                d = ws.cell(row=r, column=col)
                d.font = copy(st["font"])
                d.border = copy(st["border"])
                d.fill = copy(st["fill"])
                d.number_format = st["number_format"]
                d.protection = copy(st["protection"])
                d.alignment = copy(st["alignment"])
        if src_height:
            ws.row_dimensions[r].height = src_height


def delete_rows(ws: Worksheet, at_row: int, amount: int):
    if amount <= 0:
        return
    ws.delete_rows(at_row, amount)


def col(letter_or_idx):
    if isinstance(letter_or_idx, int):
        return letter_or_idx
    return column_index_from_string(letter_or_idx)
