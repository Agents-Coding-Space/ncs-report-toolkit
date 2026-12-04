"""Helper dựng khối tiêu đề / header / auto-height dùng chung cho các sheet."""
from __future__ import annotations

import math

from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from .theme import (BAND, BORDER, F, GRAY_TXT, NAVY, P, WHITE, YELLOW, AL)


def title_block(ws, last_col: str, title: str, project: str, date: str,
                note: str = "", date_label: str = "Ngày xuất báo cáo:") -> None:
    """A1:B2 trống · C1:<mid>2 tiêu đề · phần còn lại trống · dòng 3 ngày · dòng 4 note."""
    mid = "K" if last_col.upper() >= "K" else last_col
    ws.merge_cells(f"A1:B2")
    ws.merge_cells(f"C1:{mid}2")
    if mid != last_col:
        ws.merge_cells(f"{chr(ord(mid) + 1)}1:{last_col}2")
    c = ws["C1"]
    c.value = title
    c.font = F(15, True, NAVY)
    c.alignment = AL("center", "center")
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 24

    ws.merge_cells("A3:B3")
    a3 = ws["A3"]
    a3.value = date_label
    a3.font = F(10, True)
    a3.fill = P("FFD9E2F3")
    a3.alignment = AL("center", "center")
    ws.merge_cells(f"C3:{last_col}3")
    c3 = ws["C3"]
    c3.value = date
    c3.font = F(10, True, "FF0000FF")
    c3.fill = P(YELLOW)
    c3.alignment = AL("center", "center")
    ws.row_dimensions[3].height = 24

    ws.merge_cells("A4:B4")
    ws.merge_cells(f"D4:{last_col}4")
    if note:
        d4 = ws["D4"]
        d4.value = note
        d4.font = F(9, False, GRAY_TXT)
        d4.alignment = AL("left", "center")
    ws.row_dimensions[4].height = 42
    ws.row_dimensions[5].height = 6


def header_row(ws, row: int, headers: list[str], height: int = 44,
               fill: str = NAVY, size: float = 10) -> None:
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = F(size, True, WHITE)
        c.fill = P(fill)
        c.alignment = AL("center", "center")
        c.border = BORDER
    ws.row_dimensions[row].height = height


def autoheight(ws, row: int, cols: tuple[int, ...], widths: dict[int, float],
               cap: int = 340, line_h: float = 12.6) -> None:
    """Ước lượng số dòng wrap theo độ rộng cột thật."""
    lines = 1
    for col in cols:
        val = ws.cell(row, col).value
        if val is None:
            continue
        w = widths.get(col, 20) or 20
        chars_per_line = max(8, int(w * 1.05))
        est = sum(max(1, math.ceil(len(seg) / chars_per_line))
                  for seg in str(val).split("\n"))
        lines = max(lines, est)
    ws.row_dimensions[row].height = min(cap, max(18, lines * line_h + 6))


def set_widths(ws, widths: dict[str, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def page(ws, last_col: str, last_row: int, hdr_row: int, freeze: str,
         landscape: bool = True) -> None:
    ws.freeze_panes = freeze
    ws.auto_filter.ref = f"A{hdr_row}:{last_col}{max(last_row, hdr_row)}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{hdr_row}:{hdr_row}"


def zebra(ws, row: int, ncols: int) -> None:
    if row % 2 == 0:
        for c in range(1, ncols + 1):
            cell = ws.cell(row, c)
            if cell.fill is None or cell.fill.fill_type != "solid":
                cell.fill = P(BAND)
