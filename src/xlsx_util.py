"""Helper dựng khối tiêu đề / header / auto-height dùng chung cho các sheet.

Nguyên tắc căn ô: MỌI ô đều wrap_text + vertical=center; chiều cao dòng được
tính lại theo nội dung thật và độ rộng cột (không để chữ bị cắt như ảnh lỗi).
"""
from __future__ import annotations

import math

from openpyxl.utils import get_column_letter

from .theme import (BAND, BORDER, F, GRAY_TXT, NAVY, P, WHITE, YELLOW, AL)

LINE_H = 12.6          # chiều cao 1 dòng 10pt (Times New Roman)


def title_block(ws, last_col: str, title: str, project: str, date: str,
                note: str = "", date_label: str = "Ngày xuất báo cáo:") -> None:
    """A1:B2 trống · C1:<mid>2 tiêu đề · phần còn lại trống · dòng 3 ngày · dòng 4 note."""
    mid = "K" if last_col.upper() >= "K" else last_col
    ws.merge_cells("A1:B2")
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
    ws.row_dimensions[4].height = max(42, _est_lines(note, 150) * LINE_H + 8)
    ws.row_dimensions[5].height = 6


def _est_lines(value, width: float) -> int:
    if value is None:
        return 1
    if isinstance(value, str) and value.startswith("="):
        return 1
    chars_per_line = max(6, int((width or 20) * 1.05))
    return sum(max(1, math.ceil(len(seg) / chars_per_line))
               for seg in str(value).split("\n"))


def _col_width(ws, col: int, widths: dict[int, float] | None = None) -> float:
    if widths and col in widths:
        return widths[col]
    letter = get_column_letter(col)
    dim = ws.column_dimensions.get(letter)
    return (dim.width if dim is not None and dim.width else 20) or 20


def header_row(ws, row: int, headers: list[str], height: int | None = None,
               fill: str = NAVY, size: float = 10,
               widths: dict[int, float] | None = None) -> None:
    """Header: tự nới chiều cao theo số dòng wrap thực tế của từng tiêu đề."""
    lines = 1
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = F(size, True, WHITE)
        c.fill = P(fill)
        c.alignment = AL("center", "center")
        c.border = BORDER
        lines = max(lines, _est_lines(h, _col_width(ws, i, widths)))
    need = lines * LINE_H + 12
    ws.row_dimensions[row].height = max(height or 0, need)


def autoheight(ws, row: int, cols: tuple[int, ...], widths: dict[int, float],
               cap: int = 340, line_h: float = LINE_H) -> None:
    """Ước lượng số dòng wrap theo độ rộng cột thật (chỉ các cột chỉ định)."""
    lines = 1
    for col in cols:
        val = ws.cell(row, col).value
        if val is None or (isinstance(val, str) and val.startswith("=")):
            continue
        w = widths.get(col, 20) or 20
        chars_per_line = max(8, int(w * 1.05))
        est = sum(max(1, math.ceil(len(seg) / chars_per_line))
                  for seg in str(val).split("\n"))
        lines = max(lines, est)
    ws.row_dimensions[row].height = min(cap, max(18, lines * line_h + 6))


def autoheight_all(ws, row: int, widths: dict[int, float] | None = None,
                   ncols: int | None = None, cap: int = 340,
                   line_h: float = LINE_H, factor: float = 1.05) -> None:
    """Như autoheight nhưng quét MỌI cột có dữ liệu → không ô nào bị cắt chữ."""
    ncols = ncols or ws.max_column
    lines = 1
    for col in range(1, ncols + 1):
        val = ws.cell(row, col).value
        if val is None or (isinstance(val, str) and val.startswith("=")):
            continue
        w = (_col_width(ws, col, widths) or 20) * factor
        lines = max(lines, _est_lines(val, w))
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
