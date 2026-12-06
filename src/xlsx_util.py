"""Helper dựng khối tiêu đề / header / auto-height dùng chung cho các sheet.

Nguyên tắc căn ô: MỌI ô đều wrap_text + vertical=center; chiều cao dòng được
tính lại theo nội dung thật và độ rộng cột (không để chữ bị cắt như ảnh lỗi).
"""
from __future__ import annotations

from openpyxl.utils import get_column_letter

from .theme import (BAND, BORDER, F, GRAY_TXT, NAVY, P, P_CF, WHITE, YELLOW, AL)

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


def _cpl(width: float, size: float = 10, bold: bool = False) -> int:
    """Số ký tự vừa 1 dòng: hiệu chỉnh theo cỡ chữ + độ đậm (Times New Roman)."""
    k = 0.95 * (11.0 / max(6.0, size)) * (0.95 if bold else 1.0)
    return max(6, int((width or 20) * k))


def _wrap_count(text: str, cpl: int) -> int:
    """Đếm số dòng khi Excel wrap: ngắt tại khoảng trắng cuối cùng còn vừa."""
    lines = 0
    for seg in str(text).split("\n"):
        n = len(seg)
        if n == 0:
            lines += 1
            continue
        i = 0
        while i < n:
            end = i + cpl
            if end >= n:                    # phần còn lại vừa 1 dòng
                lines += 1
                break
            sp = seg.rfind(" ", i, end + 1)
            end = sp if sp > i else end
            i = end
            while i < n and seg[i] == " ":
                i += 1
            lines += 1
    return max(1, lines)


def _est_lines(value, width: float, size: float = 10, bold: bool = False) -> int:
    if value is None:
        return 1
    if isinstance(value, str) and value.startswith("="):
        return 1
    return _wrap_count(value, _cpl(width, size, bold))


def line_height(size: float = 10) -> float:
    """Chiều cao 1 dòng theo cỡ chữ (Excel: 10pt ≈ 13.6, 11pt ≈ 15)."""
    return round(size * 1.36, 1)


def merged_widths(ws, row: int, widths: dict) -> dict:
    """Độ rộng hiệu dụng: ô merge NGANG cộng dồn độ rộng các cột (Excel wrap theo ô merge)."""
    eff = dict(widths)
    for rng in ws.merged_cells.ranges:
        if rng.min_row != rng.max_row or rng.min_row != row or rng.max_col <= rng.min_col:
            continue
        total = sum(widths.get(get_column_letter(c), 20) or 20
                    for c in range(rng.min_col, rng.max_col + 1))
        eff[get_column_letter(rng.min_col)] = total
    return eff


def fit_height(ws, row: int, widths: dict, size: float = 10, min_h: float = 18.0,
               cap: float = 340.0, bold: bool = False, pad: float = 2.0) -> None:
    """Đặt chiều cao dòng = số dòng wrap thật × line-height (không cắt chữ)."""
    eff = merged_widths(ws, row, widths)
    lines = 1
    for col, w in eff.items():
        val = ws[f"{col}{row}"].value
        if val is None:
            continue
        lines = max(lines, _est_lines(val, w, size, bold))
    h = lines * line_height(size) + pad
    ws.row_dimensions[row].height = max(min_h, min(cap, round(h, 1)))


def fit_header_block(ws, top: int, bottom: int, widths: dict, size: float = 12,
                     min_h: float = 20.0, pad: float = 8.0) -> None:
    """Header 2 dòng: tính chiều cao RIÊNG từng dòng (Excel autofit từng dòng)."""
    for row in range(top, bottom + 1):
        fit_height(ws, row, widths, size=size, min_h=min_h, bold=True, pad=pad)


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
        lines = max(lines, _est_lines(h, _col_width(ws, i, widths), size, True))
    need = lines * line_height(size) + 8
    ws.row_dimensions[row].height = max(height or 0, need)


def autoheight(ws, row: int, cols: tuple[int, ...], widths: dict[int, float],
               cap: int = 340, line_h: float = LINE_H, size: float = 10) -> None:
    """Ước lượng số dòng wrap theo độ rộng cột thật (chỉ các cột chỉ định)."""
    lines = 1
    for col in cols:
        val = ws.cell(row, col).value
        if val is None or (isinstance(val, str) and val.startswith("=")):
            continue
        lines = max(lines, _est_lines(val, widths.get(col, 20) or 20, size))
    ws.row_dimensions[row].height = min(cap, max(18, lines * line_h + 6))


def autoheight_all(ws, row: int, widths: dict[int, float] | None = None,
                   ncols: int | None = None, cap: int = 340,
                   line_h: float = LINE_H, factor: float = 1.0,
                   size: float = 10) -> None:
    """Như autoheight nhưng quét MỌI cột có dữ liệu → không ô nào bị cắt chữ."""
    ncols = ncols or ws.max_column
    lines = 1
    for col in range(1, ncols + 1):
        val = ws.cell(row, col).value
        if val is None or (isinstance(val, str) and val.startswith("=")):
            continue
        w = (_col_width(ws, col, widths) or 20) * factor
        lines = max(lines, _est_lines(val, w, size))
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


# ---------------------------------------------------------------- dropdown + màu mức độ
def add_dropdown(ws, rng: str, values=None, source: str = "",
                 title: str = "Giá trị", error_style: str = "stop") -> None:
    """Gắn dropdown list: `values` (inline) hoặc `source` (vùng tham chiếu)."""
    from openpyxl.worksheet.datavalidation import DataValidation

    values = list(values or [])
    formula = source or ('"' + ",".join(values) + '"')
    hint = ", ".join(values) if values else "giá trị trong danh sách"
    ws.data_validations.dataValidation = [
        d for d in ws.data_validations.dataValidation if str(d.sqref) != rng
    ]
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showDropDown=False, errorStyle=error_style,
                        errorTitle=f"{title} không hợp lệ",
                        error=f"Chọn: {hint}")
    dv.add(rng)
    ws.add_data_validation(dv)


def cf_level(ws, rng: str, size: float = 9, stop: bool = True) -> None:
    """Conditional formatting 5 mức độ → đổi dropdown là nền/chữ tự đổi.

    `rng` dạng `C7:C20`; công thức neo theo ô đầu tiên nên Excel tự dời xuống.
    """
    from openpyxl.formatting.rule import FormulaRule
    from .theme import SEV_FILL, SEV_FONT

    first = rng.split(":")[0]
    for sev, fill in SEV_FILL.items():
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f'{first}="{sev}"'], fill=P_CF(fill),
            font=F(size, True, SEV_FONT[sev]), stopIfTrue=stop))
    # dòng thiếu CVSS → "⚠ nhập tay": tô vàng để người review thấy ngay
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'ISNUMBER(SEARCH("nhập tay",{first}))'],
        fill=P_CF(YELLOW), font=F(size, True, "FF9C0006"), stopIfTrue=stop))
