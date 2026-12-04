"""Đọc/ghi file Checklist cho map_cis_checklist.py (giữ nguyên định dạng gốc).

Chỉ thêm cột vào bên phải vùng dữ liệu hiện có, không sửa nội dung tiếng Việt,
không đổi tên sheet, không ghi đè file nguồn.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .cis_map import RowInput, norm_text, parse_ids

FONT = "Times New Roman"
THIN = Side(style="thin", color="FF808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="FF2E5496")
HDR_FONT = Font(name=FONT, size=11, bold=True, color="FFFFFFFF")
HDR_FILL_SUB = PatternFill("solid", fgColor="FF7F7F7F")

HEADERS = {
    "code": "Mã kiểm tra",
    "group": "Nhóm",
    "title": "Hạng mục kiểm tra",
    "criteria": "Tiêu chí đạt (khuyến nghị)",
    "method": "Lệnh / phương pháp kiểm tra",
    "cis": "Tham chiếu CIS",
    "cis_id": "CIS ID",
    "cis_level": "Cấp độ CIS",
    "form": "Hình thức",
    "status": "Trạng thái Mapping",
    "policy_key": "Policy_Key",
    "tech_key": "Tech_Key",
}
SEED_COLS = ("policy_key", "tech_key")
MAP_COLS = ("cis_id", "cis_level", "form", "status", "policy_key", "tech_key")
HIDDEN_COLS = ("policy_key", "tech_key")


@dataclass
class Sheet:
    name: str
    ws: object
    hdr_row: int
    cols: dict[str, int]
    last_row: int


def open_book(path: str | Path):
    return load_workbook(str(path))


def _last_header_col(ws, hdr_row: int) -> int:
    """Cột cuối cùng có tiêu đề (kể cả cột không nằm trong HEADERS) — tránh ghi đè."""
    last = 0
    for c in range(1, ws.max_column + 1):
        if str(ws.cell(hdr_row, c).value or "").strip():
            last = c
    return last or 1


def find_sheets(wb) -> list[Sheet]:
    """Mọi sheet có header 'Mã kiểm tra' hoặc 'CIS ID'."""
    out: list[Sheet] = []
    for name in wb.sheetnames:
        ws = wb[name]
        for r in range(1, min(ws.max_row, 30) + 1):
            vals = {str(ws.cell(r, c).value or "").strip(): c
                    for c in range(1, ws.max_column + 1)}
            if "Mã kiểm tra" in vals or "CIS ID" in vals:
                cols = {k: vals[h] for k, h in HEADERS.items() if h in vals}
                last = r
                for rr in range(r + 1, ws.max_row + 1):
                    if any(str(ws.cell(rr, c).value or "").strip()
                           for c in (cols.get("code"), cols.get("title"), cols.get("cis_id")) if c):
                        last = rr
                out.append(Sheet(name=name, ws=ws, hdr_row=r, cols=cols, last_row=last))
                break
    return out


def read_rows(sh: Sheet) -> list[RowInput]:
    """Đọc từng dòng dữ liệu → RowInput (kèm số dòng thật)."""
    ws, cols = sh.ws, sh.cols

    def val(r: int, key: str) -> str:
        c = cols.get(key)
        if not c:
            return ""
        v = ws.cell(r, c).value
        return "" if v is None else str(v).strip()

    rows: list[RowInput] = []
    for r in range(sh.hdr_row + 1, sh.last_row + 1):
        code = val(r, "code")
        cis_ref = val(r, "cis") or val(r, "cis_id")
        if not code and not cis_ref:
            continue
        rows.append(RowInput(
            code=code, title=val(r, "title"), cis_ref=cis_ref,
            method=val(r, "method"), criteria=val(r, "criteria"),
            level=val(r, "cis_level"), policy_key=val(r, "policy_key"),
            tech_key=val(r, "tech_key"), row=r,
        ))
    return rows


def ensure_columns(sh: Sheet, keys: tuple[str, ...], hidden: tuple[str, ...] = ()) -> dict[str, int]:
    """Thêm cột nếu chưa có (bên phải vùng dữ liệu), trả {key: col}."""
    ws = sh.ws
    last_col = _last_header_col(ws, sh.hdr_row)
    out: dict[str, int] = {}
    for key in keys:
        if key in sh.cols:
            out[key] = sh.cols[key]
            continue
        last_col += 1
        cell = ws.cell(sh.hdr_row, last_col, HEADERS[key])
        cell.font = HDR_FONT
        cell.fill = HDR_FILL_SUB if key in HIDDEN_COLS else HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(last_col)].width = (
            12 if key in HIDDEN_COLS else 22)
        if key in hidden:
            ws.column_dimensions[get_column_letter(last_col)].hidden = True
        sh.cols[key] = last_col
        out[key] = last_col
    return out


def write_cell(sh: Sheet, row: int, key: str, value, fill: str = "",
               bold: bool = False, size: float = 10) -> None:
    c = sh.cols.get(key)
    if not c:
        return
    cell = sh.ws.cell(row, c)
    cell.value = value
    cell.font = Font(name=FONT, size=size, bold=bold)
    cell.border = BORDER
    cell.alignment = Alignment(horizontal="left" if key in ("status", "cis_id") else "center",
                               vertical="center", wrap_text=True)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)


def write_version(wb, text: str) -> None:
    """Ghi 'Phiên bản CIS' vào sheet 'Thông tin chung' (nếu có), không ghi đè."""
    if "Thông tin chung" not in wb.sheetnames or not text:
        return
    ws = wb["Thông tin chung"]
    for r in range(1, ws.max_row + 1):
        label = str(ws.cell(r, 2).value or "").strip().lower()
        if label in ("phiên bản cis", "phiên bản chuẩn", "benchmark"):
            cell = ws.cell(r, 3)
            if not str(cell.value or "").strip():
                cell.value = text
            return
    r = ws.max_row + 1
    ws.cell(r, 2, "Phiên bản CIS").font = Font(name=FONT, size=11, bold=True)
    ws.cell(r, 3, text).font = Font(name=FONT, size=11)


def add_catalog_sheet(wb, catalog, mapped: set[str]) -> None:
    """Sheet tham chiếu `_CIS_Catalog`: toàn bộ CIS ID của benchmark + đã map hay chưa."""
    name = "_CIS_Catalog"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    hdr = ["STT", "CIS ID", "Level", "Title (EN)", "Policy_Key", "Tech_Key", "Đã map?"]
    widths = {"A": 6, "B": 14, "C": 10, "D": 78, "E": 46, "F": 46, "G": 10}
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(1, c, h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 30
    for i, it in enumerate(catalog.items, 1):
        vals = [i, it.cis_id, it.level, it.title_en, it.policy_key,
                "|".join(sorted(it.tokens)[:8]), "Có" if it.cis_id in mapped else "Chưa"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(i + 1, c, v)
            cell.font = Font(name=FONT, size=9)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="left" if c in (4, 5, 6) else "center",
                                       vertical="center", wrap_text=True)
        if it.cis_id in mapped:
            ws.cell(i + 1, 7).fill = PatternFill("solid", fgColor="FFE2EFDA")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(1, len(catalog.items) + 1)}"
    ws.sheet_view.showGridLines = False


def read_mapped(path: str | Path) -> tuple[list[tuple[str, RowInput, dict]], str]:
    """Đọc file Checklist_Mapped → ([(sheet, row, {cis_ids, level, form, status, …})], bench)."""
    wb = load_workbook(str(path), data_only=True)
    out: list[tuple[str, RowInput, dict]] = []
    bench = ""
    if "Thông tin chung" in wb.sheetnames:
        ws = wb["Thông tin chung"]
        for r in range(1, ws.max_row + 1):
            label = str(ws.cell(r, 2).value or "").strip().lower()
            if label in ("phiên bản cis", "phiên bản chuẩn", "benchmark"):
                bench = str(ws.cell(r, 3).value or "").strip()
                break
    for sh in find_sheets(wb):
        for row in read_rows(sh):
            status = ""
            cis_ids = ""
            for r in range(sh.hdr_row + 1, sh.last_row + 1):
                if r != row.row:
                    continue
                def cell(key):
                    c = sh.cols.get(key)
                    v = sh.ws.cell(r, c).value if c else None
                    return "" if v is None else str(v).strip()
                status = cell("status")
                cis_ids = cell("cis_id")
                row.level = cell("cis_level")
                row.policy_key = cell("policy_key")
                row.tech_key = cell("tech_key")
                form = cell("form")
                break
            if not cis_ids:
                continue
            ids = [cid for cid, _l, _t in parse_ids(cis_ids)] or \
                  [t.strip() for t in cis_ids.replace(",", ";").split(";") if t.strip()]
            out.append((sh.name, row, {
                "cis_ids": "; ".join(ids), "level": row.level, "form": form or "Automated",
                "status": status, "policy_key": row.policy_key, "tech_key": row.tech_key,
            }))
    wb.close()
    return out, bench


def bench_label(catalog) -> str:
    name = (catalog.benchmark_name or "").strip()
    ver = (catalog.benchmark_version or "").strip()
    return f"{name} v{ver}".strip() if ver else name


def norm_bench(text: str) -> str:
    return norm_text(text)
