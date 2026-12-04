"""Xuất file Master tổng hợp: giữ nguyên sheet khảo sát 0–5, điền lại VA + Audit.

Nguyên tắc (theo Docs/Master_guilde):
  · 2. Danh mục tài sản là nguồn chuẩn; thêm cột Asset_ID làm khóa chính.
  · Chỉ ghi vào vùng kết quả (VA, Audit, Audit_Failed_Detail, VA_Grouped);
    tuyệt đối không sửa nội dung khảo sát ở sheet 0–5.
  · Luôn backup Master cũ trước khi ghi đè.
  · In bảng đối soát Matched / Missing / Unmatched.
"""
from __future__ import annotations

import shutil
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .theme import (BORDER, F, NAVY, P, RESULT_FILL, RESULT_RANK,
                    RESULT_VI, SEV_FILL, SEV_FONT, WHITE, AL, clip, need, YELLOW)
from . import master_input

SURVEY_SHEETS = ["0. Mô tả", "1. Thông tin khách hàng", "2. Danh mục tài sản",
                 "3. Compromise Assessment", "4. VA & Security Audit", "5. Pentest ứng dụng"]

ASSET_HDR_ROW = master_input.ASSET_HDR_ROW
ASSET_FIRST = master_input.ASSET_FIRST
ASSET_COL = master_input.ASSET_COL
ASSET_ID_COL = master_input.ASSET_ID_COL


def build(ctx: dict, out_path: Path, template: Path | None = None) -> dict:
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    checklist = ctx["checklist"]
    assets_override = ctx.get("assets") or {}
    benchmark = ((ctx.get("meta") or {}).get("benchmark") or "").strip()

    backup = None
    if out_path.exists():
        backup = out_path.with_name(f"{out_path.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        shutil.copy2(out_path, backup)

    src = template if (template and Path(template).exists()) else out_path
    if src and Path(src).exists():
        wb = load_workbook(str(src))
    else:
        wb = load_workbook(str(Path(__file__).resolve().parent.parent / "Assets" / "Master.xlsx"))
    for name in ("VA", "Audit", "Audit_Failed_Detail", "VA_Grouped"):
        if name in wb.sheetnames:
            del wb[name]

    ws_asset = wb["2. Danh mục tài sản"]
    declared = ctx.get("declared")
    if declared is None:
        declared = master_input.read_assets(src)
    if assets_override:
        for rec in declared:
            ov = assets_override.get(rec["ip"]) or {}
            for k, v in ov.items():
                if v not in (None, ""):
                    rec[k] = str(v)
    matched = _reconcile(ws_asset, hosts, declared)
    _write_asset_ids(ws_asset, declared)

    _build_va_sheet(wb.create_sheet("VA"), hosts, rows, groups, benchmark)
    _build_audit_sheet(wb.create_sheet("Audit"), hosts, checklist, benchmark)
    _build_failed_sheet(wb.create_sheet("Audit_Failed_Detail"), hosts, checklist)
    _build_grouped_sheet(wb.create_sheet("VA_Grouped"), groups)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {"path": str(out_path), "backup": str(backup) if backup else "",
            "matched": matched, "hosts": len(hosts)}


# ---------------------------------------------------------------- assets

def _write_asset_ids(ws, declared: list[dict]) -> None:
    """Chỉ thêm/điền cột P `Asset_ID` — KHÔNG sửa dữ liệu khảo sát A:O."""
    hdr = ws.cell(ASSET_HDR_ROW, ASSET_ID_COL)
    if not str(hdr.value or "").strip():
        hdr.value = "Asset_ID"
    hdr.font = F(12, True, WHITE)
    hdr.fill = P("FF2E5496")
    hdr.alignment = AL("center", "center")
    hdr.border = BORDER
    ws.column_dimensions[get_column_letter(ASSET_ID_COL)].width = 12

    for rec in declared:
        r = rec["row"]
        cell = ws.cell(r, ASSET_ID_COL)
        if not str(cell.value or "").strip():
            cell.value = rec.get("asset_id") or f"M{r - ASSET_FIRST + 1:02d}"
        cell.font = F(12, True, NAVY)
        cell.alignment = AL("center", "center")
        cell.fill = P("FFD9E2F3")


def _norm(s: str) -> str:
    return master_input.norm_name(s)


def _level(g: dict) -> str:
    """Mức độ đã review trong Excel (report_level) → fallback severity gốc Nessus."""
    return (g.get("report_level") or g.get("severity") or "")


def _mac_cell(mac: str, keep: int = 3) -> str:
    """Nhiều interface → 1 dòng gọn; giữ đủ dữ liệu gốc trong sheet chi tiết."""
    parts = [m.strip() for m in str(mac or "").replace(";", "\n").split("\n") if m.strip()]
    if not parts:
        return "—"
    txt = ", ".join(parts[:keep])
    return txt + (f" (+{len(parts) - keep})" if len(parts) > keep else "")


def _fit_row(ws, r: int, widths: dict, font_size: int = 11, min_h: float = 18.0) -> None:
    """Chiều cao dòng đủ cho text wrap (ước lượng theo độ rộng cột, không cắt chữ)."""
    lines = 1
    for col, w in widths.items():
        val = ws[f"{col}{r}"].value
        if val is None:
            continue
        cpl = max(6, int(w * 1.05))          # số ký tự vừa 1 dòng
        lines = max(lines, sum(-(-len(s) // cpl) for s in str(val).split("\n")))
    ws.row_dimensions[r].height = max(min_h, round(lines * font_size * 1.35 + 4, 1))


def _reconcile(ws, hosts, declared: list[dict]) -> dict:
    """Đối soát Danh mục tài sản ↔ host thực tế trong .nessus (IP → Hostname)."""
    return master_input.match(hosts, declared)


# ---------------------------------------------------------------- sheet VA
VA_HDR = ["STT", "Hostname", "IP", "MAC", "Hệ điều hành & phiên bản",
          "Tiêu chuẩn đánh giá", "Đánh giá bảo mật", None, None, None, None]
VA_SUB = [None] * 6 + ["Nghiêm trọng", "Cao", "Trung bình", "Thấp", "Thông tin"]


def _build_va_sheet(ws, hosts, rows, groups=(), benchmark=""):
    for c, h in enumerate(VA_HDR, 1):
        if h:
            cell = ws.cell(1, c, h)
            cell.font = F(12, True, WHITE)
            cell.fill = P("FF2E5496")
            cell.alignment = AL("center", "center")
            cell.border = BORDER
    for c, h in enumerate(VA_SUB, 1):
        if h:
            cell = ws.cell(2, c, h)
            cell.font = F(12, True, WHITE)
            cell.fill = P("FF2E5496")
            cell.alignment = AL("center", "center")
            cell.border = BORDER
    ws.merge_cells("A1:A2"); ws.merge_cells("B1:B2"); ws.merge_cells("C1:C2")
    ws.merge_cells("D1:D2"); ws.merge_cells("E1:E2"); ws.merge_cells("F1:F2")
    ws.merge_cells("G1:K1")

    widths = {"A": 8, "B": 24, "C": 18, "D": 30, "E": 34, "F": 22,
              "G": 12, "H": 10, "I": 12, "J": 10, "K": 12}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    for i, h in enumerate(hosts):
        r = 3 + i
        # đếm theo NHÓM nguyên nhân (khớp mục 4.1 của DOCX + sheet 'Thông tin chung'),
        # dùng mức đã review (report_level) — không dùng severity gốc của Nessus.
        gc = Counter(_level(g) for g in groups if h.ip in (g.get("hosts") or []))
        vals = [i + 1, h.label, h.ip, _mac_cell(h.mac), h.os or "—",
                benchmark or need("Tiêu chuẩn đánh giá"),
                gc.get("Nghiêm trọng", 0), gc.get("Cao", 0), gc.get("Trung bình", 0),
                gc.get("Thấp", 0), gc.get("Thông tin", 0)]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(11)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5, 6) else "center", "center")
        if not benchmark:
            ws.cell(r, 6).fill = P(YELLOW)
        _fit_row(ws, r, widths)
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "00B050"


# ---------------------------------------------------------------- sheet Audit
AUDIT_HDR = ["STT", "Hostname", "IP", "MAC", "Hệ điều hành & phiên bản",
             "Tiêu chuẩn đánh giá", "Đánh giá cấu hình", None, None, None, None]
AUDIT_SUB = [None] * 6 + ["Pass", "Failed", "N/A", "Chưa đánh giá"]


def _build_audit_sheet(ws, hosts, checklist, benchmark=""):
    for c, h in enumerate(AUDIT_HDR, 1):
        if h:
            cell = ws.cell(1, c, h)
            cell.font = F(12, True, WHITE)
            cell.fill = P("FF2E5496")
            cell.alignment = AL("center", "center")
            cell.border = BORDER
    for c, h in enumerate(AUDIT_SUB, 1):
        if h:
            cell = ws.cell(2, c, h)
            cell.font = F(12, True, WHITE)
            cell.fill = P("FF2E5496")
            cell.alignment = AL("center", "center")
            cell.border = BORDER
    ws.merge_cells("A1:A2"); ws.merge_cells("B1:B2"); ws.merge_cells("C1:C2")
    ws.merge_cells("D1:D2"); ws.merge_cells("E1:E2"); ws.merge_cells("F1:F2")
    ws.merge_cells("G1:J1")

    widths = {"A": 8, "B": 24, "C": 18, "D": 30, "E": 34, "F": 22,
              "G": 10, "H": 10, "I": 10, "J": 14}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    for i, h in enumerate(hosts):
        r = 3 + i
        res = Counter(a.result for a in h.audits)
        vals = [i + 1, h.label, h.ip, _mac_cell(h.mac), h.os or "—",
                benchmark or need("Tiêu chuẩn đánh giá"),
                res.get("PASSED", 0), res.get("FAILED", 0) + res.get("ERROR", 0),
                res.get("N/A", 0), res.get("WARNING", 0) + res.get("", 0)]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(11)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5, 6) else "center", "center")
        if not benchmark:
            ws.cell(r, 6).fill = P(YELLOW)
        _fit_row(ws, r, widths)
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "00B050"


# ---------------------------------------------------------------- sheet Failed
FAIL_HDR = ["STT", "Asset_ID", "Hostname", "IP", "Mã kiểm tra", "Nhóm",
            "Hạng mục kiểm tra", "Mức độ rủi ro", "Kết quả", "Bằng chứng",
            "Khuyến nghị khắc phục", "Ghi chú"]
FAIL_W = {"A": 5, "B": 10, "C": 22, "D": 15, "E": 13, "F": 26, "G": 44, "H": 11,
          "I": 14, "J": 60, "K": 46, "L": 34}


def _build_failed_sheet(ws, hosts, checklist):
    for k, v in FAIL_W.items():
        ws.column_dimensions[k].width = v
    for c, h in enumerate(FAIL_HDR, 1):
        cell = ws.cell(1, c, h)
        cell.font = F(10, True, WHITE)
        cell.fill = P(NAVY)
        cell.alignment = AL("center", "center")
        cell.border = BORDER
    ws.row_dimensions[1].height = 34

    r = 2
    stt = 0
    for i, h in enumerate(hosts):
        idx = checklist.index(h.os_family)
        if not idx:
            continue
        for crit in checklist.criteria(h.os_family):
            items = [a for a in h.audits if a.code == crit.code]
            if not items:
                continue
            worst = max(items, key=lambda a: RESULT_RANK.get(a.result, 0)).result
            if worst not in ("FAILED", "ERROR"):
                continue
            stt += 1
            ev = "\n\n".join(
                (f"[{a.text or a.code}] {a.actual_value or a.info}" if len(items) > 1
                 else (a.actual_value or a.info or "—")) for a in items)
            vals = [stt, f"M{i + 1:02d}", h.label, h.ip, crit.code, crit.group or "—",
                    crit.title, crit.risk or "—", RESULT_VI.get(worst, worst),
                    clip(ev) or "—", crit.recommend or "—",
                    f"{len(items)} sub-control"]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, clip(v))
                cell.font = F(9)
                cell.border = BORDER
                cell.alignment = AL("left" if c in (3, 6, 7, 10, 11, 12) else "center", "center")
            fill, font = RESULT_FILL.get(worst, ("FFFFFFFF", "FF000000"))
            ws.cell(r, 9).fill = P(fill)
            ws.cell(r, 9).font = F(9, True, font)
            ws.row_dimensions[r].height = 60
            r += 1

    if r == 2:
        ws.cell(2, 1, "Không có tiêu chí nào Không đạt.").font = F(10, True, "FF006100")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{max(1, r - 1)}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "C00000"


# ---------------------------------------------------------------- sheet Grouped
GRP_HDR = ["STT", "Mã nhóm", "Mức độ", "Mức độ (báo cáo)", "Nguyên nhân gốc", "Phân rã phát hiện",
           "Số host", "Host ảnh hưởng (IP)", "Số lỗ hổng", "Số điểm phát hiện",
           "CVSS cao nhất", "CVE", "KB / Advisory", "Hệ điều hành / Thiết bị",
           "Cổng / Dịch vụ", "Khuyến nghị khắc phục", "Plugin tiêu biểu", "Ngày quét"]
GRP_W = {"A": 5, "B": 10, "C": 12, "D": 13, "E": 34, "F": 40, "G": 8, "H": 30, "I": 8, "J": 10,
         "K": 8, "L": 30, "M": 22, "N": 30, "O": 20, "P": 50, "Q": 32, "R": 12}


def _build_grouped_sheet(ws, groups):
    for k, v in GRP_W.items():
        ws.column_dimensions[k].width = v
    for c, h in enumerate(GRP_HDR, 1):
        cell = ws.cell(1, c, h)
        cell.font = F(10, True, WHITE)
        cell.fill = P(NAVY)
        cell.alignment = AL("center", "center")
        cell.border = BORDER
    ws.row_dimensions[1].height = 40

    r = 2
    for g in groups:
        vals = [r - 1, g["code"], g["severity"], g.get("report_level", g["severity"]),
                g["title"], g["breakdown"],
                g["n_hosts"], ", ".join(g["hosts"]), g["n_vulns"], g["n_instances"],
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                g["cves"], g["mskb"], g["os_list"], g["ports"], g["solutions"],
                g["plugin_names"], g["dates"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (5, 6, 8, 12, 13, 14, 15, 16, 17) else "center",
                                "center")
        for col, key in ((3, "severity"), (4, "report_level")):
            sev = g.get(key) or g["severity"]
            if sev in SEV_FILL:
                ws.cell(r, col).fill = P(SEV_FILL[sev])
                ws.cell(r, col).font = F(9, True, SEV_FONT[sev])
        ws.row_dimensions[r].height = 60
        r += 1

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:R{max(1, r - 1)}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "1F3864"
