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
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from .theme import (AUTOFILL, BORDER, F, NAVY, P, P_CF, RESULT_FILL, RESULT_RANK,
                    RESULT_VI, ROW_CAP, SEV_FILL, SEV_FONT, WHITE, AL, clip, is_missing,
                    need, sev_levels, YELLOW)
from .xlsx_util import add_dropdown, cf_level, fit_header_block, fit_height
from . import config, master_input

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
    _autofill_assets(ws_asset, hosts, declared)
    _fit_header(ws_asset, _sheet_widths(ws_asset), ASSET_HDR_ROW, ASSET_HDR_ROW, size=11)
    _autofill_info(wb["1. Thông tin khách hàng"], hosts)
    _apply_survey_cf(wb)
    _apply_survey_dropdowns(wb)

    _build_va_sheet(wb.create_sheet("VA"), hosts, rows, groups, benchmark)
    _build_audit_sheet(wb.create_sheet("Audit"), hosts, checklist, benchmark)
    # Audit_Failed_Detail đã có đầy đủ trong từng <Host>-<IP>_Audit.xlsx → mặc định TẮT
    # (bật lại bằng "master": {"include_failed_detail": true} trong ncs_config.json).
    if config.get("master", "include_failed_detail", False):
        _build_failed_sheet(wb.create_sheet("Audit_Failed_Detail"), hosts, checklist)
    _build_grouped_sheet(wb.create_sheet("VA_Grouped"), groups)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {"path": str(out_path), "backup": str(backup) if backup else "",
            "matched": matched, "hosts": len(hosts)}


# ---------------------------------------------------------------- assets

AUTO_FIELDS = (("hostname", 2), ("ip", 3), ("device", 4), ("os", 5), ("mac", 7),
               ("virt", 10), ("std", 14))


def _as_date(value: str) -> str:
    """Chuẩn hoá mọi định dạng ngày Nessus (vd 'Mon Nov 16 11:13:31 2026') → dd/mm/yyyy."""
    s = str(value or "").strip()
    if not s:
        return ""
    for fmt in ("%a %b %d %H:%M:%S %Y", "%a %b %d %H:%M:%S %Z %Y",
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return s


def _host_device(h) -> str:
    """Loại thiết bị suy ra từ system-type / họ HĐH — không bịa tên sản phẩm."""
    fam = (h.os_family or "").upper()
    st = (h.system_type or "").lower()
    if fam == "NET":
        return "Thiết bị mạng"
    if fam == "ESXI":
        return "Máy chủ ảo hoá (ESXi)"
    if fam in ("WIN", "LNX", "UNIX"):
        if "domain controller" in st:
            return "Máy chủ (Domain Controller)"
        if "hypervisor" in st:
            return "Máy chủ ảo hoá"
        return "Máy chủ"
    return ""


def _is_placeholder_row(ws, row: int) -> bool:
    """Dòng trống hoặc chỉ có nhãn mẫu (vd Hostname='Test', không có IP) → cho phép ghi đè."""
    ip = str(ws.cell(row, 3).value or "").strip()
    if ip:
        return False
    host = str(ws.cell(row, 2).value or "").strip().lower()
    if host not in ("", "test", "vd", "ví dụ", "vi du", "example", "sample"):
        return False
    return not any(str(ws.cell(row, c).value or "").strip() for c in range(4, 16))


def _clear_static_yellow(ws, first_row: int, last_row: int, last_col: int = 15) -> None:
    """Xoá nền vàng tĩnh cũ để dùng Conditional Formatting tô đỏ nhạt khi dòng có dữ liệu."""
    none_fill = PatternFill(fill_type=None)
    for r in range(first_row, last_row + 1):
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            rgb = str(cell.fill.fgColor.rgb or "") if cell.fill and cell.fill.fgColor else ""
            if rgb.upper().endswith("FFF2CC"):
                cell.fill = none_fill


def _autofill_assets(ws, hosts, declared: list[dict]) -> int:
    """Chỉ điền ô TRỐNG trong «2. Danh mục tài sản» + thêm dòng cho host chưa khai báo.

    Ô do script tự phát hiện + STT tương ứng → fill xanh nhạt (AUTOFILL);
    ô trống trên dòng đã có dữ liệu → Conditional Formatting tô đỏ nhạt (FFFFC7CE).
    """
    last_asset = max(ws.max_row, 100)
    _clear_static_yellow(ws, ASSET_FIRST, last_asset)

    by_ip = {r["ip"]: r for r in declared if r.get("ip")}
    by_name = {_norm(r.get("hostname", "")): r for r in declared if r.get("hostname")}
    next_row = max((r["row"] for r in declared), default=ASSET_FIRST - 1) + 1
    filled = 0
    for h in hosts:
        rec = by_ip.get(h.ip) or by_name.get(_norm(h.label))
        if rec is None:
            row = next_row
            while not _is_placeholder_row(ws, row):
                row += 1                   # bỏ qua dòng đã có dữ liệu thật
            if str(ws.cell(row, 2).value or "").strip():
                ws.cell(row, 2).value = None
            next_row = row + 1
            ws.cell(row, 1, f'=IF(B{row}="","",ROW()-6)')
            rec = {"row": row, "new": True}
            by_ip[h.ip] = rec
        row = rec["row"]
        values = {
            "hostname": h.label, "ip": h.ip, "device": _host_device(h),
            "os": h.os, "mac": _mac_cell(h.mac) if h.mac else "",
            "virt": h.virt or h.virt_hint, "std": h.benchmark_name,
        }
        row_filled = False
        for key, col in AUTO_FIELDS:
            val = (values.get(key) or "").strip()
            if not val:
                continue
            cell = ws.cell(row, col)
            if str(cell.value or "").strip():
                continue                      # không ghi đè dữ liệu người dùng
            cell.value = val
            cell.font = F(11)
            cell.fill = P(AUTOFILL)
            cell.alignment = AL("left" if col in (2, 4, 5, 10, 14) else "center", "center")
            filled += 1
            row_filled = True
        if rec.get("new") or row_filled:
            ws.cell(row, 1).fill = P(AUTOFILL)
        fit_height(ws, row, _sheet_widths(ws), size=11, min_h=20.0, pad=3.0)

    ws.conditional_formatting.add(
        f"B{ASSET_FIRST}:O{last_asset}",
        FormulaRule(
            formula=[f'AND(COUNTA($B{ASSET_FIRST}:$O{ASSET_FIRST})>0,B{ASSET_FIRST}="")'],
            fill=P_CF("FFFFC7CE"), stopIfTrue=True,
        ),
    )
    return filled


def _apply_survey_cf(wb) -> None:
    """Tô đỏ nhạt (FFFFC7CE) các ô giá trị còn trống ở sheet khảo sát khi dòng có nhãn."""
    if "1. Thông tin khách hàng" in wb.sheetnames:
        ws1 = wb["1. Thông tin khách hàng"]
        if ws1.max_row >= 4:
            ws1.conditional_formatting.add(
                f"B4:B{ws1.max_row}",
                FormulaRule(formula=['AND($A4<>"",B4="")'],
                            fill=P_CF("FFFFC7CE"), stopIfTrue=True),
            )
    for name in ("3. Compromise Assessment", "4. VA & Security Audit", "5. Pentest ứng dụng"):
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        val_col = None
        for c in range(1, ws.max_column + 1):
            hdr = str(ws.cell(6, c).value or "").strip().lower()
            if hdr in ("thông tin chi tiết", "giá trị"):
                val_col = c
                break
        if val_col and ws.max_row >= 7:
            col_l = get_column_letter(val_col)
            ws.conditional_formatting.add(
                f"{col_l}7:{col_l}{ws.max_row}",
                FormulaRule(formula=[f'AND($B7<>"",{col_l}7="")'],
                            fill=P_CF("FFFFC7CE"), stopIfTrue=True),
            )


def _apply_survey_dropdowns(wb) -> None:
    """Gắn 10 dropdown chuẩn cho sheet 1 (Thông tin) và sheet 2 (Danh mục tài sản)."""
    if "2. Danh mục tài sản" in wb.sheetnames:
        ws = wb["2. Danh mục tài sản"]
        last = max(ws.max_row, 100)
        asset_dvs = (
            ("D", ["Máy chủ", "Máy trạm", "Router", "Switch", "Firewall",
                   "Load Balancer", "Hypervisor", "Thiết bị lưu trữ", "Khác"],
             "Loại thiết bị", "stop"),
            ("H", ["Production", "UAT / Staging", "Development", "Testing", "DR / Backup"],
             "Môi trường", "stop"),
            ("I", ["Rất quan trọng", "Quan trọng", "Trung bình", "Thấp"],
             "Mức độ quan trọng", "stop"),
            ("J", ["Vật lý", "VMware", "Hyper-V", "KVM / QEMU", "Cloud", "Container", "Ảo hóa khác"],
             "Vật lý/Ảo hóa", "stop"),
            ("K", ["DMZ", "LAN / Nội bộ", "MGMT / Quản trị", "Cô lập / Offline", "Public / Internet"],
             "Vùng mạng / VLAN", "warning"),
            ("M", ["VA & Security Audit", "Vulnerability Assessment (VA)", "Security Audit",
                   "Compromise Assessment", "Pentest ứng dụng"],
             "Loại đánh giá", "stop"),
        )
        for col, vals, title, style in asset_dvs:
            add_dropdown(ws, f"{col}{ASSET_FIRST}:{col}{last}", vals,
                         title=title, error_style=style)

    if "1. Thông tin khách hàng" in wb.sheetnames:
        ws1 = wb["1. Thông tin khách hàng"]
        info_dvs = (
            ("B10", ["On-site (Trực tiếp)", "Remote (Từ xa)", "Kết hợp (On-site & Remote)"],
             "Hình thức đánh giá", "stop"),
            ("B29", ["Hạn chế truy cập – chỉ lưu hành nội bộ", "Mật (Confidential)",
                     "Nội bộ (Internal)", "Công khai (Public)"],
             "Độ mật / phạm vi lưu hành", "stop"),
            ("B31", ["Nessus Professional", "Tenable.sc", "OpenVAS", "Qualys", "Rapid7"],
             "Rà quét lỗ hổng", "warning"),
            ("B35", ["CVSS v3.1", "CVSS v3.0", "CVSS v3.0 / v3.1", "CVSS v4.0"],
             "Thang điểm", "stop"),
        )
        for cell_ref, vals, title, style in info_dvs:
            add_dropdown(ws1, cell_ref, vals, title=title, error_style=style)


def _autofill_info(ws, hosts) -> None:
    """Điền «1. Thông tin khách hàng» từ dữ liệu quét (chỉ ô trống)."""
    starts = sorted(_as_date(h.start) for h in hosts if h.start)
    ends = sorted(_as_date(h.end) for h in hosts if h.end)
    benches = []
    for h in hosts:
        b = (h.benchmark_name or "").strip()
        if b and b not in benches:
            benches.append(b)
    tools = "Nessus" if hosts else ""
    audit_tool = "Nessus Compliance" if any(h.audits for h in hosts) else ""
    wanted = {
        "ngày bắt đầu đánh giá": starts[0] if starts else "",
        "ngày kết thúc đánh giá": ends[-1] if ends else "",
        "rà quét lỗ hổng": tools,
        "kiểm tra cấu hình": audit_tool,
        "benchmark áp dụng": "; ".join(benches),
    }
    for r in range(1, ws.max_row + 1):
        label = str(ws.cell(r, 1).value or "").strip().lower()
        val = wanted.get(label)
        if not val:
            continue
        cell = ws.cell(r, 2)
        if str(cell.value or "").strip():
            continue
        cell.value = val
        cell.font = F(11)
        cell.fill = P(AUTOFILL)
        cell.alignment = AL("left", "center")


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


def _sheet_widths(ws) -> dict:
    """Độ rộng cột hiện tại của sheet → {chữ cái: width}."""
    out = {}
    for letter, dim in ws.column_dimensions.items():
        if dim.width:
            out[letter] = dim.width
    return out


def _fit_row(ws, r: int, widths: dict, font_size: float = 11) -> None:
    """Chiều cao dòng đủ cho text wrap (đếm theo khoảng trắng như Excel)."""
    fit_height(ws, r, widths, size=font_size, min_h=20.0, pad=3.0)


def _fit_header(ws, widths: dict, top: int, sub: int, size: float = 12) -> None:
    """Chiều cao 2 dòng header (kể cả ô merge ngang/dọc) — không để tiêu đề bị cắt."""
    fit_header_block(ws, top, sub, widths, size=size, min_h=22.0, pad=10.0)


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
    _fit_header(ws, widths, 1, 2)

    for i, h in enumerate(hosts):
        r = 3 + i
        # đếm theo NHÓM nguyên nhân (khớp mục 4.1 của DOCX + sheet 'Thông tin chung'),
        # dùng mức đã review (report_level) — không dùng severity gốc của Nessus.
        gc = Counter(_level(g) for g in groups if h.ip in (g.get("hosts") or []))
        bench = benchmark or (h.benchmark_name or "").strip()
        vals = [i + 1, h.label, h.ip, _mac_cell(h.mac), h.os or "—",
                bench or need("Tiêu chuẩn đánh giá"),
                gc.get("Nghiêm trọng", 0), gc.get("Cao", 0), gc.get("Trung bình", 0),
                gc.get("Thấp", 0), gc.get("Thông tin", 0)]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(11)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5, 6) else "center", "center")
        if is_missing(ws.cell(r, 6).value):
            ws.cell(r, 6).fill = P(YELLOW)
        elif not benchmark:
            ws.cell(r, 6).fill = P(AUTOFILL)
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
    _fit_header(ws, widths, 1, 2)

    for i, h in enumerate(hosts):
        r = 3 + i
        res = Counter(a.result for a in h.audits)
        bench = benchmark or (h.benchmark_name or "").strip()
        vals = [i + 1, h.label, h.ip, _mac_cell(h.mac), h.os or "—",
                bench or need("Tiêu chuẩn đánh giá"),
                res.get("PASSED", 0), res.get("FAILED", 0) + res.get("ERROR", 0),
                res.get("N/A", 0),
                res.get("CAUTION", 0) + res.get("WARNING", 0) + res.get("UNASSESSED", 0) + res.get("", 0)]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(11)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5, 6) else "center", "center")
        if is_missing(ws.cell(r, 6).value):
            ws.cell(r, 6).fill = P(YELLOW)
        elif not benchmark:
            ws.cell(r, 6).fill = P(AUTOFILL)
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
    fit_height(ws, 1, FAIL_W, size=10, min_h=26.0, bold=True, pad=8.0)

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
            fit_height(ws, r, FAIL_W, size=9, min_h=24.0, pad=4.0, cap=ROW_CAP)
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
           "Cổng / Dịch vụ", "Mô tả", "Khuyến nghị khắc phục", "Ảnh hưởng",
           "Plugin tiêu biểu", "Ngày quét"]
GRP_W = {"A": 5, "B": 10, "C": 12, "D": 13, "E": 34, "F": 40, "G": 8, "H": 30, "I": 8, "J": 10,
         "K": 8, "L": 30, "M": 22, "N": 30, "O": 20, "P": 48, "Q": 50, "R": 42, "S": 32, "T": 12}
GRP_TEXT_COLS = {5, 6, 8, 12, 13, 14, 15, 16, 17, 18, 19}   # text dài → căn trên, wrap


def _build_grouped_sheet(ws, groups):
    for k, v in GRP_W.items():
        ws.column_dimensions[k].width = v
    for c, h in enumerate(GRP_HDR, 1):
        cell = ws.cell(1, c, h)
        cell.font = F(10, True, WHITE)
        cell.fill = P(NAVY)
        cell.alignment = AL("center", "center")
        cell.border = BORDER
    fit_height(ws, 1, GRP_W, size=10, min_h=26.0, bold=True, pad=8.0)

    r = 2
    for g in groups:
        desc = (g.get("description") or g.get("synopsis") or "").strip()
        impact = (g.get("impact") or "").strip()
        vals = [r - 1, g["code"], g["severity"], g.get("report_level", g["severity"]),
                g["title"], g["breakdown"],
                g["n_hosts"], ", ".join(g["hosts"]), g["n_vulns"], g["n_instances"],
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                g["cves"], g["mskb"], g["os_list"], g["ports"],
                desc if desc else "", g["solutions"],
                impact if impact else "", g["plugin_names"], g["dates"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = (AL("left", "top") if c in GRP_TEXT_COLS
                              else AL("center", "center"))
        if not impact:
            ws.cell(r, 18).fill = P(YELLOW)
        for col, key in ((3, "severity"), (4, "report_level")):
            sev = g.get(key) or g["severity"]
            if sev in SEV_FILL:
                ws.cell(r, col).fill = P(SEV_FILL[sev])
                ws.cell(r, col).font = F(9, True, SEV_FONT[sev])
        fit_height(ws, r, GRP_W, size=9, min_h=24.0, pad=4.0, cap=ROW_CAP)
        r += 1

    last = max(2, r - 1)
    # Dropdown cho người review chỉnh tay mức độ → CF tự đổi màu ngay
    add_dropdown(ws, f"C2:D{max(last, 2)}", sev_levels(), title="Mức độ")
    cf_level(ws, f"C2:D{last}", size=9)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:T{max(1, r - 1)}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "1F3864"
