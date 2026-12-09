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
                    need, sev_levels, YELLOW, MISSING_MARK)
from .xlsx_util import add_dropdown, cf_level, fit_header_block, fit_height
from . import config, master_input

SURVEY_SHEETS = ["0. Mô tả", "1. Thông tin khách hàng", "2. Danh mục tài sản",
                 "3. Compromise Assessment", "4. VA & Security Audit", "5. Pentest ứng dụng"]

ASSET_HDR_ROW = master_input.ASSET_HDR_ROW
ASSET_FIRST = master_input.ASSET_FIRST
ASSET_COL = master_input.ASSET_COL
ASSET_ID_COL = master_input.ASSET_ID_COL


def _norm_txt(s: str) -> str:
    return "\n".join(ln.strip() for ln in str(s or "").replace("\r\n", "\n").replace("\r", "\n").splitlines()).strip()


def _clean_vg_text(val) -> str:
    s = str(val or "").strip()
    if not s or s in ("—", "-") or MISSING_MARK in s:
        return ""
    return s


def _snapshot_ws_grouped(ws) -> tuple[dict[str, dict[str, str]], dict[str, dict[str, str]]]:
    rows_iter = ws.iter_rows(values_only=True)
    hdr = next(rows_iter, None)
    if not hdr:
        return {}, {}
    cols = {" ".join(str(c or "").strip().lower().split()): i for i, c in enumerate(hdr)}
    code_idx = cols.get("mã nhóm")
    title_idx = cols.get("nguyên nhân gốc")
    desc_idx = cols.get("mô tả")
    sol_idx = cols.get("khuyến nghị khắc phục")
    imp_idx = cols.get("ảnh hưởng")
    plug_idx = cols.get("plugin tiêu biểu")
    if code_idx is None:
        return {}, {}
    by_code: dict[str, dict[str, str]] = {}
    by_plug: dict[str, dict[str, str]] = {}
    for row in rows_iter:
        if code_idx >= len(row):
            continue
        code = str(row[code_idx] or "").strip()
        if not code:
            continue
        rec = {
            "title": _clean_vg_text(row[title_idx]) if title_idx is not None and title_idx < len(row) else "",
            "description": _clean_vg_text(row[desc_idx]) if desc_idx is not None and desc_idx < len(row) else "",
            "solutions": _clean_vg_text(row[sol_idx]) if sol_idx is not None and sol_idx < len(row) else "",
            "impact": _clean_vg_text(row[imp_idx]) if imp_idx is not None and imp_idx < len(row) else "",
        }
        by_code[code] = rec
        if plug_idx is not None and plug_idx < len(row):
            plug = _clean_vg_text(row[plug_idx])
            if plug:
                by_plug[_norm_txt(plug)] = rec
    return by_code, by_plug


def _snapshot_grouped_file(path: Path | None) -> tuple[dict[str, dict[str, str]], dict[str, dict[str, str]]]:
    if not path or not Path(path).is_file():
        return {}, {}
    wb = None
    try:
        wb = load_workbook(str(path), data_only=True, read_only=True)
        if "VA_Grouped" not in wb.sheetnames:
            return {}, {}
        return _snapshot_ws_grouped(wb["VA_Grouped"])
    except Exception:
        return {}, {}
    finally:
        if wb is not None:
            wb.close()


def _merge_empty_info_from_template(wb, template: Path | None) -> None:
    """Nếu template có thêm thông tin ở ô còn trống trong sheet 1, chỉ bổ sung vào ô trống."""
    if not template or not Path(template).is_file() or "1. Thông tin khách hàng" not in wb.sheetnames:
        return
    t_wb = None
    try:
        t_wb = load_workbook(str(template), data_only=True, read_only=True)
        if "1. Thông tin khách hàng" not in t_wb.sheetnames:
            return
        t_ws = t_wb["1. Thông tin khách hàng"]
        t_vals: dict[str, object] = {}
        for row in t_ws.iter_rows(min_col=1, max_col=2, values_only=True):
            lbl = str(row[0] or "").strip().lower() if len(row) > 0 else ""
            val = row[1] if len(row) > 1 else None
            if lbl and val not in (None, "") and not str(val).strip().startswith(MISSING_MARK):
                t_vals[lbl] = val
        if not t_vals:
            return
        ws1 = wb["1. Thông tin khách hàng"]
        for r in range(1, ws1.max_row + 1):
            lbl = str(ws1.cell(r, 1).value or "").strip().lower()
            if lbl not in t_vals:
                continue
            cur = ws1.cell(r, 2).value
            if is_missing(cur):
                ws1.cell(r, 2).value = t_vals[lbl]
    except Exception:
        pass
    finally:
        if t_wb is not None:
            t_wb.close()


def _clear_cf(ws) -> None:
    if hasattr(ws.conditional_formatting, "_cf_rules"):
        ws.conditional_formatting._cf_rules.clear()
        ws.conditional_formatting.max_priority = 0


def _has_cf_sqref(ws, prefix: str) -> bool:
    return any(str(cf.sqref).startswith(prefix) for cf in ws.conditional_formatting)


def build(ctx: dict, out_path: Path, template: Path | None = None,
          preserve_existing: bool = False) -> dict:
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    checklist = ctx["checklist"]
    assets_override = ctx.get("assets") or {}
    benchmark = ((ctx.get("meta") or {}).get("benchmark") or "").strip()

    prev_src = ctx.get("_master_va_grouped_path")
    prev_vg = _snapshot_grouped_file(prev_src if prev_src else (out_path if out_path.exists() else None))

    backup = None
    if out_path.exists():
        backup = out_path.with_name(f"{out_path.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        shutil.copy2(out_path, backup)

    use_existing = preserve_existing and out_path.exists()
    if use_existing:
        src = out_path
        wb = load_workbook(str(out_path))
        _merge_empty_info_from_template(wb, template)
    else:
        src = template if (template and Path(template).exists()) else out_path
        if src and Path(src).exists():
            wb = load_workbook(str(src))
        else:
            wb = load_workbook(str(Path(__file__).resolve().parent.parent / "Assets" / "Master.xlsx"))

    keep_vg_inplace = (
        use_existing
        and "VA_Grouped" in wb.sheetnames
        and [str(wb["VA_Grouped"].cell(1, c).value or "").strip()
             for c in range(1, len(GRP_HDR) + 1)] == GRP_HDR
    )
    del_sheets = ("VA", "Audit", "Audit_Failed_Detail") if keep_vg_inplace else (
        "VA", "Audit", "Audit_Failed_Detail", "VA_Grouped"
    )
    for name in del_sheets:
        if name in wb.sheetnames:
            del wb[name]

    ws_asset = wb["2. Danh mục tài sản"]
    declared = ctx.get("declared")
    if declared is None or use_existing:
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
    ws_vg = wb["VA_Grouped"] if keep_vg_inplace else wb.create_sheet("VA_Grouped")
    _sync_grouped_sheet(ws_vg, groups, prev_vg=prev_vg, inplace=keep_vg_inplace)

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

    if not _has_cf_sqref(ws, f"B{ASSET_FIRST}:"):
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
        if ws1.max_row >= 4 and not _has_cf_sqref(ws1, "B4:"):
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
            if not _has_cf_sqref(ws, f"{col_l}7:"):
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


def _is_raw_val(val: str, g: dict, field_key: str) -> bool:
    raw_keys = {
        "title": ("_raw_title",),
        "description": ("_raw_description", "_raw_synopsis"),
        "solutions": ("_raw_solutions",),
        "impact": (),
    }.get(field_key, ())
    if not raw_keys:
        return False
    nv = _norm_txt(val)
    for rk in raw_keys:
        raw_s = str(g.get(rk) or "").strip()
        if raw_s and nv in (_norm_txt(raw_s), _norm_txt(str(clip(raw_s) or ""))):
            return True
    return False


def _pick_manual_text(g: dict, field_key: str, fallback: str,
                      ws_snap: tuple[dict[str, dict[str, str]], dict[str, dict[str, str]]],
                      prev_vg: tuple[dict[str, dict[str, str]], dict[str, dict[str, str]]] | None,
                      inplace: bool) -> tuple[str, bool]:
    """Chọn giá trị cuối cùng cho cột điền tay; trả (text, preserve_existing_cell)."""
    code = g.get("code") or ""
    plug_norm = _norm_txt(g.get("plugin_names") or "")
    locked = g.get("_master_locked") or set()
    vi_upg = g.get("_vi_upgraded") or set()

    if field_key in locked:
        val = str(g.get(field_key) or "").strip()
        if inplace and ws_snap:
            s_code, s_plug = ws_snap
            cur_rec = s_code.get(code) or (s_plug.get(plug_norm) if plug_norm else None)
            if cur_rec and _norm_txt(cur_rec.get(field_key) or "") == _norm_txt(val):
                return (val, True)
        return (val, False)

    if inplace and field_key not in vi_upg:
        s_code, s_plug = ws_snap
        cur_rec = s_code.get(code) or (s_plug.get(plug_norm) if plug_norm else None)
        cur_val = cur_rec.get(field_key) if cur_rec else ""
        if cur_val and not _is_raw_val(cur_val, g, field_key):
            return (cur_val, True)

    if prev_vg and field_key not in vi_upg:
        p_code, p_plug = prev_vg
        prev_rec = p_code.get(code) or (p_plug.get(plug_norm) if plug_norm else None)
        prev_val = prev_rec.get(field_key) if prev_rec else ""
        if prev_val and not _is_raw_val(prev_val, g, field_key):
            return (prev_val, False)

    return (fallback, False)


def _sync_grouped_sheet(ws, groups,
                        prev_vg: tuple[dict[str, dict[str, str]], dict[str, dict[str, str]]] | None = None,
                        inplace: bool = False):
    ws_snap = _snapshot_ws_grouped(ws) if inplace else ({}, {})
    for k, v in GRP_W.items():
        ws.column_dimensions[k].width = v
    if not inplace:
        for c, h in enumerate(GRP_HDR, 1):
            cell = ws.cell(1, c, h)
            cell.font = F(10, True, WHITE)
            cell.fill = P(NAVY)
            cell.alignment = AL("center", "center")
            cell.border = BORDER
        fit_height(ws, 1, GRP_W, size=10, min_h=26.0, bold=True, pad=8.0)

    none_fill = PatternFill(fill_type=None)
    manual_cols = ((5, "title"), (16, "description"), (17, "solutions"), (18, "impact"))
    r = 2
    for g in groups:
        desc_fb = (g.get("description") or g.get("synopsis") or "").strip()
        impact_fb = (g.get("impact") or "").strip()
        title_fb = (g.get("title") or "").strip()
        sol_fb = (g.get("solutions") or "").strip()

        title_v, keep_title = _pick_manual_text(g, "title", title_fb, ws_snap, prev_vg, inplace)
        desc_v, keep_desc = _pick_manual_text(g, "description", desc_fb, ws_snap, prev_vg, inplace)
        sol_v, keep_sol = _pick_manual_text(g, "solutions", sol_fb, ws_snap, prev_vg, inplace)
        impact_v, keep_imp = _pick_manual_text(g, "impact", impact_fb, ws_snap, prev_vg, inplace)

        kept_flags = {5: keep_title, 16: keep_desc, 17: keep_sol, 18: keep_imp}
        vals = [r - 1, g["code"], g["severity"], g.get("report_level", g["severity"]),
                title_v, g["breakdown"],
                g["n_hosts"], ", ".join(g["hosts"]), g["n_vulns"], g["n_instances"],
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                g["cves"], g["mskb"], g["os_list"], g["ports"],
                desc_v if desc_v else "", sol_v if sol_v else "—",
                impact_v if impact_v else "", g["plugin_names"], g["dates"]]

        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c)
            if c in kept_flags and kept_flags[c]:
                # Giữ nguyên văn ô người dùng đã điền tay trong sheet VA_Grouped hiện hữu
                if c == 18 and _clean_vg_text(cell.value):
                    rgb = str(cell.fill.fgColor.rgb or "") if cell.fill and cell.fill.fgColor else ""
                    if rgb.upper().endswith("FFF2CC"):
                        cell.fill = none_fill
                continue
            cell.value = clip(v)
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = (AL("left", "top") if c in GRP_TEXT_COLS
                              else AL("center", "center"))
            if c == 18 and impact_v:
                cell.fill = none_fill

        if not impact_v:
            ws.cell(r, 18).fill = P(YELLOW)
        for col, key in ((3, "severity"), (4, "report_level")):
            sev = g.get(key) or g["severity"]
            if sev in SEV_FILL:
                ws.cell(r, col).fill = P(SEV_FILL[sev])
                ws.cell(r, col).font = F(9, True, SEV_FONT[sev])
        if not inplace or any(c not in dict(manual_cols) for c in range(1, 21)):
            fit_height(ws, r, GRP_W, size=9, min_h=24.0, pad=4.0, cap=ROW_CAP)
        r += 1

    if inplace and ws.max_row >= r:
        ws.delete_rows(r, ws.max_row - r + 1)

    last = max(2, r - 1)
    _clear_cf(ws)
    # Dropdown cho người review chỉnh tay mức độ → CF tự đổi màu ngay
    add_dropdown(ws, f"C2:D{max(last, 2)}", sev_levels(), title="Mức độ")
    cf_level(ws, f"C2:D{last}", size=9)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:T{max(1, r - 1)}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "1F3864"


def _build_grouped_sheet(ws, groups):
    _sync_grouped_sheet(ws, groups, prev_vg=None, inplace=False)
