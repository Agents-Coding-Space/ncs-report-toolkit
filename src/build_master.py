"""Xuất file Master tổng hợp: giữ nguyên sheet khảo sát 0–5, điền lại VA + Audit.

Nguyên tắc (theo Docs/Master_guilde):
  · 3. Danh mục tài sản là nguồn chuẩn; thêm cột Asset_ID làm khóa chính.
  · Chỉ ghi vào vùng kết quả (VA, Audit, Audit_Failed_Detail, VA_Grouped);
    tuyệt đối không sửa nội dung khảo sát ở sheet 0–5.
  · Luôn backup Master cũ trước khi ghi đè.
  · In bảng đối soát Matched / Missing / Unmatched.
"""
from __future__ import annotations

import shutil
from copy import copy as _copy_style
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from .theme import (AUTOFILL, BORDER, F, NAVY, P, P_CF, RESULT_FILL, RESULT_RANK,
                    RESULT_VI, ROW_CAP, SEV_FILL, SEV_FONT, SEV_ORDER, WHITE, AL, clip,
                    is_missing, need, sev_levels, YELLOW, MISSING_MARK)
from .xlsx_util import add_dropdown, cf_level, fit_header_block, fit_height
from . import audit_metrics, config, master_input

SURVEY_SHEETS = ["0. Mô tả", "2. Thông tin chung", "3. Danh mục tài sản",
                 "3. Compromise Assessment", "4. VA & Security Audit", "5. Pentest ứng dụng"]

ASSET_HDR_ROW = master_input.ASSET_HDR_ROW
ASSET_FIRST = master_input.ASSET_FIRST
ASSET_COL = master_input.ASSET_COL
ASSET_ID_COL = master_input.ASSET_ID_COL
HIGHLIGHT_ASSET_FILL = "FFFFEB9C"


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
    info_name = master_input.find_info_sheet(wb)
    if not template or not Path(template).is_file() or info_name is None:
        return
    t_wb = None
    try:
        t_wb = load_workbook(str(template), data_only=True, read_only=True)
        t_info_name = master_input.find_info_sheet(t_wb)
        if t_info_name is None:
            return
        t_ws = t_wb[t_info_name]
        t_vals: dict[str, object] = {}
        for row in t_ws.iter_rows(min_col=1, max_col=2, values_only=True):
            lbl = str(row[0] or "").strip().lower() if len(row) > 0 else ""
            val = row[1] if len(row) > 1 else None
            if lbl and val not in (None, "") and not str(val).strip().startswith(MISSING_MARK):
                t_vals[lbl] = val
        if not t_vals:
            return
        ws1 = wb[info_name]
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

    # Chuẩn hoá tên sheet khảo sát về tên chuẩn hiện hành (file cũ có tên
    # `1. Thông tin khách hàng`/`2. Danh mục tài sản` vẫn đọc được qua alias).
    master_input.canonicalize_master_sheets(wb)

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

    ws_asset = wb["3. Danh mục tài sản"]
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
    _fill_scan_column(ws_asset, hosts)
    _fit_header(ws_asset, _sheet_widths(ws_asset), ASSET_HDR_ROW, ASSET_HDR_ROW, size=11)
    _autofill_info(wb[master_input.INFO_SHEET], hosts, ctx.get("date") or "")
    _apply_survey_cf(wb)
    _apply_survey_dropdowns(wb)
    highlighted = highlight_reported_assets(ws_asset, hosts)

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
            "matched": matched, "hosts": len(hosts), "highlighted": highlighted}


def export_assets_sheet(hosts, out_path: Path, *, base_master: Path | None = None) -> dict:
    """Xuất file .xlsx chỉ chứa sheet `3. Danh mục tài sản` điền từ danh sách host `.nessus`."""
    default_tpl = Path(__file__).resolve().parent.parent / "Assets" / "Master.xlsx"
    src = Path(base_master) if (base_master and Path(base_master).exists()) else default_tpl
    wb = load_workbook(str(src))
    try:
        master_input.canonicalize_master_sheets(wb)
        if master_input.ASSET_SHEET not in wb.sheetnames:
            raise ValueError(f"{src.name}: thiếu sheet '{master_input.ASSET_SHEET}'")
        for sname in list(wb.sheetnames):
            if sname != master_input.ASSET_SHEET:
                del wb[sname]

        ws_asset = wb[master_input.ASSET_SHEET]
        declared = master_input.read_assets(src)
        matched = _reconcile(ws_asset, hosts, declared)
        _write_asset_ids(ws_asset, declared)
        filled = _autofill_assets(ws_asset, hosts, declared)
        _fill_scan_column(ws_asset, hosts)

        for r in range(ASSET_FIRST, ws_asset.max_row + 1):
            stt_v = str(ws_asset.cell(r, 1).value or "").strip().casefold()
            ip_v = str(ws_asset.cell(r, ASSET_COL["ip"]).value or "").strip()
            if not ip_v or stt_v in ("vd", "ví dụ", "vi du"):
                continue
            id_cell = ws_asset.cell(r, ASSET_ID_COL)
            if not str(id_cell.value or "").strip():
                id_cell.value = f"M{r - ASSET_FIRST + 1:02d}"
            id_cell.font = F(12, True, NAVY)
            id_cell.alignment = AL("center", "center")
            id_cell.fill = P("FFD9E2F3")

        _fit_header(ws_asset, _sheet_widths(ws_asset), ASSET_HDR_ROW, ASSET_HDR_ROW, size=11)
        _apply_survey_dropdowns(wb)

        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(out))
    finally:
        wb.close()

    os_counts = Counter()
    for h in hosts:
        fam = (getattr(h, "os_family", "") or "").upper()
        if fam in ("WIN", "LNX", "NET"):
            os_counts[fam] += 1
        elif fam == "ESXI":
            os_counts["ESXi"] += 1
        else:
            os_counts["OTHER"] += 1
    return {
        "path": str(out),
        "hosts": len(hosts),
        "matched": matched,
        "filled": filled,
        "os_counts": dict(os_counts),
    }


def highlight_reported_assets(ws_asset, hosts) -> int:
    """Tô nền vàng (FFFFEB9C) các dòng thiết bị thuộc phạm vi báo cáo trong sheet 2."""
    hdr_map: dict[str, int] = {}
    last_col = 0
    for c in range(1, max(ws_asset.max_column, ASSET_ID_COL) + 1):
        val = ws_asset.cell(ASSET_HDR_ROW, c).value
        if val is not None and str(val).strip():
            last_col = c
            hdr_map.setdefault(master_input._asset_header(val), c)
    if last_col <= 0:
        last_col = ASSET_ID_COL

    ip_col = ASSET_COL["ip"]
    for alias in master_input.ASSET_HEADERS["ip"]:
        hit = hdr_map.get(master_input._asset_header(alias))
        if hit is not None:
            ip_col = hit
            break

    hn_col = ASSET_COL["hostname"]
    for alias in master_input.ASSET_HEADERS["hostname"]:
        hit = hdr_map.get(master_input._asset_header(alias))
        if hit is not None:
            hn_col = hit
            break

    host_ips = {
        str(getattr(h, "ip", "") or "").strip()
        for h in hosts
        if str(getattr(h, "ip", "") or "").strip()
    }
    host_names = {
        master_input.norm_name(getattr(h, "label", "") or "")
        for h in hosts
        if str(getattr(h, "label", "") or "").strip()
    }
    if not host_ips and not host_names:
        return 0

    hi_fill = PatternFill("solid", fgColor=HIGHLIGHT_ASSET_FILL)
    count = 0
    for r in range(ASSET_FIRST, ws_asset.max_row + 1):
        stt = str(ws_asset.cell(r, 1).value or "").strip().casefold()
        if stt in ("vd", "ví dụ", "vi du"):
            continue
        ip_val = str(ws_asset.cell(r, ip_col).value or "").strip()
        hn_val = master_input.norm_name(str(ws_asset.cell(r, hn_col).value or ""))
        if (ip_val and ip_val in host_ips) or (hn_val and hn_val in host_names):
            for c in range(1, last_col + 1):
                ws_asset.cell(r, c).fill = hi_fill
            count += 1
    return count


def update_metrics_only(ctx: dict, master_path: Path) -> dict:
    """Cập nhật CHỈ số liệu + CVE + highlight thiết bị trên file Master hiện có.

    Tuyệt đối không sửa nội dung/công thức/dropdown ở sheet 0..5 hay ghi đè các
    cột biên tập tay trong VA_Grouped. Luôn kiểm tra khoá ghi và tạo backup trước.
    """
    mpath = Path(master_path)
    if not mpath.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Master: {mpath}")
    try:
        with mpath.open("r+b"):
            pass
    except PermissionError as exc:
        raise PermissionError(
            f"File Master đang mở trong Excel, không thể ghi: {mpath} — hãy đóng file này rồi chạy lại."
        ) from exc

    backup = mpath.with_name(f"{mpath.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    shutil.copy2(mpath, backup)

    wb = load_workbook(str(mpath))
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    checklist = ctx["checklist"]
    benchmark = ((ctx.get("meta") or {}).get("benchmark") or "").strip()

    asset_name = master_input.find_asset_sheet(wb)
    if asset_name is not None:
        _fill_scan_column(wb[asset_name], hosts)
        highlighted = highlight_reported_assets(wb[asset_name], hosts)
    else:
        highlighted = 0

    if "VA_Grouped" in wb.sheetnames:
        vg_stats = _update_grouped_metrics_only(wb["VA_Grouped"], groups)
    else:
        _build_grouped_sheet(wb.create_sheet("VA_Grouped"), groups)
        vg_stats = {"updated": 0, "inserted": len(groups), "zeroed": 0}

    if "Audit" in wb.sheetnames:
        _update_audit_sheet_inplace(wb["Audit"], hosts, checklist, benchmark)
    else:
        _build_audit_sheet(wb.create_sheet("Audit"), hosts, checklist, benchmark)

    if "VA" in wb.sheetnames:
        _update_va_sheet_inplace(wb["VA"], hosts, rows, groups, benchmark)
    else:
        _build_va_sheet(wb.create_sheet("VA"), hosts, rows, groups, benchmark)

    if config.get("master", "include_failed_detail", False):
        if "Audit_Failed_Detail" in wb.sheetnames:
            del wb["Audit_Failed_Detail"]
        _build_failed_sheet(wb.create_sheet("Audit_Failed_Detail"), hosts, checklist)

    wb.save(str(mpath))
    return {
        "path": str(mpath),
        "backup": str(backup),
        "highlighted": highlighted,
        "hosts": len(hosts),
        "va_grouped": vg_stats,
    }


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
    """Chỉ điền ô TRỐNG trong «3. Danh mục tài sản» + thêm dòng cho host chưa khai báo.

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
    info_name = master_input.find_info_sheet(wb)
    if info_name is not None:
        ws1 = wb[info_name]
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
    asset_name = master_input.find_asset_sheet(wb)
    if asset_name is not None:
        ws = wb[asset_name]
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

    info_name = master_input.find_info_sheet(wb)
    if info_name is not None:
        ws1 = wb[info_name]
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


def _issued_default(report_date: str = "") -> str:
    """Ngày phát hành mặc định `MM/YYYY` suy từ ngày chạy báo cáo (`ctx["date"]`)."""
    cand = master_input.normalize_issued(report_date) if report_date else ""
    if len(cand) == 7 and cand[2] == "/" and cand[:2].isdigit() and cand[3:].isdigit():
        return cand
    return datetime.now().strftime("%m/%Y")


def _autofill_info(ws, hosts, report_date: str = "") -> None:
    """Điền «sheet thông tin khách hàng» từ dữ liệu quét (chỉ ô trống).

    Phiên bản/Ngày phát hành: ô trống → mặc định `v1.0` / `MM/YYYY` theo
    `report_date`; ô đã có giá trị số/ngày (kiểu Excel) → chuẩn hoá định dạng
    (`1.0` → `v1.0`, date → `MM/YYYY`) mà không đổi ngữ nghĩa; chuỗi người
    dùng đã nhập (`v2.0`, `12/2026`) giữ nguyên.
    """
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
        "phiên bản": "v1.0",
        "ngày phát hành": _issued_default(report_date),
    }
    for r in range(1, ws.max_row + 1):
        label = str(ws.cell(r, 1).value or "").strip().lower()
        cell = ws.cell(r, 2)
        if label in ("phiên bản", "ngày phát hành"):
            raw = cell.value
            if is_missing(raw):
                cell.value = wanted[label]
                cell.font = F(11)
                cell.fill = P(AUTOFILL)
                cell.alignment = AL("left", "center")
            else:
                norm = (master_input.normalize_version(raw) if label == "phiên bản"
                        else master_input.normalize_issued(raw))
                if norm and norm != raw:
                    cell.value = norm
            continue
        val = wanted.get(label)
        if not val:
            continue
        if str(cell.value or "").strip():
            continue
        cell.value = val
        cell.font = F(11)
        cell.fill = P(AUTOFILL)
        cell.alignment = AL("left", "center")


def _ensure_scan_column(ws) -> int:
    """Đảm bảo sheet Danh mục tài sản có cột `Scan` ở cuối bảng.

    Quét dòng header (`ASSET_HDR_ROW`): đã có `Scan` → dùng cột đó; chưa có →
    thêm 1 cột ngay sau cột header cuối cùng, copy đúng style header của cột
    liền kề (font / fill / border / alignment). Không sửa file mẫu.
    """
    last_col = ASSET_ID_COL
    scan_col: int | None = None
    for c in range(1, max(ws.max_column, ASSET_ID_COL) + 1):
        val = ws.cell(ASSET_HDR_ROW, c).value
        if val is None or not str(val).strip():
            continue
        last_col = max(last_col, c)
        if str(val).strip().casefold() == "scan":
            scan_col = c
    if scan_col is not None:
        return scan_col
    col = last_col + 1
    hdr = ws.cell(ASSET_HDR_ROW, col)
    hdr.value = "Scan"
    ref = ws.cell(ASSET_HDR_ROW, col - 1)
    try:
        hdr.font = _copy_style(ref.font)
        hdr.fill = _copy_style(ref.fill)
        hdr.border = _copy_style(ref.border)
        hdr.alignment = _copy_style(ref.alignment)
        hdr.number_format = ref.number_format
    except Exception:
        hdr.font = F(12, True, WHITE)
        hdr.fill = P("FF2E5496")
        hdr.border = BORDER
        hdr.alignment = AL("center", "center")
    letter = get_column_letter(col)
    if not (ws.column_dimensions[letter].width or 0) >= 20:
        ws.column_dimensions[letter].width = 34
    return col


def _fill_scan_column(ws, hosts) -> int:
    """Điền tên file `.nessus` nguồn (`", ".join(h.source_files)`) cho từng host.

    Đối soát theo IP → Hostname (cùng chuẩn `_autofill_assets`); host chưa có
    dòng khai báo nhưng đã được `_autofill_assets` tạo dòng vẫn được điền vì
    đọc IP/hostname trực tiếp từ ô trong sheet. Style ô dữ liệu copy font /
    border / alignment của ô liền kề trái trong cùng dòng (wrap text giữ nguyên).
    """
    col = _ensure_scan_column(ws)
    by_ip = {str(getattr(h, "ip", "") or ""): h for h in hosts
             if str(getattr(h, "ip", "") or "")}
    by_name = {_norm(getattr(h, "label", "") or ""): h for h in hosts}
    filled = 0
    ip_col = ASSET_COL["ip"]
    hn_col = ASSET_COL["hostname"]
    for r in range(ASSET_FIRST, ws.max_row + 1):
        ip_val = str(ws.cell(r, ip_col).value or "").strip()
        hn_val = str(ws.cell(r, hn_col).value or "").strip()
        h = by_ip.get(ip_val) or by_name.get(_norm(hn_val))
        srcs = sorted(set(getattr(h, "source_files", []) or []), key=str.casefold) if h else []
        if not srcs:
            continue
        cell = ws.cell(r, col)
        cell.value = ", ".join(srcs)
        if col > 1:
            ref = ws.cell(r, col - 1)
            try:
                cell.font = _copy_style(ref.font)
                cell.border = _copy_style(ref.border)
                cell.alignment = _copy_style(ref.alignment)
            except Exception:
                cell.font = F(11)
                cell.border = BORDER
                cell.alignment = AL("left", "center")
        filled += 1
    return filled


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


def _audit_excel_columns() -> list[str]:
    """Cột trạng thái hiển thị trên sheet Audit (Master/Audit xlsx) theo config."""
    return audit_metrics.excel_columns_for_summary(audit_metrics.resolve_summary_columns())


def _audit_display_counts(res: Counter, cols: list[str]) -> dict:
    """Đếm hiển thị: gộp theo merge_into + phần dư (WARNING…) vào Chưa đánh giá."""
    disp = audit_metrics.display_counts(res, cols)
    if "UNASSESSED" in disp:
        sts = audit_metrics.get_statuses()
        for st in sts:
            key = st["key"]
            if key in cols:
                continue
            # Đã gộp vào cột hiển thị theo merge_into thì thôi
            cur, merged = key, False
            for _ in range(5):
                nxt = st.get("merge_into") if cur == key else None
                st_cur = audit_metrics.status_by_key(cur, sts)
                nxt = st_cur.get("merge_into") if st_cur else None
                if not nxt:
                    break
                if nxt in cols:
                    merged = True
                    break
                cur = nxt
            if not merged:
                disp["UNASSESSED"] += int(res.get(key, 0))
        disp["UNASSESSED"] += int(res.get("", 0))
    return disp


def _build_audit_sheet(ws, hosts, checklist, benchmark=""):
    cols = _audit_excel_columns()
    n_status = len(cols)
    pct_col = 7 + n_status
    last_letter = get_column_letter(pct_col)
    for c, h in enumerate(AUDIT_HDR, 1):
        if h:
            cell = ws.cell(1, c, h)
            cell.font = F(12, True, WHITE)
            cell.fill = P("FF2E5496")
            cell.alignment = AL("center", "center")
            cell.border = BORDER
    for j, h in enumerate([audit_metrics.excel_header(k) for k in cols]):
        cell = ws.cell(2, 7 + j, h)
        cell.font = F(12, True, WHITE)
        cell.fill = P("FF2E5496")
        cell.alignment = AL("center", "center")
        cell.border = BORDER
    pct_cell = ws.cell(2, pct_col, "% tuân thủ")
    pct_cell.font = F(12, True, WHITE)
    pct_cell.fill = P("FF2E5496")
    pct_cell.alignment = AL("center", "center")
    pct_cell.border = BORDER
    ws.merge_cells("A1:A2"); ws.merge_cells("B1:B2"); ws.merge_cells("C1:C2")
    ws.merge_cells("D1:D2"); ws.merge_cells("E1:E2"); ws.merge_cells("F1:F2")
    ws.merge_cells(start_row=1, start_column=7, end_row=1, end_column=pct_col)

    widths = {"A": 8, "B": 24, "C": 18, "D": 30, "E": 34, "F": 22}
    for j, k in enumerate(cols):
        widths[get_column_letter(7 + j)] = 16 if k == "UNASSESSED" else 11
    widths[last_letter] = 13
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    _fit_header(ws, widths, 1, 2)

    for i, h in enumerate(hosts):
        r = 3 + i
        res = Counter(a.result for a in h.audits)
        disp = _audit_display_counts(res, cols)
        metrics = audit_metrics.calc_audit_metrics(res)
        bench = benchmark or (h.benchmark_name or "").strip()
        vals = [i + 1, h.label, h.ip, _mac_cell(h.mac), h.os or "—",
                bench or need("Tiêu chuẩn đánh giá")]
        vals += [disp.get(k, 0) for k in cols]
        vals.append(metrics["pass_rate"] if metrics["pass_rate"] is not None else "—")
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(11)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5, 6) else "center", "center")
            if c == pct_col and isinstance(v, (int, float)):
                cell.number_format = '0.0"%"'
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


def _norm_hdr(val) -> str:
    return " ".join(str(val or "").strip().lower().split())


def _two_row_header_map(ws) -> dict[str, int]:
    """Lập map tiêu đề chuẩn hoá (ưu tiên dòng 2 nếu có, sau đó dòng 1) → số cột."""
    out: dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        h2 = _norm_hdr(ws.cell(2, c).value)
        h1 = _norm_hdr(ws.cell(1, c).value)
        if h2:
            out.setdefault(h2, c)
        elif h1:
            out.setdefault(h1, c)
    return out


def _apply_sev_cell_style(cell, sev: str) -> None:
    if sev in SEV_FILL:
        cell.fill = P(SEV_FILL[sev])
        cell.font = F(9, True, SEV_FONT[sev])


def _update_grouped_metrics_only(ws, groups) -> dict[str, int]:
    """Khớp theo `Mã nhóm`, CHỈ cập nhật 9 cột số liệu + CVE trên `VA_Grouped`."""
    hdr_map = {_norm_hdr(ws.cell(1, c).value): c for c in range(1, ws.max_column + 1)
               if _norm_hdr(ws.cell(1, c).value)}
    code_col = hdr_map.get("mã nhóm")
    if code_col is None:
        return {"updated": 0, "inserted": 0, "zeroed": 0}

    by_code = {str(g.get("code") or "").strip(): g for g in groups if g.get("code")}
    seen_codes: set[str] = set()
    last_data_row = 1
    updated = 0
    zeroed = 0

    for r in range(2, ws.max_row + 1):
        code = str(ws.cell(r, code_col).value or "").strip()
        if not code:
            continue
        last_data_row = r
        g = by_code.get(code)
        if g is None:
            for col_name in ("số host", "số lỗ hổng", "số điểm phát hiện"):
                col = hdr_map.get(col_name)
                if col is not None:
                    ws.cell(r, col).value = 0
            print(f"  [WARN] VA_Grouped: Mã nhóm '{code}' không còn trong dữ liệu mới "
                  f"— đã đặt số đếm về 0 (giữ nguyên dòng).")
            zeroed += 1
            continue

        seen_codes.add(code)
        rep_lvl = g.get("report_level") or g["severity"]
        updates = {
            "mức độ": g["severity"],
            "mức độ (báo cáo)": rep_lvl,
            "phân rã phát hiện": g["breakdown"],
            "số host": g["n_hosts"],
            "host ảnh hưởng (ip)": ", ".join(g["hosts"]),
            "số lỗ hổng": g["n_vulns"],
            "số điểm phát hiện": g["n_instances"],
            "cvss cao nhất": round(g["cvss_max"], 1) if g.get("cvss_max") else "—",
            "cve": g["cves"],
        }
        for key, val in updates.items():
            col = hdr_map.get(key)
            if col is None:
                continue
            ws.cell(r, col).value = clip(val)
            if key in ("mức độ", "mức độ (báo cáo)"):
                _apply_sev_cell_style(ws.cell(r, col), rep_lvl if key == "mức độ (báo cáo)" else g["severity"])
        updated += 1

    inserted = 0
    cur_r = last_data_row + 1
    for g in groups:
        code = str(g.get("code") or "").strip()
        if not code or code in seen_codes:
            continue
        rep_lvl = g.get("report_level") or g["severity"]
        desc_v = (g.get("description") or g.get("synopsis") or "").strip()
        impact_v = (g.get("impact") or "").strip()
        sol_v = (g.get("solutions") or "").strip() or "—"
        title_v = (g.get("title") or "").strip()
        full_vals = {
            "stt": cur_r - 1,
            "mã nhóm": code,
            "mức độ": g["severity"],
            "mức độ (báo cáo)": rep_lvl,
            "nguyên nhân gốc": title_v,
            "phân rã phát hiện": g["breakdown"],
            "số host": g["n_hosts"],
            "host ảnh hưởng (ip)": ", ".join(g["hosts"]),
            "số lỗ hổng": g["n_vulns"],
            "số điểm phát hiện": g["n_instances"],
            "cvss cao nhất": round(g["cvss_max"], 1) if g.get("cvss_max") else "—",
            "cve": g["cves"],
            "kb / advisory": g["mskb"],
            "hệ điều hành / thiết bị": g["os_list"],
            "cổng / dịch vụ": g["ports"],
            "mô tả": desc_v,
            "khuyến nghị khắc phục": sol_v,
            "ảnh hưởng": impact_v,
            "plugin tiêu biểu": g["plugin_names"],
            "ngày quét": g["dates"],
        }
        for hdr_key, val in full_vals.items():
            col = hdr_map.get(hdr_key)
            if col is None:
                continue
            cell = ws.cell(cur_r, col, clip(val))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = AL("left", "top") if col in GRP_TEXT_COLS else AL("center", "center")
            if hdr_key == "mức độ":
                _apply_sev_cell_style(cell, g["severity"])
            elif hdr_key == "mức độ (báo cáo)":
                _apply_sev_cell_style(cell, rep_lvl)
            elif hdr_key == "ảnh hưởng" and not impact_v:
                cell.fill = P(YELLOW)
        cur_r += 1
        inserted += 1

    return {"updated": updated, "inserted": inserted, "zeroed": zeroed}


def _update_audit_sheet_inplace(ws, hosts, checklist, benchmark="") -> None:
    """Cập nhật số liệu tuân thủ trên sheet `Audit` hiện có, giữ nguyên cột người dùng."""
    hdr = _two_row_header_map(ws)
    ip_col = hdr.get("ip") or 3
    hn_col = hdr.get("hostname") or 2
    by_ip_row: dict[str, int] = {}
    by_hn_row: dict[str, int] = {}
    last_row = 2
    for r in range(3, ws.max_row + 1):
        ip_v = str(ws.cell(r, ip_col).value or "").strip()
        hn_v = _norm(str(ws.cell(r, hn_col).value or ""))
        if ip_v or hn_v:
            last_row = r
        if ip_v:
            by_ip_row.setdefault(ip_v, r)
        if hn_v:
            by_hn_row.setdefault(hn_v, r)

    has_err_col = "lỗi thực thi" in hdr
    has_warn_col = "cảnh báo" in hdr
    has_manual_col = "cần kiểm tra thủ công" in hdr
    cols = _audit_excel_columns()

    for i, h in enumerate(hosts):
        res = Counter(a.result for a in h.audits)
        disp = _audit_display_counts(res, cols)
        n_err = res.get("ERROR", 0)
        n_fail = res.get("FAILED", 0) + (0 if has_err_col else n_err)
        n_warn = res.get("CAUTION", 0) + res.get("WARNING", 0)
        n_manual = res.get("WARNING", 0) + res.get("MANUAL", 0)
        n_unass = disp.get("UNASSESSED", 0)
        if has_warn_col and "CAUTION" not in cols:
            n_unass -= n_warn
        if has_manual_col and "WARNING" not in cols:
            n_unass -= res.get("WARNING", 0) + res.get("MANUAL", 0)
        n_unass = max(n_unass, 0)
        total = len(h.audits)
        _m = audit_metrics.calc_audit_metrics(res)
        pct = _m["pass_rate"] if _m["pass_rate"] is not None else 0.0

        r = by_ip_row.get(h.ip) or by_hn_row.get(_norm(h.label))
        if r is None:
            last_row += 1
            r = last_row
            bench = benchmark or (h.benchmark_name or "").strip()
            init_vals = {
                "stt": i + 1, "hostname": h.label, "ip": h.ip,
                "mac": _mac_cell(h.mac), "hệ điều hành & phiên bản": h.os or "—",
                "tiêu chuẩn đánh giá": bench or need("Tiêu chuẩn đánh giá"),
            }
            for k, val in init_vals.items():
                col = hdr.get(k)
                if col is not None:
                    cell = ws.cell(r, col, val)
                    cell.font = F(11)
                    cell.border = BORDER
                    cell.alignment = AL("left" if k in ("hostname", "hệ điều hành & phiên bản", "tiêu chuẩn đánh giá") else "center", "center")

        metrics = {audit_metrics.column_label(k).lower(): disp.get(k, 0) for k in cols}
        metrics.update({
            "pass": disp.get("PASSED", 0),
            "đạt": disp.get("PASSED", 0),
            "failed": n_fail,
            "không đạt": n_fail,
            "lỗi thực thi": n_err,
            "cảnh báo": disp.get("CAUTION", n_warn),
            "cần kiểm tra thủ công": n_manual,
            "n/a": disp.get("N/A", res.get("N/A", 0)),
            "chưa đánh giá": n_unass,
            "tổng tiêu chí": total,
            "% tuân thủ": pct,
        })
        for k, val in metrics.items():
            col = hdr.get(k)
            if col is not None:
                ws.cell(r, col).value = val


def _update_va_sheet_inplace(ws, hosts, rows, groups=(), benchmark="") -> None:
    """Cập nhật số liệu VA trên sheet `VA` hiện có, giữ nguyên cột ghi chú/người dùng."""
    hdr = _two_row_header_map(ws)
    ip_col = hdr.get("ip") or 3
    hn_col = hdr.get("hostname") or 2
    by_ip_row: dict[str, int] = {}
    by_hn_row: dict[str, int] = {}
    last_row = 2
    for r in range(3, ws.max_row + 1):
        ip_v = str(ws.cell(r, ip_col).value or "").strip()
        hn_v = _norm(str(ws.cell(r, hn_col).value or ""))
        if ip_v or hn_v:
            last_row = r
        if ip_v:
            by_ip_row.setdefault(ip_v, r)
        if hn_v:
            by_hn_row.setdefault(hn_v, r)

    for i, h in enumerate(hosts):
        host_groups = [g for g in groups if h.ip in (g.get("hosts") or [])]
        gc = Counter(_level(g) for g in host_groups)
        max_cvss = max((float(g.get("cvss_max") or 0) for g in host_groups), default=0.0)
        worst_lvl = min((_level(g) for g in host_groups if _level(g)),
                        key=lambda s: SEV_ORDER.get(s, 9), default="")
        prios = [str(g.get("priority") or "").strip() for g in host_groups if g.get("priority")]
        best_prio = min(prios, key=lambda s: {"P1": 1, "P2": 2, "P3": 3, "P4": 4}.get(s, 9), default="")
        cves = sorted({
            tok.strip()
            for g in host_groups
            for tok in str(g.get("cves") or "").split(",")
            if tok.strip() and tok.strip() != "—"
        })

        r = by_ip_row.get(h.ip) or by_hn_row.get(_norm(h.label))
        if r is None:
            last_row += 1
            r = last_row
            bench = benchmark or (h.benchmark_name or "").strip()
            init_vals = {
                "stt": i + 1, "hostname": h.label, "ip": h.ip,
                "mac": _mac_cell(h.mac), "hệ điều hành & phiên bản": h.os or "—",
                "tiêu chuẩn đánh giá": bench or need("Tiêu chuẩn đánh giá"),
            }
            for k, val in init_vals.items():
                col = hdr.get(k)
                if col is not None:
                    cell = ws.cell(r, col, val)
                    cell.font = F(11)
                    cell.border = BORDER
                    cell.alignment = AL("left" if k in ("hostname", "hệ điều hành & phiên bản", "tiêu chuẩn đánh giá") else "center", "center")

        metrics = {
            "nghiêm trọng": gc.get("Nghiêm trọng", 0),
            "cao": gc.get("Cao", 0),
            "trung bình": gc.get("Trung bình", 0),
            "thấp": gc.get("Thấp", 0),
            "thông tin": gc.get("Thông tin", 0),
            "số lỗ hổng": sum(gc.values()),
            "điểm cvss sau review": round(max_cvss, 1) if max_cvss else "—",
            "cvss cao nhất": round(max_cvss, 1) if max_cvss else "—",
            "mức độ sau review": worst_lvl or "—",
            "mức độ (báo cáo)": worst_lvl or "—",
            "ưu tiên": best_prio or "—",
            "ưu tiên khắc phục": best_prio or "—",
            "cve": ", ".join(cves) if cves else "—",
        }
        for k, val in metrics.items():
            col = hdr.get(k)
            if col is not None:
                ws.cell(r, col).value = clip(val)
