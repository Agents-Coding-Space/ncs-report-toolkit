"""Trích xuất & nhập ngược các tiêu chí Audit cần review thủ công (*_Audit_Review.xlsx).

Xuất toàn bộ mục đang ở trạng thái WARNING (Cần kiểm tra thủ công),
ERROR (Lỗi thực thi), UNASSESSED (Chưa đánh giá) hoặc ô Kết quả trống
(tuỳ chọn thêm FAILED khi bật --include-failed) ra 1 file Excel 3 sheet:
  1. Tổng hợp          — thống kê theo từng máy (công thức COUNTIFS / SUM).
  2. Gộp theo tiêu chí — review hàng loạt theo (Họ HĐH, Mã kiểm tra).
  3. Chi tiết từng máy — review chi tiết từng máy (ưu tiên ghi đè khi --apply).
"""
from __future__ import annotations

import json
import os
import re
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule

from . import build_audit, checklist as ck_mod, sanitizer
from .theme import (AL, BORDER, F, P, P_CF, RESULT_FILL, RESULT_VI,
                    ROW_CAP, YELLOW, clip)
from .xlsx_util import (add_dropdown, autoheight_all, cf_level, fit_height,
                        header_row, page, set_widths, title_block, zebra)

REVIEW_STATUSES = [
    RESULT_VI["PASSED"],
    RESULT_VI["FAILED"],
    RESULT_VI["CAUTION"],
    RESULT_VI["N/A"],
    RESULT_VI["WARNING"],
    RESULT_VI["ERROR"],
    RESULT_VI["UNASSESSED"],
]
_TARGET_STATES_DEFAULT = {"CAUTION", "WARNING", "ERROR", "UNASSESSED", ""}
_IPV4_RE = re.compile(r"\b(\d{1,3}(?:\.\d{1,3}){3})\b")

SUM_HDR = ["STT", "Hostname", "IP", "Nhóm HĐH", "Cần kiểm tra thủ công",
           "Lỗi thực thi", "Chưa đánh giá", "Tổng cần review",
           "Đã có kết quả review", "Còn lại"]
SUM_W = {"A": 6, "B": 24, "C": 16, "D": 12, "E": 16, "F": 14,
         "G": 15, "H": 14, "I": 16, "J": 12}

GRP_HDR = ["STT", "Họ HĐH", "Mã kiểm tra", "Nhóm", "Hạng mục kiểm tra",
           "Mức độ rủi ro", "Trạng thái hiện tại", "Số máy",
           "Danh sách máy (Hostname / IP)", "Tiêu chí đạt (khuyến nghị)",
           "Cách thức đánh giá", "Đánh giá sau review", "Bằng chứng",
           "Ghi chú", "Khuyến nghị khắc phục"]
GRP_W = {"A": 5, "B": 10, "C": 14, "D": 24, "E": 38, "F": 12, "G": 20, "H": 9,
         "I": 28, "J": 36, "K": 36, "L": 22, "M": 36, "N": 28, "O": 44}
GRP_TEXT_COLS = {3, 4, 5, 9, 10, 11, 13, 14, 15}

DET_HDR = ["STT", "Hostname", "IP", "Họ HĐH", "Mã kiểm tra", "Nhóm",
           "Hạng mục kiểm tra", "Mức độ rủi ro", "Trạng thái hiện tại",
           "Bằng chứng gốc", "Tiêu chí đạt (khuyến nghị)", "Cách thức đánh giá",
           "Đánh giá sau review", "Bằng chứng bổ sung", "Ghi chú",
           "Khuyến nghị khắc phục"]
DET_W = {"A": 5, "B": 22, "C": 15, "D": 10, "E": 14, "F": 24, "G": 38, "H": 12,
         "I": 20, "J": 42, "K": 36, "L": 36, "M": 22, "N": 36, "O": 28, "P": 44}
DET_TEXT_COLS = {2, 5, 6, 7, 10, 11, 12, 14, 15, 16}


def _is_audit_file(p: Path) -> bool:
    return (p.is_file()
            and not p.name.startswith("~$")
            and p.name.endswith("_Audit.xlsx")
            and not p.name.endswith("_Audit_Review.xlsx"))


def find_audit_systems(outputs_root: str | Path) -> dict[str, Path]:
    """{tên dự án: thư mục outputs/<DuAn>} chứa ít nhất 1 `*_Audit.xlsx`."""
    base = Path(outputs_root)
    out: dict[str, Path] = {}
    if not base.is_dir():
        return out
    for d in sorted(p for p in base.iterdir() if p.is_dir()):
        if any(_is_audit_file(f) for f in d.rglob("*_Audit.xlsx")):
            out[d.name] = d
    return out


def _status_key(label: str) -> str:
    txt = str(label or "").strip()
    if not txt:
        return ""
    low = txt.casefold()
    for k, v in RESULT_VI.items():
        if v.casefold() == low:
            return k
    return {
        "pass": "PASSED", "passed": "PASSED",
        "fail": "FAILED", "failed": "FAILED",
        "cảnh báo": "CAUTION", "caution": "CAUTION", "warning": "CAUTION",
        "cần kiểm tra thủ công": "WARNING",
        "error": "ERROR",
        "n/a": "N/A", "na": "N/A", "unassessed": "UNASSESSED",
    }.get(low, "")


def _status_display(key: str) -> str:
    return RESULT_VI.get(key or "UNASSESSED", RESULT_VI["UNASSESSED"])


def _add_result_cf(ws, rng: str, size: float = 9) -> None:
    for key in ("PASSED", "FAILED", "CAUTION", "ERROR", "WARNING", "N/A", "UNASSESSED"):
        fill_c, font_c = RESULT_FILL[key]
        ws.conditional_formatting.add(rng, CellIsRule(
            operator="equal", formula=[f'"{RESULT_VI[key]}"'],
            stopIfTrue=True, fill=P_CF(fill_c), font=F(size, True, font_c)))


def _header_map(ws, row: int = 6) -> dict[str, int]:
    return {str(ws.cell(row, c).value).strip(): c
            for c in range(1, ws.max_column + 1)
            if ws.cell(row, c).value is not None and str(ws.cell(row, c).value).strip()}


def _host_info_from_wb(wb, audit_path: Path, manifest_hosts: dict[str, dict]) -> tuple[str, str, str]:
    host_name = ""
    ip = ""
    os_txt = ""
    if "Summary" in wb.sheetnames:
        ws = wb["Summary"]
        row8 = next(ws.iter_rows(min_row=8, max_row=8, max_col=6, values_only=True), ())
        if len(row8) >= 3:
            host_name = str(row8[1] or "").strip()
            ip = str(row8[2] or "").strip()
        if len(row8) >= 5:
            os_txt = str(row8[4] or "").strip()

    if not ip:
        m = _IPV4_RE.search(audit_path.stem)
        ip = m.group(1) if m else ""
    if not host_name:
        stem = audit_path.stem[:-6] if audit_path.stem.endswith("_Audit") else audit_path.stem
        host_name = stem.replace(f"-{ip}", "") if ip else stem

    mrec = manifest_hosts.get(ip) or {}
    os_fam = (mrec.get("os_family") or "").strip()
    if not os_fam:
        os_fam = ck_mod.detect_family(os_txt, host_name, audit_path.stem)
    return host_name, ip, os_fam


def _host_info(audit_path: Path, manifest_hosts: dict[str, dict]) -> tuple[str, str, str]:
    wb = load_workbook(str(audit_path), data_only=True, read_only=True)
    try:
        return _host_info_from_wb(wb, audit_path, manifest_hosts)
    finally:
        wb.close()


def _manifest_hosts(sys_dir: Path) -> dict[str, dict]:
    p = sys_dir / "manifest.json"
    if not p.is_file():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8-sig"))
        return {str(h.get("ip") or "").strip(): h for h in (data.get("hosts") or []) if h.get("ip")}
    except Exception:
        return {}


def _project_name(sdir: Path, project_name: str | None = None) -> str:
    if project_name:
        return project_name
    man_p = sdir / "manifest.json"
    if man_p.is_file():
        try:
            data = json.loads(man_p.read_text(encoding="utf-8-sig"))
            proj = str(data.get("project") or "").strip() if isinstance(data, dict) else ""
            if proj:
                return proj
        except Exception:
            pass
    if sdir.name == "work" and sdir.parent.name:
        return sdir.parent.name
    return sdir.name


def _summary_hosts_from_wb(wb) -> list[tuple[str, str, str]]:
    """Đọc danh sách `(hostname, ip, os_txt)` từ sheet Summary."""
    out: list[tuple[str, str, str]] = []
    if "Summary" not in wb.sheetnames:
        return out
    ws = wb["Summary"]
    for row in ws.iter_rows(min_row=8, max_col=6, values_only=True):
        hostname = str(row[1] or "").strip() if len(row) > 1 and row[1] is not None else ""
        ip = str(row[2] or "").strip() if len(row) > 2 and row[2] is not None else ""
        os_txt = str(row[4] or "").strip() if len(row) > 4 and row[4] is not None else ""
        if hostname == "Tổng cộng":
            break
        if not hostname and not ip:
            break
        out.append((hostname, ip, os_txt))
    return out


def _detect_os_fam(ip: str, hostname: str, os_txt: str, code: str,
                   manifest_hosts: dict[str, dict], fallback_stem: str = "") -> str:
    mrec = manifest_hosts.get(ip) or {}
    os_fam = (mrec.get("os_family") or "").strip()
    if os_fam:
        return os_fam
    fam = ck_mod.detect_family(os_txt, hostname, fallback_stem)
    if fam:
        return fam
    cup = (code or "").strip().upper()
    for pfx in ("WIN", "LNX", "NET", "ESXI", "UNIX"):
        if cup.startswith(f"{pfx}-"):
            return pfx
    return ""


def _read_audit_file(task: tuple[str, dict[str, dict], bool]) -> dict:
    """Worker top-level: mở mỗi `*_Audit.xlsx` (file gộp hoặc lẻ) đúng 1 lần."""
    af_str, mhosts, include_failed = task
    af = Path(af_str)
    allowed = set(_TARGET_STATES_DEFAULT)
    if include_failed:
        allowed.add("FAILED")

    detail_rows: list[dict] = []
    hosts_meta: list[tuple[str, str, str]] = []
    wb = load_workbook(str(af), data_only=True, read_only=True)
    try:
        sum_rows = _summary_hosts_from_wb(wb)
        sum_by_ip = {sip: (shost, sos) for shost, sip, sos in sum_rows if sip}
        for shost, sip, sos in sum_rows:
            fam = _detect_os_fam(sip, shost, sos, "", mhosts, af.stem)
            hosts_meta.append((shost, sip, fam))

        file_host, file_ip, file_fam = _host_info_from_wb(wb, af, mhosts)
        if not hosts_meta and (file_host or file_ip):
            hosts_meta.append((file_host, file_ip, file_fam))

        seen_hosts = {(hn, hip) for hn, hip, _ in hosts_meta}
        if "Checklist" in wb.sheetnames:
            ws = wb["Checklist"]
            hdr_row = next(ws.iter_rows(min_row=6, max_row=6, values_only=True), ())
            hdr = {str(v).strip(): idx for idx, v in enumerate(hdr_row) if v and str(v).strip()}
            i_host = hdr.get("Hostname")
            i_ip = hdr.get("IP")
            is_unified = (i_ip is not None) or (i_host is not None)
            i_code = hdr.get("Mã kiểm tra")
            i_res = hdr.get("Kết quả")
            if i_code is not None and i_res is not None:
                i_grp = hdr.get("Nhóm")
                i_title = hdr.get("Hạng mục kiểm tra")
                i_risk = hdr.get("Mức độ rủi ro")
                i_ev = hdr.get("Bằng chứng")
                i_cri = hdr.get("Tiêu chí đạt (khuyến nghị)")
                i_met = hdr.get("Cách thức đánh giá")

                def _col(row_vals, idx: int | None) -> str:
                    if idx is not None and idx < len(row_vals) and row_vals[idx] is not None:
                        return str(row_vals[idx]).strip()
                    return ""

                for row in ws.iter_rows(min_row=7, values_only=True):
                    code = str(row[i_code] or "").strip() if i_code < len(row) else ""
                    if not code:
                        continue
                    if is_unified:
                        r_ip = _col(row, i_ip)
                        r_host = _col(row, i_host) or (sum_by_ip.get(r_ip, ("", ""))[0])
                        r_os_txt = sum_by_ip.get(r_ip, ("", ""))[1]
                        r_fam = _detect_os_fam(r_ip, r_host, r_os_txt, code, mhosts)
                        if (r_host or r_ip) and (r_host, r_ip) not in seen_hosts:
                            hosts_meta.append((r_host, r_ip, r_fam))
                            seen_hosts.add((r_host, r_ip))
                    else:
                        r_host, r_ip, r_fam = file_host, file_ip, file_fam

                    raw_res = str(row[i_res] or "").strip() if i_res < len(row) else ""
                    key = _status_key(raw_res)
                    if key not in allowed:
                        continue
                    detail_rows.append({
                        "hostname": r_host,
                        "ip": r_ip,
                        "os_family": r_fam or "OTHER",
                        "code": code,
                        "group": _col(row, i_grp),
                        "title": _col(row, i_title),
                        "risk": _col(row, i_risk),
                        "status_key": key or "UNASSESSED",
                        "status": _status_display(key),
                        "evidence": _col(row, i_ev),
                        "criteria": _col(row, i_cri),
                        "method": _col(row, i_met),
                    })
    finally:
        wb.close()
    return {"hosts_meta": hosts_meta, "rows": detail_rows}


def export_review(sys_dir: str | Path, out_path: str | Path | None = None,
                  include_failed: bool = False, project_name: str | None = None,
                  workers: int | None = None) -> dict:
    """Trích các tiêu chí cần review thủ công từ `*_Audit.xlsx` → 1 file Review."""
    sdir = Path(sys_dir)
    if not sdir.is_dir():
        raise FileNotFoundError(f"Không thấy thư mục dự án: {sdir}")
    audit_files = sorted(f for f in sdir.rglob("*_Audit.xlsx") if _is_audit_file(f))
    if not audit_files:
        raise FileNotFoundError(f"Không có file *_Audit.xlsx nào trong {sdir}")

    mhosts = _manifest_hosts(sdir)
    w = sanitizer.resolve_workers(workers)
    total = len(audit_files)
    if total >= 2 and w > 1:
        pool_n = min(w, total)
        with ProcessPoolExecutor(max_workers=pool_n) as ex:
            futs = [ex.submit(_read_audit_file, (str(af), mhosts, include_failed)) for af in audit_files]
            parsed_files = []
            for idx, fut in enumerate(futs, 1):
                parsed_files.append(fut.result())
                sanitizer._progress_step(idx, total, "review")
    else:
        parsed_files = []
        for idx, af in enumerate(audit_files, 1):
            parsed_files.append(_read_audit_file((str(af), mhosts, include_failed)))
            sanitizer._progress_step(idx, total, "review")

    hosts_meta: list[tuple[str, str, str]] = []
    seen_meta: set[tuple[str, str]] = set()
    detail_rows: list[dict] = []
    grouped_order: list[tuple[str, str]] = []
    grouped_map: dict[tuple[str, str], dict] = {}

    for item in parsed_files:
        item_hosts = item.get("hosts_meta") or ([item["host_meta"]] if "host_meta" in item else [])
        for hostname, ip, os_fam in item_hosts:
            if (hostname, ip) not in seen_meta:
                hosts_meta.append((hostname, ip, os_fam))
                seen_meta.add((hostname, ip))
        for rec in item["rows"]:
            r_host = rec["hostname"]
            r_ip = rec["ip"]
            detail_rows.append(rec)
            gk = (rec["os_family"], rec["code"])
            g = grouped_map.get(gk)
            if g is None:
                g = {
                    "os_family": rec["os_family"],
                    "code": rec["code"],
                    "group": rec["group"],
                    "title": rec["title"],
                    "risk": rec["risk"],
                    "criteria": rec["criteria"],
                    "method": rec["method"],
                    "status_keys": [rec["status_key"]],
                    "hosts": [(r_host, r_ip)],
                }
                grouped_map[gk] = g
                grouped_order.append(gk)
            else:
                g["status_keys"].append(rec["status_key"])
                if (r_host, r_ip) not in g["hosts"]:
                    g["hosts"].append((r_host, r_ip))

    project = _project_name(sdir, project_name)
    dst = Path(out_path) if out_path else (sdir / f"{project}_Audit_Review.xlsx")

    wb_out = Workbook()
    ws_sum = wb_out.active
    ws_sum.title = "Tổng hợp"
    ws_grp = wb_out.create_sheet("Gộp theo tiêu chí")
    ws_det = wb_out.create_sheet("Chi tiết từng máy")

    det_last = _write_detail_sheet(ws_det, project, detail_rows)
    _write_grouped_sheet(ws_grp, project, [grouped_map[k] for k in grouped_order])
    _write_summary_sheet(ws_sum, project, hosts_meta, det_last)

    dst.parent.mkdir(parents=True, exist_ok=True)
    wb_out.calculation.fullCalcOnLoad = True
    wb_out.save(dst)
    return {
        "path": str(dst),
        "system": project,
        "hosts": len(hosts_meta),
        "grouped_rows": len(grouped_order),
        "detail_rows": len(detail_rows),
        "counts": dict(Counter(r["status_key"] for r in detail_rows)),
    }


def _write_summary_sheet(ws, project: str, hosts_meta: list[tuple[str, str, str]], det_last: int) -> None:
    set_widths(ws, SUM_W)
    title_block(ws, "J", "TỔNG HỢP TIÊU CHÍ AUDIT CẦN REVIEW THỦ CÔNG", project, "",
                "Số liệu tự động đếm bằng COUNTIFS từ sheet 'Chi tiết từng máy'. "
                "Điền cột 'Đánh giá sau review' ở sheet Gộp hoặc Chi tiết → chạy export_audit_review.py --apply.")
    header_row(ws, 6, SUM_HDR, height=40, widths={i: SUM_W[k] for i, k in enumerate(SUM_W, 1)})

    det_span = max(det_last + 100, 300)
    first = 8
    last = first + max(len(hosts_meta), 1) - 1

    # Dòng 7: Tổng cộng (SUM thuần — không dùng hàm Excel 365)
    ws.cell(7, 2, "Tổng cộng").font = F(10, True)
    ws.row_dimensions[7].height = 24
    for c in range(1, 11):
        cell = ws.cell(7, c)
        cell.border = BORDER
        cell.fill = P("FFDEEAF6")
        if c >= 5:
            col_l = chr(ord("A") + c - 1)
            cell.value = f"=SUM({col_l}{first}:{col_l}{last})" if hosts_meta else 0
            cell.font = F(10, True)
            cell.alignment = AL("center", "center")

    for idx, (hostname, ip, os_fam) in enumerate(hosts_meta):
        r = first + idx
        c_ip = f"$C{r}"
        s_ip = f"'Chi tiết từng máy'!$C$7:$C${det_span}"
        s_st = f"'Chi tiết từng máy'!$I$7:$I${det_span}"
        s_cd = f"'Chi tiết từng máy'!$E$7:$E${det_span}"
        s_rv = f"'Chi tiết từng máy'!$M$7:$M${det_span}"
        vals = [
            idx + 1, hostname, ip, os_fam or "—",
            f'=COUNTIFS({s_ip},{c_ip},{s_st},"{RESULT_VI["WARNING"]}")',
            f'=COUNTIFS({s_ip},{c_ip},{s_st},"{RESULT_VI["ERROR"]}")',
            f'=COUNTIFS({s_ip},{c_ip},{s_st},"{RESULT_VI["UNASSESSED"]}")'
            f'+COUNTIFS({s_ip},{c_ip},{s_st},"{RESULT_VI["CAUTION"]}")'
            f'+COUNTIFS({s_ip},{c_ip},{s_st},"")',
            f'=COUNTIFS({s_ip},{c_ip},{s_cd},"<>")',
            f'=COUNTIFS({s_ip},{c_ip},{s_rv},"<>")',
            f"=MAX(0,H{r}-I{r})",
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(10, c == 8)
            cell.border = BORDER
            cell.alignment = AL("left" if c == 2 else "center", "center")
        zebra(ws, r, len(SUM_HDR))
        fit_height(ws, r, SUM_W, size=10, min_h=22.0, cap=ROW_CAP)

    page(ws, "J", max(last, 7), 6, "A8")


def _write_grouped_sheet(ws, project: str, groups: list[dict]) -> int:
    set_widths(ws, GRP_W)
    widths = {i: GRP_W[k] for i, k in enumerate(GRP_W, 1)}
    title_block(ws, "O", "REVIEW NHANH THEO TIÊU CHÍ (GỘP CÁC MÁY CÙNG HỌ HĐH)", project, "",
                "Điền cột L ('Đánh giá sau review') hoặc M..O (Bằng chứng, Ghi chú, Khuyến nghị). "
                "Muốn sửa riêng 1 máy, điền ở sheet 'Chi tiết từng máy' (ưu tiên ghi đè).")
    header_row(ws, 6, GRP_HDR, height=44, widths=widths)

    rank = {"ERROR": 5, "FAILED": 4, "CAUTION": 3, "WARNING": 2, "UNASSESSED": 1}
    r = 7
    for idx, g in enumerate(groups, 1):
        worst_key = max(g["status_keys"], key=lambda k: rank.get(k, 0))
        host_txt = "\n".join(f"{hn} / {hip}" for hn, hip in g["hosts"])
        vals = [
            idx, g["os_family"], g["code"], g["group"] or "—", g["title"],
            g["risk"] or "—", _status_display(worst_key), len(g["hosts"]),
            host_txt, g["criteria"] or "—", g["method"] or "—", "", "", "", "",
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = AL("left", "top") if c in GRP_TEXT_COLS else AL("center", "center")
        zebra(ws, r, len(GRP_HDR))
        for col in (12, 13, 14, 15):
            ws.cell(r, col).fill = P(YELLOW)
        autoheight_all(ws, r, widths, len(GRP_HDR), cap=ROW_CAP, size=9)
        r += 1

    last = max(r - 1, 6)
    span = max(last + 100, 300)
    add_dropdown(ws, f"L7:L{span}", REVIEW_STATUSES, title="Đánh giá sau review")
    cf_level(ws, f"F7:F{span}", size=9)
    _add_result_cf(ws, f"G7:G{span}", size=9)
    _add_result_cf(ws, f"L7:L{span}", size=9)
    ws.conditional_formatting.add(f"L7:L{span}", FormulaRule(
        formula=['AND($C7<>"",L7="")'], stopIfTrue=True, fill=P_CF("FFFFEB9C")))
    page(ws, "O", last, 6, "A7")
    return last


def _write_detail_sheet(ws, project: str, rows: list[dict]) -> int:
    set_widths(ws, DET_W)
    widths = {i: DET_W[k] for i, k in enumerate(DET_W, 1)}
    title_block(ws, "P", "CHI TIẾT TIÊU CHÍ AUDIT CẦN REVIEW THEO TỪNG MÁY", project, "",
                "Điền cột M ('Đánh giá sau review'), N ('Bằng chứng bổ sung'), O ('Ghi chú'), P ('Khuyến nghị khắc phục'). "
                "Kết quả ở đây được ưu tiên ghi đè kết quả từ sheet 'Gộp theo tiêu chí' khi --apply.")
    header_row(ws, 6, DET_HDR, height=44, widths=widths)

    r = 7
    for idx, rec in enumerate(rows, 1):
        vals = [
            idx, rec["hostname"], rec["ip"], rec["os_family"], rec["code"],
            rec["group"] or "—", rec["title"], rec["risk"] or "—",
            rec["status"], clip(rec["evidence"]) if rec["evidence"] else "",
            rec["criteria"] or "—", rec["method"] or "—", "", "", "", "",
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = AL("left", "top") if c in DET_TEXT_COLS else AL("center", "center")
        zebra(ws, r, len(DET_HDR))
        for col in (13, 14, 15, 16):
            ws.cell(r, col).fill = P(YELLOW)
        autoheight_all(ws, r, widths, len(DET_HDR), cap=ROW_CAP, size=9)
        r += 1

    last = max(r - 1, 6)
    span = max(last + 100, 300)
    add_dropdown(ws, f"M7:M{span}", REVIEW_STATUSES, title="Đánh giá sau review")
    cf_level(ws, f"H7:H{span}", size=9)
    _add_result_cf(ws, f"I7:I{span}", size=9)
    _add_result_cf(ws, f"M7:M{span}", size=9)
    ws.conditional_formatting.add(f"M7:M{span}", FormulaRule(
        formula=['AND($E7<>"",M7="")'], stopIfTrue=True, fill=P_CF("FFFFEB9C")))
    page(ws, "P", last, 6, "A7")
    return last


def _apply_audit_file(task: tuple[str, dict[str, dict], dict[str, dict[str, dict]]]) -> dict:
    """Worker top-level: áp ngược kết quả review vào 1 file `*_Audit.xlsx` (ghi nguyên tử)."""
    af_str, mhosts, updates_by_ip = task
    af = Path(af_str)
    m_ip = _IPV4_RE.search(af.stem)
    stem_ip = m_ip.group(1) if m_ip else ""
    if stem_ip and stem_ip not in updates_by_ip:
        return {"file": af.name, "touched": 0, "locked": False}

    wb = load_workbook(str(af), data_only=False)
    touched = 0
    locked = False
    try:
        if "Checklist" not in wb.sheetnames:
            return {"file": af.name, "touched": 0, "locked": False}
        ws = wb["Checklist"]
        hdr = _header_map(ws)
        c_ip = hdr.get("IP")
        c_host = hdr.get("Hostname")
        c_code = hdr.get("Mã kiểm tra")
        c_res = hdr.get("Kết quả") or (build_audit.U_RESULT_COL if c_ip is not None else build_audit.RESULT_COL)
        c_ev = hdr.get("Bằng chứng")
        c_note = hdr.get("Ghi chú")
        c_rec = hdr.get("Khuyến nghị khắc phục")
        if not c_code:
            return {"file": af.name, "touched": 0, "locked": False}

        is_unified = c_ip is not None
        host_to_ip: dict[str, str] = {}
        file_updates: dict[str, dict] = {}
        if is_unified:
            for shost, sip, _ in _summary_hosts_from_wb(wb):
                if shost and sip:
                    host_to_ip[shost.casefold()] = sip
            for mip, mrec in mhosts.items():
                lbl = str(mrec.get("label") or "").strip()
                if lbl and mip:
                    host_to_ip.setdefault(lbl.casefold(), mip)
        else:
            ip = stem_ip
            if not ip:
                _, ip, _ = _host_info_from_wb(wb, af, mhosts)
            file_updates = updates_by_ip.get(ip) or {}
            if not file_updates:
                return {"file": af.name, "touched": 0, "locked": False}

        res_fills = {k: P(v[0]) for k, v in RESULT_FILL.items()}
        res_fonts = {k: F(9, True, v[1]) for k, v in RESULT_FILL.items()}
        fill_def = P("FFFFFFFF")
        font_def = F(9, True, "FF000000")

        for r in range(7, ws.max_row + 1):
            code = str(ws.cell(r, c_code).value or "").strip()
            if not code:
                continue
            if is_unified:
                row_ip = str(ws.cell(r, c_ip).value or "").strip()
                if not row_ip and c_host:
                    rhn = str(ws.cell(r, c_host).value or "").strip().casefold()
                    row_ip = host_to_ip.get(rhn, "")
                upd = (updates_by_ip.get(row_ip) or {}).get(code) if row_ip else None
            else:
                upd = file_updates.get(code)
            if not upd:
                continue
            if upd.get("result"):
                skey = _status_key(upd["result"])
                label = RESULT_VI.get(skey, upd["result"])
                rc = ws.cell(r, c_res, label)
                rc.fill = res_fills.get(skey, fill_def)
                rc.font = res_fonts.get(skey, font_def)
            if c_ev and upd.get("evidence"):
                old_ev = str(ws.cell(r, c_ev).value or "").strip()
                if not old_ev:
                    ws.cell(r, c_ev, upd["evidence"])
                elif upd["evidence"] not in old_ev:
                    ws.cell(r, c_ev, f"{old_ev}\n\n[Review bổ sung]\n{upd['evidence']}")
            if c_note and upd.get("note"):
                ws.cell(r, c_note, upd["note"])
            if c_rec and upd.get("recommend"):
                ws.cell(r, c_rec, upd["recommend"])
            touched += 1
        if touched:
            wb.calculation.fullCalcOnLoad = True
            tmp_f = af.with_name(f".~apply_{af.stem}_{os.getpid()}{af.suffix}")
            try:
                wb.save(tmp_f)
                os.replace(tmp_f, af)
            except PermissionError:
                locked = True
                touched = 0
            finally:
                if tmp_f.exists():
                    try:
                        tmp_f.unlink()
                    except OSError:
                        pass
    finally:
        wb.close()
    return {"file": af.name, "touched": touched, "locked": locked}


def apply_review(review_path: str | Path, sys_dir: str | Path | None = None,
                 project_name: str | None = None,
                 workers: int | None = None) -> dict:
    """Nhập ngược kết quả từ `*_Audit_Review.xlsx` về từng `*_Audit.xlsx`."""
    rpath = Path(review_path)
    if not rpath.is_file():
        raise FileNotFoundError(f"Không thấy file review: {rpath}")

    sdir = Path(sys_dir) if sys_dir else rpath.parent
    audit_files = sorted(f for f in sdir.rglob("*_Audit.xlsx") if _is_audit_file(f))
    if not audit_files:
        raise FileNotFoundError(f"Không thấy file *_Audit.xlsx trong {sdir}")

    wb_rev = load_workbook(str(rpath), data_only=True, read_only=True)
    updates: dict[tuple[str, str], dict[str, str]] = {}
    grouped_hits = 0
    detail_hits = 0
    try:
        if "Gộp theo tiêu chí" in wb_rev.sheetnames:
            ws = wb_rev["Gộp theo tiêu chí"]
            hdr_row = next(ws.iter_rows(min_row=6, max_row=6, values_only=True), ())
            hdr = {str(v).strip(): i for i, v in enumerate(hdr_row) if v and str(v).strip()}
            ic, ih, ir = hdr.get("Mã kiểm tra"), hdr.get("Danh sách máy (Hostname / IP)"), hdr.get("Đánh giá sau review")
            ie, inote, irec = hdr.get("Bằng chứng"), hdr.get("Ghi chú"), hdr.get("Khuyến nghị khắc phục")
            if ic is not None and ih is not None and ir is not None:
                for row in ws.iter_rows(min_row=7, values_only=True):
                    code = str(row[ic] or "").strip() if ic < len(row) else ""
                    verdict = str(row[ir] or "").strip() if ir < len(row) else ""
                    rec_txt = str(row[irec] or "").strip() if (irec is not None and irec < len(row) and row[irec]) else ""
                    skey = _status_key(verdict)
                    if not code or (not skey and not rec_txt):
                        continue
                    ips = _IPV4_RE.findall(str(row[ih] or "") if ih < len(row) else "")
                    ev = str(row[ie] or "").strip() if (ie is not None and ie < len(row) and row[ie]) else ""
                    nt = str(row[inote] or "").strip() if (inote is not None and inote < len(row) and row[inote]) else ""
                    for ip in ips:
                        prev = updates.get((ip, code)) or {}
                        if skey:
                            prev["result"] = verdict
                        if ev:
                            prev["evidence"] = ev
                        if nt:
                            prev["note"] = nt
                        if rec_txt:
                            prev["recommend"] = rec_txt
                        updates[(ip, code)] = prev
                        grouped_hits += 1

        if "Chi tiết từng máy" in wb_rev.sheetnames:
            ws = wb_rev["Chi tiết từng máy"]
            hdr_row = next(ws.iter_rows(min_row=6, max_row=6, values_only=True), ())
            hdr = {str(v).strip(): i for i, v in enumerate(hdr_row) if v and str(v).strip()}
            iip, ic, ir = hdr.get("IP"), hdr.get("Mã kiểm tra"), hdr.get("Đánh giá sau review")
            ie = hdr.get("Bằng chứng bổ sung") or hdr.get("Bằng chứng")
            inote, irec = hdr.get("Ghi chú"), hdr.get("Khuyến nghị khắc phục")
            if iip is not None and ic is not None and ir is not None:
                for row in ws.iter_rows(min_row=7, values_only=True):
                    ip = str(row[iip] or "").strip() if iip < len(row) else ""
                    code = str(row[ic] or "").strip() if ic < len(row) else ""
                    verdict = str(row[ir] or "").strip() if ir < len(row) else ""
                    rec_txt = str(row[irec] or "").strip() if (irec is not None and irec < len(row) and row[irec]) else ""
                    skey = _status_key(verdict)
                    if not ip or not code or (not skey and not rec_txt):
                        continue
                    ev = str(row[ie] or "").strip() if (ie is not None and ie < len(row) and row[ie]) else ""
                    nt = str(row[inote] or "").strip() if (inote is not None and inote < len(row) and row[inote]) else ""
                    prev = updates.get((ip, code)) or {}
                    if skey:
                        prev["result"] = verdict
                    if ev:
                        prev["evidence"] = ev
                    if nt:
                        prev["note"] = nt
                    if rec_txt:
                        prev["recommend"] = rec_txt
                    updates[(ip, code)] = prev
                    detail_hits += 1
    finally:
        wb_rev.close()

    updates_by_ip: dict[str, dict[str, dict]] = {}
    for (uip, code), rec in updates.items():
        updates_by_ip.setdefault(uip, {})[code] = rec

    mhosts = _manifest_hosts(sdir)
    tasks = []
    for af in audit_files:
        m_ip = _IPV4_RE.search(af.stem)
        stem_ip = m_ip.group(1) if m_ip else ""
        if stem_ip and stem_ip not in updates_by_ip:
            continue
        tasks.append((str(af), mhosts, updates_by_ip))

    w = sanitizer.resolve_workers(workers)
    total = len(tasks)
    if total >= 2 and w > 1:
        pool_n = min(w, total)
        with ProcessPoolExecutor(max_workers=pool_n) as ex:
            futs = [ex.submit(_apply_audit_file, t) for t in tasks]
            results = []
            for idx, fut in enumerate(futs, 1):
                results.append(fut.result())
                sanitizer._progress_step(idx, total, "apply")
    else:
        results = []
        for idx, t in enumerate(tasks, 1):
            results.append(_apply_audit_file(t))
            sanitizer._progress_step(idx, total, "apply")

    updated_files = sum(1 for item in results if item["touched"] > 0)
    updated_rows = sum(item["touched"] for item in results)
    locked = [item["file"] for item in results if item["locked"]]
    if locked:
        print(f"  [WARN] File đang mở Excel (không cập nhật được): {', '.join(locked)}")

    return {
        "system": _project_name(sdir, project_name),
        "files": updated_files,
        "rows": updated_rows,
        "grouped_applied": grouped_hits,
        "detail_overrides": detail_hits,
        "locked": locked,
    }
