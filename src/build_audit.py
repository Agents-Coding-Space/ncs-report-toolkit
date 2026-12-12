"""Xuất Audit Excel (file gộp `<DuAn>_Audit.xlsx` cho toàn bộ máy, hoặc từng máy `<Host>-<IP>_Audit.xlsx`).

Sheet 1  Summary        — bảng ngang 1 dòng / máy: STT | Hostname | IP | MAC | HĐH & phiên bản |
                          Tiêu chuẩn | Pass | Failed | N/A | Chưa đánh giá
Sheet 2  Checklist      — 1 dòng / (máy, mã kiểm tra); dropdown cột Kết quả,
                          cột ẩn GroupIdx đánh số nhóm động
Sheet 3  Tổng hợp nhóm  — INDEX/MATCH + COUNTIFS trên Checklist → tự nhận nhóm mới
Sheet 4  Đối soát mã    — mã checklist ↔ mã trong .nessus (coverage theo Họ HĐH)

Nguyên tắc: Summary và Tổng hợp nhóm dùng CÙNG một nguồn đếm là sheet Checklist
(công thức Excel, không phải số tĩnh của Python) → người dùng thêm/sửa dòng trong
Checklist thì cả 2 sheet tự cập nhật ngay.
"""
from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Protection
from openpyxl.utils import get_column_letter

from . import audit_metrics
from .theme import (AUTOFILL, BORDER, F, NAVY, P, P_CF, RESULT_FILL, RESULT_RANK,
                    RESULT_VI, ROW_CAP, WHITE, YELLOW, AL, clip, is_missing, need,
                    sev_levels)
from .xlsx_util import (add_dropdown, autoheight_all, cf_level, header_row, page,
                        set_widths, title_block, zebra)

CHECK_HDR = ["STT", "Mã kiểm tra", "Nhóm", "Hạng mục kiểm tra", "Mức độ rủi ro",
             "Tiêu chí đạt (khuyến nghị)", "Cách thức đánh giá", "Kết quả",
             "Bằng chứng", "Ghi chú", "Khuyến nghị khắc phục", "Tham chiếu",
             "Số sub-control", "CIS ID", "Hình thức"]
CHECK_W = {"A": 5, "B": 13, "C": 26, "D": 44, "E": 11, "F": 40, "G": 40,
           "H": 15, "I": 60, "J": 34, "K": 46, "L": 22, "M": 9, "N": 18, "O": 11}
# cột text dài → căn trên để 3 dòng đầu đọc được khi dòng bị giới hạn chiều cao
CHECK_TEXT_COLS = {2, 3, 4, 6, 7, 9, 10, 11, 12}

U_CHECK_HDR = ["STT", "Hostname", "IP", "Mã kiểm tra", "Nhóm", "Hạng mục kiểm tra",
               "Mức độ rủi ro", "Tiêu chí đạt (khuyến nghị)", "Cách thức đánh giá",
               "Kết quả", "Bằng chứng", "Ghi chú", "Khuyến nghị khắc phục",
               "Tham chiếu", "Số sub-control", "CIS ID", "Hình thức"]
U_CHECK_W = {"A": 5, "B": 22, "C": 15, "D": 13, "E": 26, "F": 44, "G": 11,
             "H": 40, "I": 40, "J": 15, "K": 60, "L": 34, "M": 46, "N": 22,
             "O": 9, "P": 18, "Q": 11}
U_CHECK_TEXT_COLS = {2, 4, 5, 6, 8, 9, 11, 12, 13, 14}
U_GROUPIDX_COL = 18        # cột R (ẩn, sau Hình thức)
U_RESULT_COL = 10          # cột J
U_RISK_COL = 7             # cột G
U_FORM_COL = 17            # cột Q

GROUP_HDR = ["STT", "Nhóm nội dung", "Số tiêu chí", "Pass", "Failed", "N/A",
             "Chưa đánh giá", "Tỉ lệ Pass"]
GROUP_W = {"A": 5, "B": 56, "C": 12, "D": 10, "E": 10, "F": 10, "G": 14, "H": 12}

COVER_HDR = ["STT", "Mã kiểm tra", "Hạng mục", "Có trong .nessus", "Số sub-control",
             "Kết quả gộp", "Ghi chú"]
U_COVER_HDR = ["STT", "Họ HĐH", "Mã kiểm tra", "Hạng mục", "Có trong .nessus",
               "Số máy khớp", "Số sub-control", "Kết quả gộp", "Ghi chú"]

# Bảng ngang của sheet Summary (giống sheet Audit trong Master)
SUM_HDR = ["STT", "Hostname", "IP", "MAC", "Hệ điều hành & phiên bản",
           "Tiêu chuẩn đánh giá"]
SUM_SUB = ["Pass", "Failed", "N/A", "Chưa đánh giá"]
SUM_W = {"A": 6, "B": 26, "C": 16, "D": 20, "E": 46, "F": 24,
         "G": 10, "H": 10, "I": 10, "J": 16}

CHECK_FIRST = 7
GROUPIDX_COL = 16          # cột P (ẩn, sau Hình thức)
RESULT_COL = 8             # cột H
RISK_COL = 5               # cột E
FORM_COL = 15              # cột O
MANUAL_RESULT = "Cần kiểm tra thủ công"
RESULTS = [RESULT_VI[k] for k in ("PASSED", "FAILED", "CAUTION", "N/A", "WARNING", "ERROR", "UNASSESSED")]
RESULT_REV = {v: k for k, v in RESULT_VI.items()}
SUM_W_IDX = {i: w for i, w in enumerate(SUM_W.values(), 1)}


def _excel_status_columns() -> list[str]:
    """Cột trạng thái hiển thị trong Excel: summary_columns + N/A + UNASSESSED ở cuối."""
    return audit_metrics.excel_columns_for_summary(audit_metrics.resolve_summary_columns())


def _group_header() -> list[str]:
    cols = _excel_status_columns()
    return (["STT", "Nhóm nội dung", "Số tiêu chí"]
            + [audit_metrics.excel_header(k) for k in cols] + ["Tỉ lệ Đạt"])


def _group_widths(cols: list[str]) -> dict:
    widths = {"A": 5, "B": 56, "C": 12}
    for j, k in enumerate(cols):
        widths[get_column_letter(4 + j)] = 16 if k == "UNASSESSED" else 11
    widths[get_column_letter(4 + len(cols))] = 12
    return widths


def _sum_widths(cols: list[str]) -> dict:
    widths = {"A": 6, "B": 26, "C": 16, "D": 20, "E": 46, "F": 24}
    for j, k in enumerate(cols):
        widths[get_column_letter(7 + j)] = 16 if k == "UNASSESSED" else 11
    return widths


def build_merged(project: str, date: str, hosts_meta: list[dict], rows: list[dict],
                 out_path: Path) -> dict:
    """Dựng file Audit gộp từ các file lẻ đã chỉnh tay — giữ nguyên 100% nội dung cột.

    `hosts_meta`: [{hostname, ip, mac, os, benchmark, os_family}] từ Summary từng file lẻ
    (thiếu một số trường được bổ sung từ manifest ở tầng CLI).
    `rows`: [{hostname, ip, code, group, title, risk, criteria, method, recommend,
    reference, result, evidence, note, n, cis_id, form}] đọc nguyên vẹn từ sheet Checklist.
    """
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_ck = wb.create_sheet("Checklist")
    ws_grp = wb.create_sheet("Tổng hợp nhóm")
    ws_cov = wb.create_sheet("Đối soát mã")

    last_row = _sheet_checklist_merged(ws_ck, project, date, hosts_meta, rows)
    meta_hosts = [
        _MergedHost(
            hostname=h.get("hostname") or "",
            ip=h.get("ip") or "",
            mac=h.get("mac") or "",
            os=h.get("os") or "",
            benchmark_name=h.get("benchmark") or "",
        )
        for h in hosts_meta
    ]
    _sheet_summary(ws_sum, project, date, meta_hosts, {}, "", last_row, unified=True)
    ngroups = len({(r.get("group") or "").strip() for r in rows if (r.get("group") or "").strip()})
    _sheet_groups(ws_grp, project, date, last_row, {"cats": {i: 0 for i in range(ngroups)}},
                  unified=True)
    _sheet_coverage_merged(ws_cov, project, date, hosts_meta, rows)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.fullCalcOnLoad = True
    wb.save(out_path)
    return {"path": str(out_path), "hosts": len(hosts_meta),
            "rows": max(0, last_row - CHECK_FIRST + 1), "unified": True}


class _MergedHost:
    __slots__ = ("hostname", "ip", "mac", "os", "benchmark_name")

    def __init__(self, hostname="", ip="", mac="", os="", benchmark_name=""):
        self.hostname = hostname
        self.ip = ip
        self.mac = mac
        self.os = os
        self.benchmark_name = benchmark_name

    @property
    def label(self) -> str:
        return self.hostname or self.ip


def _result_fill_font(result: str):
    key = RESULT_REV.get((result or "").strip())
    if key in RESULT_FILL:
        fill_c, font_c = RESULT_FILL[key]
        return P(fill_c), F(9, True, font_c)
    return P("FFFFFFFF"), F(9, True, "FF000000")


def _merged_cell_value(v):
    if v is None or v == "":
        return ""
    return v


def _sheet_checklist_merged(ws, project, date, hosts_meta, rows) -> int:
    set_widths(ws, U_CHECK_W)
    title_block(ws, "R", "CHI TIẾT KIỂM TRA CẤU HÌNH AN TOÀN (TỔNG HỢP)", project, date,
                "Mỗi dòng = 1 mã kiểm tra của 1 máy chủ. Dùng AutoFilter trên dòng tiêu đề "
                "để lọc theo Hostname/IP, Mã kiểm tra hoặc Kết quả. Dropdown ở cột G (mức độ), J (kết quả), Q (hình thức).")
    header_row(ws, 6, U_CHECK_HDR, height=46)

    widths = {i: U_CHECK_W[k] for i, k in enumerate(U_CHECK_W, 1)}
    f9 = F(9)
    al_left_top = AL("left", "top")
    al_center = AL("center", "center")
    fill_band = P("FFF7F9FC")

    r = CHECK_FIRST
    for stt, row in enumerate(rows, 1):
        vals = [stt,
                row.get("hostname") or "",
                row.get("ip") or "",
                row.get("code") or "",
                row.get("group") or "—",
                row.get("title") or "",
                row.get("risk") or "—",
                row.get("criteria") or "—",
                row.get("method") or "—",
                row.get("result") or "",
                row.get("evidence") or "",
                row.get("note") or "",
                row.get("recommend") or "—",
                row.get("reference") or "—",
                row.get("n") if isinstance(row.get("n"), int) else 0,
                row.get("cis_id") or "—",
                row.get("form") or "Automated"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(_merged_cell_value(v)))
            cell.font = f9
            cell.border = BORDER
            cell.alignment = al_left_top if c in U_CHECK_TEXT_COLS else al_center
            if r % 2 == 0:
                cell.fill = fill_band
        rc = ws.cell(r, U_RESULT_COL)
        fill_c, font_c = _result_fill_font(str(row.get("result") or ""))
        rc.fill = fill_c
        rc.font = font_c
        autoheight_all(ws, r, widths, len(U_CHECK_HDR), cap=ROW_CAP)
        r += 1

    last_row = max(r - 1, 6)
    span = max(last_row + 100, 300)

    hdr = ws.cell(6, U_GROUPIDX_COL, "GroupIdx")
    hdr.font = F(9, True, WHITE)
    hdr.fill = P("FF7F7F7F")
    hdr.alignment = al_center
    for row_no in range(CHECK_FIRST, span + 1):
        grp = f"$E{row_no}"
        f = (f'=IF(OR({grp}="",{grp}="—"),"",'
             f'IF(COUNTIF($E${CHECK_FIRST}:{grp},{grp})=1,'
             f'MAX($R${CHECK_FIRST - 1}:$R{row_no - 1})+1,""))')
        cell = ws.cell(row_no, U_GROUPIDX_COL, f)
        cell.font = f9
        cell.alignment = al_center
    ws.column_dimensions["R"].hidden = True

    add_dropdown(ws, f"G{CHECK_FIRST}:G{span}", sev_levels(include_info=False), title="Mức độ rủi ro")
    add_dropdown(ws, f"J{CHECK_FIRST}:J{span}", RESULTS, title="Kết quả")
    add_dropdown(ws, f"Q{CHECK_FIRST}:Q{span}", ["Automated", "Manual"], title="Hình thức")

    cf_level(ws, f"G{CHECK_FIRST}:G{span}", size=9)
    res_rng = f"J{CHECK_FIRST}:J{span}"
    for key in ("PASSED", "FAILED", "CAUTION", "ERROR", "WARNING", "N/A", "UNASSESSED"):
        fill_c, font_c = RESULT_FILL[key]
        ws.conditional_formatting.add(res_rng, CellIsRule(
            operator="equal", formula=[f'"{RESULT_VI[key]}"'],
            stopIfTrue=True, fill=P_CF(fill_c), font=F(9, True, font_c)))
    ws.conditional_formatting.add(res_rng, FormulaRule(
        formula=[f'AND($E{CHECK_FIRST}<>"",$E{CHECK_FIRST}<>"—",J{CHECK_FIRST}="")'],
        stopIfTrue=True, fill=P_CF("FFFFEB9C")))

    ws.protection.sheet = False
    prot_unlock = Protection(locked=False)
    for row_no in range(CHECK_FIRST, span + 1):
        for col in (U_RISK_COL, U_RESULT_COL, U_FORM_COL):
            ws.cell(row_no, col).protection = prot_unlock
    page(ws, "Q", last_row, 6, "D7")
    return last_row


def _sheet_coverage_merged(ws, project, date, hosts_meta, rows) -> None:
    hdrs = U_COVER_HDR
    widths_map = {"A": 5, "B": 10, "C": 16, "D": 52, "E": 16, "F": 14, "G": 14, "H": 16, "I": 42}
    widths_idx = {i: v for i, v in enumerate(widths_map.values(), 1)}
    last_col = get_column_letter(len(hdrs))
    set_widths(ws, widths_map)
    title_block(ws, last_col, "ĐỐI SOÁT MÃ KIỂM TRA", project, date,
                "Kiểm tra mọi mã trong checklist gốc có xuất hiện trong kết quả .nessus hay không.")
    header_row(ws, 6, hdrs, height=36)

    by_key: dict[tuple[str, str], dict] = {}
    for row in rows:
        key = (row.get("os_family") or "", row.get("code") or "")
        if not key[1]:
            continue
        acc = by_key.setdefault(key, {"title": row.get("title") or "", "rows": [],
                                       "manual": str(row.get("form") or "").lower().startswith("manual")})
        if not acc["title"] and row.get("title"):
            acc["title"] = row["title"]
        acc["rows"].append(row)

    fam_hosts: dict[str, list[str]] = defaultdict(list)
    for h in hosts_meta:
        fam_hosts[h.get("os_family") or ""].append(h.get("ip") or "")

    r = 7
    stt = 0
    for (fam, code), acc in by_key.items():
        stt += 1
        rs = acc["rows"]
        n_sub = sum(int(x.get("n") or 0) for x in rs)
        ips = {(x.get("ip") or "") for x in rs}
        matched = len(ips - {""})
        total_hosts = len(fam_hosts.get(fam) or [])
        host_cov = f"{matched}/{total_hosts}" if total_hosts else f"{matched}/0"
        worst_key = ""
        worst_rank = -1
        for x in rs:
            k = RESULT_REV.get((x.get("result") or "").strip(), "")
            if k and RESULT_RANK.get(k, 0) > worst_rank:
                worst_rank = RESULT_RANK.get(k, 0)
                worst_key = k
        worst_vi = RESULT_VI.get(worst_key, worst_key) or "—"
        has = n_sub > 0
        manual = acc["manual"]
        note = "" if has else ("Cần kiểm tra thủ công" if manual else "Control không có trong kết quả quét")
        vals = [stt, fam, code, acc["title"], "Có" if has else "KHÔNG", host_cov,
                n_sub, worst_vi, note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (4, 9) else "center", "center")
        zebra(ws, r, len(hdrs))
        if not has and not manual:
            ws.cell(r, 5).fill = P("FFFFC7CE")
            ws.cell(r, 5).font = F(10, True, "FF9C0006")
        elif not has and manual:
            ws.cell(r, 5).fill = P(YELLOW)
        autoheight_all(ws, r, widths_idx, len(hdrs), cap=ROW_CAP)
        r += 1

    page(ws, last_col, r - 1, 6, "A7", landscape=True)


def build(ctx: dict, out_path: Path, *, unified: bool = False) -> dict:
    project = ctx["project"]
    date = ctx["date"]
    hosts = ctx["hosts"]
    checklist = ctx["checklist"]
    meta = ctx.get("meta") or {}
    note = ctx.get("note", "")

    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_ck = wb.create_sheet("Checklist")
    ws_grp = wb.create_sheet("Tổng hợp nhóm")
    ws_cov = wb.create_sheet("Đối soát mã")

    stats = _collect(hosts, checklist)
    last_row = _sheet_checklist(ws_ck, project, date, hosts, checklist, unified=unified)
    _sheet_summary(ws_sum, project, date, hosts, meta, note, last_row, unified=unified)
    _sheet_groups(ws_grp, project, date, last_row, stats, unified=unified)
    _sheet_coverage(ws_cov, project, date, hosts, checklist, stats, unified=unified)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.fullCalcOnLoad = True
    wb.save(out_path)
    return {"path": str(out_path), "hosts": len(hosts), "stats": stats,
            "rows": max(0, last_row - CHECK_FIRST + 1), "unified": unified}


# ---------------------------------------------------------------- roll-up
def rollup(host, crit, code_index, aud_by_code: dict[str, list] | None = None) -> dict:
    """Gộp mọi sub-control của 1 (host, mã) → 1 dòng.

    Khớp theo `Mã kiểm tra` (TCVN/nội bộ) HOẶC bất kỳ CIS ID nào của tiêu chí
    (1 tiêu chí ↔ nhiều CIS ID). Không có kết quả → để trống, trừ khi tiêu chí
    là Manual → "Cần kiểm tra thủ công".
    """
    if aud_by_code is not None:
        items = []
        for code_key in (crit.code, *crit.cis_ids):
            if code_key in aud_by_code:
                items.extend(aud_by_code[code_key])
    else:
        wanted = {crit.code} | set(crit.cis_ids)
        items = [a for a in host.audits if a.code in wanted]
    if not items:
        manual = crit.is_manual
        return {"result": "", "evidence": "", "note": "", "n": 0,
                "counts": Counter(), "manual": manual,
                "display": MANUAL_RESULT if manual else ""}
    counts = Counter(a.result for a in items)
    worst = max(items, key=lambda a: RESULT_RANK.get(a.result, 0)).result
    blocks = []
    for a in items:
        body = (a.actual_value or a.info or "").strip() or "(không có output)"
        if len(items) > 1:
            label = a.text or a.check_name
            if a.cap_do:
                label = f"{label} ({a.cap_do})"
            blocks.append(f"[{a.code} - {label}]\n{body}")
        else:
            blocks.append(body)
    evidence = "\n\n".join(blocks)
    note_txt = ""
    if worst == "ERROR":
        errs = [a.error for a in items if a.result == "ERROR" and a.error]
        note_txt = (f"Lỗi thực thi — {errs[0][:200]}"
                    if errs else "Lỗi thực thi — cần kiểm tra lại quyền/lệnh quét")
    return {"result": worst, "evidence": evidence, "note": note_txt,
            "n": len(items), "counts": counts, "manual": False, "display": ""}


def _collect(hosts, checklist) -> dict:
    per_host = {h.ip: Counter(a.result for a in h.audits) for h in hosts}
    cats = Counter()
    cat_res = defaultdict(Counter)
    for h in hosts:
        idx = checklist.index(h.os_family)
        for a in h.audits:
            crit = idx.get(a.code)
            if not crit:
                continue
            cats[crit.group or "Khác"] += 1
            cat_res[crit.group or "Khác"][a.result] += 1
    return {"per_host": per_host, "cats": cats, "cat_res": cat_res}


# ---------------------------------------------------------------- sheet 1
def _sheet_summary(ws, project, date, hosts, meta, note, last_row, *, unified: bool = False):
    """Bảng ngang 1 dòng / máy — số liệu là COUNTIFS trên sheet Checklist."""
    cols = _excel_status_columns()
    widths = _sum_widths(cols)
    widths_idx = {i: w for i, w in enumerate(widths.values(), 1)}
    last_letter = get_column_letter(6 + len(cols))
    set_widths(ws, widths)
    title_block(ws, last_letter, "BÁO CÁO KIỂM TRA CẤU HÌNH AN TOÀN (AUDIT)",
                project, date, note)

    hdr, sub = 6, 7
    for c, h in enumerate(SUM_HDR, 1):
        cell = ws.cell(hdr, c, h)
        cell.font = F(11, True, WHITE)
        cell.fill = P(NAVY)
        cell.alignment = AL("center", "center")
        cell.border = BORDER
        ws.merge_cells(start_row=hdr, start_column=c, end_row=sub, end_column=c)
    ws.merge_cells(start_row=hdr, start_column=7, end_row=hdr, end_column=6 + len(cols))
    cell = ws.cell(hdr, 7, "Đánh giá cấu hình")
    cell.font = F(11, True, WHITE)
    cell.fill = P(NAVY)
    cell.alignment = AL("center", "center")
    cell.border = BORDER
    for j, h in enumerate([audit_metrics.excel_header(k) for k in cols]):
        cell = ws.cell(sub, 7 + j, h)
        cell.font = F(10, True, WHITE)
        cell.fill = P(NAVY)
        cell.alignment = AL("center", "center")
        cell.border = BORDER
    ws.row_dimensions[hdr].height = 24
    ws.row_dimensions[sub].height = 22

    benchmark = (meta.get("benchmark") or "").strip()
    # dùng span dự phòng như sheet Checklist / Tổng hợp nhóm → thêm dòng mới vẫn tự nhảy
    n = max(last_row + 100, 300)
    r = sub + 1
    for i, h in enumerate(hosts, 1):
        bench = benchmark or (h.benchmark_name or "").strip()
        auto_bench = bool(bench) and not benchmark
        vals = [i, h.label, h.ip, _mac_cell(h.mac),
                h.os or need("Hệ điều hành"),
                bench or need("Tiêu chuẩn đánh giá")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(11)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5, 6) else "center", "center")
        for c in (4, 5, 6):
            if is_missing(ws.cell(r, c).value):
                ws.cell(r, c).fill = P(YELLOW)
        if auto_bench:
            ws.cell(r, 6).fill = P(AUTOFILL)
        sts = audit_metrics.get_statuses()
        if unified:
            ip_col = f"Checklist!$C${CHECK_FIRST}:$C${n}"
            code_col = f"Checklist!$D${CHECK_FIRST}:$D${n}"
            res = f"Checklist!$J${CHECK_FIRST}:$J${n}"
            ip_ref = f"$C{r}"
        else:
            # 1 file = 1 máy → không cần lọc theo IP, đếm trực tiếp trên Checklist
            grp_crit = f"Checklist!$C${CHECK_FIRST}:$C${n}"
            res = f"Checklist!$H${CHECK_FIRST}:$H${n}"

        def _count_formula(key: str) -> str:
            labels = audit_metrics.labels_for_display_key(key, cols, sts)
            if key == "UNASSESSED":
                for lab in audit_metrics.residual_labels(cols, sts):
                    if lab not in labels:
                        labels.append(lab)
            if unified:
                terms = [f'COUNTIFS({ip_col},{ip_ref},{res},"{lab}")' for lab in labels]
                if key == "UNASSESSED":
                    terms.append(f'COUNTIFS({code_col},"<>",{res},"")')
            else:
                terms = [f'COUNTIFS({grp_crit},"<>",{res},"{lab}")' for lab in labels]
                if key == "UNASSESSED":
                    terms.append(f'COUNTIFS({grp_crit},"<>",{res},"")')
            return "=" + "+".join(terms)

        formulas = [_count_formula(k) for k in cols]
        _fill_map = {"PASSED": "FFC6EFCE", "FAILED": "FFFFC7CE",
                     "CAUTION": "FFFFE699", "N/A": "FFF2F2F2"}
        fills = []
        for k in cols:
            if k == "UNASSESSED":
                fills.append(YELLOW)
            else:
                st_def = audit_metrics.status_by_key(k, sts)
                fills.append((st_def or {}).get("fill") or _fill_map.get(k, "FFFFFFFF"))
        for j, f in enumerate(formulas):
            cell = ws.cell(r, 7 + j, f)
            cell.font = F(11, True)
            cell.border = BORDER
            cell.alignment = AL("center", "center")
            cell.fill = P(fills[j])
        autoheight_all(ws, r, widths_idx, ncols=6 + len(cols), line_h=14.0, factor=0.85)
        r += 1

    if not hosts:
        ws.cell(r, 2, need("Danh sách máy chủ")).font = F(11, True)
        ws.cell(r, 2).fill = P(YELLOW)
        r += 1

    if len(hosts) > 1:
        total = r
        ws.cell(total, 2, "Tổng cộng").font = F(11, True)
        ws.row_dimensions[total].height = 22
        for c in range(1, 7 + len(cols)):
            cell = ws.cell(total, c)
            cell.border = BORDER
            cell.fill = P("FFDEEAF6")
            if c >= 7:
                cell.value = f"=SUM({get_column_letter(c)}{sub + 1}:{get_column_letter(c)}{total - 1})"
                cell.font = F(11, True)
                cell.alignment = AL("center", "center")

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = f"A{sub + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{hdr}:{sub}"


def _mac_cell(mac: str, keep: int = 3) -> str:
    parts = [m.strip() for m in str(mac or "").replace(";", "\n").split("\n") if m.strip()]
    if not parts:
        return need("MAC")
    txt = ", ".join(parts[:keep])
    return txt + (f" (+{len(parts) - keep})" if len(parts) > keep else "")


# ---------------------------------------------------------------- sheet 2
def _sheet_checklist(ws, project, date, hosts, checklist, *, unified: bool = False) -> int:
    col_w = U_CHECK_W if unified else CHECK_W
    col_hdr = U_CHECK_HDR if unified else CHECK_HDR
    text_cols = U_CHECK_TEXT_COLS if unified else CHECK_TEXT_COLS
    grp_col = U_GROUPIDX_COL if unified else GROUPIDX_COL
    res_col = U_RESULT_COL if unified else RESULT_COL
    risk_col = U_RISK_COL if unified else RISK_COL
    form_col = U_FORM_COL if unified else FORM_COL
    last_col_letter = get_column_letter(grp_col)
    grp_letter = "E" if unified else "C"
    risk_letter = get_column_letter(risk_col)
    res_letter = get_column_letter(res_col)
    form_letter = get_column_letter(form_col)

    set_widths(ws, col_w)
    if unified:
        title_block(ws, last_col_letter, "CHI TIẾT KIỂM TRA CẤU HÌNH AN TOÀN (TỔNG HỢP)", project, date,
                    "Mỗi dòng = 1 mã kiểm tra của 1 máy chủ. Dùng AutoFilter trên dòng tiêu đề "
                    "để lọc theo Hostname/IP, Mã kiểm tra hoặc Kết quả. Dropdown ở cột G (mức độ), J (kết quả), Q (hình thức).")
    else:
        title_block(ws, last_col_letter, "CHI TIẾT KIỂM TRA CẤU HÌNH AN TOÀN", project, date,
                    "Mỗi dòng = 1 mã kiểm tra của máy này. Cột Kết quả/Bằng chứng/Ghi chú "
                    "được điền tự động từ kết quả .nessus; nhiều sub-control được gộp theo mức "
                    "xấu nhất. Dropdown ở cột E (mức độ), H (kết quả), O (hình thức).")
    header_row(ws, 6, col_hdr, height=46)

    widths = {i: col_w[k] for i, k in enumerate(col_w, 1)}
    n_cols = len(col_hdr)
    # Pre-allocate style dùng chung để tối ưu 5.000+ dòng
    f9 = F(9)
    f9_manual_warn = F(9, True, "FF9C0006")
    al_left_top = AL("left", "top")
    al_center = AL("center", "center")
    fill_band = P("FFF7F9FC")
    fill_yellow = P(YELLOW)
    res_fills = {k: P(v[0]) for k, v in RESULT_FILL.items()}
    res_fonts = {k: F(9, True, v[1]) for k, v in RESULT_FILL.items()}
    fill_default_res = P("FFFFFFFF")
    font_default_res = F(9, True, "FF000000")
    prot_unlock = Protection(locked=False)

    r = CHECK_FIRST
    stt = 0
    for h in hosts:
        idx = checklist.index(h.os_family)
        if not idx:
            continue
        aud_by_code: dict[str, list] = defaultdict(list)
        for a in h.audits:
            aud_by_code[a.code].append(a)
        for crit in checklist.criteria(h.os_family):
            stt += 1
            ro = rollup(h, crit, idx, aud_by_code=aud_by_code)
            shown = RESULT_VI.get(ro["result"], ro["result"]) or ro.get("display", "")
            ev_txt = clip(ro["evidence"]) if ro["evidence"] else ""
            cis_txt = "; ".join(crit.cis_ids) or "—"
            form_txt = "Manual" if crit.is_manual else "Automated"
            if unified:
                vals = [stt, h.label, h.ip, crit.code, crit.group or "—", crit.title,
                        crit.risk or "—", crit.criteria or "—", crit.method or "—",
                        shown, ev_txt, ro["note"], crit.recommend or "—",
                        crit.cis or crit.tcvn or "—", ro["n"], cis_txt, form_txt]
            else:
                vals = [stt, crit.code, crit.group or "—", crit.title,
                        crit.risk or "—", crit.criteria or "—", crit.method or "—",
                        shown, ev_txt, ro["note"], crit.recommend or "—",
                        crit.cis or crit.tcvn or "—", ro["n"], cis_txt, form_txt]
            is_even = (r % 2 == 0)
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, clip(v))
                cell.font = f9
                cell.border = BORDER
                cell.alignment = al_left_top if c in text_cols else al_center
                if is_even:
                    cell.fill = fill_band
            rc = ws.cell(r, res_col)
            if ro.get("manual") and not ro["result"]:
                rc.fill = fill_yellow
                rc.font = f9_manual_warn
            else:
                rc.fill = res_fills.get(ro["result"], fill_default_res)
                rc.font = res_fonts.get(ro["result"], font_default_res)
            autoheight_all(ws, r, widths, n_cols, cap=ROW_CAP)
            r += 1

    last_row = max(r - 1, 6)
    span = max(last_row + 100, 300)

    # cột GroupIdx (ẩn): đánh số nhóm theo lần xuất hiện đầu tiên
    hdr = ws.cell(6, grp_col, "GroupIdx")
    hdr.font = F(9, True, WHITE)
    hdr.fill = P("FF7F7F7F")
    hdr.alignment = al_center
    for row in range(CHECK_FIRST, span + 1):
        grp = f"${grp_letter}{row}"
        f = (f'=IF(OR({grp}="",{grp}="—"),"",'
             f'IF(COUNTIF(${grp_letter}${CHECK_FIRST}:{grp},{grp})=1,'
             f'MAX(${last_col_letter}${CHECK_FIRST - 1}:${last_col_letter}{row - 1})+1,""))')
        cell = ws.cell(row, grp_col, f)
        cell.font = f9
        cell.alignment = al_center
    ws.column_dimensions[last_col_letter].hidden = True

    # Đúng 1 dropdown theo dải cho mỗi cột: Mức độ rủi ro, Kết quả, Hình thức
    add_dropdown(ws, f"{risk_letter}{CHECK_FIRST}:{risk_letter}{span}",
                 sev_levels(include_info=False), title="Mức độ rủi ro")
    add_dropdown(ws, f"{res_letter}{CHECK_FIRST}:{res_letter}{span}", RESULTS, title="Kết quả")
    add_dropdown(ws, f"{form_letter}{CHECK_FIRST}:{form_letter}{span}",
                 ["Automated", "Manual"], title="Hình thức")

    # Conditional Formatting theo dải chung (không tạo rule theo từng dòng)
    cf_level(ws, f"{risk_letter}{CHECK_FIRST}:{risk_letter}{span}", size=9)
    res_rng = f"{res_letter}{CHECK_FIRST}:{res_letter}{span}"
    for key in ("PASSED", "FAILED", "CAUTION", "ERROR", "WARNING", "N/A", "UNASSESSED"):
        fill_c, font_c = RESULT_FILL[key]
        ws.conditional_formatting.add(res_rng, CellIsRule(
            operator="equal", formula=[f'"{RESULT_VI[key]}"'],
            stopIfTrue=True, fill=P_CF(fill_c), font=F(9, True, font_c)))
    ws.conditional_formatting.add(res_rng, FormulaRule(
        formula=[f'AND(${grp_letter}{CHECK_FIRST}<>"",{res_letter}{CHECK_FIRST}="")'],
        stopIfTrue=True, fill=P_CF("FFFFEB9C")))

    ws.protection.sheet = False
    for row in range(CHECK_FIRST, span + 1):
        for col in (risk_col, res_col, form_col):
            ws.cell(row, col).protection = prot_unlock
    page(ws, get_column_letter(n_cols), last_row, 6, "D7" if unified else "C7")
    return last_row


# ---------------------------------------------------------------- sheet 3
def _sheet_groups(ws, project, date, last_row, stats, *, unified: bool = False):
    """Toàn bộ số liệu là công thức trên Checklist → tự nhận nhóm mới.

    v2.0.3: cột trạng thái sinh động theo `summary_columns` (bật CAUTION sẽ tách
    cột Cảnh báo riêng thay vì gộp vào Chưa đánh giá); Tỉ lệ Đạt thống nhất
    ``Đạt / (Tổng - Không áp dụng)`` cho cả dòng nhóm và dòng Tổng cộng.
    """
    cols = _excel_status_columns()
    sts = audit_metrics.get_statuses()
    headers = _group_header()
    widths = _group_widths(cols)
    ncols = len(headers)
    last_letter = get_column_letter(ncols)
    pass_idx = 4 + cols.index("PASSED") if "PASSED" in cols else 4
    na_idx = 4 + cols.index("N/A")
    unass_idx = 4 + cols.index("UNASSESSED") if "UNASSESSED" in cols else ncols - 1
    pass_l = get_column_letter(pass_idx)
    na_l = get_column_letter(na_idx)
    unass_l = get_column_letter(unass_idx)
    rate_idx = ncols
    rate_l = last_letter
    set_widths(ws, widths)
    title_block(ws, last_letter, "THỐNG KÊ KẾT QUẢ THEO NHÓM NỘI DUNG", project, date,
                "Số liệu lấy trực tiếp từ sheet Checklist bằng công thức (INDEX/MATCH + "
                "COUNTIFS). Thêm dòng hoặc nhóm mới trong Checklist → bảng này tự cập nhật.")
    header_row(ws, 6, headers, height=40)

    span = max(last_row + 100, 300)
    n_rows = max(50, len(stats.get("cats") or {}) + 5)
    first = 8
    last = first + n_rows - 1
    grp_col = "E" if unified else "C"
    res_col = "J" if unified else "H"
    gidx_col = "R" if unified else "P"
    e = f"Checklist!${grp_col}${CHECK_FIRST}:${grp_col}${span}"
    jres = f"Checklist!${res_col}${CHECK_FIRST}:${res_col}${span}"
    p = f"Checklist!${gidx_col}${CHECK_FIRST}:${gidx_col}${span}"

    # Dòng 7: Tổng cộng cố định ở đầu bảng (để thêm tới 50 nhóm không bao giờ đụng)
    ws.cell(7, 2, "Tổng cộng").font = F(10, True)
    ws.row_dimensions[7].height = 22
    for c in range(1, ncols + 1):
        cell = ws.cell(7, c)
        cell.border = BORDER
        cell.fill = P("FFDEEAF6")
        if 3 <= c < ncols:
            cell.value = f"=SUM({get_column_letter(c)}{first}:{get_column_letter(c)}{last})"
            cell.font = F(10, True)
            cell.alignment = AL("center", "center")
    cell = ws.cell(7, rate_idx, f'=IF(($C7-${na_l}7)=0,"—",${pass_l}7/($C7-${na_l}7))')
    cell.font = F(10, True)
    cell.alignment = AL("center", "center")
    cell.number_format = "0.0%"

    status_letters = [get_column_letter(4 + t) for t in range(len(cols))]
    for r in range(first, last + 1):
        ws.cell(r, 2, f'=IFERROR(INDEX({e},MATCH(ROW()-7,{p},0)),"")')
        ws.cell(r, 1, f'=IF($B{r}="","",ROW()-7)')
        ws.cell(r, 3, f'=IF($B{r}="","",COUNTIF({e},$B{r}))')
        for t_idx, key in enumerate(cols):
            cidx = 4 + t_idx
            if key == "UNASSESSED":
                others = "-".join(f"${status_letters[t]}{r}"
                                   for t in range(len(cols)) if cols[t] != key)
                ws.cell(r, cidx, f'=IF($B{r}="","",$C{r}-{others})')
            else:
                labels = audit_metrics.labels_for_display_key(key, cols, sts)
                terms = "+".join(f'COUNTIFS({e},$B{r},{jres},"{lab}")' for lab in labels)
                ws.cell(r, cidx, f'=IF($B{r}="","",{terms})')
        ws.cell(r, rate_idx,
                f'=IF($B{r}="","",IF(($C{r}-${na_l}{r})=0,"—",${pass_l}{r}/($C{r}-${na_l}{r})))')
        for c in range(1, ncols + 1):
            cell = ws.cell(r, c)
            cell.font = F(10)
            cell.alignment = AL("left" if c == 2 else "center", "center")
        ws.cell(r, rate_idx).number_format = "0.0%"
        ws.row_dimensions[r].height = 20

    # Chỉ kẻ viền cho dòng đã có tên nhóm → bảng gọn khít, không lộ ô trống phía dưới
    ws.conditional_formatting.add(f"A{first}:{last_letter}{last}", FormulaRule(
        formula=[f'$B{first}<>""'], border=BORDER, stopIfTrue=False))

    # Conditional formatting: ≥80% xanh, 50–79% vàng, <50% đỏ (dùng P_CF để lên bgColor)
    rng = f"{rate_l}{first}:{rate_l}{last}"
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="greaterThanOrEqual", formula=["0.8"], fill=P_CF("FFC6EFCE")))
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="between", formula=["0.5", "0.7999999"], fill=P_CF("FFFFEB9C")))
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="lessThan", formula=["0.5"], fill=P_CF("FFFFC7CE")))
    # nhóm chưa có kết quả nào → tô vàng cảnh báo
    ws.conditional_formatting.add(f"B{first}:{unass_l}{last}", FormulaRule(
        formula=[f'AND($B{first}<>"",$C{first}=${unass_l}{first})'],
        fill=P_CF(YELLOW), stopIfTrue=False))

    page(ws, last_letter, last, 6, f"A{first}", landscape=False)


# ---------------------------------------------------------------- sheet 4
def _sheet_coverage(ws, project, date, hosts, checklist, stats, *, unified: bool = False):
    hdrs = U_COVER_HDR if unified else COVER_HDR
    widths_map = (
        {"A": 5, "B": 10, "C": 16, "D": 52, "E": 16, "F": 14, "G": 14, "H": 16, "I": 42}
        if unified
        else {"A": 5, "B": 16, "C": 56, "D": 16, "E": 14, "F": 16, "G": 46}
    )
    widths_idx = {i: v for i, v in enumerate(widths_map.values(), 1)}
    last_col = get_column_letter(len(hdrs))
    set_widths(ws, widths_map)
    title_block(ws, last_col, "ĐỐI SOÁT MÃ KIỂM TRA", project, date,
                "Kiểm tra mọi mã trong checklist gốc có xuất hiện trong kết quả .nessus hay không.")
    header_row(ws, 6, hdrs, height=36)

    r = 7
    stt = 0
    active_fams = [fam for fam in checklist.families()
                   if any(h.os_family == fam for h in hosts)]
    if not active_fams:
        active_fams = checklist.families()
    for fam in active_fams:
        crits = checklist.criteria(fam)
        if not crits:
            continue
        fam_hosts = [h for h in hosts if h.os_family == fam]
        fam_auds = []
        for h in fam_hosts:
            amap: dict[str, list] = defaultdict(list)
            for a in h.audits:
                amap[a.code].append(a)
            fam_auds.append((h, amap))
        for crit in crits:
            stt += 1
            ros = [rollup(h, crit, None, aud_by_code=amap) for h, amap in fam_auds]
            n_items = sum(x["n"] for x in ros)
            matched_hosts = sum(1 for x in ros if x["n"] > 0)
            worst = "—"
            if fam_hosts:
                worst = max((x["result"] for x in ros), key=lambda s: RESULT_RANK.get(s, 0))
            manual = crit.is_manual
            if n_items:
                note = ""
            elif manual:
                note = "Cần kiểm tra thủ công"
            else:
                note = "Control không có trong kết quả quét"
            if unified:
                host_cov = f"{matched_hosts}/{len(fam_hosts)}" if fam_hosts else "0/0"
                vals = [stt, fam, crit.code, crit.title, "Có" if n_items else "KHÔNG",
                        host_cov, n_items, RESULT_VI.get(worst, worst), note]
                left_cols = (4, 9)
                mark_col = 5
            else:
                vals = [stt, crit.code, crit.title, "Có" if n_items else "KHÔNG",
                        n_items, RESULT_VI.get(worst, worst), note]
                left_cols = (3, 7)
                mark_col = 4
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, v)
                cell.font = F(10)
                cell.border = BORDER
                cell.alignment = AL("left" if c in left_cols else "center", "center")
            zebra(ws, r, len(hdrs))
            if not n_items and not manual:
                ws.cell(r, mark_col).fill = P("FFFFC7CE")
                ws.cell(r, mark_col).font = F(10, True, "FF9C0006")
            elif not n_items and manual:
                ws.cell(r, mark_col).fill = P(YELLOW)
            autoheight_all(ws, r, widths_idx, len(hdrs), cap=ROW_CAP)
            r += 1

    page(ws, last_col, r - 1, 6, "A7", landscape=unified)
