"""Xuất file <project>_Audit.xlsx.

Sheet 1  Summary          — thông tin từng máy + thống kê theo danh mục
Sheet 2  Checklist        — 1 dòng / (máy, mã kiểm tra); tự điền Kết quả / Bằng chứng / Ghi chú
Sheet 3  Tổng hợp nhóm    — Pass/Failed/N/A theo nhóm nội dung × máy
Sheet 4  Đối soát mã      — mã checklist ↔ mã trong .nessus (coverage)

Quy tắc gộp sub-control:
  Kết quả = mức XẤU NHẤT (ERROR > FAILED > WARNING > PASSED)
  Bằng chứng = mọi actual_value, mỗi block có tiền tố [<check text>] khi >1 sub-control
  Ghi chú = "N sub-control: nF không đạt, nW cảnh báo, nE lỗi; Benchmark: ..."
"""
from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook

from .theme import (BORDER, F, NAVY, P, RESULT_FILL, RESULT_RANK,
                    RESULT_VI, WHITE, YELLOW, AL, clip)
from .xlsx_util import (autoheight_all, header_row, page, set_widths,
                        title_block, zebra)

SUMMARY_LABELS = ["STT", "Tên thiết bị / Hostname", "Địa chỉ IP", "MAC", "Loại thiết bị",
                  "Hệ điều hành", "Tiêu chuẩn đánh giá", "Ngày đánh giá",
                  "Kết quả tổng hợp", "Mức độ / Khả năng tiếp cận"]

CAT_HDR = ["STT", "Danh mục", "Pass", "Failed", "N/A", "Chưa đánh giá"]

CHECK_HDR = ["STT", "Hostname", "IP", "Mã kiểm tra", "Nhóm", "Hạng mục kiểm tra",
             "Mức độ rủi ro", "Tiêu chí đạt (khuyến nghị)", "Cách thức đánh giá",
             "Kết quả", "Bằng chứng", "Ghi chú", "Khuyến nghị khắc phục",
             "Tham chiếu", "Số sub-control"]
CHECK_W = {"A": 5, "B": 22, "C": 15, "D": 13, "E": 26, "F": 44, "G": 11, "H": 40,
           "I": 40, "J": 13, "K": 60, "L": 34, "M": 46, "N": 22, "O": 9}

GROUP_HDR = ["STT", "Nhóm nội dung", "Số tiêu chí", "Pass", "Failed", "N/A",
             "Chưa đánh giá", "Tỉ lệ Pass"]

COVER_HDR = ["STT", "Mã kiểm tra", "Hạng mục", "Có trong .nessus", "Số sub-control",
             "Kết quả gộp", "Ghi chú"]


def build(ctx: dict, out_path: Path) -> dict:
    project = ctx["project"]
    date = ctx["date"]
    hosts = ctx["hosts"]
    checklist = ctx["checklist"]
    note = ctx.get("note", "")

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    stats = _sheet_summary(ws, project, date, hosts, checklist, note)
    _sheet_checklist(wb.create_sheet("Checklist"), project, date, hosts, checklist, stats)
    _sheet_groups(wb.create_sheet("Tổng hợp nhóm"), project, date, hosts, checklist, stats)
    _sheet_coverage(wb.create_sheet("Đối soát mã"), project, date, hosts, checklist, stats)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {"path": str(out_path), "hosts": len(hosts), "stats": stats}


# ---------------------------------------------------------------- roll-up
def rollup(host, crit, code_index) -> dict:
    """Gộp mọi sub-control của 1 (host, mã) → 1 dòng."""
    items = [a for a in host.audits if a.code == crit.code]
    if not items:
        # Không có kết quả trong .nessus → để trống (không ghi "Không áp dụng").
        # Việc thiếu mã được báo riêng ở sheet "Đối soát mã".
        return {"result": "", "evidence": "",
                "note": "", "n": 0, "counts": Counter()}
    counts = Counter(a.result for a in items)
    worst = max(items, key=lambda a: RESULT_RANK.get(a.result, 0)).result
    blocks = []
    for a in items:
        body = (a.actual_value or a.info or "").strip() or "(không có output)"
        if len(items) > 1:
            label = a.text or a.check_name
            if a.cap_do:
                label = f"{label} ({a.cap_do})"
            blocks.append(f"[{label}]\n{body}")
        else:
            blocks.append(body)
    evidence = "\n\n".join(blocks)
    bench = items[0].benchmark
    parts = [f"{len(items)} sub-control"]
    if counts.get("FAILED"):
        parts.append(f"{counts['FAILED']} không đạt")
    if counts.get("WARNING"):
        parts.append(f"{counts['WARNING']} cảnh báo")
    if counts.get("ERROR"):
        parts.append(f"{counts['ERROR']} lỗi")
    if counts.get("PASSED"):
        parts.append(f"{counts['PASSED']} đạt")
    note_txt = ", ".join(parts)
    if bench:
        note_txt += f"; Benchmark: {bench}"
    if worst == "ERROR":
        errs = [a.error for a in items if a.result == "ERROR" and a.error]
        if errs:
            note_txt += f"; Lỗi: {errs[0][:200]}"
    return {"result": worst, "evidence": evidence, "note": note_txt,
            "n": len(items), "counts": counts}


# ---------------------------------------------------------------- sheet 1
def _sheet_summary(ws, project, date, hosts, checklist, note):
    set_widths(ws, {"A": 6, "B": 34, "C": 16, "D": 20, "E": 18, "F": 34,
                    "G": 26, "H": 14, "I": 40, "J": 26, "K": 16})
    title_block(ws, "K", "BÁO CÁO KIỂM TRA CẤU HÌNH AN TOÀN (AUDIT)", project, date, note)

    # --- khối A: thông tin thiết bị (dọc)
    r = 6
    ws.cell(r, 1, "THÔNG TIN ĐÁNH GIÁ").font = F(11, True, NAVY)
    r += 1
    per_host = {}
    for h in hosts:
        res = Counter()
        for a in h.audits:
            res[a.result] += 1
        per_host[h.ip] = res

    row = r
    for label in SUMMARY_LABELS:
        c = ws.cell(row, 1, label)
        c.font = F(10, True)
        c.fill = P("FFF2F6FC")
        c.border = BORDER
        c.alignment = AL("left", "center")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        row += 1

    for i, h in enumerate(hosts):
        col = 3 + i
        res = per_host[h.ip]
        n_fail = res.get("FAILED", 0) + res.get("ERROR", 0)
        n_pass = res.get("PASSED", 0)
        n_na = res.get("N/A", 0)
        n_none = res.get("", 0)
        total = n_fail + n_pass
        rate = f"{n_pass / total * 100:.1f}%" if total else "—"
        summary_txt = f"{n_pass} Pass / {n_fail} Failed / {n_na} N/A"
        if n_none:
            summary_txt += f" / {n_none} chưa có kết quả"
        summary_txt += f" — Tỉ lệ Pass {rate}"
        vals = [i + 1, h.label, h.ip, h.mac or "—",
                "Máy chủ" if h.os_family in ("WIN", "LNX") else "Thiết bị",
                h.os or "—", "TCVN 11930:2017", date,
                summary_txt,
                "Có xác thực" if h.credentialed else "Không xác thực"]
        for k, v in enumerate(vals):
            cell = ws.cell(r + k, col, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if k in (1, 5, 6, 8) else "center", "center")
            cell.fill = P(YELLOW if k in (1, 2) else WHITE)
        from openpyxl.utils import get_column_letter as _gcl
        ws.column_dimensions[_gcl(col)].width = 34

    # nới chiều cao theo nội dung dài nhất (OS 2 dòng, tổng hợp Pass/Failed…)
    for k in range(len(SUMMARY_LABELS)):
        autoheight_all(ws, r + k, None, 11, cap=200)

    # --- khối B: thống kê theo danh mục
    cat_start_row = 6
    ws.merge_cells(start_row=cat_start_row, start_column=6, end_row=cat_start_row, end_column=11)
    c = ws.cell(cat_start_row, 6, "THỐNG KÊ THEO DANH MỤC")
    c.font = F(11, True, WHITE)
    c.fill = P(NAVY)
    c.alignment = AL("center", "center")
    for j, h in enumerate(CAT_HDR):
        cell = ws.cell(cat_start_row + 1, 6 + j, h)
        cell.font = F(10, True, WHITE)
        cell.fill = P(NAVY)
        cell.alignment = AL("center", "center")
        cell.border = BORDER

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

    rr = cat_start_row + 2
    for i, (cat, n) in enumerate(sorted(cats.items(), key=lambda kv: (-kv[1], kv[0])), 1):
        res = cat_res[cat]
        vals = [i, cat, res.get("PASSED", 0), res.get("FAILED", 0) + res.get("ERROR", 0),
                res.get("N/A", 0), res.get("WARNING", 0) + res.get("", 0)]
        for j, v in enumerate(vals):
            cell = ws.cell(rr, 6 + j, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if j == 1 else "center", "center")
        zebra(ws, rr, 11)
        autoheight_all(ws, rr, {6: 16, 7: 26, 8: 11, 9: 11, 10: 16, 11: 18}, 11, cap=120)
        rr += 1

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"
    return {"per_host": per_host, "cats": cats, "cat_res": cat_res}


# ---------------------------------------------------------------- sheet 2
def _sheet_checklist(ws, project, date, hosts, checklist, stats):
    set_widths(ws, CHECK_W)
    title_block(ws, "O", "CHI TIẾT KIỂM TRA CẤU HÌNH AN TOÀN", project, date,
                "Mỗi dòng = 1 cặp (máy chủ, mã kiểm tra). Cột Kết quả/Bằng chứng/Ghi chú "
                "được điền tự động từ kết quả .nessus; nhiều sub-control được gộp theo mức xấu nhất.")
    header_row(ws, 6, CHECK_HDR, height=46)

    widths = {i: CHECK_W[k] for i, k in enumerate(CHECK_W, 1)}
    r = 7
    stt = 0
    for h in hosts:
        idx = checklist.index(h.os_family)
        if not idx:
            continue
        for crit in checklist.criteria(h.os_family):
            stt += 1
            ro = rollup(h, crit, idx)
            vals = [stt, h.label, h.ip, crit.code, crit.group or "—", crit.title,
                    crit.risk or "—", crit.criteria or "—", crit.method or "—",
                    RESULT_VI.get(ro["result"], ro["result"]),
                    clip(ro["evidence"]) if ro["evidence"] else "",
                    ro["note"], crit.recommend or "—",
                    crit.cis or crit.tcvn or "—",
                    ro["n"]]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, clip(v))
                cell.font = F(9)
                cell.border = BORDER
                cell.alignment = AL("left" if c in (2, 5, 6, 8, 9, 11, 12, 13, 14) else "center",
                                    "center")
            zebra(ws, r, len(CHECK_HDR))
            fill, font = RESULT_FILL.get(ro["result"], ("FFFFFFFF", "FF000000"))
            rc = ws.cell(r, 10)
            rc.fill = P(fill)
            rc.font = F(9, True, font)
            autoheight_all(ws, r, widths, len(CHECK_HDR), cap=300)
            r += 1

    page(ws, "O", r - 1, 6, "D7")


# ---------------------------------------------------------------- sheet 3
def _sheet_groups(ws, project, date, hosts, checklist, stats):
    set_widths(ws, {"A": 5, "B": 56, "C": 11, "D": 10, "E": 10, "F": 10, "G": 14, "H": 12})
    title_block(ws, "H", "THỐNG KÊ KẾT QUẢ THEO NHÓM NỘI DUNG", project, date,
                "Tổng hợp Pass/Failed/N/A theo từng nhóm tiêu chí của checklist gốc.")
    header_row(ws, 6, GROUP_HDR, height=40)

    agg = defaultdict(Counter)
    n_crit = Counter()
    for h in hosts:
        idx = checklist.index(h.os_family)
        for crit in checklist.criteria(h.os_family):
            ro = rollup(h, crit, idx)
            key = crit.group or "Khác"
            agg[key][ro["result"]] += 1
            n_crit[key] += 1

    r = 7
    for i, (grp, n) in enumerate(sorted(agg.items(), key=lambda kv: (-n_crit[kv[0]], kv[0])), 1):
        res = agg[grp]
        npass = res.get("PASSED", 0)
        nfail = res.get("FAILED", 0) + res.get("ERROR", 0)
        nna = res.get("N/A", 0)
        nwait = res.get("WARNING", 0) + res.get("", 0)
        total = npass + nfail
        vals = [i, grp, n_crit[grp], npass, nfail, nna, nwait,
                f"{npass / total * 100:.1f}%" if total else "—"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if c == 2 else "center", "center")
        zebra(ws, r, len(GROUP_HDR))
        autoheight_all(ws, r, {1: 5, 2: 56, 3: 11, 4: 10, 5: 10, 6: 10, 7: 14, 8: 12},
                       len(GROUP_HDR), cap=120)
        r += 1

    page(ws, "H", r - 1, 6, "A7", landscape=False)


# ---------------------------------------------------------------- sheet 4
def _sheet_coverage(ws, project, date, hosts, checklist, stats):
    set_widths(ws, {"A": 5, "B": 16, "C": 56, "D": 16, "E": 14, "F": 16, "G": 46})
    title_block(ws, "G", "ĐỐI SOÁT MÃ KIỂM TRA", project, date,
                "Kiểm tra mọi mã trong checklist gốc có xuất hiện trong kết quả .nessus hay không.")
    header_row(ws, 6, COVER_HDR, height=36)

    r = 7
    stt = 0
    for fam in ("WIN", "LNX"):
        crits = checklist.criteria(fam)
        if not crits:
            continue
        fam_hosts = [h for h in hosts if h.os_family == fam]
        for crit in crits:
            stt += 1
            n_items = sum(len([a for a in h.audits if a.code == crit.code]) for h in fam_hosts)
            worst = "—"
            if fam_hosts:
                ros = [rollup(h, crit, None) for h in fam_hosts]
                worst = max((x["result"] for x in ros), key=lambda s: RESULT_RANK.get(s, 0))
            vals = [stt, crit.code, crit.title, "Có" if n_items else "KHÔNG",
                    n_items, RESULT_VI.get(worst, worst),
                    "—" if n_items else "Control không có trong kết quả quét"]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, v)
                cell.font = F(10)
                cell.border = BORDER
                cell.alignment = AL("left" if c in (3, 7) else "center", "center")
            zebra(ws, r, len(COVER_HDR))
            if not n_items:
                ws.cell(r, 4).fill = P("FFFFC7CE")
                ws.cell(r, 4).font = F(10, True, "FF9C0006")
            autoheight_all(ws, r, {1: 5, 2: 16, 3: 56, 4: 16, 5: 14, 6: 16, 7: 46},
                           len(COVER_HDR), cap=160)
            r += 1

    page(ws, "G", r - 1, 6, "A7", landscape=False)
