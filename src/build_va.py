"""Xuất file <project>_VA.xlsx — 4 sheet, công thức CVSS v3.1 thuần (không VBA).

Sheet 1  Thông tin chung            — trạng thái quét từng máy
Sheet 2  Tổng hợp theo nhóm         — 1 dòng / nhóm (MC-xx); R..U công thức, V = Ảnh hưởng
Sheet 3  Chi tiết lỗ hổng           — 1 dòng / (host, plugin) + 11 dropdown + công thức Z..AD
Sheet 4  _CVSS (hiển thị, khoá)     — bảng tra hệ số / ma trận / hướng dẫn Vector CVSS v3.1

Tuỳ chọn (config `va.extra_sheets = true`): thêm "Dữ liệu gốc Nessus" + "Đối soát dữ liệu".

Mọi cột công thức đều khoá khi bật `va.protect`; chỉ các cột nhập liệu (D, K, R..Y, AB)
và cột "Ảnh hưởng" (V) của sheet nhóm được mở khoá; AC chỉ mở cho dòng thiếu CVSS.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Protection
from openpyxl.utils import get_column_letter

from . import config, cvss, cvss_excel, grouping, risk, theme
from .theme import (BORDER, F, GRAY_TXT, NAVY, P, ROW_CAP, SEV_EN, SEV_FILL,
                    SEV_FONT, SEV_INT, SEV_ORDER, WHITE, YELLOW, AL, clip,
                    sev_levels)
from .xlsx_util import (add_dropdown, autoheight_all, cf_level, header_row, page,
                        set_widths, title_block, zebra)

INFO_HDR = ["STT", "Tên máy", "Địa chỉ IP", "Hệ điều hành", "Trạng thái xác thực",
            "Mức độ cao nhất", "Nghiêm trọng", "Cao", "Trung bình", "Thấp",
            "Tổng nhóm lỗ hổng", "Ghi chú"]
INFO_W = {"A": 5, "B": 32, "C": 16, "D": 46, "E": 20, "F": 18,
          "G": 11, "H": 9, "I": 11, "J": 8, "K": 15, "L": 44}

GROUP_HDR = ["STT", "Mã nhóm", "Mức độ (Nessus)", "Nguyên nhân gốc",
             "Số host ảnh hưởng", "Host ảnh hưởng (IP)", "Số lỗ hổng",
             "Số điểm phát hiện", "CVSS cao nhất", "CVE", "KB / Advisory",
             "Hệ điều hành / Thiết bị", "Tên lỗ hổng tiêu biểu",
             "Cổng / Dịch vụ ảnh hưởng", "Khuyến nghị khắc phục",
             "Scan nguồn", "Ngày quét",
             "Điểm CVSS sau review", "Khả năng khai thác thực tế",
             "Mức độ sau review", "Ưu tiên khắc phục", "Ảnh hưởng"]
GROUP_W = {"A": 5, "B": 10, "C": 13, "D": 34, "E": 9, "F": 30, "G": 8,
           "H": 10, "I": 8, "J": 34, "K": 22, "L": 30, "M": 34, "N": 22, "O": 56,
           "P": 20, "Q": 12, "R": 11, "S": 15, "T": 13, "U": 9, "V": 48}

DETAIL_HDR = ["STT", "Mã nhóm", "Nguyên nhân gốc", "Loại xử lý", "Hostname", "IP",
              "Plugin ID", "Tên plugin", "Family", "Cổng/Dịch vụ", "Mức CVSS",
              "CVSS", "Vector", "CVE", "KB", "Khuyến nghị", "Ghi chú",
              "AV", "AC", "PR", "UI", "S", "C", "I", "A",
              "Điểm CVSS sau review", "Mức CVSS sau review",
              "Khả năng khai thác thực tế", "Mức độ sau review", "Ưu tiên khắc phục"]
DETAIL_W = {"A": 5, "B": 9, "C": 30, "D": 16, "E": 22, "F": 15, "G": 9, "H": 46,
            "I": 22, "J": 18, "K": 12, "L": 7, "M": 34, "N": 30, "O": 20, "P": 50,
            "Q": 26, "R": 6, "S": 6, "T": 6, "U": 6, "V": 6, "W": 6, "X": 6,
            "Y": 6, "Z": 11, "AA": 12, "AB": 15, "AC": 13, "AD": 9}
HELPER_HDR = ["wAV", "wAC", "wPR", "wUI", "ISC", "Impact", "Exploitability",
              "Base", "Score", "ExpRank", "LvlRank"]

VEC_COLS = {18: "AV", 19: "AC", 20: "PR", 21: "UI", 22: "S", 23: "C", 24: "I", 25: "A"}
EXP_ORDER = {"Cao": 0, "Trung bình": 1, "Thấp": 2, "": 9}
_LVL_ORDER = {theme.SEV_CRIT: 0, theme.SEV_HIGH: 1, theme.SEV_MED: 2,
              theme.SEV_LOW: 3, theme.SEV_INFO: 4}
_EXP_ORDER = EXP_ORDER
HELPER_FIRST = 31
DETAIL_LAST_COL = HELPER_FIRST + len(HELPER_HDR) - 1      # 41

MANUAL_TAG = "⚠ nhập tay"              # dòng thiếu CVSS — người dùng tự chọn
GROUP_TEXT_COLS = {4, 6, 10, 11, 12, 13, 14, 15, 16, 22}
DETAIL_TEXT_COLS = {3, 5, 8, 9, 10, 13, 14, 15, 16, 17}

# Vùng người dùng được sửa (mở khoá khi protect)
# Z, AA, AC, AD là CÔNG THỨC → khoá (AC chỉ mở cho từng dòng thiếu CVSS trong _sheet_detail).
EDIT_DETAIL = ("D7:D{R}", "K7:K{R}", "R7:Y{R}", "AB7:AB{R}")
EDIT_GROUP = ("V7:V{R}",)                  # cột Ảnh hưởng

RAW_HDR = ["Plugin Name", "Plugin ID", "Severity", "Risk Factor", "Family", "Type",
           "Version", "Published Date", "Modified Date", "VPR", "EPSS",
           "CVSS v3.0 Base Score", "CVSS v3.0 Vector",
           "CVSS v3.0 Temporal Score", "CVSS v3.0 Temporal Vector",
           "CVSS v2.0 Base Score", "CVSS v2.0 Vector",
           "CVSS v2.0 Temporal Score", "CVSS v2.0 Temporal Vector",
           "Exploit Available", "Exploit Ease", "Exploit Code Maturity",
           "Threat Recency", "Threat Intensity", "Age of Vuln", "Product Coverage",
           "CVSSV3 Impact Score", "Threat Sources", "CPE",
           "Vulnerability Pub Date", "Patch Pub Date", "CVE", "CISA-KNOWN-EXPLOITED",
           "USN", "See Also", "Description", "Solution", "Output",
           "Installed package", "Fixed package", "Hosts"]
RAW_W = {"A": 44, "B": 10, "C": 11, "D": 11, "E": 22, "F": 12, "G": 9,
         "H": 13, "I": 13, "J": 7, "K": 8, "L": 8, "M": 42, "N": 8, "O": 42,
         "P": 8, "Q": 42, "R": 8, "S": 42, "T": 10, "U": 12, "V": 14, "W": 11,
         "X": 11, "Y": 13, "Z": 13, "AA": 8, "AB": 26, "AC": 40, "AD": 13,
         "AE": 13, "AF": 32, "AG": 12, "AH": 26, "AI": 40, "AJ": 60, "AK": 50,
         "AL": 60, "AM": 26, "AN": 26, "AO": 20}


def _sev_values() -> list[str]:
    """5 mức độ chuẩn (config) + nhãn cảnh báo cho dòng thiếu CVSS."""
    return sev_levels() + [MANUAL_TAG]


def _sev_fill(cell, sev: str) -> None:
    if sev in SEV_FILL:
        cell.fill = P(SEV_FILL[sev])
        cell.font = F(10, True, SEV_FONT[sev])


def _vec_parts(m: dict) -> dict:
    """Vector CVSS v3 đã tách metric; fallback sang vector v2 nếu thiếu v3."""
    parts = cvss.parse(m.get("cvss3_vector") or "")
    if cvss.valid(parts):
        return parts
    return cvss.parse(m.get("cvss2_vector") or "")


def _recalc(m: dict, zone: str, fallback: str) -> dict:
    """Tính lại điểm/mức từ vector đang có trong dòng (không ghi đè giá trị gốc)."""
    parts = _vec_parts(m)
    vector = m.get("cvss3_vector") or m.get("cvss2_vector") or ""
    score = cvss.score_of(vector) if vector else cvss.base_score(parts)
    vec = cvss.build(parts)
    exp, _ = risk.exposure_of(vec, zone, fallback)
    level = risk.cvss_level(score)
    rk, rep = risk.risk_of(score, exp)
    prio = risk.PRIO.get(rep, "") if rep and not rep.startswith("⚠") else ""
    return {"parts": parts, "score": score, "exposure": exp, "level": level,
            "risk": rk, "report": rep, "priority": prio}


def build(ctx: dict, out_path: Path) -> dict:
    """ctx: project, date, hosts, groups, rows, counters, note, fallback_zone."""
    project = ctx["project"]
    date = ctx["date"]
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    counters = ctx.get("counters", {})
    note = ctx.get("note", "")
    fallback = ctx.get("fallback_zone", "") or ""
    extra = bool(config.get("va", "extra_sheets", False))

    # tính lại 1 lần cho mọi dòng (vector đã tự fill từ .nessus) — dùng để seed
    for m in rows:
        m["re"] = _recalc(m, (m.get("host").zone if m.get("host") else "") or fallback, fallback)
    for g in groups:
        g["re"] = _group_recalc(g)

    # dòng cuối thật của sheet chi tiết — dùng cho mọi công thức tham chiếu chéo
    last_detail = 6 + len(rows)
    last_group = 6 + len(groups)

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Thông tin chung"
    _sheet_info(ws1, project, date, hosts, note, rows, last_group)

    ws2 = wb.create_sheet("Tổng hợp theo nhóm")
    _sheet_groups(ws2, project, date, groups, note, last_detail)

    ws3 = wb.create_sheet("Chi tiết lỗ hổng")
    _sheet_detail(ws3, project, date, rows, groups)

    ws4 = wb.create_sheet(cvss_excel.SHEET)
    cvss_excel.write_sheet(ws4)

    if extra:
        _sheet_raw(wb.create_sheet("Dữ liệu gốc Nessus"), project, date, hosts, note)
        _sheet_recon(wb.create_sheet("Đối soát dữ liệu"), project, date,
                     counters, groups, rows)

    if config.get("va", "protect", True):
        _protect(ws3, last_detail, EDIT_DETAIL)
        _protect(ws2, 6 + len(groups), EDIT_GROUP)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.fullCalcOnLoad = True    # Excel tính lại toàn bộ khi mở (file chưa có cached)
    wb.save(out_path)
    return {"path": str(out_path),
            "hosts": len(hosts), "groups": len(groups), "rows": len(rows)}


def _protect(ws, last_row: int, editable) -> None:
    """Khoá sheet nhưng mở đúng vùng người dùng cần sửa (không đặt mật khẩu)."""
    ranges = (editable,) if isinstance(editable, str) else tuple(editable)
    if last_row >= 7:
        for rng in ranges:
            for row in ws[rng.format(R=last_row)]:
                for cell in row:
                    cell.protection = Protection(locked=False)
    p = ws.protection
    p.sheet = True
    p.selectLockedCells = False
    p.selectUnlockedCells = False
    p.formatCells = False
    p.formatColumns = False
    p.formatRows = False
    p.sort = False
    p.autoFilter = False


def _group_recalc(g: dict) -> dict:
    """Điểm + mức của nhóm = mức XẤU NHẤT trong các dòng thành viên (khớp công thức Excel)."""
    best = max((m["re"]["score"] for m in g["members"] if m["re"]["score"] is not None),
               default=None)
    exps = [m["re"]["exposure"] for m in g["members"] if m["re"]["exposure"]]
    exp = min(exps, key=lambda e: _EXP_ORDER.get(e, 9)) if exps else ""
    reports = [m["re"]["report"] for m in g["members"] if m["re"]["report"]]
    rep = min(reports, key=lambda x: _LVL_ORDER.get(x, 9)) if reports else ""
    return {"score": best, "exposure": exp, "level": risk.cvss_level(best),
            "risk": rep, "report": rep,
            "priority": risk.PRIO.get(rep, "") if rep and not rep.startswith("⚠") else ""}


# ---------------------------------------------------------------- sheet 1
DET_SHEET = "Chi tiết lỗ hổng"
GRP_SHEET = "Tổng hợp theo nhóm"


def _sheet_info(ws, project, date, hosts, note, rows=(), last_group=0):
    """Số liệu là công thức SUMPRODUCT/SEARCH trỏ sang sheet nhóm → tự nhảy.

    Đếm theo NGUYÊN TOKEN IP (không dùng wildcard) và theo cột `T` (Mức độ sau
    review) để khớp với mục 4.1 và tự cập nhật khi người dùng đổi dropdown.
    """
    set_widths(ws, INFO_W)
    widths = {i: INFO_W[k] for i, k in enumerate(INFO_W, 1)}
    title_block(ws, "L", "BẢNG TỔNG HỢP TRẠNG THÁI QUÉT AN TOÀN THÔNG TIN",
                project, date, note)
    header_row(ws, 6, INFO_HDR, widths=widths)

    grades = [theme.SEV_CRIT, theme.SEV_HIGH, theme.SEV_MED, theme.SEV_LOW]

    r = 7
    for i, h in enumerate(hosts, 1):
        vals = [i, h.label, h.ip, h.os or "—",
                "CREDENTIALED" if h.credentialed else "UNCREDENTIALED",
                None, None, None, None, None, None, ""]
        for c, v in enumerate(vals, 1):
            if v is None:
                continue
            cell = ws.cell(r, c, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 4, 12) else "center", "center")
        for col, formula in cvss_excel.host_count_formulas("C", r, last_group).items():
            cell = ws.cell(r, col, formula)
            cell.font = F(10, True)
            cell.border = BORDER
            cell.alignment = AL("center", "center")
        top = (f'=IF(G{r}>0,"{grades[0]}",IF(H{r}>0,"{grades[1]}",'
               f'IF(I{r}>0,"{grades[2]}",IF(J{r}>0,"{grades[3]}","—"))))')
        cell = ws.cell(r, 6, top)
        cell.font = F(10, True)
        cell.border = BORDER
        cell.alignment = AL("center", "center")

        zebra(ws, r, len(INFO_HDR))
        ac = ws.cell(r, 5)
        if h.credentialed:
            ac.font = F(10, True, "FF375623")
            ac.fill = P("FFE2EFDA")
        else:
            ac.font = F(10, True, "FFC00000")
            ac.fill = P("FFFCE4D6")
        autoheight_all(ws, r, widths, len(INFO_HDR), cap=ROW_CAP)
        r += 1

    last = r - 1
    if last >= 7:
        cf_level(ws, f"F7:F{last}", size=10)
    page(ws, "L", last, 6, "A7")


# ---------------------------------------------------------------- sheet 2
def _sheet_groups(ws, project, date, groups, note, last_detail=0):
    set_widths(ws, GROUP_W)
    widths = {i: GROUP_W[k] for i, k in enumerate(GROUP_W, 1)}
    title_block(ws, "V", "BÁO CÁO TỔNG HỢP LỖ HỔNG BẢO MẬT (VA)", project, date, note)
    header_row(ws, 6, GROUP_HDR, widths=widths)

    r = 7
    for i, g in enumerate(groups, 1):
        vals = [i, g["code"], g["severity"], g["title"],
                g["n_hosts"], ", ".join(g["hosts"]),
                g["n_vulns"], g["n_instances"],
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                g["cves"], g["mskb"], g["os_list"], g["plugin_names"],
                f"{g['ports']}\n{g['svcs']}", g["solutions"],
                g["scans"], g["dates"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = (AL("left", "top") if c in GROUP_TEXT_COLS
                              else AL("center", "center"))
        # cột 18..21 (R..U): công thức Excel thuần (tự nhảy khi đổi dropdown ở sheet chi tiết)
        for col, formula in cvss_excel.group_formulas(r, last_detail).items():
            cell = ws.cell(r, col, formula)
            cell.font = F(10, True)
            cell.border = BORDER
            cell.alignment = AL("center", "center")
        # cột 22 (V): Ảnh hưởng — người dùng nhập, script KHÔNG tự điền
        cell = ws.cell(r, 22, None)
        cell.font = F(10)
        cell.border = BORDER
        cell.alignment = AL("left", "top")

        zebra(ws, r, len(GROUP_HDR))
        _sev_fill(ws.cell(r, 3), g["severity"])
        ws.cell(r, 22).fill = P(YELLOW)
        autoheight_all(ws, r, widths, len(GROUP_HDR), cap=ROW_CAP)
        r += 1

    last = max(7, r - 1)
    if r > 7:
        cf_level(ws, f"C7:C{last}", size=10)
        cf_level(ws, f"T7:T{last}", size=10)
    page(ws, "V", last, 6, "A7")


# ---------------------------------------------------------------- sheet 3
def _sheet_detail(ws, project, date, rows, groups) -> int:
    set_widths(ws, DETAIL_W)
    widths = {i: DETAIL_W[k] for i, k in enumerate(DETAIL_W, 1)}
    code_of = {}
    for g in groups:
        for m in g["members"]:
            code_of[id(m)] = (g["code"], g["title"], g["action"])

    title_block(ws, "AD", "CHI TIẾT LỖ HỔNG THEO TỪNG MÁY CHỦ (VA)", project, date,
                f"1 dòng = 1 cặp (máy chủ, plugin). D (Loại xử lý), K (Mức CVSS), "
                f"R..Y (8 metric CVSS v{cvss.VERSION}) và AB (Khả năng khai thác thực tế) "
                f"là dropdown — đổi giá trị, Z..AD và sheet 'Tổng hợp theo nhóm' tự tính lại.")
    header_row(ws, 6, DETAIL_HDR, widths=widths)
    for i, h in enumerate(HELPER_HDR, HELPER_FIRST):
        c = ws.cell(6, i, h)
        c.font = F(9, True, WHITE)
        c.fill = P("FF7F7F7F")
        c.alignment = AL("center", "center")
        ws.column_dimensions[get_column_letter(i)].width = 10
        ws.column_dimensions[get_column_letter(i)].hidden = True

    ordered = sorted(rows, key=lambda x: (SEV_ORDER.get(SEV_INT.get(int(x.get("severity") or 0), "Thông tin"), 9),
                                          -(x.get("cvss3") or x.get("cvss2") or 0)))
    r = 7
    for i, m in enumerate(ordered, 1):
        code, title, action = code_of.get(id(m), ("", "", ""))
        sev = SEV_INT.get(int(m.get("severity") or 0), "Thông tin")
        port = ", ".join(m.get("ports") or []) or "—"
        svc = ", ".join(m.get("svcs") or [])
        re = m.get("re") or {}
        parts = re.get("parts") or {}
        vals = [i, code, title, action, m["host"].label, m["host"].ip,
                m.get("plugin_id"), m.get("plugin_name"), m.get("plugin_family"),
                f"{port}\n{svc}" if svc else port, sev,
                round(m.get("cvss3") or m.get("cvss2") or 0, 1) or "—",
                m.get("cvss3_vector") or m.get("cvss2_vector") or "—",
                ", ".join((m.get("cves") or [])[:8]) or "—",
                ", ".join((m.get("mskb") or [])[:8]) or "—",
                m.get("solution") or "—",
                ("Thiếu CVSS — cần chọn tay Mức độ sau review" if m.get("manual")
                 else ("Chưa có vùng mạng — cần chọn Khả năng khai thác thực tế"
                       if not (re.get("exposure") or "").strip() else "")),
                parts.get("AV", ""), parts.get("AC", ""), parts.get("PR", ""),
                parts.get("UI", ""), parts.get("S", ""), parts.get("C", ""),
                parts.get("I", ""), parts.get("A", ""),
                # Z/AA (26/27) để trống (công thức ghi đè); AB (28): Exposure khởi tạo
                None, None, re.get("exposure") or ""]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = (AL("left", "top") if c in DETAIL_TEXT_COLS
                              else AL("center", "center"))
        for col, formula in cvss_excel.detail_formulas(r).items():
            cell = ws.cell(r, col, formula)
            cell.font = F(9, True if col <= 30 else False)
            cell.border = BORDER
            cell.alignment = AL("center", "center")
        zebra(ws, r, len(DETAIL_HDR))
        _sev_fill(ws.cell(r, 11), sev)
        if m.get("manual"):
            ws.cell(r, 29).fill = P(YELLOW)
            ws.cell(r, 29).font = F(9, True, "FF9C0006")
            # dòng thiếu CVSS → mở khoá AC (29) + gắn dropdown mức độ để chọn tay
            ws.cell(r, 29).protection = Protection(locked=False)
            add_dropdown(ws, f"AC{r}", _sev_values(), title="Mức độ sau review")
        elif not (m.get("re") or {}).get("exposure"):
            # thiếu vùng mạng → AB (Khả năng khai thác thực tế) để trống + vàng, tự chọn
            ws.cell(r, 28).fill = P(YELLOW)
        autoheight_all(ws, r, widths, len(DETAIL_HDR), cap=ROW_CAP)
        r += 1

    last = r - 1
    _add_dropdowns(ws, last)
    if last >= 7:
        for rng in (f"K7:K{last}", f"AA7:AA{last}", f"AC7:AC{last}"):
            cf_level(ws, rng, size=9)
    page(ws, "AD", last, 6, "A7")
    return last


def _add_dropdowns(ws, last_row: int) -> None:
    """11 dropdown: 8 metric CVSS (R..Y) + Exposure (AB) + Loại xử lý (D) + Mức CVSS (K)."""
    if last_row < 7:
        return
    for col, key in VEC_COLS.items():
        letter = get_column_letter(col)
        add_dropdown(ws, f"{letter}7:{letter}{last_row}", cvss.VALUES[key],
                     title=f"Metric {key}")

    src = f"{cvss_excel.SHEET}!$D${cvss_excel.EXP_FIRST}:$D${cvss_excel.EXP_LAST}"
    add_dropdown(ws, f"AB7:AB{last_row}", source=src, title="Khả năng khai thác thực tế")

    add_dropdown(ws, f"D7:D{last_row}", list(grouping.ACTIONS), title="Loại xử lý")
    add_dropdown(ws, f"K7:K{last_row}", _sev_values(), title="Mức CVSS")


# ---------------------------------------------------------------- sheet phụ (tuỳ chọn)
def _raw_records(hosts) -> list[dict]:
    """Gộp mọi ReportItem theo plugin_id, giữ nguyên giá trị gốc của .nessus."""
    recs: dict[str, dict] = {}
    order: list[str] = []
    for h in hosts:
        for v in h.vulns:
            key = v.plugin_id or v.plugin_name
            rec = recs.get(key)
            if rec is None:
                rec = {
                    "name": v.plugin_name, "id": v.plugin_id, "sev": v.severity,
                    "risk": v.risk_factor, "family": v.plugin_family, "type": v.plugin_type,
                    "version": v.script_version, "published": v.publication,
                    "modified": v.modified, "vpr": v.vpr, "epss": v.epss,
                    "cvss3": v.cvss3, "cvss3_vec": v.cvss3_vector,
                    "cvss3_t": v.cvss3_temporal, "cvss3_tvec": v.cvss3_temporal_vector,
                    "cvss2": v.cvss2, "cvss2_vec": v.cvss2_vector,
                    "cvss2_t": v.cvss2_temporal, "cvss2_tvec": v.cvss2_temporal_vector,
                    "exploit_avail": v.exploit_available, "exploit_ease": v.exploit_ease,
                    "exploit_maturity": v.exploit_maturity, "threat_recency": v.threat_recency,
                    "threat_intensity": v.threat_intensity, "age": v.age_of_vuln,
                    "coverage": v.product_coverage, "impact": v.cvss3_impact,
                    "threat_sources": v.threat_sources, "cpe": [], "vuln_pub": v.vuln_publication,
                    "patch_pub": v.patch_publication, "cve": [], "kev": False, "usn": [],
                    "see_also": [], "desc": v.description, "solution": v.solution,
                    "outputs": [], "installed": [], "fixed": [], "hosts": [],
                }
                recs[key] = rec
                order.append(key)
            rec["sev"] = max(rec["sev"], v.severity)
            for fld, val in (("cvss3", v.cvss3), ("cvss2", v.cvss2),
                             ("cvss3_t", v.cvss3_temporal), ("cvss2_t", v.cvss2_temporal),
                             ("vpr", v.vpr), ("epss", v.epss), ("impact", v.cvss3_impact)):
                if val is not None and (rec[fld] is None or val > rec[fld]):
                    rec[fld] = val
            if len(v.description or "") > len(rec["desc"] or ""):
                rec["desc"] = v.description
            if len(v.solution or "") > len(rec["solution"] or ""):
                rec["solution"] = v.solution
            for fld, values in (("cpe", v.cpes), ("cve", v.cves), ("usn", v.usn),
                                ("see_also", v.see_also), ("installed", v.installed_pkg),
                                ("fixed", v.fixed_pkg)):
                for item in values:
                    if item not in rec[fld]:
                        rec[fld].append(item)
            rec["kev"] = rec["kev"] or v.kev
            if h.ip not in rec["hosts"]:
                rec["hosts"].append(h.ip)
            if v.plugin_output:
                tag = (h.ip, v.plugin_output)
                if tag not in rec["outputs"]:
                    rec["outputs"].append(tag)

    out = []
    for key in order:
        rec = recs[key]
        if len(rec["outputs"]) == 1:
            output = rec["outputs"][0][1]
        else:
            output = "\n\n".join(f"[{ip}]\n{txt}" for ip, txt in rec["outputs"])
        out.append({
            "Plugin Name": rec["name"], "Plugin ID": rec["id"],
            "Severity": SEV_EN.get(rec["sev"], "Info"),
            "Risk Factor": rec["risk"], "Family": rec["family"], "Type": rec["type"],
            "Version": rec["version"], "Published Date": rec["published"],
            "Modified Date": rec["modified"], "VPR": rec["vpr"], "EPSS": rec["epss"],
            "CVSS v3.0 Base Score": rec["cvss3"], "CVSS v3.0 Vector": rec["cvss3_vec"],
            "CVSS v3.0 Temporal Score": rec["cvss3_t"],
            "CVSS v3.0 Temporal Vector": rec["cvss3_tvec"],
            "CVSS v2.0 Base Score": rec["cvss2"], "CVSS v2.0 Vector": rec["cvss2_vec"],
            "CVSS v2.0 Temporal Score": rec["cvss2_t"],
            "CVSS v2.0 Temporal Vector": rec["cvss2_tvec"],
            "Exploit Available": rec["exploit_avail"], "Exploit Ease": rec["exploit_ease"],
            "Exploit Code Maturity": rec["exploit_maturity"],
            "Threat Recency": rec["threat_recency"],
            "Threat Intensity": rec["threat_intensity"], "Age of Vuln": rec["age"],
            "Product Coverage": rec["coverage"],
            "CVSSV3 Impact Score": rec["impact"],
            "Threat Sources": rec["threat_sources"], "CPE": "\n".join(rec["cpe"]),
            "Vulnerability Pub Date": rec["vuln_pub"],
            "Patch Pub Date": rec["patch_pub"], "CVE": "\n".join(rec["cve"]),
            "CISA-KNOWN-EXPLOITED": "YES" if rec["kev"] else "",
            "USN": "\n".join(rec["usn"]), "See Also": "\n".join(rec["see_also"]),
            "Description": rec["desc"], "Solution": rec["solution"],
            "Output": output, "Installed package": "\n".join(rec["installed"]),
            "Fixed package": "\n".join(rec["fixed"]),
            "Hosts": "\n".join(rec["hosts"]),
            "_sev": rec["sev"], "_cvss": rec["cvss3"] or rec["cvss2"] or 0,
            "_id": rec["id"],
        })
    out.sort(key=lambda r: (-r["_sev"], -r["_cvss"], str(r["_id"])))
    return out


def _sheet_raw(ws, project, date, hosts, note):
    set_widths(ws, RAW_W)
    widths = {i: w for i, w in enumerate(RAW_W.values(), 1)}
    title_block(ws, "AO", "DỮ LIỆU GỐC NESSUS (RAW DATA)", project, date,
                "1 dòng / plugin, gộp toàn bộ host phát hiện. Giữ nguyên giá trị gốc đọc từ "
                ".nessus để đối chiếu; cột Hosts liệt kê mọi IP xuất hiện.")
    header_row(ws, 6, RAW_HDR, widths=widths)

    recs = _raw_records(hosts)
    r = 7
    for rec in recs:
        for c, h in enumerate(RAW_HDR, 1):
            cell = ws.cell(r, c, clip(rec.get(h)))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (1, 5, 13, 15, 17, 19, 29, 32, 34, 35,
                                                36, 37, 38, 39, 40, 41) else "center",
                                "center")
        zebra(ws, r, len(RAW_HDR))
        _sev_fill(ws.cell(r, 3), rec["Severity"])
        if rec.get("CISA-KNOWN-EXPLOITED"):
            ws.cell(r, 33).font = F(9, True, "FFC00000")
        autoheight_all(ws, r, widths, len(RAW_HDR), cap=ROW_CAP)
        r += 1

    if not recs:
        ws.cell(7, 1, "Không có dữ liệu lỗ hổng trong .nessus.").font = F(10, True, GRAY_TXT)
    page(ws, "AO", r - 1, 6, "A7")


def _sheet_recon(ws, project, date, counters, groups, rows):
    set_widths(ws, {"A": 6, "B": 46, "C": 22, "D": 22, "E": 40})
    title_block(ws, "E", "ĐỐI SOÁT DỮ LIỆU VA", project, date,
                "Bảng kiểm tra Zero-Miss: mọi dòng Critical/High phải nằm trong một nhóm.")
    header_row(ws, 6, ["STT", "Chỉ số", "Giá trị", "Kỳ vọng", "Ghi chú"])

    items = [
        ("ReportItem đọc được (đã bỏ Policy)", counters.get("items", 0), "", "Toàn bộ item trong Report"),
        ("Item compliance (Audit)", counters.get("compliance", 0), "", "Tách sang file Audit"),
        ("Item lỗ hổng severity ≥ 1", counters.get("vuln_ge1", 0), "", "Trước khi gộp (host,plugin)"),
        ("Cặp (host, plugin) sau gộp", counters.get("pairs", 0), "", "1 dòng / plugin / host"),
        ("Cặp có nhiều biến thể output", counters.get("multi_output", 0), "", "Đã gộp, giữ note"),
        ("Số nhóm nguyên nhân", len(groups), "", "Group_Key = Sản phẩm + Loại xử lý"),
        ("Tổng Critical trong nhóm", counters.get("sum_crit", 0), counters.get("total_crit", 0),
         "PASS" if counters.get("sum_crit") == counters.get("total_crit") else "FAIL"),
        ("Tổng High trong nhóm", counters.get("sum_high", 0), counters.get("total_high", 0),
         "PASS" if counters.get("sum_high") == counters.get("total_high") else "FAIL"),
        ("Dòng thiếu CVSS (nhập tay)", sum(1 for r in rows if r.get("manual")), "",
         "Cần xác định mức độ thủ công"),
    ]
    r = 7
    for i, (label, val, expect, note_txt) in enumerate(items, 1):
        for c, v in enumerate([i, label, val, expect, note_txt], 1):
            cell = ws.cell(r, c, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 5) else "center", "center")
        zebra(ws, r, 5)
        if note_txt in ("PASS", "FAIL"):
            cell = ws.cell(r, 5)
            cell.fill = P("FFC6EFCE" if note_txt == "PASS" else "FFFFC7CE")
            cell.font = F(10, True, "FF006100" if note_txt == "PASS" else "FF9C0006")
        ws.row_dimensions[r].height = 22
        r += 1

    r += 1
    ws.cell(r, 2, "Phân bố mức độ (theo nhóm)").font = F(11, True, NAVY)
    r += 1
    for sev in ("Nghiêm trọng", "Cao", "Trung bình", "Thấp"):
        n = sum(1 for g in groups if (g.get("report_level") or g["severity"]) == sev)
        ws.cell(r, 2, sev).font = F(10)
        ws.cell(r, 3, n).font = F(10)
        ws.cell(r, 2).fill = P(SEV_FILL[sev])
        ws.cell(r, 2).font = F(10, True, SEV_FONT[sev])
        r += 1

    page(ws, "E", r - 1, 6, "A7", landscape=False)
