"""Xuất file <project>_VA.xlsx.

Sheet 1  Thông tin chung            — 12 cột, khớp Assets/VA_Audit/WEB-01-192.0.2.10/WEB-01-192.0.2.10_VA.xlsx
Sheet 2  Tổng hợp theo nguyên nhân  — 17 cột, mỗi dòng = 1 nhóm (Group_Key)
Sheet 3  Chi tiết lỗ hổng           — 1 dòng / (host, plugin) + Exposure/Rủi ro/Mức độ báo cáo
Sheet 4  Dữ liệu gốc Nessus         — 41 cột raw, 1 dòng / plugin, gộp toàn bộ host
Sheet 5  Đối soát dữ liệu           — ReportItem → cặp (host,plugin) → nhóm; Zero-Miss
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation

from . import cvss, risk
from .theme import (BAND, BORDER, F, GRAY_TXT, NAVY, P, PRIO_LABEL, SEV_EN, SEV_FILL,
                    SEV_FONT, SEV_INT, SEV_ORDER, WHITE, YELLOW, AL, clip)
from .xlsx_util import autoheight, header_row, page, set_widths, title_block, zebra

INFO_HDR = ["STT", "Tên máy", "Địa chỉ IP", "Hệ điều hành", "Trạng thái xác thực",
            "Mức độ cao nhất", "Nghiêm trọng", "Cao", "Trung bình", "Thấp",
            "Tổng lỗ hổng (C-H-M-L)", "Ghi chú"]
INFO_W = {"A": 5, "B": 30, "C": 16, "D": 40, "E": 22, "F": 18,
          "G": 11, "H": 9, "I": 11, "J": 8, "K": 15, "L": 40}

GROUP_HDR = ["STT", "Mức độ", "Mức độ (báo cáo)", "Nguyên nhân gốc", "Số host ảnh hưởng",
             "Host ảnh hưởng (IP)", "Số lỗ hổng", "Số điểm phát hiện", "CVSS cao nhất",
             "CVE", "KB / Advisory", "Hệ điều hành / Thiết bị", "Tên lỗ hổng tiêu biểu",
             "Cổng / Dịch vụ ảnh hưởng", "Khuyến nghị khắc phục", "Plugin tiêu biểu",
             "Scan nguồn", "Ngày quét",
             "Điểm CVSS TB (tính lại)", "Exposure (tổng hợp)", "Rủi ro thực tế (tính lại)",
             "Mức độ (tính lại)", "Ưu tiên (tính lại)"]
GROUP_W = {"A": 5, "B": 12, "C": 13, "D": 34, "E": 9, "F": 30, "G": 8, "H": 10,
           "I": 8, "J": 34, "K": 22, "L": 30, "M": 34, "N": 22, "O": 56,
           "P": 34, "Q": 20, "R": 12, "S": 11, "T": 16, "U": 13, "V": 13, "W": 9}

DETAIL_HDR = ["STT", "Mã nhóm", "Nguyên nhân gốc", "Loại xử lý", "Hostname", "IP",
              "Plugin ID", "Tên plugin", "Family", "Cổng/Dịch vụ", "Mức CVSS",
              "CVSS", "Vector", "Exposure", "Rủi ro thực tế", "Mức độ (báo cáo)",
              "Ưu tiên", "CVE", "KB", "Khuyến nghị", "Ghi chú",
              "AV", "AC", "PR", "UI", "S", "C", "I", "A",
              "Điểm CVSS (tính lại)", "Mức CVSS (tính lại)", "Exposure (tính lại)",
              "Rủi ro thực tế (tính lại)", "Mức độ (báo cáo) tính lại",
              "Ưu tiên (tính lại)"]
DETAIL_W = {"A": 5, "B": 9, "C": 30, "D": 16, "E": 22, "F": 15, "G": 9, "H": 46,
            "I": 22, "J": 18, "K": 12, "L": 7, "M": 34, "N": 11, "O": 13, "P": 14,
            "Q": 7, "R": 30, "S": 20, "T": 50, "U": 26,
            "V": 6, "W": 6, "X": 6, "Y": 6, "Z": 6, "AA": 6, "AB": 6, "AC": 6,
            "AD": 11, "AE": 12, "AF": 12, "AG": 13, "AH": 14, "AI": 9}

# 8 cột vector (V..AC) — dropdown giới hạn giá trị hợp lệ, đúng chỉ số CVSS v3.0
VEC_COLS = {22: "AV", 23: "AC", 24: "PR", 25: "UI", 26: "S", 27: "C", 28: "I", 29: "A"}

# 41 trường gốc Nessus (theo danh sách trường dữ liệu .nessus của NCS)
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
    score = cvss.base_score(parts)
    vec = cvss.build(parts)
    exp, _ = risk.exposure_of(vec, zone, fallback)
    level = risk.cvss_level(score)
    rk, rep = risk.risk_of(score, exp)
    prio = risk.PRIO.get(rep, "") if rep and not rep.startswith("⚠") else ""
    return {"parts": parts, "score": score, "exposure": exp, "level": level,
            "risk": rk, "report": rep, "priority": prio}


def build(ctx: dict, out_path: Path) -> dict:
    """ctx: project, date, hosts, groups, rows, counters, zones, notes."""
    project = ctx["project"]
    date = ctx["date"]
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    counters = ctx["counters"]
    note = ctx.get("note", "")
    fallback = ctx.get("fallback_zone", "LAN")

    # tính lại 1 lần cho mọi dòng (vector đã tự fill từ .nessus)
    for m in rows:
        m["re"] = _recalc(m, (m.get("host").zone if m.get("host") else "") or fallback, fallback)
    for g in groups:
        g["re"] = _group_recalc(g)

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Thông tin chung"
    _sheet_info(ws1, project, date, hosts, note)
    _sheet_groups(wb.create_sheet("Tổng hợp theo nguyên nhân"), project, date, groups, note)
    _sheet_detail(wb.create_sheet("Chi tiết lỗ hổng"), project, date, rows, groups)
    _sheet_raw(wb.create_sheet("Dữ liệu gốc Nessus"), project, date, hosts, note)
    _sheet_recon(wb.create_sheet("Đối soát dữ liệu"), project, date, counters, groups, rows)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {"path": str(out_path),
            "hosts": len(hosts), "groups": len(groups), "rows": len(rows)}


def _group_recalc(g: dict) -> dict:
    """Điểm tính lại của nhóm = MAX điểm tính lại của các dòng thành viên."""
    best = max((m["re"]["score"] for m in g["members"] if m["re"]["score"] is not None),
               default=None)
    exp_order = {"Cao": 0, "Trung bình": 1, "Thấp": 2, "": 9}
    exps = [m["re"]["exposure"] for m in g["members"] if m["re"]["exposure"]]
    exp = min(exps, key=lambda e: exp_order.get(e, 9)) if exps else ""
    rk, rep = risk.risk_of(best, exp)
    return {"score": best, "exposure": exp, "level": risk.cvss_level(best),
            "risk": rk, "report": rep,
            "priority": risk.PRIO.get(rep, "") if rep and not rep.startswith("⚠") else ""}


# ---------------------------------------------------------------- sheet 1
def _sheet_info(ws, project, date, hosts, note):
    set_widths(ws, INFO_W)
    title_block(ws, "L", "BẢNG TỔNG HỢP TRẠNG THÁI QUÉT AN TOÀN THÔNG TIN",
                project, date, note)
    header_row(ws, 6, INFO_HDR, height=44)

    r = 7
    for i, h in enumerate(hosts, 1):
        sev_counts = {4: 0, 3: 0, 2: 0, 1: 0}
        for v in h.vulns:
            if v.severity in sev_counts:
                sev_counts[v.severity] += 1
        top = next((SEV_INT[s] for s in (4, 3, 2, 1) if sev_counts[s]), "—")
        total = sum(sev_counts.values())
        errs = sum(1 for a in h.audits if a.result == "ERROR")
        note_txt = f"Audit completed with {errs} ERROR control(s)" if errs else "—"

        vals = [i, h.label, h.ip, h.os or "—",
                "CREDENTIALED" if h.credentialed else "UNCREDENTIALED",
                top, sev_counts[4], sev_counts[3], sev_counts[2], sev_counts[1],
                total, note_txt]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (2, 4, 12) else "center", "center")
        zebra(ws, r, len(INFO_HDR))
        _sev_fill(ws.cell(r, 6), top)
        ac = ws.cell(r, 5)
        if h.credentialed:
            ac.font = F(10, True, "FF375623")
            ac.fill = P("FFE2EFDA")
        else:
            ac.font = F(10, True, "FFC00000")
            ac.fill = P("FFFCE4D6")
        ws.row_dimensions[r].height = 30
        r += 1

    page(ws, "L", r - 1, 6, "A7")


# ---------------------------------------------------------------- sheet 2
def _sheet_groups(ws, project, date, groups, note):
    set_widths(ws, GROUP_W)
    title_block(ws, "W", "BÁO CÁO TỔNG HỢP LỖ HỔNG BẢO MẬT (VA)", project, date, note)
    header_row(ws, 6, GROUP_HDR, height=58)

    widths = {i: GROUP_W[k] for i, k in enumerate(GROUP_W, 1)}
    r = 7
    for i, g in enumerate(groups, 1):
        re = g.get("re") or {}
        vals = [i, g["severity"], g.get("report_level", g["severity"]), g["title"],
                g["n_hosts"], ", ".join(g["hosts"]),
                g["n_vulns"], g["n_instances"],
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                g["cves"], g["mskb"], g["os_list"], g["plugin_names"],
                f"{g['ports']}\n{g['svcs']}", g["solutions"], g["plugin_names"],
                g["scans"], g["dates"],
                round(re["score"], 1) if re.get("score") is not None else "—",
                re.get("exposure") or "—", re.get("risk") or "—",
                re.get("report") or "—", re.get("priority") or "—"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(10)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (4, 6, 10, 11, 12, 13, 14, 15, 16, 17) else "center",
                                "center")
        zebra(ws, r, len(GROUP_HDR))
        _sev_fill(ws.cell(r, 2), g["severity"])
        _sev_fill(ws.cell(r, 3), g.get("report_level", ""))
        _sev_fill(ws.cell(r, 22), re.get("report") or "")
        autoheight(ws, r, (4, 6, 10, 12, 13, 14, 15, 16, 17), widths, cap=340)
        r += 1

    page(ws, "W", r - 1, 6, "A7")


# ---------------------------------------------------------------- sheet 3
def _sheet_detail(ws, project, date, rows, groups):
    set_widths(ws, DETAIL_W)
    code_of = {}
    for g in groups:
        for m in g["members"]:
            code_of[id(m)] = (g["code"], g["title"], g["action"])

    title_block(ws, "AE", "CHI TIẾT LỖ HỔNG THEO TỪNG MÁY CHỦ (VA)", project, date,
                "Mỗi dòng = 1 cặp (máy chủ, plugin). Cột V..AC là 8 metric CVSS v3.0 — chọn "
                "từ dropdown để tính lại điểm/mức ở các cột AD..AI; cột 'Mức độ (báo cáo)' "
                "có dấu ⚠ là cần nhập tay.")
    header_row(ws, 6, DETAIL_HDR, height=46)

    widths = {i: DETAIL_W[k] for i, k in enumerate(DETAIL_W, 1)}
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
                m.get("exposure", "—"), m.get("risk_actual", "—"),
                m.get("report_level", "—"), m.get("priority", "—"),
                ", ".join((m.get("cves") or [])[:8]) or "—",
                ", ".join((m.get("mskb") or [])[:8]) or "—",
                m.get("solution") or "—",
                "Thiếu CVSS — cần xác định mức độ thủ công" if m.get("manual") else
                m.get("exposure_reason", ""),
                parts.get("AV", ""), parts.get("AC", ""), parts.get("PR", ""),
                parts.get("UI", ""), parts.get("S", ""), parts.get("C", ""),
                parts.get("I", ""), parts.get("A", ""),
                round(re["score"], 1) if re.get("score") is not None else "—",
                re.get("level") or "—", re.get("exposure") or "—",
                re.get("risk") or "—", re.get("report") or "—",
                re.get("priority") or "—"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, clip(v))
            cell.font = F(9)
            cell.border = BORDER
            cell.alignment = AL("left" if c in (3, 5, 8, 9, 10, 13, 18, 19, 20, 21) else "center",
                                "center")
        zebra(ws, r, len(DETAIL_HDR))
        _sev_fill(ws.cell(r, 11), sev)
        _sev_fill(ws.cell(r, 15), m.get("risk_actual", ""))
        _sev_fill(ws.cell(r, 16), m.get("report_level", ""))
        _sev_fill(ws.cell(r, 31), re.get("level") or "")
        _sev_fill(ws.cell(r, 33), re.get("risk") or "")
        _sev_fill(ws.cell(r, 34), re.get("report") or "")
        if m.get("manual"):
            ws.cell(r, 16).fill = P(YELLOW)
            ws.cell(r, 16).font = F(9, True, "FF9C0006")
        autoheight(ws, r, (3, 8, 13, 20), widths, cap=200)
        r += 1

    _add_vector_dropdowns(ws, r - 1)
    page(ws, "AE", r - 1, 6, "A7")


def _add_vector_dropdowns(ws, last_row: int) -> None:
    """Dropdown cho 8 cột metric (V..AC) — chỉ cho phép giá trị CVSS hợp lệ."""
    if last_row < 7:
        return
    from openpyxl.utils import get_column_letter
    for col, key in VEC_COLS.items():
        letter = get_column_letter(col)
        vals = ",".join(cvss.VALUES[key])
        dv = DataValidation(type="list", formula1=f'"{vals}"',
                            allow_blank=True, showDropDown=False,
                            errorTitle="Giá trị CVSS không hợp lệ",
                            error=f"{key} chỉ nhận: {', '.join(cvss.VALUES[key])}")
        dv.add(f"{letter}7:{letter}{last_row}")
        ws.add_data_validation(dv)


# ---------------------------------------------------------------- sheet 4

def _raw_records(hosts) -> list[dict]:
    """Gộp mọi ReportItem theo plugin_id, giữ nguyên giá trị gốc của .nessus.

    Khác với sheet 'Chi tiết lỗ hổng' (1 dòng / host / plugin), sheet này là góc nhìn
    theo plugin: 1 dòng / plugin, cột `Hosts` liệt kê mọi IP phát hiện.
    """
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
            # gộp: mức độ / CVSS lấy giá trị cao nhất, mô tả lấy bản dài nhất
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
        # Output: 1 host → nguyên văn; nhiều host/output → gắn nhãn [IP] từng khối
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
    title_block(ws, "AO", "DỮ LIỆU GỐC NESSUS (RAW DATA)", project, date,
                "1 dòng / plugin, gộp toàn bộ host phát hiện. Giữ nguyên giá trị gốc đọc từ "
                ".nessus để đối chiếu; cột Hosts liệt kê mọi IP xuất hiện.")
    header_row(ws, 6, RAW_HDR, height=54)

    widths = {i: w for i, w in enumerate(RAW_W.values(), 1)}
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
        autoheight(ws, r, (1, 36, 37, 38), widths, cap=240)
        r += 1

    if not recs:
        ws.cell(7, 1, "Không có dữ liệu lỗ hổng trong .nessus.").font = F(10, True, GRAY_TXT)
    page(ws, "AO", r - 1, 6, "A7")


# ---------------------------------------------------------------- sheet 5
def _sheet_recon(ws, project, date, counters, groups, rows):
    set_widths(ws, {"A": 6, "B": 46, "C": 22, "D": 22, "E": 40})
    title_block(ws, "E", "ĐỐI SOÁT DỮ LIỆU VA", project, date,
                "Bảng kiểm tra Zero-Miss: mọi dòng Critical/High phải nằm trong một nhóm.")
    header_row(ws, 6, ["STT", "Chỉ số", "Giá trị", "Kỳ vọng", "Ghi chú"], height=32)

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
        n = sum(1 for g in groups if g["severity"] == sev)
        ws.cell(r, 2, sev).font = F(10)
        ws.cell(r, 3, n).font = F(10)
        ws.cell(r, 2).fill = P(SEV_FILL[sev])
        ws.cell(r, 2).font = F(10, True, SEV_FONT[sev])
        r += 1

    page(ws, "E", r - 1, 6, "A7", landscape=False)
