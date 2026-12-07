"""Đọc ngược file <project>_VA.xlsx sau khi người dùng review trong Excel.

Ưu tiên giá trị cached do Excel tính (mở file + Ctrl+S). Nếu ô công thức chưa có
cached value (file vừa sinh, chưa mở Excel) → tự tính lại bằng Python từ chính
8 cột vector trong sheet, KHÔNG cần file .nessus.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from . import cvss, risk, theme

GROUPS_SHEET = "Tổng hợp theo nhóm"
GROUPS_SHEET_OLD = "Tổng hợp theo nguyên nhân"
DETAIL_SHEET = "Chi tiết lỗ hổng"
HDR_ROW = 6

COLS = ["AV", "AC", "PR", "UI", "S", "C", "I", "A"]


def _header_map(ws, row: int = HDR_ROW) -> dict[str, int]:
    out = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(row, c).value
        if isinstance(name, str) and name.strip():
            out.setdefault(name.strip(), c)
    return out


def _first(hdr: dict[str, int], *names: str) -> int | None:
    """Tìm cột đầu tiên khớp theo danh sách tên (hỗ trợ cả cột mới v12 lẫn tên cũ)."""
    for name in names:
        if name in hdr:
            return hdr[name]
    return None


def _num(val):
    if isinstance(val, (int, float)):
        return float(val)
    return None


def read(path: str | Path) -> dict:
    """Trả {code: {title, solutions, impact, score, exposure, risk, report, priority, cvss_vector}} + WARN."""
    path = Path(path)
    res: dict[str, dict] = {}
    warn: list[str] = []
    try:
        wb_cached = load_workbook(str(path), data_only=True)
    except Exception as exc:
        return {"groups": {}, "warn": [f"không đọc được {path.name}: {exc}"]}

    name = GROUPS_SHEET if GROUPS_SHEET in wb_cached.sheetnames else (
        GROUPS_SHEET_OLD if GROUPS_SHEET_OLD in wb_cached.sheetnames else "")
    if not name:
        wb_cached.close()
        return {"groups": {}, "warn": [f"{path.name}: thiếu sheet '{GROUPS_SHEET}'"]}
    ws = wb_cached[name]
    hdr = _header_map(ws)
    c_code = hdr.get("Mã nhóm")
    c_title = hdr.get("Nguyên nhân gốc")
    c_sol = hdr.get("Khuyến nghị khắc phục")
    c_impact = hdr.get("Ảnh hưởng")
    c_score = _first(hdr, "Điểm CVSS sau review", "Điểm CVSS TB (tính lại)", "Điểm CVSS TB")
    c_exp = _first(hdr, "Khả năng khai thác thực tế", "Exposure (tổng hợp)", "Exposure (tính lại)")
    c_risk = _first(hdr, "Rủi ro thực tế sau review", "Rủi ro thực tế (tính lại)")
    c_rep = _first(hdr, "Mức độ sau review", "Mức độ (tính lại)")
    c_prio = _first(hdr, "Ưu tiên khắc phục", "Ưu tiên (tính lại)")
    if not c_code:
        wb_cached.close()
        return {"groups": {}, "warn": [f"{path.name}: thiếu cột 'Mã nhóm'"]}

    last = HDR_ROW
    for r in range(HDR_ROW + 1, ws.max_row + 1):
        code = ws.cell(r, c_code).value
        if not code:
            continue
        last = r
        rec = {
            "title": (str(ws.cell(r, c_title).value).strip()
                      if c_title and ws.cell(r, c_title).value else ""),
            "solutions": (str(ws.cell(r, c_sol).value).strip()
                          if c_sol and ws.cell(r, c_sol).value else ""),
            "impact": (str(ws.cell(r, c_impact).value).strip()
                       if c_impact and ws.cell(r, c_impact).value else ""),
            "score": _num(ws.cell(r, c_score).value) if c_score else None,
            "exposure": str(ws.cell(r, c_exp).value or "").strip() if c_exp else "",
            "risk": str(ws.cell(r, c_risk).value or "").strip() if c_risk else "",
            "report": str(ws.cell(r, c_rep).value or "").strip() if c_rep else "",
            "priority": str(ws.cell(r, c_prio).value or "").strip() if c_prio else "",
            "cvss_vector": "",
        }
        if not rec["risk"] and rec["report"]:
            rec["risk"] = rec["report"]
        res[str(code).strip()] = rec
    wb_cached.close()

    if res:
        filled = _from_detail(path, res)
        if filled:
            warn.append(f"{filled} nhóm chưa có cached value (chưa mở Excel/Ctrl+S) — "
                        f"đã tính lại bằng Python từ cột vector.")
    return {"groups": res, "warn": warn, "rows": last - HDR_ROW}


def _from_detail(path: Path, res: dict) -> int:
    """Trích xuất `cvss_vector` từ 8 cột metric và tính lại khi thiếu cached value."""
    try:
        wb = load_workbook(str(path), data_only=False)
    except Exception:
        return 0
    if DETAIL_SHEET not in wb.sheetnames:
        wb.close()
        return 0
    ws = wb[DETAIL_SHEET]
    hdr = _header_map(ws)
    c_code = hdr.get("Mã nhóm")
    c_edit_exp = _first(hdr, "Khả năng khai thác thực tế", "Exposure (tính lại)",
                        "Exposure", "Khả năng khai thác (gốc)")
    c_rep_det = _first(hdr, "Mức độ sau review", "Mức độ (báo cáo)")
    c_vec = hdr.get("Vector")
    vec_cols = {k: hdr.get(k) for k in COLS}
    if not c_code or any(v is None for v in vec_cols.values()):
        wb.close()
        return 0

    exp_order = {"Cao": 0, "Trung bình": 1, "Thấp": 2, "": 9}
    lvl_order = {theme.SEV_CRIT: 0, theme.SEV_HIGH: 1, theme.SEV_MED: 2,
                 theme.SEV_LOW: 3, theme.SEV_INFO: 4}
    agg: dict[str, dict] = {}
    for r in range(HDR_ROW + 1, ws.max_row + 1):
        code = ws.cell(r, c_code).value
        if not code:
            continue
        code = str(code).strip()
        vals = {k: str(ws.cell(r, col).value or "").strip() for k, col in vec_cols.items()}
        parts = {k: vals[k] for k in COLS}
        raw_vec = str(ws.cell(r, c_vec).value or "").strip() if c_vec else ""
        ver = cvss.version_of(raw_vec)
        if cvss.valid(parts):
            vec_str = cvss.build(parts, prefix=f"CVSS:{ver}")
            score = cvss.base_score(parts, ver)
        else:
            vec_str = raw_vec if (raw_vec and raw_vec != "—") else ""
            score = cvss.score_of(vec_str) if vec_str else None
        exp = str(ws.cell(r, c_edit_exp).value or "").strip() if c_edit_exp else ""
        rk, rep = risk.risk_of(score, exp)
        if score is None and c_rep_det:
            manual_rep = str(ws.cell(r, c_rep_det).value or "").strip()
            if manual_rep and not manual_rep.startswith(("=", "⚠")):
                rep = rk = manual_rep
        item = {"score": score, "exposure": exp, "risk": rk, "report": rep,
                "vector": vec_str,
                "priority": risk.PRIO.get(rep, "") if rep and not rep.startswith("⚠") else ""}
        cur = agg.get(code)
        if cur is None:
            agg[code] = item
        else:
            if item["score"] is not None and (cur["score"] is None or item["score"] > cur["score"]):
                cur["score"] = item["score"]
                if item["vector"]:
                    cur["vector"] = item["vector"]
            elif not cur.get("vector") and item["vector"]:
                cur["vector"] = item["vector"]
            if exp_order.get(item["exposure"], 9) < exp_order.get(cur["exposure"], 9):
                cur["exposure"] = item["exposure"]
            if lvl_order.get(item["report"], 9) < lvl_order.get(cur["report"], 9):
                cur["report"] = item["report"]
            cur["risk"] = cur["report"]
            cur["priority"] = (risk.PRIO.get(cur["report"], "")
                               if cur["report"] and not cur["report"].startswith("⚠") else "")
    wb.close()

    n = 0
    for code, item in agg.items():
        rec = res.get(code)
        if rec is None:
            continue
        if item.get("vector"):
            rec["cvss_vector"] = item["vector"]
        if rec["score"] is None:
            rec.update({k: item[k] for k in ("score", "exposure", "risk", "report", "priority")})
            n += 1
        else:
            if not rec["exposure"]:
                rec["exposure"] = item["exposure"]
            if not rec["risk"]:
                rec["risk"] = item["risk"]
            if not rec["report"]:
                rec["report"] = item["report"]
            if not rec["priority"]:
                rec["priority"] = item["priority"]
    return n
