"""Tính lại điểm/mức trong file _VA.xlsx sau khi người dùng đổi dropdown vector.

Excel không giữ được công thức CVSS v3.0 an toàn trong 1 ô (quá dài, dễ vỡ khi
mở bằng LibreOffice), nên script ghi giá trị tĩnh. Khi sửa vector trong Excel,
chạy:  python ncs_report.py --recalc-va Outputs/<du-an>/<du-an>_VA.xlsx
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from . import config, cvss, risk
from .theme import SEV_FILL, SEV_FONT, P, F

SHEET = "Chi tiết lỗ hổng"
FIRST_ROW = 7
# cột (1-based) trong sheet Chi tiết lỗ hổng
C_VEC = {"AV": 22, "AC": 23, "PR": 24, "UI": 25, "S": 26, "C": 27, "I": 28, "A": 29}
C_SCORE, C_LEVEL, C_EXP, C_RISK, C_REPORT, C_PRIO = 30, 31, 32, 33, 34, 35
C_GROUP = 2


def _sev_fill(cell, sev: str) -> None:
    if sev in SEV_FILL:
        cell.fill = P(SEV_FILL[sev])
        cell.font = F(9, True, SEV_FONT[sev])


def recalc(path: Path) -> dict:
    """Dùng cấu hình đã nạp bởi caller; nếu chưa nạp thì nạp mặc định."""
    if not config.CFG.get("risk"):
        config.load()
        config.apply()
    fallback = config.get("risk", "fallback_zone", "LAN")

    wb = load_workbook(str(path))
    if SHEET not in wb.sheetnames:
        raise SystemExit(f"[ERR] {path.name} không có sheet «{SHEET}»")
    ws = wb[SHEET]

    n = 0
    group_best: dict[str, float] = {}
    group_exp: dict[str, str] = {}
    exp_order = {"Cao": 0, "Trung bình": 1, "Thấp": 2, "": 9}

    for r in range(FIRST_ROW, ws.max_row + 1):
        if ws.cell(r, 1).value in (None, ""):
            continue
        parts = {k: (ws.cell(r, c).value or "").strip() for k, c in C_VEC.items()}
        score = cvss.base_score(parts) if cvss.valid(parts) else None
        vec = cvss.build(parts)
        exp, _ = risk.exposure_of(vec, fallback, fallback)
        level = risk.cvss_level(score)
        rk, rep = risk.risk_of(score, exp)
        prio = risk.PRIO.get(rep, "") if rep and not rep.startswith("⚠") else ""

        ws.cell(r, C_SCORE).value = round(score, 1) if score is not None else "—"
        ws.cell(r, C_LEVEL).value = level or "—"
        ws.cell(r, C_EXP).value = exp or "—"
        ws.cell(r, C_RISK).value = rk or "—"
        ws.cell(r, C_REPORT).value = rep or "—"
        ws.cell(r, C_PRIO).value = prio or "—"
        _sev_fill(ws.cell(r, C_LEVEL), level)
        _sev_fill(ws.cell(r, C_RISK), rk)
        _sev_fill(ws.cell(r, C_REPORT), rep)

        g = ws.cell(r, C_GROUP).value
        if g:
            if score is not None and (g not in group_best or score > group_best[g]):
                group_best[g] = score
            if exp and (g not in group_exp or
                        exp_order.get(exp, 9) < exp_order.get(group_exp[g], 9)):
                group_exp[g] = exp
        n += 1

    # đồng bộ sheet Tổng hợp theo nguyên nhân (cột S..W)
    gs = wb["Tổng hợp theo nguyên nhân"] if "Tổng hợp theo nguyên nhân" in wb.sheetnames else None
    if gs:
        for r in range(FIRST_ROW, gs.max_row + 1):
            code = gs.cell(r, 1).value
            if code in (None, ""):
                continue
            # cột A = STT, B = Mức độ; mã nhóm nằm ở cột D (Nguyên nhân gốc) → dùng STT
            g = f"MC-{int(code):02d}" if isinstance(code, int) else str(code)
            best = group_best.get(g)
            exp = group_exp.get(g, "")
            rk, rep = risk.risk_of(best, exp)
            gs.cell(r, 19).value = round(best, 1) if best is not None else "—"
            gs.cell(r, 20).value = exp or "—"
            gs.cell(r, 21).value = rk or "—"
            gs.cell(r, 22).value = rep or "—"
            gs.cell(r, 23).value = (risk.PRIO.get(rep, "") or "—") if rep else "—"
            _sev_fill(gs.cell(r, 22), rep)

    wb.save(str(path))
    return {"path": str(path), "rows": n}
