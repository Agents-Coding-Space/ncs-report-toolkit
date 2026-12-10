"""Đọc ngược sheet `Checklist` trong `<DuAn>_Audit.xlsx` (file gộp) hoặc `<Host>-<IP>_Audit.xlsx` (lẻ cũ).

Mục đích: người dùng có thể sửa/thêm dòng trực tiếp trong file Audit (chung hoặc từng
máy); bước 2 (generate_report / ncs.py report) đọc lại để Master + DOCX phản ánh đúng
những gì đã review — không cần chạy lại bước 1.

Trả về danh sách bản ghi phẳng:
    {hostname, ip, code, group, title, criteria, risk, method, recommend, reference,
     result, evidence, note, n}
`result` là nhãn tiếng Việt đúng như trong file (`Đạt`, `Không đạt`, …).
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

SHEET = "Checklist"
HDR_ROW = 6
COLS = {
    "hostname": "Hostname",
    "ip": "IP",
    "code": "Mã kiểm tra",
    "group": "Nhóm",
    "title": "Hạng mục kiểm tra",
    "criteria": "Tiêu chí đạt (khuyến nghị)",
    "risk": "Mức độ rủi ro",
    "method": "Cách thức đánh giá",
    "recommend": "Khuyến nghị khắc phục",
    "reference": "Tham chiếu",
    "result": "Kết quả",
    "evidence": "Bằng chứng",
    "note": "Ghi chú",
    "n": "Số sub-control",
}


def _header_map(ws, row: int = HDR_ROW) -> dict[str, int]:
    out = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(row, c).value
        if isinstance(name, str) and name.strip():
            out.setdefault(name.strip(), c)
    return out


def read(path: str | Path) -> dict:
    """Trả {rows: [...], warn: [...]}."""
    path = Path(path)
    warn: list[str] = []
    if not path.exists():
        return {"rows": [], "warn": [f"không thấy {path.name}"]}
    wb = None
    try:
        wb = load_workbook(str(path), data_only=True, read_only=True)
        if SHEET not in wb.sheetnames:
            return {"rows": [], "warn": [f"{path.name}: thiếu sheet '{SHEET}'"]}

        ws = wb[SHEET]
        hdr_row = next(ws.iter_rows(min_row=HDR_ROW, max_row=HDR_ROW, values_only=True), ())
        hdr = {}
        for idx, name in enumerate(hdr_row):
            if isinstance(name, str) and name.strip():
                hdr.setdefault(name.strip(), idx)
        cmap = {k: hdr.get(name) for k, name in COLS.items()}
        c_code = cmap.get("code")
        if c_code is None:
            return {"rows": [], "warn": [f"{path.name}: thiếu cột 'Mã kiểm tra'"]}

        rows: list[dict] = []
        col_items = list(cmap.items())
        for row_vals in ws.iter_rows(min_row=HDR_ROW + 1, values_only=True):
            if c_code >= len(row_vals):
                continue
            code_raw = row_vals[c_code]
            if not code_raw:
                continue
            code = str(code_raw).strip()
            if not code:
                continue
            rec: dict = {}
            rlen = len(row_vals)
            for key, idx in col_items:
                if idx is None or idx >= rlen:
                    rec[key] = "" if key != "n" else 0
                    continue
                val = row_vals[idx]
                if key == "n":
                    try:
                        rec[key] = int(val or 0)
                    except (TypeError, ValueError):
                        rec[key] = 0
                else:
                    rec[key] = str(val).strip() if val is not None else ""
            rec["code"] = code
            rows.append(rec)
    except Exception as exc:
        return {"rows": [], "warn": [f"không đọc được {path.name}: {exc}"]}
    finally:
        if wb is not None:
            wb.close()
    if not rows:
        warn.append(f"{path.name}: sheet Checklist không có dòng dữ liệu")
    return {"rows": rows, "warn": warn}


def apply_to_audits(host, rows: list[dict]) -> int:
    """Ghi đè Kết quả/Bằng chứng/Ghi chú của host từ các dòng đã review.

    Khớp theo `code`; mã không có trong .nessus vẫn được thêm (người dùng tự đánh
    giá thủ công) dưới dạng Audit tổng hợp. Trả về số dòng đã áp.
    """
    from .nessus import Audit

    by_code: dict[str, list] = {}
    for a in host.audits:
        by_code.setdefault(a.code, []).append(a)

    recs_map = getattr(host, "audit_recommends", None)
    if recs_map is None:
        recs_map = {}
        host.audit_recommends = recs_map
    review_map = getattr(host, "audit_review_results", None)
    if review_map is None:
        review_map = {}
        host.audit_review_results = review_map

    n = 0
    for rec in rows:
        code = rec.get("code") or ""
        if not code:
            continue
        rec_txt = (rec.get("recommend") or "").strip()
        if rec_txt and rec_txt != "—":
            recs_map[code] = rec_txt
        new_res = _to_result(rec.get("result"))
        if new_res:
            # Checklist lưu kết quả ở cấp tiêu chí, không phải từng sub-control.
            review_map[code] = new_res
        items = by_code.get(code)
        if items:
            # 1 dòng Excel = 1 mã `code` (có thể gồm nhiều sub-control): cập nhật toàn bộ
            # `items` khi người dùng đã chấm `new_res`; nếu để trống thì giữ kết quả .nessus.
            if new_res:
                for item in items:
                    item.result = new_res
            if rec.get("evidence"):
                items[0].actual_value = rec["evidence"]
            n += 1
        else:
            if not new_res and not (rec.get("evidence") or rec.get("note")):
                continue                      # dòng Manual chưa chấm → bỏ qua
            host.audits.append(Audit(
                code=code, check_name=rec.get("title") or code,
                text=rec.get("title") or "", result=new_res,
                actual_value=rec.get("evidence") or "", info=rec.get("note") or "",
                host_ip=host.ip))
            by_code[code] = [host.audits[-1]]
            n += 1
    return n


_RESULT_MAP = {
    "đạt": "PASSED", "pass": "PASSED", "passed": "PASSED",
    "không đạt": "FAILED", "fail": "FAILED", "failed": "FAILED",
    "cảnh báo": "CAUTION", "caution": "CAUTION", "warning": "CAUTION",
    "không áp dụng": "N/A", "n/a": "N/A", "na": "N/A",
    "cần kiểm tra thủ công": "WARNING",
    "chưa đánh giá": "UNASSESSED", "unassessed": "UNASSESSED",
    "lỗi thực thi": "ERROR", "error": "ERROR",
}


def _to_result(label: str) -> str:
    return _RESULT_MAP.get((label or "").strip().lower(), "")
