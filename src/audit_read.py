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
    "cis_id": "CIS ID",
    "form": "Hình thức",
}


def _header_map(ws, row: int = HDR_ROW) -> dict[str, int]:
    out = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(row, c).value
        if isinstance(name, str) and name.strip():
            out.setdefault(name.strip(), c)
    return out


def is_audit_file(path: Path) -> bool:
    return (
        path.is_file()
        and "_legacy_audit" not in path.parts
        and not path.name.startswith("~$")
        and path.name.endswith("_Audit.xlsx")
        and not path.name.endswith("_Audit_Review.xlsx")
    )


def is_unified_audit(path: str | Path) -> bool:
    """True nếu `*_Audit.xlsx` là bản gộp nhiều máy (sheet Checklist có cột IP/Hostname)."""
    p = Path(path)
    if not is_audit_file(p):
        return False
    wb = None
    try:
        wb = load_workbook(str(p), data_only=True, read_only=True)
        if SHEET not in wb.sheetnames:
            return False
        ws = wb[SHEET]
        hdr_row = next(ws.iter_rows(min_row=HDR_ROW, max_row=HDR_ROW, values_only=True), ())
        names = {str(v).strip() for v in hdr_row if isinstance(v, str) and v.strip()}
        return "IP" in names or "Hostname" in names
    except Exception:
        return False
    finally:
        if wb is not None:
            wb.close()


def find_audit_workbooks(sys_dir: str | Path) -> list[Path]:
    """Trả danh sách `*_Audit.xlsx` cần đọc/cập nhật trong `sys_dir`.

    Nếu có file Audit gộp (qua `manifest.json["audit_workbook"]` hoặc file `*_Audit.xlsx` ở
    cấp gốc `sys_dir` / `sys_dir/xlsx/` có cột `IP`/`Hostname`), CHỈ trả về file gộp đó và
    bỏ qua mọi `<Host>-<IP>_Audit.xlsx` lẻ cũ. Ngược lại fallback trả về các file lẻ.
    """
    import json

    sdir = Path(sys_dir)
    if sdir.is_file():
        return [sdir] if is_audit_file(sdir) else []
    if not sdir.is_dir():
        return []

    for man_p in (sdir / "manifest.json", sdir.parent / "manifest.json"):
        if not man_p.is_file():
            continue
        try:
            man = json.loads(man_p.read_text(encoding="utf-8-sig"))
        except Exception:
            continue
        rel_au = str(man.get("audit_workbook") or "").strip()
        if not rel_au:
            continue
        raw_p = Path(rel_au)
        for cand in (raw_p, man_p.parent / raw_p, sdir / raw_p):
            if is_audit_file(cand) and is_unified_audit(cand):
                return [cand]

    top_cands: list[Path] = []
    for base in (sdir, sdir / "xlsx"):
        if base.is_dir():
            top_cands.extend(sorted(p for p in base.glob("*_Audit.xlsx") if is_audit_file(p)))
    unified = [p for p in top_cands if is_unified_audit(p)]
    if unified:
        seen: set[Path] = set()
        out: list[Path] = []
        for p in unified:
            rp = p.resolve()
            if rp not in seen:
                seen.add(rp)
                out.append(p)
        return out

    all_cands = sorted(p for p in sdir.rglob("*_Audit.xlsx") if is_audit_file(p))
    deep_unified = [p for p in all_cands if is_unified_audit(p)]
    return deep_unified if deep_unified else all_cands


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


def read_summary_host(path: str | Path) -> dict:
    """Đọc metadata 1 máy từ sheet Summary của file Audit lẻ.

    Trả {hostname, ip, mac, os, benchmark}; cột tìm theo header dòng 6
    (fallback vị trí chuẩn B/C/D/E/F). Ô thiếu dữ liệu `[Cần điền …]` → "".
    """
    path = Path(path)
    out = {"hostname": "", "ip": "", "mac": "", "os": "", "benchmark": ""}
    if not path.is_file():
        return out
    wb = None
    try:
        wb = load_workbook(str(path), data_only=True, read_only=True)
        if "Summary" not in wb.sheetnames:
            return out
        ws = wb["Summary"]
        hdr_row = next(ws.iter_rows(min_row=6, max_row=6, values_only=True), ())
        hdr = {}
        for idx, name in enumerate(hdr_row):
            if isinstance(name, str) and name.strip():
                hdr.setdefault(name.strip(), idx)
        colmap = {
            "hostname": hdr.get("Hostname", 1),
            "ip": hdr.get("IP", 2),
            "mac": hdr.get("MAC", 3),
            "os": hdr.get("Hệ điều hành & phiên bản", hdr.get("HĐH & phiên bản", 4)),
            "benchmark": hdr.get("Tiêu chuẩn đánh giá", hdr.get("Tiêu chuẩn", 5)),
        }
        for row_vals in ws.iter_rows(min_row=8, values_only=True):
            if not row_vals:
                continue

            def _cell(key, _rv=row_vals):
                idx = colmap.get(key)
                if idx is None or idx >= len(_rv):
                    return ""
                v = _rv[idx]
                if v is None:
                    return ""
                s = str(v).strip()
                if s.startswith("[Cần điền") or s in ("—", "-", "…"):
                    return ""
                return s

            ip = _cell("ip")
            hostname = _cell("hostname")
            if not ip and not hostname:
                continue
            out = {"hostname": hostname, "ip": ip, "mac": _cell("mac"),
                   "os": _cell("os"), "benchmark": _cell("benchmark")}
            break
    except Exception:
        return out
    finally:
        if wb is not None:
            wb.close()
    return out


def count_error_results_in_dir(root: str | Path) -> dict[str, int]:
    """Đếm số dòng Kết quả = 'Lỗi thực thi' trong mọi *_Audit.xlsx đệ quy dưới `root`.

    Trả {đường_dẫn_tương_đối_posix: số_dòng}. Bỏ qua file khoá `~$` và
    `*_Audit_Review.xlsx`; file lỗi đọc → bỏ qua (không ném).
    """
    base = Path(root)
    if not base.is_dir():
        return {}
    out: dict[str, int] = {}
    for p in sorted(base.rglob("*_Audit.xlsx")):
        if not is_audit_file(p):
            continue
        try:
            data = read(p)
        except Exception:
            continue
        n_err = sum(1 for r in data.get("rows") or []
                    if (r.get("result") or "").strip() == "Lỗi thực thi")
        if n_err:
            try:
                rel = p.relative_to(base).as_posix()
            except ValueError:
                rel = p.as_posix()
            out[rel] = n_err
    return out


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
