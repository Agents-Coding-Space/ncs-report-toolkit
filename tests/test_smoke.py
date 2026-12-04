"""Smoke test 2 bước: parse_nessus.py → generate_report.py + kiểm tra sản phẩm."""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable


def run(script: str, *args) -> subprocess.CompletedProcess:
    return subprocess.run([PY, script, *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def main() -> int:
    out = Path(tempfile.mkdtemp(prefix="ncs_test_"))
    proj = "7.DEMO_COMPLAINT"
    src = ROOT / "Evidence" / ".nessus" / proj
    fails = []

    # 1. QA-only
    p = run("parse_nessus.py", "--nessus", str(src), "--name", proj,
            "--out", str(out), "--qa-only")
    if p.returncode != 0:
        fails.append(f"qa-only rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if "0 FAIL" not in (p.stdout or ""):
        fails.append("qa-only: có FAIL\n" + (p.stdout or ""))

    # 2. Bước 1 — parse
    p = run("parse_nessus.py", "--nessus", str(src), "--name", proj,
            "--out", str(out), "--overwrite")
    if p.returncode != 0:
        fails.append(f"parse rc={p.returncode}\n{p.stdout}\n{p.stderr}")

    d = out / proj
    x = d / "xlsx"
    for name in (f"{proj}_VA.xlsx", f"{proj}_Audit.xlsx", f"{proj}_Master.xlsx"):
        f = x / name
        if not f.exists() or f.stat().st_size < 1000:
            fails.append(f"thiếu/rỗng: xlsx/{name}")

    # 3. Bước 2 — report (không PDF để chạy headless)
    p = run("generate_report.py", "--va", str(x / f"{proj}_VA.xlsx"), "--no-pdf")
    if p.returncode != 0:
        fails.append(f"report rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    docx = d / f"{proj}_Report.docx"
    if not docx.exists() or docx.stat().st_size < 1000:
        fails.append(f"thiếu/rỗng: {docx.name}")

    # 4. Cấu trúc _VA.xlsx
    import openpyxl
    vp = x / f"{proj}_VA.xlsx"
    if vp.exists():
        wb = openpyxl.load_workbook(str(vp))
        need = ["Thông tin chung", "Tổng hợp theo nhóm", "Chi tiết lỗ hổng", "_CVSS"]
        for s in need:
            if s not in wb.sheetnames:
                fails.append(f"VA thiếu sheet '{s}' (có: {wb.sheetnames})")
        if "_CVSS" in wb.sheetnames and wb["_CVSS"].sheet_state != "veryHidden":
            fails.append("_CVSS phải veryHidden")
        if "Tổng hợp theo nhóm" in wb.sheetnames:
            ws = wb["Tổng hợp theo nhóm"]
            hdr = [ws.cell(6, c).value for c in range(1, ws.max_column + 1)]
            if "Ảnh hưởng" not in hdr:
                fails.append("sheet nhóm thiếu cột 'Ảnh hưởng'")
            if not ws.protection.sheet:
                fails.append("sheet nhóm chưa protect")
            if ws.cell(7, 25).protection.locked:
                fails.append("cột 'Ảnh hưởng' phải được mở khoá")
        if "Chi tiết lỗ hổng" in wb.sheetnames:
            ws = wb["Chi tiết lỗ hổng"]
            if len(ws.data_validations.dataValidation) != 9:
                fails.append(f"cần 9 dropdown, có {len(ws.data_validations.dataValidation)}")
            for col in (36, 45):
                if not ws.column_dimensions[openpyxl.utils.get_column_letter(col)].hidden:
                    fails.append(f"cột helper {col} phải ẩn")
            if not str(ws.cell(7, 30).value or "").startswith("="):
                fails.append("cột AD sheet chi tiết phải là công thức")
            if not str(ws.cell(7, 44).value or "").startswith("="):
                fails.append("cột AR (helper score) phải là công thức")

    # 5. Master
    mp = x / f"{proj}_Master.xlsx"
    if mp.exists():
        wb = openpyxl.load_workbook(str(mp))
        for need in ("VA", "Audit", "Audit_Failed_Detail", "VA_Grouped"):
            if need not in wb.sheetnames:
                fails.append(f"Master thiếu sheet {need}")
        if "VA_Grouped" in wb.sheetnames:
            ws = wb["VA_Grouped"]
            hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            if "Mức độ (báo cáo)" not in hdr:
                fails.append("VA_Grouped thiếu cột 'Mức độ (báo cáo)'")

    # 6. DOCX không còn placeholder metadata (bỏ qua dòng TOC — Word tự cập nhật field)
    if docx.exists():
        from docx import Document
        doc = Document(str(docx))
        left = [p.text for p in doc.paragraphs
                if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))
                and any(k in (p.text or "") for k in
                        ("[hostname", "[IP]", "[Khách hàng]", "[Hệ điều hành áp dụng", "[Số "))]
        if left:
            fails.append(f"còn {len(left)} placeholder: {left[:3]}")

    shutil.rmtree(out, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — 2 bước + cấu trúc workbook OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
