"""Smoke test: chạy toàn pipeline trên 1 dự án nhỏ, kiểm tra sản phẩm + Zero-Miss."""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable


def run(*args) -> subprocess.CompletedProcess:
    return subprocess.run([PY, "ncs_report.py", *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def main() -> int:
    out = Path(tempfile.mkdtemp(prefix="ncs_test_"))
    proj = "7.DEMO_COMPLAINT"
    src = ROOT / "Evidence" / ".nessus" / proj
    fails = []

    # 1. QA-only
    p = run("--nessus", str(src), "--project", proj, "--out", str(out), "--qa-only")
    if p.returncode != 0:
        fails.append(f"qa-only rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if "0 FAIL" not in (p.stdout or ""):
        fails.append("qa-only: có FAIL\n" + (p.stdout or ""))

    # 2. Full pipeline
    p = run("--nessus", str(src), "--project", proj, "--out", str(out),
            "--stage", "all", "--customer", "Smoke Test")
    if p.returncode != 0:
        fails.append(f"full rc={p.returncode}\n{p.stdout}\n{p.stderr}")

    d = out / proj
    for name in (f"{proj}_VA.xlsx", f"{proj}_Audit.xlsx", f"{proj}_Master.xlsx",
                 f"{proj}_BaoCao.docx", f"{proj}_BaoCao.pdf"):
        f = d / name
        if not f.exists() or f.stat().st_size < 1000:
            fails.append(f"thiếu/rỗng: {name}")

    # 3. Zero-Miss + không còn placeholder trong DOCX
    if (d / f"{proj}_BaoCao.docx").exists():
        from docx import Document
        doc = Document(str(d / f"{proj}_BaoCao.docx"))
        left = [p.text for p in doc.paragraphs if "[" in (p.text or "") and "]" in (p.text or "")]
        left = [t for t in left if any(k in t for k in ("[hostname", "[IP]", "[Khách hàng]",
                                                        "[Hệ điều hành", "[Tên ", "[Số "))]
        if left:
            fails.append(f"còn {len(left)} placeholder: {left[:3]}")

    # 4. Đối soát Master
    import openpyxl
    vp = d / f"{proj}_VA.xlsx"
    if vp.exists():
        wbv = openpyxl.load_workbook(str(vp))
        raw = "Dữ liệu gốc Nessus"
        if raw not in wbv.sheetnames:
            fails.append("VA thiếu sheet 'Dữ liệu gốc Nessus'")
        else:
            hdr = [c.value for c in wbv[raw][6]]
            hdr = [h for h in hdr if h]
            if len(hdr) != 41:
                fails.append(f"sheet raw có {len(hdr)} cột, cần 41")
    mp = d / f"{proj}_Master.xlsx"
    if mp.exists():
        wb = openpyxl.load_workbook(str(mp))
        for need in ("VA", "Audit", "Audit_Failed_Detail", "VA_Grouped"):
            if need not in wb.sheetnames:
                fails.append(f"Master thiếu sheet {need}")
        ws = wb["VA_Grouped"]
        hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        if "Mức độ (báo cáo)" not in hdr:
            fails.append("VA_Grouped thiếu cột 'Mức độ (báo cáo)'")

    shutil.rmtree(out, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — toàn bộ pipeline OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
