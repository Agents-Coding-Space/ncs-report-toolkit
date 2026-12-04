"""Smoke test 2 bước — chạy OFFLINE bằng fixture nhỏ trong tests/fixtures/.

Không phụ thuộc dữ liệu .nessus thật của bất kỳ dự án nào → chạy được ở mọi máy.

    python tests/test_smoke.py
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIXTURE = ROOT / "tests" / "fixtures" / "fixture_small.nessus"
PROJ = "fixture_small"


def run(script: str, *args) -> subprocess.CompletedProcess:
    return subprocess.run([PY, script, *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def main() -> int:
    out = Path(tempfile.mkdtemp(prefix="ncs_test_"))
    fails: list[str] = []
    if not FIXTURE.exists():
        print(f"FAIL — thiếu fixture {FIXTURE}")
        return 1

    # 1. QA-only
    p = run("parse_nessus.py", "--nessus", str(FIXTURE), "--name", PROJ,
            "--out", str(out), "--qa-only")
    if p.returncode != 0:
        fails.append(f"qa-only rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if "0 FAIL" not in (p.stdout or ""):
        fails.append("qa-only: có FAIL\n" + (p.stdout or ""))

    # 2. Bước 1 — parse
    p = run("parse_nessus.py", "--nessus", str(FIXTURE), "--name", PROJ,
            "--out", str(out), "--overwrite")
    if p.returncode != 0:
        fails.append(f"parse rc={p.returncode}\n{p.stdout}\n{p.stderr}")

    d = out / PROJ
    x = d / "xlsx"
    for name in (f"{PROJ}_VA.xlsx", f"{PROJ}_Audit.xlsx", f"{PROJ}_Master.xlsx"):
        f = x / name
        if not f.exists() or f.stat().st_size < 1000:
            fails.append(f"thiếu/rỗng: xlsx/{name}")

    # 3. Bước 2 — report (không PDF để chạy headless)
    p = run("generate_report.py", "--va", str(x / f"{PROJ}_VA.xlsx"),
            "--nessus", str(FIXTURE), "--no-pdf")
    if p.returncode != 0:
        fails.append(f"report rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    docx = d / f"{PROJ}_Report.docx"
    if not docx.exists() or docx.stat().st_size < 1000:
        fails.append(f"thiếu/rỗng: {docx.name}")

    # 4. Cấu trúc _VA.xlsx
    import openpyxl
    vp = x / f"{PROJ}_VA.xlsx"
    if vp.exists():
        wb = openpyxl.load_workbook(str(vp))
        need = ["Thông tin chung", "Tổng hợp theo nhóm", "Chi tiết lỗ hổng", "_CVSS"]
        for s in need:
            if s not in wb.sheetnames:
                fails.append(f"VA thiếu sheet '{s}' (có: {wb.sheetnames})")
        if "_CVSS" in wb.sheetnames and wb["_CVSS"].sheet_state != "veryHidden":
            fails.append("_CVSS phải veryHidden")

        # dòng nhóm cuối thật — Sheet1 chỉ được quét tới đây (không quét thừa)
        grp_last = 6
        if "Tổng hợp theo nhóm" in wb.sheetnames:
            wsg = wb["Tổng hợp theo nhóm"]
            for r in range(7, wsg.max_row + 1):
                if wsg.cell(r, 2).value:
                    grp_last = r

        if "Thông tin chung" in wb.sheetnames:
            ws = wb["Thông tin chung"]
            f7 = str(ws.cell(7, 7).value or "")
            if "COUNTIFS" in f7.upper():
                fails.append("Sheet1 còn COUNTIFS wildcard (đếm sai IP .1 vs .10)")
            if "SUMPRODUCT" not in f7.upper() or "SEARCH" not in f7.upper():
                fails.append("Sheet1 phải đếm theo nguyên token IP (SUMPRODUCT+SEARCH)")
            if "'Tổng hợp theo nhóm'!$W$" not in f7:
                fails.append("Sheet1 phải đếm theo cột W (Mức độ tính lại)")
            if f"$G${grp_last}" not in f7:
                fails.append(f"Sheet1 phải dừng đúng dòng nhóm cuối ({grp_last}), không quét thừa")

        if "Tổng hợp theo nhóm" in wb.sheetnames:
            ws = wb["Tổng hợp theo nhóm"]
            hdr = [ws.cell(6, c).value for c in range(1, ws.max_column + 1)]
            if "Ảnh hưởng" not in hdr:
                fails.append("sheet nhóm thiếu cột 'Ảnh hưởng'")
            if not ws.protection.sheet:
                fails.append("sheet nhóm chưa protect")
            if ws.cell(7, 25).protection.locked:
                fails.append("cột 'Ảnh hưởng' phải được mở khoá")
            if not ws.cell(7, 3).protection.locked:
                fails.append("cột 'Mức độ' (gốc) phải bị khoá")
            f20 = str(ws.cell(7, 20).value or "")
            if "$2000" in f20:
                fails.append("công thức nhóm còn chặn cứng dòng 2000 (R_MAX)")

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
            # cột công thức phải BỊ KHOÁ, cột dropdown phải MỞ
            for col, want_locked, label in ((22, False, "V (AV)"), (29, False, "AC (A)"),
                                            (30, True, "AD (Điểm CVSS)"),
                                            (31, True, "AE (Mức CVSS)"),
                                            (32, False, "AF (Exposure)")):
                got = ws.cell(7, col).protection.locked
                if got != want_locked:
                    fails.append(f"cột {label}: locked={got}, cần {want_locked}")
            # công thức Impact phải là v3.1 (0.9731) khi config cvss_version=3.1
            f_impact = str(ws.cell(7, 41).value or "")
            if "0.9731" not in f_impact:
                fails.append("công thức Impact chưa theo CVSS v3.1 (thiếu 0.9731)")
            if 'SEARCH("CVSS:3.0"' not in f_impact:
                fails.append("Impact phải rẽ nhánh theo CVSS:3.0 trước (khớp version_of)")

    # 5. Master
    mp = x / f"{PROJ}_Master.xlsx"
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

    # 7. Đồng bộ review Excel → ctx (report_level / priority / exposure / risk)
    if vp.exists():
        sys.path.insert(0, str(ROOT))
        from ncs import config, pipeline, va_read  # noqa: E402
        config.load(ROOT / "Assets" / "config" / "ncs_config.json")
        config.apply()
        data = va_read.read(vp)
        if not data.get("groups"):
            fails.append("va_read không đọc được nhóm nào từ _VA.xlsx")
        else:
            ctx = {"groups": [{"code": c, "severity": "Nghiêm trọng"} for c in data["groups"]]}
            pipeline.apply_va_edits(ctx, vp)
            for g in ctx["groups"]:
                rec = data["groups"][g["code"]]
                if rec.get("report") and g.get("report_level") != rec["report"]:
                    fails.append(f"{g['code']}: report_level không đồng bộ từ Excel")
                if rec.get("priority") and g.get("priority") != rec["priority"]:
                    fails.append(f"{g['code']}: priority không đồng bộ từ Excel")
                if rec.get("exposure") and g.get("exposure") != rec["exposure"]:
                    fails.append(f"{g['code']}: exposure không đồng bộ từ Excel")

    shutil.rmtree(out, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — 2 bước + cấu trúc workbook + đồng bộ review OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
