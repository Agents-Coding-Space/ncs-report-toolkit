"""Test xuất & nhập ngược file Review Audit (*_Audit_Review.xlsx) — chạy OFFLINE.

    python tests/test_audit_review.py
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIXTURE = ROOT / "tests" / "fixtures" / "fixture_small.nessus"
MASTER = ROOT / "Assets" / "Master.xlsx"
PROJ = "fixture_small"


def run(script: str, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run([PY, script, *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_au_rev_"))
    fails: list[str] = []
    try:
        out = tmp / "outputs"
        # 1. Chạy parse_nessus tạo bộ *_Audit.xlsx
        p = run("parse_nessus.py", "--nessus", str(FIXTURE), "--name", PROJ,
                "--master", str(MASTER), "--out", str(out), "--overwrite")
        if p.returncode != 0:
            fails.append(f"parse_nessus rc={p.returncode}\n{p.stdout}\n{p.stderr}")
            return 1

        sys_dir = out / PROJ
        rev_path = sys_dir / f"{PROJ}_Audit_Review.xlsx"

        # 2. Xuất mặc định (không --include-failed): không được lọt Đạt / Không đạt
        p = run("export_audit_review.py", "--dir", str(out), "--system", PROJ)
        if p.returncode != 0 or not rev_path.is_file():
            fails.append(f"export_audit_review rc={p.returncode}\n{p.stdout}\n{p.stderr}")
            return 1

        wb = load_workbook(rev_path, data_only=False)
        for need in ("Tổng hợp", "Gộp theo tiêu chí", "Chi tiết từng máy"):
            if need not in wb.sheetnames:
                fails.append(f"Review thiếu sheet '{need}'")
        if "Tổng hợp" in wb.sheetnames:
            wss = wb["Tổng hợp"]
            if str(wss["E7"].value or "") != "=SUM(E8:E9)":
                fails.append(f"Tổng hợp E7 phải =SUM(E8:E9), có {wss['E7'].value!r}")
            e8 = str(wss["E8"].value or "")
            if "COUNTIFS(" not in e8.upper() or "Chi tiết từng máy" not in e8:
                fails.append(f"Tổng hợp E8 phải dùng COUNTIFS trỏ Chi tiết từng máy: {e8!r}")

        if "Chi tiết từng máy" in wb.sheetnames:
            wsd = wb["Chi tiết từng máy"]
            statuses = {str(wsd.cell(r, 9).value or "") for r in range(7, wsd.max_row + 1) if wsd.cell(r, 5).value}
            for banned in ("Đạt", "Không đạt"):
                if banned in statuses:
                    fails.append(f"Review mặc định không được chứa trạng thái '{banned}': {statuses}")
            dv_m = next((d for d in wsd.data_validations.dataValidation if "M7:" in str(d.sqref)), None)
            if dv_m is None or "Cảnh báo" not in str(dv_m.formula1 or ""):
                fails.append("Chi tiết từng máy thiếu dropdown ở cột M hoặc thiếu 'Cảnh báo'")

        if "Gộp theo tiêu chí" in wb.sheetnames:
            wsg = wb["Gộp theo tiêu chí"]
            dv_l = next((d for d in wsg.data_validations.dataValidation if "L7:" in str(d.sqref)), None)
            if dv_l is None or "Cảnh báo" not in str(dv_l.formula1 or ""):
                fails.append("Gộp theo tiêu chí thiếu dropdown ở cột L hoặc thiếu 'Cảnh báo'")
        wb.close()

        # Kiểm tra mọi <dxf> có patternFill solid đều đủ bgColor
        with zipfile.ZipFile(rev_path) as zf:
            styles_root = ET.fromstring(zf.read("xl/styles.xml"))
        ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        for idx, dxf in enumerate(styles_root.findall(".//x:dxfs/x:dxf", ns)):
            pf = dxf.find(".//x:patternFill[@patternType='solid']", ns)
            if pf is not None:
                bg = pf.find("x:bgColor", ns)
                rgb = bg.get("rgb", "") if bg is not None else ""
                if not rgb or rgb == "00000000":
                    fails.append(f"Audit_Review xl/styles.xml dxf[{idx}] thiếu bgColor")

        # 3. Kiểm tra --include-failed: thêm 'Không đạt', vẫn loại 'Đạt'
        rev_inc = tmp / "inc_failed.xlsx"
        pi = run("export_audit_review.py", "--dir", str(out), "--system", PROJ,
                 "--include-failed", "--out", str(rev_inc))
        if pi.returncode != 0 or not rev_inc.is_file():
            fails.append(f"--include-failed rc={pi.returncode}\n{pi.stdout}\n{pi.stderr}")
        else:
            wbi = load_workbook(rev_inc, data_only=False)
            wsdi = wbi["Chi tiết từng máy"]
            st_i = {str(wsdi.cell(r, 9).value or "") for r in range(7, wsdi.max_row + 1) if wsdi.cell(r, 5).value}
            wbi.close()
            if "Không đạt" not in st_i or "Đạt" in st_i:
                fails.append(f"--include-failed lọc sai trạng thái: {st_i}")

        # 3b. Trạng thái 'Cảnh báo' trong *_Audit.xlsx được export_audit_review trích xuất mặc định
        lnx_audit = next(sys_dir.rglob("*10.0.0.1*_Audit.xlsx"))
        wbl = load_workbook(lnx_audit)
        wsl = wbl["Checklist"]
        caution_code = str(wsl.cell(7, 2).value or "")
        wsl.cell(7, 8, "Cảnh báo")
        wbl.save(lnx_audit)
        wbl.close()
        rev_caution = tmp / "caution_rev.xlsx"
        pcau = run("export_audit_review.py", "--dir", str(out), "--system", PROJ, "--out", str(rev_caution))
        if pcau.returncode != 0 or not rev_caution.is_file():
            fails.append(f"export với Cảnh báo rc={pcau.returncode}\n{pcau.stdout}\n{pcau.stderr}")
        else:
            wbc = load_workbook(rev_caution, data_only=False)
            wsdc = wbc["Chi tiết từng máy"]
            found_caution = any(
                str(wsdc.cell(r, 3).value or "") == "10.0.0.1"
                and str(wsdc.cell(r, 5).value or "") == caution_code
                and str(wsdc.cell(r, 9).value or "") == "Cảnh báo"
                for r in range(7, wsdc.max_row + 1)
            )
            wbc.close()
            if not found_caution:
                fails.append(f"export_audit_review không trích xuất mặc định trạng thái 'Cảnh báo' cho {caution_code}")

        # 4. Điền Review trên Gộp theo tiêu chí + override ở Chi tiết từng máy → --apply → generate_report
        wb = load_workbook(rev_path)
        wsg = wb["Gộp theo tiêu chí"]
        # Chọn 2 mã đầu của WIN (hoặc mã đầu bất kỳ) trong sheet Gộp → 'Đạt'
        win_codes = []
        for r in range(7, wsg.max_row + 1):
            if str(wsg.cell(r, 2).value or "") == "WIN":
                code = str(wsg.cell(r, 3).value or "")
                win_codes.append((r, code))
                if len(win_codes) == 2:
                    break
        if len(win_codes) < 2:
            fails.append("Fixture WIN cần >= 2 dòng chưa đánh giá để test --apply")
        else:
            r_grp1, code_grp1 = win_codes[0]
            r_grp2, code_grp2 = win_codes[1]
            wsg.cell(r_grp1, 12, "Đạt")
            wsg.cell(r_grp1, 13, "Đã kiểm tra cấu hình thực tế")
            wsg.cell(r_grp1, 15, "Khuyến nghị gộp từ Review")
            wsg.cell(r_grp2, 12, "Đạt")
            wsg.cell(r_grp2, 15, "Khuyến nghị nhóm bị ghi đè")
            # Override code_grp2 riêng cho máy 10.0.0.2 ở Chi tiết từng máy → 'Cảnh báo' + khuyến nghị riêng
            wsd = wb["Chi tiết từng máy"]
            ov_done = False
            for r in range(7, wsd.max_row + 1):
                if str(wsd.cell(r, 3).value or "") == "10.0.0.2" \
                        and str(wsd.cell(r, 5).value or "") == code_grp2:
                    wsd.cell(r, 13, "Cảnh báo")
                    wsd.cell(r, 14, "Ngoại lệ máy 10.0.0.2")
                    wsd.cell(r, 15, "Đã duyệt ngoại lệ")
                    wsd.cell(r, 16, "Khuyến nghị riêng máy 10.0.0.2")
                    ov_done = True
                    break
            if not ov_done:
                fails.append(f"Không tìm thấy ({code_grp2}, 10.0.0.2) trong Chi tiết từng máy")
            wb.save(rev_path)
            wb.close()

            pa = run("export_audit_review.py", "--dir", str(out), "--system", PROJ,
                     "--apply", str(rev_path))
            if pa.returncode != 0:
                fails.append(f"--apply rc={pa.returncode}\n{pa.stdout}\n{pa.stderr}")
            else:
                win_audit = next(sys_dir.rglob("*10.0.0.2*_Audit.xlsx"))
                wba = load_workbook(win_audit, data_only=False)
                wsc = wba["Checklist"]
                res_map = {str(wsc.cell(r, 2).value or ""): (
                    str(wsc.cell(r, 8).value or ""),
                    str(wsc.cell(r, 9).value or ""),
                    str(wsc.cell(r, 10).value or ""),
                    str(wsc.cell(r, 11).value or ""),
                ) for r in range(7, wsc.max_row + 1)}
                got1 = res_map.get(code_grp1, ("", "", "", ""))
                if got1[0] != "Đạt" or got1[3] != "Khuyến nghị gộp từ Review":
                    fails.append(f"--apply không áp từ sheet Gộp cho {code_grp1}: {got1}")
                got2 = res_map.get(code_grp2, ("", "", "", ""))
                if got2[0] != "Cảnh báo" or "Ngoại lệ máy 10.0.0.2" not in got2[1] \
                        or got2[2] != "Đã duyệt ngoại lệ" \
                        or got2[3] != "Khuyến nghị riêng máy 10.0.0.2":
                    fails.append(f"--apply không ưu tiên Chi tiết từng máy cho {code_grp2}: {got2}")
                # Bảo toàn công thức Summary và dropdown Checklist
                if "COUNTIFS(" not in str(wba["Summary"]["G8"].value or "").upper():
                    fails.append("--apply làm hỏng công thức Summary")
                if len(wsc.data_validations.dataValidation) != 3:
                    fails.append("--apply làm mất dropdown Checklist")
                wba.close()

                # Chạy generate_report và kiểm tra Pass=1 (code_grp1), Chưa đánh giá tăng cho Cảnh báo (code_grp2)
                pg = run("generate_report.py", "--out", str(out), "--system", PROJ,
                         "--master", str(MASTER), "--no-pdf")
                if pg.returncode != 0:
                    fails.append(f"generate_report sau --apply rc={pg.returncode}\n{pg.stdout}\n{pg.stderr}")
                else:
                    wbm = load_workbook(sys_dir / f"{PROJ}_Master.xlsx", data_only=True)
                    master_row = next(r for r in wbm["Audit"].iter_rows(min_row=3, values_only=True)
                                      if r[2] == "10.0.0.2")
                    wbm.close()
                    if master_row[6] != 1:
                        fails.append(f"Master Audit sau --apply sai (cần Pass=1): {master_row[6:10]}")

                    doc = Document(str(sys_dir / f"{PROJ}_Report.docx"))
                    t22 = next(t for t in doc.tables
                               if "Thiết bị / Máy chủ" in " ".join(c.text or "" for c in t.rows[0].cells))
                    row_win = next(r.cells for r in t22.rows[2:]
                                   if r.cells[1].text.strip().endswith("/ 10.0.0.2"))
                    if int(row_win[5].text.strip()) != 1:
                        fails.append(f"DOCX Bảng 2.2 máy 10.0.0.2 phải có Pass=1, có {row_win[5].text!r}")
                    # Khuyến nghị riêng của code_grp2 (trạng thái Cảnh báo) lên Phụ lục Word
                    app_rows = [r for t in doc.tables for r in t.rows if len(r.cells) >= 5]
                    hit_rec = any("Khuyến nghị riêng máy 10.0.0.2" in (r.cells[4].text or "")
                                  and "Cảnh báo" in (r.cells[2].text or "")
                                  for r in app_rows)
                    if not hit_rec:
                        fails.append("DOCX Phụ lục không hiển thị trạng thái 'Cảnh báo' + khuyến nghị riêng sau --apply")

                    # 5. Tự giải mã token ẩn danh khi --apply & generate_report (--no-unmask)
                    import json as _json
                    map_dir = tmp / "Masked" / ".maps"
                    map_dir.mkdir(parents=True)
                    (map_dir / f"{PROJ}_secret_map.json").write_text(_json.dumps({
                        "version": 1,
                        "counters": {"ip": 46, "host": 3},
                        "forward": {"10.1.144.46": "192.0.2.46", "WIN-APP03": "HOST-03"},
                        "reverse": {"192.0.2.46": "10.1.144.46", "HOST-03": "WIN-APP03"},
                        "categories": {"10.1.144.46": "ip", "WIN-APP03": "host"},
                    }, ensure_ascii=False, indent=2), encoding="utf-8")

                    # test_export_audit_review_apply_auto_unmask: dán token giả vào Review rồi --apply
                    wbm_r = load_workbook(rev_path)
                    ws_dr = wbm_r["Chi tiết từng máy"]
                    for rr in range(7, ws_dr.max_row + 1):
                        if str(ws_dr.cell(rr, 3).value or "") == "10.0.0.2" \
                                and str(ws_dr.cell(rr, 5).value or "") == code_grp2:
                            ws_dr.cell(rr, 16, "Đồng bộ chính sách từ HOST-03 (192.0.2.46)")
                            break
                    wbm_r.save(rev_path)
                    wbm_r.close()
                    pa_um = run("export_audit_review.py", "--dir", str(out), "--system", PROJ,
                                "--apply", str(rev_path))
                    if pa_um.returncode != 0 or "Tự động giải mã" not in (pa_um.stdout or ""):
                        fails.append(f"--apply auto-unmask sai rc={pa_um.returncode}\n{pa_um.stdout}\n{pa_um.stderr}")
                    wbrev_after = load_workbook(rev_path, data_only=True)
                    ws_dra = wbrev_after["Chi tiết từng máy"]
                    rev_rec_after = next((str(ws_dra.cell(rr, 16).value or "")
                                          for rr in range(7, ws_dra.max_row + 1)
                                          if str(ws_dra.cell(rr, 3).value or "") == "10.0.0.2"
                                          and str(ws_dra.cell(rr, 5).value or "") == code_grp2), "")
                    wbrev_after.close()
                    if "WIN-APP03" not in rev_rec_after or "10.1.144.46" not in rev_rec_after \
                            or "HOST-03" in rev_rec_after or "192.0.2.46" in rev_rec_after:
                        fails.append(f"Audit_Review sau --apply chưa giải mã sạch: {rev_rec_after!r}")

                    # Dán tiếp token giả thẳng vào *_Audit.xlsx để test generate_report --no-unmask và mặc định
                    wba2 = load_workbook(win_audit)
                    wsc2 = wba2["Checklist"]
                    for rr in range(7, wsc2.max_row + 1):
                        if str(wsc2.cell(rr, 2).value or "") == code_grp2:
                            wsc2.cell(rr, 11, "Kết nối trực tiếp tới HOST-03 / 192.0.2.46")
                            break
                    wba2.save(win_audit)
                    wba2.close()

                    p_noum = run("generate_report.py", "--out", str(out), "--system", PROJ,
                                 "--master", str(MASTER), "--no-pdf", "--no-unmask")
                    if p_noum.returncode != 0 or "192.0.2.46" not in (p_noum.stdout or ""):
                        fails.append(f"generate_report --no-unmask phải cảnh báo token giả: {p_noum.stdout!r}")
                    wba_chk1 = load_workbook(win_audit, data_only=False)
                    still_fake = next((str(wba_chk1["Checklist"].cell(rr, 11).value or "")
                                       for rr in range(7, wba_chk1["Checklist"].max_row + 1)
                                       if str(wba_chk1["Checklist"].cell(rr, 2).value or "") == code_grp2), "")
                    wba_chk1.close()
                    if "192.0.2.46" not in still_fake:
                        fails.append("--no-unmask vẫn sửa nhầm file *_Audit.xlsx")

                    p_um = run("generate_report.py", "--out", str(out), "--system", PROJ,
                               "--master", str(MASTER), "--no-pdf")
                    if p_um.returncode != 0 or "Tự động giải mã" not in (p_um.stdout or ""):
                        fails.append(f"generate_report auto-unmask sai rc={p_um.returncode}\n{p_um.stdout}\n{p_um.stderr}")
                    doc_um = Document(str(sys_dir / f"{PROJ}_Report.docx"))
                    doc_all_txt = "\n".join(c.text or "" for t in doc_um.tables for r in t.rows for c in r.cells)
                    if "192.0.2.46" in doc_all_txt or "HOST-03" in doc_all_txt:
                        fails.append("DOCX sau generate_report auto-unmask vẫn còn token giả")
                    if "10.1.144.46" not in doc_all_txt or "WIN-APP03" not in doc_all_txt:
                        fails.append("DOCX sau generate_report auto-unmask thiếu dữ liệu thật (WIN-APP03 / 10.1.144.46)")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — xuất Review 3 sheet (dxf bgColor + COUNTIFS/SUM) · lọc trạng thái · "
          "--apply (ưu tiên Chi tiết > Gộp) → Master & DOCX OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
