"""Smoke test 2 bước — chạy OFFLINE bằng fixture nhỏ trong tests/fixtures/.

    python tests/test_smoke.py

Kiểm tra:
  1. Cấu trúc output theo từng máy: <Host>-<IP>/<Host>-<IP>_{VA,Audit}.xlsx + Master ở gốc.
  2. Mã MC-xx nhất quán giữa các máy (cùng lỗ hổng gốc → cùng mã).
  3. _Audit.xlsx: GroupIdx (P) + INDEX/MATCH + COUNTIFS tự nhận nhóm thêm vào.
  4. Không còn hardcode khi Master trống (TCVN 11930:2017, Nessus Professional,
     "Hợp đồng giữa Khách hàng và NCS", "Không có ngoại lệ").
  5. Đồng bộ review Excel → ctx (report/priority/exposure) + gộp worst qua nhiều máy.
"""
from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIXTURE = ROOT / "tests" / "fixtures" / "fixture_small.nessus"
PROJ = "fixture_small"
CHECK_SPAN = 300          # Summary/Tổng hợp nhóm phải phủ tới dòng dự phòng này

HARDCODE = ["TCVN 11930:2017", "Nessus Professional",
            "Hợp đồng giữa Khách hàng và NCS", "Không có ngoại lệ"]


def run(script: str, *args) -> subprocess.CompletedProcess:
    return subprocess.run([PY, script, *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def main() -> int:
    out = Path(tempfile.mkdtemp(prefix="ncs_test_"))
    fails: list[str] = []
    if not FIXTURE.exists():
        print(f"FAIL — thiếu fixture {FIXTURE}")
        return 1

    MASTER = ROOT / "Assets" / "Master.xlsx"

    # 1. QA-only
    p = run("parse_nessus.py", "--nessus", str(FIXTURE), "--name", PROJ,
            "--master", str(MASTER), "--out", str(out), "--qa-only")
    if p.returncode != 0:
        fails.append(f"qa-only rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if "0 FAIL" not in (p.stdout or ""):
        fails.append("qa-only: có FAIL\n" + (p.stdout or ""))

    # 2. Bước 1 — parse
    p = run("parse_nessus.py", "--nessus", str(FIXTURE), "--name", PROJ,
            "--master", str(MASTER), "--out", str(out), "--overwrite")
    if p.returncode != 0:
        fails.append(f"parse rc={p.returncode}\n{p.stdout}\n{p.stderr}")

    d = out / PROJ
    x = d / "xlsx"
    va_files = sorted(x.glob("*/*_VA.xlsx"))
    au_files = sorted(x.glob("*/*_Audit.xlsx"))
    if len(va_files) < 2:
        fails.append(f"cần >=2 thư mục máy có _VA.xlsx, có {len(va_files)}")
    if len(au_files) != len(va_files):
        fails.append(f"_Audit.xlsx ({len(au_files)}) != _VA.xlsx ({len(va_files)})")
    for f in va_files + au_files:
        if f.stat().st_size < 1000:
            fails.append(f"file rỗng: {f.relative_to(x)}")
        if not f.parent.name.endswith(f.stem.split("_")[-2] if False else ""):
            pass
    # tên thư mục phải là <Hostname>-<IP>
    for f in va_files:
        if "-" not in f.parent.name:
            fails.append(f"thư mục máy phải dạng <Hostname>-<IP>: {f.parent.name}")
    if not (x / f"{PROJ}_Master.xlsx").exists():
        fails.append(f"thiếu Master ở gốc: {PROJ}_Master.xlsx")
    if list(x.glob(f"{PROJ}_VA.xlsx")):
        fails.append("không được còn _VA.xlsx tổng hợp ở gốc xlsx/")

    # 3. Bước 2 — report (không PDF để chạy headless)
    p = run("generate_report.py", "--out", str(out), "--system", PROJ,
            "--master", str(MASTER), "--nessus", str(FIXTURE), "--no-pdf")
    if p.returncode != 0:
        fails.append(f"report rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    docx = d / f"{PROJ}_Report.docx"
    if not docx.exists() or docx.stat().st_size < 1000:
        fails.append(f"thiếu/rỗng: {docx.name}")

    import openpyxl
    from openpyxl.utils import get_column_letter

    def _check_cf_bgcolor(wb_obj, tag: str) -> None:
        for sname in wb_obj.sheetnames:
            w = wb_obj[sname]
            for cf in w.conditional_formatting:
                for rule in cf.rules:
                    dxf = getattr(rule, "dxf", None)
                    fl = getattr(dxf, "fill", None) if dxf else None
                    if fl and fl.fill_type == "solid":
                        bg = getattr(fl.bgColor, "rgb", None) if fl.bgColor else None
                        if not bg or str(bg) == "00000000":
                            fails.append(f"{tag}/{sname}: CF fill thiếu bgColor ({cf.sqref})")

    # 4. Cấu trúc _VA.xlsx + mã MC-xx nhất quán
    codes_by_host: dict[str, set[str]] = {}
    for vp in va_files:
        wb = openpyxl.load_workbook(str(vp))
        need = ["Thông tin chung", "Tổng hợp theo nhóm", "Chi tiết lỗ hổng", "_CVSS"]
        for s in need:
            if s not in wb.sheetnames:
                fails.append(f"{vp.parent.name}: VA thiếu sheet '{s}'")
        if "_CVSS" in wb.sheetnames:
            wsc = wb["_CVSS"]
            if wsc.sheet_state != "visible":
                fails.append(f"_CVSS phải visible, có {wsc.sheet_state!r}")
            if not wsc.protection.sheet:
                fails.append("_CVSS phải bật protection.sheet=True để chống sửa nhầm")
            if (wsc["A4"].value, wsc["B4"].value, wsc["D4"].value, wsc["E4"].value,
                    wsc["D10"].value, wsc["G16"].value, wsc["L16"].value, wsc["M17"].value) != (
                    "AV:N", 0.85, 9.0, "Nghiêm trọng", "Cao",
                    "Mức CVSS \\ Exposure", "Mức độ", "P1"):
                fails.append("_CVSS bị lệch tọa độ bảng tra cứu cũ A1:M21")
            guide_txt = " ".join(str(wsc.cell(r, c).value or "")
                                 for r in range(24, wsc.max_row + 1) for c in (1, 3, 6, 8))
            for grp_tok in ("AV", "AC", "PR", "UI", "S", "C / I / A"):
                if grp_tok not in guide_txt:
                    fails.append(f"_CVSS thiếu bảng hướng dẫn nhóm '{grp_tok}'")

        grp_last = 6
        codes = set()
        if "Tổng hợp theo nhóm" in wb.sheetnames:
            wsg = wb["Tổng hợp theo nhóm"]
            for r in range(7, wsg.max_row + 1):
                if wsg.cell(r, 2).value:
                    grp_last = r
                    codes.add(str(wsg.cell(r, 2).value))
            hdr = [wsg.cell(6, c).value for c in range(1, wsg.max_column + 1)]
            if len(hdr) != 22:
                fails.append(f"sheet nhóm phải có đúng 22 cột (A..V), có {len(hdr)}")
            for rm_h in ("Mức độ (báo cáo)", "Plugin tiêu biểu", "Rủi ro thực tế sau review"):
                if rm_h in hdr:
                    fails.append(f"sheet nhóm vẫn còn cột thừa '{rm_h}'")
            for need_h in ("Mức độ (Nessus)", "Điểm CVSS sau review",
                           "Khả năng khai thác thực tế", "Mức độ sau review",
                           "Ưu tiên khắc phục", "Ảnh hưởng"):
                if need_h not in hdr:
                    fails.append(f"sheet nhóm thiếu cột '{need_h}'")
            if not wsg.protection.sheet:
                fails.append("sheet nhóm chưa protect")
            if wsg.cell(7, 22).protection.locked:
                fails.append("cột 'Ảnh hưởng' (V) phải được mở khoá")
            if not wsg.cell(7, 3).protection.locked:
                fails.append("cột 'Mức độ (Nessus)' (C) phải khoá (tĩnh)")
            for fcol in (18, 19, 20, 21):
                fval = str(wsg.cell(7, fcol).value or "")
                if not fval.startswith("="):
                    fails.append(f"sheet nhóm cột {get_column_letter(fcol)} phải là công thức")
                if any(err in fval for err in ("#REF!", "#NAME?", "#VALUE!")):
                    fails.append(f"sheet nhóm cột {get_column_letter(fcol)} lỗi công thức: {fval}")
            if len(wsg.conditional_formatting) < 2:
                fails.append("sheet nhóm thiếu conditional formatting cho C/T")
            tall = [r for r in range(7, wsg.max_row + 1)
                    if (wsg.row_dimensions[r].height or 0) > 50]
            if tall:
                fails.append(f"sheet nhóm còn dòng cao > 50pt: {tall[:5]}")
            if "$2000" in str(wsg.cell(7, 18).value or ""):
                fails.append("công thức nhóm còn chặn cứng dòng 2000")
        codes_by_host[vp.parent.name] = codes

        if "Thông tin chung" in wb.sheetnames:
            ws = wb["Thông tin chung"]
            f7 = str(ws.cell(7, 7).value or "")
            if "COUNTIFS" in f7.upper():
                fails.append("Sheet1 còn COUNTIFS wildcard (đếm sai IP .1 vs .10)")
            if "SUMPRODUCT" not in f7.upper() or "SEARCH" not in f7.upper():
                fails.append("Sheet1 phải đếm theo nguyên token IP (SUMPRODUCT+SEARCH)")
            if "'Tổng hợp theo nhóm'!$T$" not in f7:
                fails.append("Sheet1 phải đếm theo cột T (Mức độ sau review)")
            if f"$F${grp_last}" not in f7:
                fails.append(f"Sheet1 phải trỏ IP cột F và dừng đúng dòng nhóm cuối ({grp_last})")
            for r_info in range(7, ws.max_row + 1):
                if ws.cell(r_info, 2).value and str(ws.cell(r_info, 12).value or "").strip():
                    fails.append(f"VA/Thông tin chung dòng {r_info} cột Ghi chú phải trống mặc định")

        if "Chi tiết lỗ hổng" in wb.sheetnames:
            ws = wb["Chi tiết lỗ hổng"]
            det_hdr = [ws.cell(6, c).value for c in range(1, ws.max_column + 1)]
            if len(det_hdr) != 41:
                fails.append(f"sheet chi tiết phải có 30 hiển thị + 11 helper = 41 cột, có {len(det_hdr)}")
            for rm_h in ("Khả năng khai thác (gốc)", "Rủi ro thực tế", "Mức độ (báo cáo)",
                         "Ưu tiên", "Rủi ro thực tế sau review"):
                if rm_h in det_hdr[:30]:
                    fails.append(f"sheet chi tiết vẫn còn cột thừa '{rm_h}'")
            for need_h in ("Mức CVSS", "Điểm CVSS sau review", "Mức CVSS sau review",
                           "Khả năng khai thác thực tế", "Mức độ sau review", "Ưu tiên khắc phục"):
                if need_h not in det_hdr[:30]:
                    fails.append(f"sheet chi tiết thiếu cột '{need_h}'")
            if len(ws.data_validations.dataValidation) < 11:
                fails.append(f"cần ít nhất 11 dropdown, có {len(ws.data_validations.dataValidation)}")
            if len(ws.conditional_formatting) < 3:
                fails.append("sheet chi tiết thiếu conditional formatting K/AA/AC")
            tall = [r for r in range(7, ws.max_row + 1)
                    if (ws.row_dimensions[r].height or 0) > 50]
            if tall:
                fails.append(f"sheet chi tiết còn dòng cao > 50pt: {tall[:5]}")
            for col in (31, 40, 41):
                if not ws.column_dimensions[get_column_letter(col)].hidden:
                    fails.append(f"cột helper {col} phải ẩn")
            for col in (26, 27, 29, 30, 39):
                fval = str(ws.cell(7, col).value or "")
                if not fval.startswith("="):
                    fails.append(f"sheet chi tiết cột {get_column_letter(col)} phải là công thức")
                if any(err in fval for err in ("#REF!", "#NAME?", "#VALUE!")):
                    fails.append(f"sheet chi tiết cột {get_column_letter(col)} lỗi công thức: {fval}")
            for col, want_locked, label in ((4, False, "D (Loại xử lý)"),
                                            (11, False, "K (Mức CVSS)"),
                                            (18, False, "R (AV)"), (25, False, "Y (A)"),
                                            (26, True, "Z (Điểm CVSS sau review)"),
                                            (27, True, "AA (Mức CVSS sau review)"),
                                            (28, False, "AB (Khả năng khai thác thực tế)"),
                                            (30, True, "AD (Ưu tiên khắc phục)")):
                got = ws.cell(7, col).protection.locked
                if got != want_locked:
                    fails.append(f"cột {label}: locked={got}, cần {want_locked}")
            f_impact = str(ws.cell(7, 36).value or "")
            if "0.9731" not in f_impact:
                fails.append("công thức Impact chưa theo CVSS v3.1 (thiếu 0.9731)")
            if 'SEARCH("CVSS:3.0"' not in f_impact:
                fails.append("Impact phải rẽ nhánh theo CVSS:3.0 trước (khớp version_of)")

        _check_cf_bgcolor(wb, vp.parent.name)
    # mã MC-xx không được trùng nghĩa khác nhau giữa 2 máy: mỗi mã chỉ thuộc 1 nhóm gốc
    if len(codes_by_host) >= 2:
        all_codes = [c for s in codes_by_host.values() for c in s]
        if len(all_codes) != len(set(all_codes)):
            dup = sorted({c for c in all_codes if all_codes.count(c) > 1})
            fails.append(f"mã MC-xx bị dùng lại ở nhiều máy: {dup}")

    # 5. _Audit.xlsx: Summary ngang + GroupIdx + INDEX/MATCH + COUNTIFS
    for ap in au_files:
        wb = openpyxl.load_workbook(str(ap))
        for s in ("Summary", "Checklist", "Tổng hợp nhóm", "Đối soát mã"):
            if s not in wb.sheetnames:
                fails.append(f"{ap.parent.name}: Audit thiếu sheet '{s}'")
        if "Summary" in wb.sheetnames:
            ws = wb["Summary"]
            hdr = [ws.cell(6, c).value for c in range(1, 11)]
            if "Hostname" not in hdr or "IP" not in hdr:
                fails.append(f"Summary phải là bảng ngang (STT|Hostname|IP|…), có {hdr}")
            if "MAC" not in hdr:
                fails.append("Summary thiếu cột MAC")
            if ws.cell(7, 7).value != "Pass":
                fails.append("Summary phải có header con Pass/Failed/N/A/Chưa đánh giá")
            f = str(ws.cell(8, 7).value or "")
            if "COUNTIFS" not in f.upper() or "Checklist!" not in f:
                fails.append("Summary phải đếm bằng COUNTIFS trên sheet Checklist")
            if f"$C${CHECK_SPAN}" not in f:
                fails.append(f"Summary phải dùng span dự phòng tới dòng {CHECK_SPAN} "
                             f"(thêm tiêu chí mới vẫn tự nhảy): {f[:90]}")
            if any(str(ws.cell(r, 2).value or "").strip() == "Tổng cộng"
                   for r in range(8, ws.max_row + 1)):
                fails.append("Summary của file 1 máy không được có dòng 'Tổng cộng'")
        if "Checklist" in wb.sheetnames:
            ws = wb["Checklist"]
            if str(ws.cell(6, 16).value or "") != "GroupIdx":
                fails.append("Checklist thiếu cột P 'GroupIdx'")
            f7 = str(ws.cell(7, 16).value or "")
            if "COUNTIF($C$7:$C7" not in f7 or "MAX($P$6:$P6)+1" not in f7:
                fails.append(f"công thức GroupIdx sai: {f7[:90]}")
            if not str(ws.cell(300, 16).value or "").startswith("="):
                fails.append("GroupIdx phải mở rộng tới ít nhất dòng 300")
            dvs = ws.data_validations.dataValidation
            if len(dvs) != 3:
                fails.append(f"Checklist cần 3 dropdown (E/H/O), có {len(dvs)}")
            for want in ("Nghiêm trọng", "Đạt", "Chưa đánh giá", "Automated"):
                if not any(want in (dv.formula1 or "") for dv in dvs):
                    fails.append(f"Checklist thiếu dropdown '{want}'")
            cf_e = [r for cf in ws.conditional_formatting if str(cf.sqref).startswith("E7:")
                    for r in cf.rules]
            cf_h = [r for cf in ws.conditional_formatting if str(cf.sqref).startswith("H7:")
                    for r in cf.rules]
            if len(cf_e) < 4:
                fails.append(f"Checklist thiếu Conditional Formatting cột E (mức độ rủi ro), có {len(cf_e)}")
            h_formulas = " ".join(f for r in cf_h for f in (r.formula or []))
            for status_lbl in ("Đạt", "Không đạt", "Lỗi thực thi",
                               "Cần kiểm tra thủ công", "Không áp dụng", "Chưa đánh giá"):
                if f'"{status_lbl}"' not in h_formulas:
                    fails.append(f"Checklist thiếu CF cột H cho trạng thái '{status_lbl}'")
            if "$C7<>\"\"" not in h_formulas:
                fails.append("Checklist thiếu CF cột H nhắc ô trống ($C7<>\"\")")
            with zipfile.ZipFile(ap) as zf:
                styles_root = ET.fromstring(zf.read("xl/styles.xml"))
            ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            for idx_dxf, dxf in enumerate(styles_root.findall(".//x:dxfs/x:dxf", ns)):
                pf = dxf.find(".//x:patternFill[@patternType='solid']", ns)
                if pf is None:
                    continue
                bg = pf.find("x:bgColor", ns)
                rgb = bg.get("rgb", "") if bg is not None else ""
                if not rgb or rgb == "00000000":
                    fails.append(f"{ap.parent.name}: xl/styles.xml dxf[{idx_dxf}] thiếu bgColor")
            if not ws.column_dimensions["P"].hidden:
                fails.append("cột P (GroupIdx) phải ẩn")
            hdr17 = [ws.cell(6, c).value for c in range(1, 17)]
            for need in ("CIS ID", "Hình thức"):
                if need not in hdr17:
                    fails.append(f"Checklist thiếu cột '{need}' (PART 3)")
            for banned in ("Hostname", "IP"):
                if banned in hdr17:
                    fails.append(f"Checklist không được có cột '{banned}' (1 file / 1 máy)")
            tall = [r for r in range(7, ws.max_row + 1)
                    if (ws.row_dimensions[r].height or 0) > 50]
            if tall:
                fails.append(f"Checklist còn dòng cao > 50pt: {tall[:5]}")
            for r_ck in range(7, ws.max_row + 1):
                res_v = str(ws.cell(r_ck, 8).value or "").strip()
                if res_v in ("Đạt", "Không đạt") and str(ws.cell(r_ck, 10).value or "").strip():
                    fails.append(f"{ap.parent.name}/Checklist dòng {r_ck} ({res_v}) cột Ghi chú phải trống")
        if "Tổng hợp nhóm" in wb.sheetnames:
            ws = wb["Tổng hợp nhóm"]
            if str(ws.cell(7, 2).value or "").strip() != "Tổng cộng":
                fails.append("Tổng hợp nhóm phải đặt dòng 'Tổng cộng' ở dòng 7")
            else:
                for c in range(3, 8):
                    col_l = get_column_letter(c)
                    if f"SUM({col_l}8:{col_l}57)" not in str(ws.cell(7, c).value or ""):
                        fails.append(f"Tổng hợp nhóm cột {col_l}7 phải là SUM({col_l}8:{col_l}57)")
                h7 = str(ws.cell(7, 8).value or "")
                if "SUM(" in h7.upper():
                    fails.append(f"cột H 'Tỉ lệ Pass' không được cộng dồn %: {h7[:90]}")
                if "$D7/($C7-$F7)" not in h7:
                    fails.append(f"cột H7 phải = D7/(C7-F7) (Đạt/(Tổng-Không áp dụng)): {h7[:90]}")
            b8 = str(ws.cell(8, 2).value or "")
            if "INDEX(" not in b8 or "MATCH(ROW()-7" not in b8:
                fails.append(f"Tổng hợp nhóm phải dùng INDEX/MATCH(ROW()-7): {b8[:90]}")
            c8 = str(ws.cell(8, 3).value or "")
            if "COUNTIF(" not in c8:
                fails.append("Tổng hợp nhóm phải đếm bằng COUNTIF")
            d8 = str(ws.cell(8, 4).value or "")
            if "COUNTIFS(" not in d8:
                fails.append("Tổng hợp nhóm phải đếm Pass bằng COUNTIFS")
            if not str(ws.cell(57, 2).value or "").startswith("="):
                fails.append("Tổng hợp nhóm phải mở rộng vùng nhóm động tới dòng 57")
            if ws.cell(8, 2).border and ws.cell(8, 2).border.left and ws.cell(8, 2).border.left.style:
                fails.append("Tổng hợp nhóm dòng 8..57 không được kẻ border tĩnh (dùng CF)")
            if not any("$B8<>\"\"" in "".join(r.formula)
                       for cf in ws.conditional_formatting for r in cf.rules):
                fails.append("Tổng hợp nhóm thiếu CF kẻ viền dòng có tên nhóm ($B8<>\"\")")
        if "Đối soát mã" in wb.sheetnames:
            ws = wb["Đối soát mã"]
            codes_cov = [str(ws.cell(r, 2).value or "") for r in range(7, ws.max_row + 1)
                         if ws.cell(r, 2).value]
            if "lnx" in ap.parent.name.lower() and any(c.startswith("WIN-") for c in codes_cov):
                fails.append(f"{ap.parent.name}: Đối soát mã LNX không được lẫn mã WIN-*")
            if "win" in ap.parent.name.lower() and any(c.startswith("LNX-") for c in codes_cov):
                fails.append(f"{ap.parent.name}: Đối soát mã WIN không được lẫn mã LNX-*")
        _check_cf_bgcolor(wb, ap.parent.name)

    # 6. Master
    mp = x / f"{PROJ}_Master.xlsx"
    if mp.exists():
        wb = openpyxl.load_workbook(str(mp))
        for need in ("VA", "Audit", "VA_Grouped"):
            if need not in wb.sheetnames:
                fails.append(f"Master thiếu sheet {need}")
        if "Audit_Failed_Detail" in wb.sheetnames:
            fails.append("Master không tạo Audit_Failed_Detail khi config tắt (mặc định)")
        _check_cf_bgcolor(wb, "Master")
        if "3. Danh mục tài sản" in wb.sheetnames:
            wsa = wb["3. Danh mục tài sản"]
            for r in range(7, wsa.max_row + 1):
                if str(wsa.cell(r, 2).value or "").strip().lower() == "test" and not wsa.cell(r, 3).value:
                    fails.append(f"Master/2. Danh mục tài sản còn dòng rác 'Test' không có IP ở dòng {r}")
            if wsa.cell(7, 3).value:
                stt_fill = str(wsa.cell(7, 1).fill.fgColor.rgb or "").upper() if wsa.cell(7, 1).fill else ""
                if not stt_fill.endswith("FFEB9C"):
                    fails.append(f"Master STT dòng 7 (thiết bị trong phạm vi báo cáo) phải tô vàng FFEB9C, có {stt_fill}")
            if not any("FFFFC7CE" in str(r.dxf.fill.bgColor.rgb or "")
                       for cf in wsa.conditional_formatting for r in cf.rules
                       if r.dxf and r.dxf.fill and r.dxf.fill.bgColor):
                fails.append("Master/2. Danh mục tài sản thiếu CF tô đỏ nhạt FFFFC7CE cho ô trống")
            dvs_a = {str(d.sqref): d for d in wsa.data_validations.dataValidation}
            for col in ("D", "H", "I", "J", "K", "M"):
                if not any(k.startswith(f"{col}7:") for k in dvs_a):
                    fails.append(f"Master/2. Danh mục tài sản thiếu dropdown cột {col}")
            if not any(k.startswith("K7:") and d.errorStyle == "warning" for k, d in dvs_a.items()):
                fails.append("Master/2. Danh mục tài sản cột K phải dùng errorStyle='warning'")
            for r_a in range(7, wsa.max_row + 1):
                if wsa.cell(r_a, 3).value and str(wsa.cell(r_a, 15).value or "").strip():
                    fails.append(f"Master/2. Danh mục tài sản dòng {r_a} cột Ghi chú phải trống mặc định")
        if "2. Thông tin chung" in wb.sheetnames:
            ws1 = wb["2. Thông tin chung"]
            if not ws1.conditional_formatting:
                fails.append("Master/1. Thông tin khách hàng thiếu CF tô đỏ nhạt ô trống")
            dvs_1 = {str(d.sqref): d for d in ws1.data_validations.dataValidation}
            for ref in ("B10", "B29", "B31", "B35"):
                if ref not in dvs_1:
                    fails.append(f"Master/1. Thông tin khách hàng thiếu dropdown {ref}")
            if "B31" in dvs_1 and dvs_1["B31"].errorStyle != "warning":
                fails.append("Master/1. Thông tin khách hàng B31 phải dùng errorStyle='warning'")
            b32 = str(ws1["B32"].value or "")
            if b32 and b32 != "Nessus Compliance":
                fails.append(f"Master B32 (Kiểm tra cấu hình) không được điền benchmark: {b32!r}")
            labels_s1 = [str(ws1.cell(r, 1).value or "").strip().lower()
                         for r in range(1, ws1.max_row + 1)]
            if "kết luận" not in labels_s1:
                fails.append("Master/1. Thông tin khách hàng thiếu dòng 'Kết luận'")
        if "VA_Grouped" in wb.sheetnames:
            ws = wb["VA_Grouped"]
            hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            if len(hdr) != 20 or hdr[15] != "Mô tả" or hdr[16] != "Khuyến nghị khắc phục" or hdr[17] != "Ảnh hưởng":
                fails.append(f"VA_Grouped phải có 20 cột (A..T) với P='Mô tả', R='Ảnh hưởng', có {len(hdr)} cột: {hdr!r}")
            if "Mức độ (báo cáo)" not in hdr:
                fails.append("VA_Grouped thiếu cột 'Mức độ (báo cáo)'")
            if ws.max_row >= 2:
                r2_val = str(ws.cell(2, 18).value or "").strip()
                r2_rgb = str(ws.cell(2, 18).fill.fgColor.rgb or "").upper()
                if r2_val or not r2_rgb.endswith("FFF2CC"):
                    fails.append(f"VA_Grouped ô Ảnh hưởng trống phải để trống + tô vàng FFF2CC: val={r2_val!r}, rgb={r2_rgb!r}")
            if not str(ws.auto_filter.ref or "").startswith("A1:T"):
                fails.append(f"VA_Grouped auto_filter phải bắt đầu A1:T, có {ws.auto_filter.ref!r}")
            if not any("C2" in str(dv.sqref) for dv in ws.data_validations.dataValidation):
                fails.append("VA_Grouped thiếu dropdown mức độ ở C2:D")
            if not ws.conditional_formatting:
                fails.append("VA_Grouped thiếu conditional formatting cho C2:D")
            tall = [r for r in range(2, ws.max_row + 1)
                    if (ws.row_dimensions[r].height or 0) > 50]
            if tall:
                fails.append(f"VA_Grouped còn dòng cao > 50pt: {tall[:5]}")
        for sh in ("VA", "Audit"):
            if sh in wb.sheetnames:
                ws = wb[sh]
                vals = [str(ws.cell(r, 6).value or "") for r in range(3, 6)]
                # Master gốc trống → auto-fill benchmark từ .nessus (xanh nhạt) hoặc để trống
                if any(v and not v.startswith("[Cần điền") and v != "CIS" for v in vals):
                    fails.append(f"Master/{sh} cột 'Tiêu chuẩn' sai: {vals}")
                if any(v == "CIS" for v in vals):
                    fill = ws.cell(3, 6).fill.fgColor.rgb
                    if str(fill)[-6:] != "E8F4FD":
                        fails.append(f"Master/{sh}: benchmark auto-fill phải tô E8F4FD, có {fill}")

    # 7. DOCX: không hardcode + có highlight cho ô thiếu
    if docx.exists():
        from docx import Document
        from docx.oxml.ns import qn
        doc = Document(str(docx))
        texts = [p.text or "" for p in doc.paragraphs
                 if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))]
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    texts.append(cell.text or "")
        for bad in HARDCODE:
            if any(bad in t for t in texts):
                sample = next(t for t in texts if bad in t)[:90]
                fails.append(f"còn hardcode '{bad}': {sample}")
        if not list(doc.element.body.iter(qn("w:highlight"))):
            fails.append("DOCX phải còn highlight vàng cho ô thiếu dữ liệu")
        if not any("Cần điền" in t for t in texts):
            fails.append("DOCX phải dùng token '[Cần điền …]' khi Master trống")

        # 7.1 Bỏ mẫu giả ở Mục 7, không lặp CVSS CVSS / CIS Benchmark TCVN, va_tool = Nessus
        for bad in ("CVE-2020-1350", "27 lỗ hổng", "03 máy chủ", "[Hệ quản trị CSDL]",
                    "CVSS CVSS", "CIS Benchmark TCVN", "[Cần điền Công cụ rà quét]",
                    "[Tự bổ sung thêm]"):
            if any(bad in t for t in texts):
                sample = next(t for t in texts if bad in t)[:90]
                fails.append(f"DOCX còn mẫu giả / lỗi lặp '{bad}': {sample}")
        if not any("Nessus" in t for t in texts):
            fails.append("DOCX phải tự điền công cụ rà quét 'Nessus' từ .nessus")

        # 7.2 Bảng Thông tin tài liệu: Master mặc định được điền v1.0/MMYYYY nên ô
        # 'Phiên bản' phải có giá trị chuẩn, không còn token [Cần điền] + highlight.
        info_tbls = [t for t in doc.tables if "Tên tài liệu" in (t.rows[0].cells[0].text or "")]
        if info_tbls:
            for row in info_tbls[0].rows:
                if (row.cells[0].text or "").strip() == "Phiên bản":
                    ver_txt = (row.cells[1].text or "").strip()
                    if not re.fullmatch(r"v\d+\.\d+ / \d{2}/\d{4}", ver_txt):
                        fails.append(f"DOCX Bảng Thông tin tài liệu ô 'Phiên bản' sai chuẩn v1.0 / MMYYYY: {ver_txt!r}")

        # 7.3 Mục 5.3 có hyperlink Appendix_X_Y trỏ đúng bookmarkStart tồn tại
        bookmarks = {el.get(qn("w:name")) for el in doc.element.body.iter(qn("w:bookmarkStart"))}
        apx_links = [el.get(qn("w:anchor")) for el in doc.element.body.iter(qn("w:hyperlink"))
                     if (el.get(qn("w:anchor")) or "").startswith("Appendix_")]
        if not apx_links:
            fails.append("DOCX Mục 5.3 thiếu hyperlink nội bộ Appendix_* xuống phụ lục")
        for anc in apx_links:
            if anc not in bookmarks:
                fails.append(f"DOCX hyperlink trỏ tới bookmark không tồn tại: {anc}")

        # 7.4 Phụ lục C giữ nguyên bảng gốc SAMPLE.docx (Nhóm chỉ số + first.org/cvss) & sectPr
        if not any(el.tag.split("}")[-1] == "sectPr" for el in doc.element.body):
            fails.append("DOCX mất thẻ <w:sectPr> cuối tài liệu (mất lề/header/footer)")
        elif doc.element.body[-1].find(qn("w:pgNumType")) is not None:
            fails.append("DOCX final sectPr còn <w:pgNumType> gây trang trắng số 2")
        cvss_tbls = [t for t in doc.tables
                     if len(t.rows) >= 9 and "Nhóm chỉ số" in " ".join(c.text or "" for c in t.rows[0].cells)]
        if not cvss_tbls:
            fails.append("DOCX PHỤ LỤC C mất bảng gốc 'Nhóm chỉ số | Chỉ số | Mô tả' của SAMPLE.docx")
        if not any("first.org/cvss" in t for t in texts):
            fails.append("DOCX PHỤ LỤC C mất đoạn tham khảo first.org/cvss của SAMPLE.docx")

        # 7.4a Bảng 4.1 Kết quả tổng quan mới (2 dòng × 4 cột 'Số lượng | Nghiêm trọng | Cao | Trung bình')
        t21 = [t for t in doc.tables if "Phạm vi tổng hợp" in (t.rows[0].cells[0].text or "")]
        t41 = [t for t in doc.tables
               if len(t.rows) == 2 and len(t.columns) == 4
               and (t.rows[1].cells[0].text or "").strip().lower().startswith("số lượng")]
        if not t41:
            fails.append("DOCX thiếu bảng 4.1 tổng quan VA dạng 2×4 ('Số lượng')")
        elif t21:
            got41 = [int(str(t41[0].rows[1].cells[i].text or "0").strip()) for i in (1, 2, 3)]
            want21 = [int(str(t21[0].rows[2].cells[i].text or "0").strip()) for i in (1, 2, 3)]
            if got41 != want21:
                fails.append(f"DOCX Bảng 4.1 {got41} != Bảng 2.1 {want21}")

        # 7.4b Bảng chi tiết VA §4.3: mẫu 5 dòng (CVSS Vector + Khả năng khai thác thực tế)
        card_paras = [p.text.strip() for p in doc.paragraphs
                      if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))
                      and re.match(r"^MC-0?1\.", p.text.strip())]
        card_tbls = [t for t in doc.tables
                     if len(t.rows) == 5 and "Mức độ" in (t.rows[0].cells[0].text or "")
                     and "CVSS Vector" in (t.rows[3].cells[0].text or "")
                     and "Khả năng khai thác thực tế" in (t.rows[4].cells[0].text or "")]
        if not card_paras:
            fails.append(f"DOCX §4.3 thiếu tiêu đề card 'MC-01. ...': {card_paras[:2]}")
        if not card_tbls:
            fails.append("DOCX §4.3 thiếu bảng chi tiết VA 5 dòng (có CVSS Vector + Khả năng khai thác thực tế)")
        else:
            ct = card_tbls[0]
            labels = [(ct.rows[i].cells[0].text or "").strip() for i in range(5)]
            if not labels[0].startswith("Mức độ") or labels[1] != "Máy chủ bị ảnh hưởng" \
                    or not labels[2].startswith("CVE") or labels[3] != "CVSS Vector" \
                    or labels[4] != "Khả năng khai thác thực tế":
                fails.append(f"DOCX §4.3 card sai nhãn 5 dòng: {labels}")
            if not (ct.rows[3].cells[1].text or "").strip().startswith("CVSS:"):
                fails.append(f"DOCX §4.3 thiếu chuỗi CVSS Vector: {ct.rows[3].cells[1].text!r}")
            if "Cần điền Khả năng khai thác" not in (ct.rows[4].cells[1].text or "") \
                    or not list(ct.rows[4].cells[1]._tc.iter(qn("w:highlight"))):
                fails.append("DOCX §4.3 thiếu token tô vàng '[Cần điền Khả năng khai thác]' khi trống")

        # 7.4c Không gắn <w:updateFields> vào word/settings.xml + bỏ "rà quét mã độc" ở Bảng 0 & Mục 3.1
        with zipfile.ZipFile(str(docx)) as zf:
            settings_xml = zf.read("word/settings.xml").decode("utf-8", errors="replace")
        if "updateFields" in settings_xml:
            fails.append("DOCX không được gắn <w:updateFields> vào word/settings.xml (tránh popup khi mở)")

        # 7.4c2 Màu sắc Phần 2 (Bảng 2.1 & 2.2) phải khớp 100% SAMPLE.docx mới
        def _cell_fill(cell):
            shd = cell._tc.find(".//" + qn("w:shd"))
            return shd.get(qn("w:fill")) if shd is not None else None

        def _cell_color(cell):
            for r in cell._tc.iter(qn("w:r")):
                cel = r.find("./" + qn("w:rPr") + "/" + qn("w:color"))
                if cel is not None:
                    return cel.get(qn("w:val"))
            return None

        t22_chk = [t for t in doc.tables
                   if len(t.rows[0].cells) > 1 and "Thiết bị / Máy chủ" in (t.rows[0].cells[1].text or "")]
        if t21:
            r1_fills = [_cell_fill(c) for c in t21[0].rows[1].cells]
            if r1_fills != ["1F3864", "C00000", "E26B0A", "FFC000", "92D050", "C00000"]:
                fails.append(f"DOCX Bảng 2.1 row 1 sai màu nền SAMPLE.docx: {r1_fills!r}")
            r2_fills = [_cell_fill(c) for c in t21[0].rows[2].cells]
            if any(f != "FFFFFF" for f in r2_fills):
                fails.append(f"DOCX Bảng 2.1 row 2 phải nền trắng FFFFFF: {r2_fills!r}")
        if t22_chk:
            r1_22_fills = [_cell_fill(c) for c in t22_chk[0].rows[1].cells]
            if r1_22_fills != ["1F3864", "1F3864", "C00000", "E26B0A", "FFC000", "92D050", "C00000", "1F3864"]:
                fails.append(f"DOCX Bảng 2.2 row 1 sai màu nền SAMPLE.docx: {r1_22_fills!r}")
            r2_22_fills = [_cell_fill(c) for c in t22_chk[0].rows[2].cells]
            if any(f != "FFFFFF" for f in r2_22_fills):
                fails.append(f"DOCX Bảng 2.2 row 2 phải nền trắng FFFFFF: {r2_22_fills!r}")
        if info_tbls:
            t0_kv = {(r.cells[0].text or "").strip(): (r.cells[1].text or "").strip()
                     for r in info_tbls[0].rows if len(r.cells) >= 2}
            if "mã độc" in (t0_kv.get("Hạng mục", "") + " " + t0_kv.get("Hình thức đánh giá", "")).lower():
                fails.append(f"DOCX Bảng 0 vẫn còn 'mã độc' khi Master trống: {t0_kv}")
            if not t0_kv.get("Hạng mục") or not t0_kv.get("Hình thức đánh giá") \
                    or "[Hình thức đánh giá]" in t0_kv.get("Hình thức đánh giá", ""):
                fails.append(f"DOCX Bảng 0 thiếu giá trị sạch cho Hạng mục / Hình thức đánh giá: {t0_kv}")
        p31_mal = [p.text for p in doc.paragraphs if "mã độc, dấu hiệu xâm nhập" in (p.text or "").lower()]
        if p31_mal:
            fails.append(f"DOCX Mục 3.1 vẫn còn câu 'rà quét mã độc' khi Master trống: {p31_mal}")

        # 7.4d Bảng Roadmap (§6): run '☐' dùng Segoe UI Symbol, run 'Chưa làm' không gán Segoe UI Symbol
        rm_tbls = [t for t in doc.tables
                   if len(t.rows) >= 2 and len(t.rows[0].cells) >= 5
                   and "Ưu tiên" in (t.rows[0].cells[0].text or "")
                   and "Trạng thái" in (t.rows[0].cells[4].text or "")]
        if not rm_tbls:
            fails.append("DOCX thiếu bảng Roadmap (§6)")
        else:
            st_runs = rm_tbls[0].rows[1].cells[4].paragraphs[0].runs
            if len(st_runs) < 2 or "☐" not in st_runs[0].text or "Chưa làm" not in st_runs[1].text:
                fails.append(f"Roadmap cột Trạng thái phải tách 2 run ('☐' + ' Chưa làm'): {[r.text for r in st_runs]!r}")
            else:
                r1_fonts = [el.get(qn("w:ascii")) for el in st_runs[0]._r.findall(".//" + qn("w:rFonts"))]
                r2_fonts = [el.get(qn("w:ascii")) for el in st_runs[1]._r.findall(".//" + qn("w:rFonts"))]
                if "Segoe UI Symbol" not in r1_fonts:
                    fails.append(f"Roadmap run '☐' thiếu font Segoe UI Symbol: {r1_fonts!r}")
                if any("segoe ui symbol" in str(f or "").lower() for f in r2_fonts):
                    fails.append(f"Roadmap run 'Chưa làm' không được dùng Segoe UI Symbol: {r2_fonts!r}")
                if (st_runs[1].font.size and int(st_runs[1].font.size.pt) != 9):
                    fails.append(f"Roadmap run 'Chưa làm' phải cỡ 9pt: {st_runs[1].font.size.pt}")

        # 7.5 Phụ lục bảng gộp (đánh số nhóm 1, 2… và tiêu chí 1.1, 1.2…) + tblHeader ở row 0
        merged_apx = [t for t in doc.tables
                      if "Cấu hình an toàn" in " ".join(c.text or "" for c in t.rows[0].cells)
                      and "Kết quả" in " ".join(c.text or "" for c in t.rows[0].cells)]
        if not merged_apx:
            fails.append("DOCX thiếu bảng chi tiết phụ lục ('Cấu hình an toàn')")
        else:
            has_grp1 = any((r.cells[0].text or "").strip() == "1"
                           for t in merged_apx for r in t.rows[1:])
            has_sub1 = any((r.cells[0].text or "").strip() == "1.1"
                           for t in merged_apx for r in t.rows[1:])
            if not has_grp1 or not has_sub1:
                fails.append(f"DOCX bảng phụ lục thiếu đánh số 1 / 1.1 (grp1={has_grp1}, sub1={has_sub1})")
            for ti, t in enumerate(merged_apx, 1):
                if t.rows[0]._tr.find(".//" + qn("w:tblHeader")) is None:
                    fails.append(f"DOCX bảng phụ lục #{ti} thiếu <w:tblHeader/> trên row 0")
                for ri in range(1, len(t.rows)):
                    tr = t.rows[ri]._tr
                    if tr.find(".//" + qn("w:tblHeader")) is not None:
                        fails.append(f"DOCX bảng phụ lục #{ti} dòng {ri} không được có <w:tblHeader/>")
                        break
                    c0 = (t.rows[ri].cells[0].text or "").strip()
                    if re.fullmatch(r"(?:N)?\d+", c0):
                        if tr.find(".//" + qn("w:cantSplit")) is None:
                            fails.append(f"DOCX bảng phụ lục #{ti} dòng nhóm {c0} thiếu <w:cantSplit/>")
                        if tr.find(".//" + qn("w:keepNext")) is None:
                            fails.append(f"DOCX bảng phụ lục #{ti} dòng nhóm {c0} thiếu <w:keepNext/>")
                    elif re.fullmatch(r"\d+\.\d+", c0):
                        if tr.find(".//" + qn("w:cantSplit")) is None:
                            fails.append(f"DOCX bảng phụ lục #{ti} dòng {ri} ({c0}) thiếu <w:cantSplit/>")
                        res_txt = (t.rows[ri].cells[2].text or "").strip()
                        if not res_txt:
                            fails.append(f"DOCX bảng phụ lục #{ti} dòng {ri} cột 'Kết quả' bị trống")
                        elif res_txt == "Chưa đánh giá" and not (t.rows[ri].cells[3].text or "").strip():
                            fails.append(f"DOCX bảng phụ lục #{ti} dòng {ri} 'Chưa đánh giá' thiếu IP ảnh hưởng")
        host_heads = []
        for p in doc.paragraphs:
            if p.style is not None and (p.style.name or "").lower().startswith("toc"):
                continue
            pt = (p.text or "").strip()
            if re.match(r"^5\.[23]\.\d+\.\s*Máy chủ", pt):
                host_heads.append(pt)
                if p._p.find(".//" + qn("w:keepNext")) is None:
                    fails.append(f"DOCX '{pt[:40]}' thiếu <w:keepNext/>")
        if not any(h.startswith("5.2.1. Máy chủ") for h in host_heads) \
                or not any(h.startswith("5.2.2. Máy chủ") for h in host_heads) \
                or any(h.startswith("5.3.") for h in host_heads):
            fails.append(f"DOCX Mục 5 phải đánh số 5.2.1, 5.2.2…: {host_heads}")
        in_b_outer = False
        for p in doc.paragraphs:
            if p.style is not None and (p.style.name or "").lower().startswith("toc"):
                continue
            pt = (p.text or "").strip()
            if pt.startswith("PHỤ LỤC B"):
                in_b_outer = True
                continue
            if pt.startswith("B.1."):
                break
            if in_b_outer and pt.startswith("Áp dụng cho"):
                fails.append("DOCX còn dòng 'Áp dụng cho:' lặp thừa ở đầu PHỤ LỤC B")

        # 7.6 Đồng nhất Audit Pass/Fail giữa Bảng 2.1, Bảng 2.2 và Bảng 5.2.x
        t22 = [t for t in doc.tables if "Thiết bị / Máy chủ" in " ".join(c.text or "" for c in t.rows[0].cells)]
        has_group_stats = any("thống kê theo nhóm nội dung" in (p.text or "").lower()
                              for p in doc.paragraphs
                              if not (p.style is not None and (p.style.name or "").lower().startswith("toc")))
        stat_tbls = [t for t in doc.tables if "Nhóm nội dung" in " ".join(c.text or "" for c in t.rows[0].cells)]
        t53 = stat_tbls[1:] if has_group_stats else stat_tbls
        if t21 and t22:
            p21 = int(str(t21[0].rows[2].cells[4].text or "0").strip())
            f21 = int(str(t21[0].rows[2].cells[5].text or "0").strip())
            p22 = sum(int(str(r.cells[5].text or "0").strip()) for r in t22[0].rows[2:])
            f22 = sum(int(str(r.cells[6].text or "0").strip()) for r in t22[0].rows[2:])
            if (p21, f21) != (p22, f22):
                fails.append(f"DOCX Audit Bảng 2.1 ({p21}/{f21}) != tổng Bảng 2.2 ({p22}/{f22})")
            if len(t53) != len(t22[0].rows[2:]):
                fails.append(f"DOCX số bảng per-host Mục 5 ({len(t53)}) != số máy Bảng 2.2 ({len(t22[0].rows[2:])})")
            for idx_h, (r22, tbl53) in enumerate(zip(t22[0].rows[2:], t53), 1):
                hp22 = int(str(r22.cells[5].text or "0").strip())
                hf22 = int(str(r22.cells[6].text or "0").strip())
                tot_r = tbl53.rows[-1]
                hp53 = int(str(tot_r.cells[2].text or "0").strip())
                hf53 = int(str(tot_r.cells[3].text or "0").strip())
                if (hp22, hf22) != (hp53, hf53):
                    fails.append(f"DOCX Host #{idx_h} Bảng 2.2 ({hp22}/{hf22}) != Bảng 5.2.{idx_h} ({hp53}/{hf53})")

    # 7.7 Regression: 2 nhóm cùng HĐH khác benchmark → A.1 & A.2 phân biệt tiêu đề + còn sectPr
    sys.path.insert(0, str(ROOT))
    from docx import Document
    from docx.oxml.ns import qn
    from src import (build_audit, build_va, checklist as ck_mod, config, grouping,
                     master_input, nessus, pipeline, report, risk, theme, va_read)
    config.load(ROOT / "Assets" / "config" / "ncs_config.json")
    config.apply()
    default_ck = ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx"
    if pipeline.DEFAULT_CHECKLIST != default_ck or not default_ck.is_file():
        fails.append("Checklist mặc định phải nằm trực tiếp trong Assets/")
    if pipeline.resolve_checklist(None, out / "inputs", PROJ) != (
            default_ck, "mặc định Assets/Checklist_Danh_gia_Goc.xlsx"):
        fails.append("Resolver không trả đường dẫn và log mặc định mới")
    with patch.object(pipeline, "DEFAULT_CHECKLIST", out / default_ck.name), \
            patch.object(pipeline, "LEGACY_CHECKLIST", default_ck):
        legacy_path, legacy_source = pipeline.resolve_checklist(None, out / "inputs", PROJ)
        if legacy_path != default_ck or "tương thích ngược" not in legacy_source:
            fails.append("Resolver không fallback về checklist cũ khi thiếu bản mới")

    # 7.7b Ghi chú mặc định trong Audit (chỉ ERROR có ghi chú) & VA (chỉ thiếu CVSS/Khả năng khai thác có ghi chú)
    c_note = ck_mod.Criterion(code="WIN-NOTE-01", form="Automated")
    for res_kind, want_nonempty in (("PASSED", False), ("FAILED", False), ("ERROR", True)):
        h_nt = nessus.Host(ip="10.0.9.1", os_family="WIN",
                           audits=[nessus.Audit(code="WIN-NOTE-01", result=res_kind,
                                                host_ip="10.0.9.1", benchmark="CIS")])
        ro_nt = build_audit.rollup(h_nt, c_note, {"WIN-NOTE-01": c_note})
        has_note = bool((ro_nt.get("note") or "").strip())
        if has_note != want_nonempty:
            fails.append(f"rollup({res_kind}) note={ro_nt.get('note')!r}, want_nonempty={want_nonempty}")

    h_zone = nessus.Host(ip="10.0.9.2", hostname="lan-srv", os_family="WIN", zone="LAN / Nội bộ")
    h_nozone = nessus.Host(ip="10.0.9.3", hostname="unk-srv", os_family="WIN", zone="")
    va_rows_test = [
        {"plugin_id": "1001", "plugin_name": "Local Vuln", "severity": 2,
         "cvss3": 5.5, "cvss3_vector": "CVSS:3.1/AV:L/AC:L/PR:L/UI:N/S:U/C:H/I:N/A:N",
         "host": h_nozone, "manual": False},
        {"plugin_id": "1002", "plugin_name": "LAN Vuln", "severity": 3,
         "cvss3": 7.5, "cvss3_vector": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:N/A:N",
         "host": h_zone, "manual": False},
        {"plugin_id": "1003", "plugin_name": "Missing CVSS", "severity": 2,
         "cvss3": None, "cvss3_vector": "", "host": h_zone, "manual": True},
        {"plugin_id": "1004", "plugin_name": "No Zone Net", "severity": 3,
         "cvss3": 7.5, "cvss3_vector": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:N/A:N",
         "host": h_nozone, "manual": False},
    ]
    for r_va in va_rows_test:
        risk.annotate(r_va, (r_va["host"].zone or ""), "")
    va_groups_test, va_cnt_test = grouping.build_groups(va_rows_test)
    va_note_xlsx = out / "va_notes_test.xlsx"
    build_va.build({"project": PROJ, "date": "07/12/2026", "hosts": [h_zone, h_nozone],
                    "groups": va_groups_test, "rows": va_rows_test,
                    "counters": va_cnt_test, "note": "", "fallback_zone": ""},
                   va_note_xlsx)
    nwb = openpyxl.load_workbook(va_note_xlsx)
    nws = nwb["Chi tiết lỗ hổng"]
    nhdr = {nws.cell(6, c).value: c for c in range(1, nws.max_column + 1)}
    got_notes = {str(nws.cell(r_v, nhdr["Plugin ID"]).value): str(nws.cell(r_v, nhdr["Ghi chú"]).value or "")
                 for r_v in range(7, nws.max_row + 1) if nws.cell(r_v, nhdr["Plugin ID"]).value}
    nwb.close()
    if got_notes.get("1001") or got_notes.get("1002"):
        fails.append(f"VA Ghi chú dòng bình thường (AV:L / có vùng mạng) phải trống: {got_notes}")
    if "Thiếu CVSS" not in got_notes.get("1003", ""):
        fails.append(f"VA Ghi chú dòng thiếu CVSS sai: {got_notes.get('1003')!r}")
    if "Chưa có vùng mạng" not in got_notes.get("1004", ""):
        fails.append(f"VA Ghi chú dòng thiếu Khả năng khai thác sai: {got_notes.get('1004')!r}")

    # 7.8 Tự dò 4 tầng cho Master và Checklist (CLI > inputs/<DuAn>/ > inputs/ dùng chung > Assets/)
    tier_root = out / "tier_inputs"
    proj_a = tier_root / "DuAnA"
    proj_b = tier_root / "DuAnB"
    proj_a.mkdir(parents=True, exist_ok=True)
    proj_b.mkdir(parents=True, exist_ok=True)
    # File nằm ở dự án khác + file khoá tạm ~$ ở mọi cấp không được chọn nhầm
    for p_dummy in (
        proj_b / "Master.xlsx",
        proj_b / "Checklist_Other.xlsx",
        proj_a / "~$Master.xlsx",
        proj_a / "~$Checklist_A.xlsx",
        tier_root / "~$Master.xlsx",
        tier_root / "~$Checklist_Shared.xlsx",
    ):
        p_dummy.write_bytes(b"dummy")

    if pipeline.resolve_master(None, tier_root, "DuAnA") != (
            pipeline.DEFAULT_MASTER, "mặc định Assets/Master.xlsx"):
        fails.append("Tier 4 Master: không fallback về Assets hoặc quét nhầm thư mục dự án khác")
    if pipeline.resolve_checklist(None, tier_root, "DuAnA") != (
            default_ck, "mặc định Assets/Checklist_Danh_gia_Goc.xlsx"):
        fails.append("Tier 4 Checklist: không fallback về Assets hoặc quét nhầm thư mục dự án khác")

    # Tier 3: file dùng chung ngay dưới inputs/
    shared_ms = tier_root / "Master.xlsx"
    shared_ck = tier_root / "Checklist_Shared.xlsx"
    shared_ms.write_bytes(b"shared_ms")
    shared_ck.write_bytes(b"shared_ck")
    if pipeline.resolve_master(None, tier_root, "DuAnA") != (shared_ms, "dùng chung (tier_inputs/)"):
        fails.append("Tier 3 Master: không tự dò Master dùng chung")
    if pipeline.resolve_checklist(None, tier_root, "DuAnA") != (shared_ck, "dùng chung (tier_inputs/)"):
        fails.append("Tier 3 Checklist: không tự dò Checklist dùng chung")
    shared_mapped = tier_root / "Checklist_Shared_Mapped.xlsx"
    shared_mapped.write_bytes(b"shared_mapped")
    if pipeline.resolve_checklist(None, tier_root, "DuAnA") != (shared_mapped, "dùng chung (tier_inputs/)"):
        fails.append("Tier 3 Checklist: không ưu tiên *_Mapped.xlsx ở thư mục dùng chung")

    # Kiểm tra tìm được inputs/ từ nessus_paths khi nằm dưới inputs/, nhưng không quét nhầm tests/fixtures/
    scan_a = proj_a / "scan.nessus"
    scan_a.write_bytes(b"")
    real_inputs = out / "inputs"
    real_duanx = real_inputs / "DuAnX"
    real_duanx.mkdir(parents=True, exist_ok=True)
    real_shared_ms = real_inputs / "Master.xlsx"
    real_shared_ms.write_bytes(b"real_shared_ms")
    if pipeline.resolve_master(None, out / "missing_root", "other_name",
                               nessus_paths=[real_duanx / "a.nessus"]) != (
            real_shared_ms, "dùng chung (inputs/)"):
        fails.append("Tier 3 Master qua nessus_paths không nhận diện đúng thư mục inputs/ dùng chung")
    real_proj_ms = real_duanx / "Master.xlsx"
    real_proj_ms.write_bytes(b"real_proj_ms")
    if pipeline.resolve_master(None, out / "missing_root", "other_name",
                               nessus_paths=[real_duanx / "a.nessus"]) != (
            real_proj_ms, "dự án (DuAnX/)"):
        fails.append("Tier 2 Master qua nessus_paths không ưu tiên thư mục chứa .nessus dưới inputs/")
    if pipeline.resolve_checklist(None, out / "missing_root", PROJ, nessus_paths=[FIXTURE]) != (
            default_ck, "mặc định Assets/Checklist_Danh_gia_Goc.xlsx"):
        fails.append("Resolver không được coi tests/fixtures/ (ngoài inputs/) là thư mục dự án")

    # Tier 2: cùng thư mục dự án ưu tiên hơn dùng chung
    proj_ms = proj_a / "Master.xlsx"
    proj_ck = proj_a / "Checklist_A.xlsx"
    proj_ms.write_bytes(b"proj_ms")
    proj_ck.write_bytes(b"proj_ck")
    if pipeline.resolve_master(None, tier_root, "DuAnA") != (proj_ms, "dự án (DuAnA/)"):
        fails.append("Tier 2 Master: không ưu tiên file trong thư mục dự án")
    if pipeline.resolve_checklist(None, tier_root, "DuAnA") != (proj_ck, "dự án (DuAnA/)"):
        fails.append("Tier 2 Checklist: không ưu tiên file trong thư mục dự án")
    proj_mapped = proj_a / "Checklist_A_Mapped.xlsx"
    proj_mapped.write_bytes(b"proj_mapped")
    if pipeline.resolve_checklist(None, tier_root, "DuAnA") != (proj_mapped, "dự án (DuAnA/)"):
        fails.append("Tier 2 Checklist: không ưu tiên *_Mapped.xlsx trong thư mục dự án")
    if pipeline.resolve_master(None, tier_root, "other_name", nessus_paths=[scan_a]) != (
            proj_ms, "dự án (DuAnA/)"):
        fails.append("Tier 2 Master qua nessus_paths không ưu tiên thư mục chứa .nessus dưới root")

    # Tier 1: CLI luôn thắng mọi tầng dưới
    cli_ms = out / "cli_master.xlsx"
    cli_ck = out / "cli_ck.xlsx"
    if pipeline.resolve_master(str(cli_ms), tier_root, "DuAnA") != (cli_ms, "CLI"):
        fails.append("Tier 1 Master: tham số CLI không ưu tiên cao nhất")
    if pipeline.resolve_checklist(str(cli_ck), tier_root, "DuAnA") != (cli_ck, "CLI"):
        fails.append("Tier 1 Checklist: tham số CLI không ưu tiên cao nhất")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Windows"
    ws.append(["Mã kiểm tra", "Hạng mục kiểm tra"])
    ws.append(["18.6.4.2", "Tiêu chí thử nghiệm"])
    ws.append(["18.6.4.2-invalid", "Không phải mã CIS"])
    numeric_ck = out / "numeric_cis.xlsx"
    wb.save(numeric_ck)
    wb.close()
    numeric = ck_mod.load(numeric_ck)
    item = numeric.index("WIN").get("18.6.4.2")
    if item is None or numeric.cis_index("WIN").get("18.6.4.2") != [item]:
        fails.append("Checklist không nhận diện mã CIS trực tiếp khi thiếu cột CIS ID")
    if len(numeric.criteria("WIN")) != 1:
        fails.append("Checklist nhận nhầm mã CIS có hậu tố không hợp lệ")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = master_input.ASSET_SHEET
    fields = {
        1: ("  ĐỊA CHỈ IP  ", "192.0.2.7"),
        3: ("Tên máy chủ/\nHostname", "fixture-server"),
        6: ("Vai trò (đã đổi nhãn)", "App"),
        11: ("Vùng mạng / VLAN", "VLAN 200"),
        12: ("Đầu mối Quản trị  (Owner)", "Fixture Ops"),
        17: ("Asset_ID", "M07"),
        18: ("STT", 7),
    }
    for col, (header, value) in fields.items():
        ws.cell(5, col, header)
        ws.cell(7, col, value)
    ws.cell(8, 1, "192.0.2.8")
    ws.cell(8, 18, "Ví dụ")
    ws.cell(9, 3, "fixture-no-ip")
    reordered_master = out / "reordered_master.xlsx"
    wb.save(reordered_master)
    wb.close()
    assets = master_input.read_assets(reordered_master)
    expected = {"row": 7, "stt": "7", "ip": "192.0.2.7", "hostname": "fixture-server",
                "asset_id": "M07", "role": "App", "vlan": "VLAN 200", "owner": "Fixture Ops"}
    if len(assets) != 1 or any(assets[0].get(key) != val for key, val in expected.items()):
        fails.append(f"Bộ đọc Master sai khi đổi vị trí hoặc đổi nhãn cột: {assets}")

    # Nhãn Ghi chú ở vị trí cũ của Asset_ID, nhưng không có cột Asset_ID.
    wb = openpyxl.load_workbook(reordered_master)
    ws = wb[master_input.ASSET_SHEET]
    ws.delete_cols(17)
    ws.cell(5, 16, "Ghi chú")
    ws.cell(7, 16, "Không phải mã tài sản")
    wb.save(reordered_master)
    wb.close()
    shifted = master_input.read_assets(reordered_master)
    expected.update(asset_id="", note="Không phải mã tài sản")
    if len(shifted) != 1 or any(shifted[0].get(key) != val for key, val in expected.items()):
        fails.append(f"Fallback ghi đè cột Master đã có tiêu đề: {shifted}")

    ck = ck_mod.load(default_ck)
    h_cis = nessus.Host(ip="10.0.1.1", hostname="win-cis", os_family="WIN",
                        os="Microsoft Windows Server 2022 Standard Build 20348",
                        benchmark_name="CIS Windows Server 2022")
    h_tcvn = nessus.Host(ip="10.0.1.2", hostname="win-tcvn", os_family="WIN",
                         os="Microsoft Windows Server 2022 Standard Build 20348",
                         benchmark_name="TCVN 11930:2017")
    dup_docx = out / "diff_bench.docx"
    report.build({"project": PROJ, "date": "06/12/2026", "hosts": [h_cis, h_tcvn],
                  "groups": [], "checklist": ck, "meta": {}},
                 dup_docx, ROOT / "Assets" / "SAMPLE.docx")
    d2 = Document(str(dup_docx))
    apx_heads = [
        (p.text or "").strip() for p in d2.paragraphs
        if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))
        and ((p.text or "").strip().startswith("A.1.") or (p.text or "").strip().startswith("A.2."))
    ]
    if len(apx_heads) < 2:
        fails.append(f"cùng HĐH khác benchmark phải tách A.1 & A.2, có {apx_heads}")
    else:
        body1 = apx_heads[0].split(".", 2)[-1].strip()
        body2 = apx_heads[1].split(".", 2)[-1].strip()
        if body1 == body2:
            fails.append(f"tiêu đề A.1 và A.2 bị trùng nhau: {body1!r}")
        if "CIS Windows Server 2022" not in apx_heads[0] or "TCVN 11930:2017" not in apx_heads[1]:
            fails.append(f"tiêu đề A.1/A.2 thiếu tên benchmark: {apx_heads}")
    if not any(el.tag.split("}")[-1] == "sectPr" for el in d2.element.body):
        fails.append("diff_bench DOCX mất <w:sectPr> khi xoá PHỤ LỤC B")
    if not any(el.tag.split("}")[-1] == "tbl" for el in d2.element.body) or not any(
        "Nhóm chỉ số" in " ".join(c.text or "" for c in t.rows[0].cells) for t in d2.tables
    ):
        fails.append("diff_bench DOCX mất bảng gốc PHỤ LỤC C khi chỉ có WIN")

    # 8. Đồng bộ review Excel → ctx (gộp worst qua nhiều máy)
    if va_files:
        data = va_read.read(va_files[0])
        if not data.get("groups"):
            fails.append("va_read không đọc được nhóm nào từ _VA.xlsx")
        else:
            codes = list(data["groups"])
            ctx = {"groups": [{"code": c, "severity": "Nghiêm trọng"} for c in codes]}
            pipeline.apply_va_edits(ctx, va_files)
            for g in ctx["groups"]:
                rec = data["groups"][g["code"]]
                if rec.get("report") and g.get("report_level") != rec["report"]:
                    fails.append(f"{g['code']}: report_level không đồng bộ từ Excel")
                if rec.get("priority") and g.get("priority") != rec["priority"]:
                    fails.append(f"{g['code']}: priority không đồng bộ từ Excel")
                if rec.get("exposure") and g.get("exposure") != rec["exposure"]:
                    fails.append(f"{g['code']}: exposure không đồng bộ từ Excel")
                if not str(rec.get("cvss_vector") or "").startswith("CVSS:"):
                    fails.append(f"{g['code']}: va_read không trích xuất cvss_vector từ file mới")

            # Tương thích ngược: va_read phải đọc được file _VA.xlsx có tên cột v11 cũ
            legacy_va = out / "legacy_va.xlsx"
            shutil.copy2(va_files[0], legacy_va)
            lwb = openpyxl.load_workbook(legacy_va)
            lws2 = lwb["Tổng hợp theo nhóm"]
            old_grp = {
                "Mức độ (Nessus)": "Mức độ",
                "Điểm CVSS sau review": "Điểm CVSS TB (tính lại)",
                "Khả năng khai thác thực tế": "Exposure (tổng hợp)",
                "Mức độ sau review": "Mức độ (tính lại)",
                "Ưu tiên khắc phục": "Ưu tiên (tính lại)",
            }
            for cell in lws2[6]:
                if cell.value in old_grp:
                    cell.value = old_grp[cell.value]
            lws3 = lwb["Chi tiết lỗ hổng"]
            old_det = {
                "Điểm CVSS sau review": "Điểm CVSS (tính lại)",
                "Mức CVSS sau review": "Mức CVSS (tính lại)",
                "Khả năng khai thác thực tế": "Exposure (tính lại)",
                "Mức độ sau review": "Mức độ (báo cáo) tính lại",
                "Ưu tiên khắc phục": "Ưu tiên (tính lại)",
            }
            for cell in lws3[6]:
                if cell.value in old_det:
                    cell.value = old_det[cell.value]
            lwb.save(legacy_va)
            lwb.close()
            legacy_data = va_read.read(legacy_va)
            if set(legacy_data.get("groups") or {}) != set(data["groups"]):
                fails.append("va_read không đọc tương thích ngược tên cột cũ")
            for k_chk, v_chk in (legacy_data.get("groups") or {}).items():
                if not str(v_chk.get("cvss_vector") or "").startswith("CVSS:"):
                    fails.append(f"va_read mất cvss_vector khi đọc file tên cột cũ ({k_chk})")

            # Fallback SAMPLE.docx 3 dòng cũ: report.build vẫn chèn đủ 5 dòng không crash
            legacy_tpl = out / "sample_3row.docx"
            sdoc = Document(str(ROOT / "Assets" / "SAMPLE.docx"))
            stbl = next(t for t in sdoc.tables
                        if len(t.rows) >= 3 and "Mức độ" in (t.rows[0].cells[0].text or "")
                        and "CVSS" in (t.rows[0].cells[2].text or ""))
            while len(stbl.rows) > 3:
                stbl._tbl.remove(stbl.rows[-1]._tr)
            sdoc.save(str(legacy_tpl))
            legacy_out = out / "legacy_3row_out.docx"
            report.build({"project": PROJ, "date": "07/12/2026", "hosts": [h_cis],
                          "groups": [{"code": "MC-01", "title": "Test Legacy",
                                      "severity": "Cao", "report_level": "Cao",
                                      "cvss_max": 7.5, "cvss_version": "3.1",
                                      "cvss_vector": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:N/A:N",
                                      "exposure": "Trung bình", "hosts": ["10.0.1.1"],
                                      "host_names": ["win-cis"], "n_hosts": 1,
                                      "cves": "—", "cwe": ["CWE-20"], "mskb": "—",
                                      "os_list": "Windows", "ports": "443/tcp", "svcs": "HTTPS",
                                      "solutions": "Patch", "n_solution": 0,
                                      "breakdown": "1 Cao", "members": []}],
                          "checklist": ck, "meta": {}},
                         legacy_out, legacy_tpl)
            ldoc = Document(str(legacy_out))
            ltbl = next((t for t in ldoc.tables
                         if len(t.rows) == 5 and "CVSS Vector" in (t.rows[3].cells[0].text or "")), None)
            if ltbl is None or "CWE-20" not in (ltbl.rows[2].cells[1].text or "") \
                    or "Trung bình" not in (ltbl.rows[4].cells[1].text or ""):
                fails.append("report.build không nâng cấp được mẫu SAMPLE.docx 3 dòng cũ lên 5 dòng")

    # 9. Unit test: mở rộng nhận diện Config + ưu tiên Patch + khử trùng QA WARN theo plugin_id
    cases_cfg = [
        {"plugin_id": "345664", "plugin_name": "Command Path Injection",
         "solution": "Modify the target system's settings to move user controlled directories out of PATH."},
        {"plugin_id": "900001", "plugin_name": "Credential Exposure Through Environment Variables",
         "solution": ""},
        {"plugin_id": "900002", "plugin_name": "SSH Weak MAC Algorithms Enabled",
         "solution": ""},
        {"plugin_id": "900003", "plugin_name": "DNS Server Zone Transfer Information Disclosure",
         "solution": ""},
        {"plugin_id": "900004", "plugin_name": "Missing X-Frame-Options / Clickjacking",
         "solution": ""},
    ]
    for row in cases_cfg:
        got = grouping.action_of(row)
        if got != "Config":
            fails.append(f"action_of({row['plugin_name']})={got}, cần Config")

    for patch_sig in (
        {"plugin_id": "900010", "plugin_name": "Test App",
         "fixed_pkg": ["app-1.2.3"], "solution": "Modify the configuration or install package."},
        {"plugin_id": "900011", "plugin_name": "Test App",
         "patch_publication": "2026/01/01", "solution": "Modify the configuration."},
        {"plugin_id": "35453", "plugin_name": "Microsoft Windows Update Reboot Required",
         "solution": "Reboot the remote host to allow the pending updates to be applied."},
        {"plugin_id": "35453", "plugin_name": "Microsoft Windows Update Reboot Required",
         "solution": ""},
    ):
        got = grouping.action_of(patch_sig)
        if got != "Patch":
            fails.append(f"action_of({patch_sig['plugin_id']} / {patch_sig['plugin_name']})={got}, cần Patch")

    q = pipeline.qa({
        "counters": {"sum_crit": 0, "total_crit": 0, "sum_high": 0, "total_high": 0},
        "groups": [{"code": "MC-01"}],
        "hosts": [
            nessus.Host(ip="10.0.2.1", os_family="LNX", credentialed=True),
            nessus.Host(ip="10.0.2.2", os_family="LNX", credentialed=True),
        ],
        "checklist": ck,
        "rows": [
            {"plugin_id": "999999", "plugin_name": "Custom Unclassified Finding",
             "solution": "", "exposure": "Thấp", "host": None},
            {"plugin_id": "999999", "plugin_name": "Custom Unclassified Finding",
             "solution": "", "exposure": "Thấp", "host": None},
        ],
    })
    unres_warns = [w for w in q["warn"] if "chưa phân loại được" in w]
    if not unres_warns:
        fails.append("pipeline.qa() thiếu cảnh báo plugin chưa phân loại được")
    else:
        uw = unres_warns[0]
        if not uw.startswith("1 plugin chưa phân loại được"):
            fails.append(f"qa() phải đếm số plugin duy nhất (1), có: {uw}")
        if uw.count("999999") != 1 or "×2" not in uw:
            fails.append(f"qa() phải khử trùng và gắn '×2': {uw}")

    # 10. Phụ lục Audit: UNASSESSED + IP WARNING + IP hỗn hợp ERROR/FAILED + giải mã escape CPE
    c_auto = ck_mod.Criterion(code="WIN-AUTO-99", form="Automated")
    h_empty = nessus.Host(ip="10.0.2.1", os_family="WIN")
    ov_un, ips_un = report._crit_overall(c_auto, [h_empty])
    if ov_un != "UNASSESSED" or theme.RESULT_VI.get(ov_un) != "Chưa đánh giá" or ips_un != ["10.0.2.1"]:
        fails.append(f"UNASSESSED sai: ov={ov_un}, ips={ips_un}")

    c_man = ck_mod.Criterion(code="WIN-MAN-99", form="Manual")
    h_m1 = nessus.Host(ip="10.0.2.1", os_family="WIN")
    h_m2 = nessus.Host(ip="10.0.2.2", os_family="WIN")
    ov_w, ips_w = report._crit_overall(c_man, [h_m1, h_m2])
    if ov_w != "WARNING" or ips_w != ["10.0.2.1", "10.0.2.2"]:
        fails.append(f"WARNING phải liệt kê đủ IP: ov={ov_w}, ips={ips_w}")

    c_mix = ck_mod.Criterion(code="WIN-MIX-99", form="Automated")
    h_err = nessus.Host(ip="10.1.144.168", os_family="WIN",
                        audits=[nessus.Audit(code="WIN-MIX-99", result="ERROR", host_ip="10.1.144.168")])
    h_fail = nessus.Host(ip="10.1.144.167", os_family="WIN",
                         audits=[nessus.Audit(code="WIN-MIX-99", result="FAILED", host_ip="10.1.144.167")])
    ov_m, ips_m = report._crit_overall(c_mix, [h_err, h_fail])
    if ov_m != "ERROR" or ips_m != ["10.1.144.168 (Lỗi thực thi)", "10.1.144.167 (Không đạt)"]:
        fails.append(f"ERROR+FAILED hỗn hợp sai: ov={ov_m}, ips={ips_m}")

    for cpe_raw, want_prod in (
        (r"cpe:/a:notepad-plus-plus:notepad\+\+", "Notepad++"),
        ("cpe:/a:filezilla-project:filezilla", "FileZilla"),
        ("cpe:/a:microsoft:ie", "Microsoft Internet Explorer"),
    ):
        got_prod = grouping.product_from_cpe([cpe_raw])
        if got_prod != want_prod:
            fails.append(f"product_from_cpe({cpe_raw})={got_prod!r}, cần {want_prod!r}")

    # Đổi đúng một ô Kết quả trong Audit theo host, rồi xuất lại Master và DOCX.
    ip = "10.0.0.2"
    audit_file = next((f for f in au_files if f.name.endswith(f"-{ip}_Audit.xlsx")), None)
    if audit_file is None:
        fails.append(f"Thiếu Audit theo host {ip} để kiểm tra đọc lại")
    else:
        def audit_totals(*, master_only=False):
            wb = openpyxl.load_workbook(d / f"{PROJ}_Master.xlsx", read_only=True, data_only=True)
            try:
                master = next(tuple(row[6:8]) for row in wb["Audit"].iter_rows(
                    min_row=3, values_only=True) if row[2] == ip)
            finally:
                wb.close()
            if master_only:
                return master
            report_doc = Document(str(docx))
            table = next(t for t in report_doc.tables
                         if any("Thiết bị / Máy chủ" in c.text for c in t.rows[0].cells))
            cells = next(row.cells for row in table.rows[2:]
                         if row.cells[1].text.strip().endswith(f" / {ip}"))
            return master, (int(cells[5].text), int(cells[6].text))

        before = audit_totals()
        wb = openpyxl.load_workbook(audit_file)
        ws = wb["Checklist"]
        headers = {c.value: c.column for c in ws[6]}
        target_row = next((r for r in range(7, ws.max_row + 1)
                           if ws.cell(r, headers["Mã kiểm tra"]).value == "WIN-AUTH-01"), None)
        if target_row is None or ws.cell(target_row, headers["Kết quả"]).value != "Không đạt":
            fails.append("Fixture Audit thiếu kết quả Không đạt của WIN-AUTH-01")
        else:
            ws.cell(target_row, headers["Kết quả"], "Đạt")
            wb.save(audit_file)
            lock_file = audit_file.with_name(f"~${audit_file.name}")
            lock_file.write_bytes(b"Excel lock fixture, not a workbook")
            va_file = va_files[0]
            va_wb = openpyxl.load_workbook(va_file)
            va_ws = va_wb["Tổng hợp theo nhóm"]
            title_col = next(c.column for c in va_ws[6] if c.value == "Nguyên nhân gốc")
            imp_col = next(c.column for c in va_ws[6] if c.value == "Ảnh hưởng")
            title = "Nguyên nhân gốc đã rà soát trong chế độ master-only"
            imp_txt = "Ảnh hưởng tới dịch vụ xác thực nội bộ"
            va_ws.cell(7, title_col, title)
            va_ws.cell(7, imp_col, imp_txt)
            # Sửa metric AV/AC và Khả năng khai thác thực tế trên sheet Chi tiết cho MC-01
            va_det = va_wb["Chi tiết lỗ hổng"]
            dhdr = {c.value: c.column for c in va_det[6] if c.value}
            for r_det in range(7, va_det.max_row + 1):
                if va_det.cell(r_det, dhdr["Mã nhóm"]).value == "MC-01":
                    va_det.cell(r_det, dhdr["AV"], "L")
                    va_det.cell(r_det, dhdr["AC"], "H")
                    va_det.cell(r_det, dhdr["Khả năng khai thác thực tế"], "Thấp")
            va_wb.save(va_file)
            va_wb.close()

            manifest = d / "manifest.json"
            unchanged = {f: (f.stat().st_mtime_ns, f.read_bytes()) for f in (docx, manifest)}
            master_only = run("generate_report.py", "--out", str(out), "--system", PROJ,
                              "--master", str(MASTER), "--master-only",
                              "--template", str(out / "missing.docx"))
            if master_only.returncode:
                fails.append(f"--master-only rc={master_only.returncode}\n{master_only.stdout}\n{master_only.stderr}")
            else:
                if audit_totals(master_only=True) != (before[0][0] + 1, before[0][1] - 1):
                    fails.append("--master-only không đồng bộ thay đổi Audit")
                master_wb = openpyxl.load_workbook(d / f"{PROJ}_Master.xlsx", data_only=True)
                try:
                    if not any(title in row for row in master_wb["VA_Grouped"].values):
                        fails.append("--master-only không đồng bộ thay đổi VA")
                    if not any(imp_txt in row for row in master_wb["VA_Grouped"].values):
                        fails.append("--master-only không đồng bộ cột 'Ảnh hưởng' sang Master VA_Grouped")
                finally:
                    master_wb.close()
                if any(not f.exists() or (f.stat().st_mtime_ns, f.read_bytes()) != state
                       for f, state in unchanged.items()) or list(d.rglob("*.pdf")):
                    fails.append("--master-only thay đổi DOCX, PDF hoặc manifest")

            rerun = run("generate_report.py", "--out", str(out), "--system", PROJ,
                        "--master", str(MASTER), "--no-pdf")
            if rerun.returncode:
                fails.append(f"report khi đọc lại Audit rc={rerun.returncode}\n{rerun.stdout}\n{rerun.stderr}")
            else:
                if lock_file.name in rerun.stdout + rerun.stderr:
                    fails.append("Không được đọc file khóa Excel ~$*_Audit.xlsx")
                after = audit_totals()
                expected_totals = tuple((passed + 1, failed - 1) for passed, failed in before)
                if after != expected_totals:
                    fails.append(f"Master/DOCX không cập nhật Audit: {before} → {after}, cần {expected_totals}")
                # Kiểm tra CVSS Vector và Khả năng khai thác thực tế sau review đã lên DOCX
                rdoc2 = Document(str(docx))
                ct2 = next((t for t in rdoc2.tables
                            if len(t.rows) == 5 and "CVSS Vector" in (t.rows[3].cells[0].text or "")
                            and "Khả năng khai thác thực tế" in (t.rows[4].cells[0].text or "")), None)
                if ct2 is None:
                    fails.append("DOCX rerun thiếu bảng 5 dòng §4.3")
                else:
                    v_txt = (ct2.rows[3].cells[1].text or "").strip()
                    e_txt = (ct2.rows[4].cells[1].text or "").strip()
                    if "AV:L/AC:H" not in v_txt:
                        fails.append(f"DOCX CVSS Vector không cập nhật sau khi sửa AV/AC: {v_txt!r}")
                    if e_txt != "Thấp" or list(ct2.rows[4].cells[1]._tc.iter(qn("w:highlight"))):
                        fails.append(f"DOCX Khả năng khai thác thực tế sau sửa sai: {e_txt!r}")
                    color_el = ct2.rows[4].cells[1]._tc.find(".//" + qn("w:color"))
                    if color_el is None or (color_el.get(qn("w:val")) or "").upper() != "375623":
                        fails.append("DOCX Khả năng khai thác 'Thấp' phải tô màu chữ 375623")
        wb.close()

        # 10. Khuyến nghị riêng theo máy & trạng thái Cảnh báo (CAUTION)
        from src import audit_read as ar_mod, checklist as ck_mod
        from src.nessus import Audit as NesAudit, Host as NesHost
        if ar_mod._to_result("Cảnh báo") != "CAUTION" or ar_mod._to_result("Warning") != "CAUTION" \
                or ar_mod._to_result("Cần kiểm tra thủ công") != "WARNING":
            fails.append("audit_read._to_result() ánh xạ sai Cảnh báo / Warning / Thủ công")

        wb_au = openpyxl.load_workbook(audit_file, data_only=False)
        try:
            ws_au = wb_au["Checklist"]
            dv_h = next((dv for dv in ws_au.data_validations.dataValidation if "H7" in str(dv.sqref)), None)
            if dv_h is None or "Cảnh báo" not in str(dv_h.formula1 or ""):
                fails.append("Audit Checklist cột H thiếu dropdown 'Cảnh báo'")
        finally:
            wb_au.close()

        # Test gộp khuyến nghị khác/giống nhau + CAUTION trên bảng Phụ lục Word
        au_ck = ck_mod.load(ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx")
        win_crits = au_ck.criteria("WIN")
        if len(win_crits) >= 2:
            c1, c2 = win_crits[0], win_crits[1]
            ha = NesHost(ip="10.1.144.167", hostname="WIN-A", os="Windows Server 2022",
                         os_family="WIN", audits=[
                             NesAudit(code=c1.code, check_name=c1.title, result="FAILED"),
                             NesAudit(code=c2.code, check_name=c2.title, result="PASSED"),
                         ],
                         audit_recommends={c1.code: "Bật chức năng A", c2.code: "Cùng bật chính sách X"})
            hb = NesHost(ip="10.1.144.168", hostname="WIN-B", os="Windows Server 2022",
                         os_family="WIN", audits=[
                             NesAudit(code=c1.code, check_name=c1.title, result="CAUTION"),
                             NesAudit(code=c2.code, check_name=c2.title, result="CAUTION"),
                         ],
                         audit_recommends={c1.code: "Bật chức năng B", c2.code: "Cùng bật chính sách X"})
            same_rec = report._crit_recommend(c2, [ha, hb], "CAUTION")
            if same_rec != "Cùng bật chính sách X":
                fails.append(f"_crit_recommend khi giống nhau phải gọn 1 đoạn, có: {same_rec!r}")
            multi_docx = out / "multi_rec.docx"
            report.build({"project": PROJ, "date": "07/12/2026", "hosts": [ha, hb],
                          "groups": [], "checklist": au_ck, "meta": {}},
                         multi_docx, ROOT / "Assets" / "SAMPLE.docx")
            mdoc = Document(str(multi_docx))
            app_rows = [r for t in mdoc.tables for r in t.rows if len(r.cells) >= 5]
            row_c1 = next((r for r in app_rows if r.cells[1].text.strip() == c1.title), None)
            row_c2 = next((r for r in app_rows if r.cells[1].text.strip() == c2.title), None)
            if row_c1 is None:
                fails.append(f"DOCX Phụ lục không thấy tiêu chí {c1.code}")
            else:
                ips_txt = row_c1.cells[3].text
                rec_txt = row_c1.cells[4].text
                if "10.1.144.167 (Không đạt)" not in ips_txt or "10.1.144.168 (Cảnh báo)" not in ips_txt:
                    fails.append(f"DOCX Phụ lục sai cột IP hỗn hợp FAILED/CAUTION: {ips_txt!r}")
                if "• 10.1.144.167: Bật chức năng A" not in rec_txt \
                        or "• 10.1.144.168: Bật chức năng B" not in rec_txt:
                    fails.append(f"DOCX Phụ lục không tách khuyến nghị theo IP: {rec_txt!r}")
                rec_ps = row_c1.cells[4].paragraphs
                if len(rec_ps) != 2:
                    fails.append(f"DOCX Phụ lục ô khuyến nghị khác nhau phải tách 2 đoạn <w:p>, có {len(rec_ps)}")
                else:
                    if not rec_ps[0].runs or not rec_ps[0].runs[0].bold \
                            or "• 10.1.144.167:" not in rec_ps[0].runs[0].text \
                            or rec_ps[0].runs[1].bold:
                        fails.append("DOCX Phụ lục đoạn 1 ô khuyến nghị sai in đậm tiền tố IP / nội dung thường")
                    if not rec_ps[1].runs or not rec_ps[1].runs[0].bold \
                            or "• 10.1.144.168:" not in rec_ps[1].runs[0].text \
                            or rec_ps[1].runs[1].bold:
                        fails.append("DOCX Phụ lục đoạn 2 ô khuyến nghị sai in đậm tiền tố IP / nội dung thường")
                    sp0 = rec_ps[0]._p.find(".//" + qn("w:spacing"))
                    if sp0 is None or int(sp0.get(qn("w:after")) or 0) <= 0 or rec_ps[0].paragraph_format.line_spacing != 1.15:
                        fails.append("DOCX Phụ lục đoạn 1 ô khuyến nghị thiếu space_after / line_spacing=1.15")
            if row_c2 is None or row_c2.cells[2].text.strip() != "Cảnh báo" \
                    or "10.1.144.168" not in row_c2.cells[3].text \
                    or len(row_c2.cells[4].paragraphs) != 1 \
                    or row_c2.cells[4].text.strip() != "Cùng bật chính sách X":
                fails.append("DOCX Phụ lục sai hiển thị CAUTION / khuyến nghị gộp 1 đoạn")

            # Kiểm tra show_warning=False (mặc định): 2.1 (6 cột), 2.2 (8 cột), 5.2.x (5 cột)
            def _tbl_by_hdr(d_obj, *keys):
                return [t for t in d_obj.tables
                        if all(k in " ".join(c.text for c in t.rows[0].cells) for k in keys)]

            t21_def = _tbl_by_hdr(mdoc, "Phạm vi tổng hợp")
            t22_def = _tbl_by_hdr(mdoc, "Thiết bị / Máy chủ")
            t52_def = _tbl_by_hdr(mdoc, "Nhóm nội dung", "Tỉ lệ Đạt")
            if not t21_def or len(t21_def[0].rows[1].cells) != 6:
                fails.append("Mặc định (--show-warning tắt) bảng 2.1 phải giữ nguyên 6 cột")
            if not t22_def or len(t22_def[0].rows[1].cells) != 8:
                fails.append("Mặc định (--show-warning tắt) bảng 2.2 phải giữ nguyên 8 cột")
            if len(t52_def) != 2 or any(len(t.rows[0].cells) != 5 for t in t52_def):
                fails.append("Mặc định (--show-warning tắt) bảng 5.2.x phải giữ nguyên 5 cột")

            # Kiểm tra show_warning=True: 2.1 (7 cột), 2.2 (9 cột), 5.2.x (6 cột) + gridCol/gridSpan
            warn_docx = out / "multi_warn.docx"
            report.build({"project": PROJ, "date": "07/12/2026", "hosts": [ha, hb],
                          "groups": [], "checklist": au_ck, "meta": {}},
                         warn_docx, ROOT / "Assets" / "SAMPLE.docx", show_warning=True)
            wdoc = Document(str(warn_docx))
            t21_w = _tbl_by_hdr(wdoc, "Phạm vi tổng hợp")
            t22_w = _tbl_by_hdr(wdoc, "Thiết bị / Máy chủ")
            t52_w = _tbl_by_hdr(wdoc, "Nhóm nội dung", "Tỉ lệ Đạt")
            if not t21_w or len(t21_w[0].rows[1].cells) != 7 \
                    or len(t21_w[0]._tbl.tblGrid.findall(qn("w:gridCol"))) != 7 \
                    or t21_w[0].rows[1].cells[6].text.strip() != "Cảnh báo" \
                    or t21_w[0].rows[2].cells[6].text.strip() != "2":
                fails.append("show_warning=True bảng 2.1 sai cấu trúc 7 cột hoặc số Cảnh báo != 2")
            else:
                gs21 = [int(el.get(qn("w:val"))) for el in t21_w[0].rows[0]._tr.findall(".//" + qn("w:gridSpan"))]
                if gs21 != [3, 3]:
                    fails.append(f"show_warning=True bảng 2.1 sai gridSpan (cần [3, 3]): {gs21}")
                if _cell_fill(t21_w[0].rows[1].cells[6]) != "FFC000" \
                        or _cell_color(t21_w[0].rows[1].cells[6]) != "FFFFFF" \
                        or _cell_fill(t21_w[0].rows[2].cells[6]) != "FFFFFF" \
                        or _cell_color(t21_w[0].rows[2].cells[6]) != "000000":
                    fails.append("show_warning=True bảng 2.1 cột Cảnh báo sai màu đồng bộ SAMPLE.docx")

            if not t22_w or len(t22_w[0].rows[1].cells) != 9 \
                    or len(t22_w[0]._tbl.tblGrid.findall(qn("w:gridCol"))) != 9 \
                    or t22_w[0].rows[1].cells[7].text.strip() != "Cảnh báo" \
                    or t22_w[0].rows[2].cells[7].text.strip() != "0" \
                    or t22_w[0].rows[3].cells[7].text.strip() != "2" \
                    or not list(t22_w[0].rows[2].cells[8]._tc.iter(qn("w:hyperlink"))):
                fails.append("show_warning=True bảng 2.2 sai cấu trúc 9 cột, số Cảnh báo, hoặc mất hyperlink")
            else:
                gs22 = [int(el.get(qn("w:val"))) for el in t22_w[0].rows[0]._tr.findall(".//" + qn("w:gridSpan"))]
                if gs22 != [3, 3]:
                    fails.append(f"show_warning=True bảng 2.2 sai gridSpan (cần [3, 3]): {gs22}")
                if _cell_fill(t22_w[0].rows[1].cells[7]) != "FFC000" \
                        or _cell_color(t22_w[0].rows[1].cells[7]) != "FFFFFF" \
                        or _cell_fill(t22_w[0].rows[2].cells[7]) != "FFFFFF" \
                        or _cell_color(t22_w[0].rows[2].cells[7]) != "000000":
                    fails.append("show_warning=True bảng 2.2 cột Cảnh báo sai màu đồng bộ SAMPLE.docx")

            if len(t52_w) != 2 or any(
                    len(t.rows[0].cells) != 6
                    or len(t._tbl.tblGrid.findall(qn("w:gridCol"))) != 6
                    or t.rows[0].cells[4].text.strip() != "Cảnh báo"
                    for t in t52_w):
                fails.append("show_warning=True bảng 5.2.x sai cấu trúc 6 cột / tblGrid")
            elif t52_w[1].rows[-1].cells[4].text.strip() != "2":
                fails.append(f"show_warning=True bảng 5.2.2 Tổng cộng Cảnh báo sai: {t52_w[1].rows[-1].cells[4].text!r}")

        # 11. export_pdf & write_report không nuốt lỗi mù + ExportAsFixedFormat
        import contextlib
        import io
        import types
        from unittest import mock

        with mock.patch.object(report.shutil, "which", return_value=None):
            fake_err_mod = types.ModuleType("win32com.client")

            def _raise_com(_prog):
                raise RuntimeError("Simulated Word COM lock")

            fake_err_mod.DispatchEx = _raise_com
            fake_err_mod.Dispatch = _raise_com
            fake_pkg = types.ModuleType("win32com")
            fake_pkg.client = fake_err_mod
            with mock.patch.dict(sys.modules, {"win32com": fake_pkg, "win32com.client": fake_err_mod}):
                res_err = report.export_pdf(docx)
                if res_err != "" or "Simulated Word COM lock" not in (report.LAST_PDF_ERROR or ""):
                    fails.append(f"export_pdf nuốt lỗi Word COM: res={res_err!r}, err={report.LAST_PDF_ERROR!r}")
                buf = io.StringIO()
                with mock.patch.object(report, "build", return_value={"path": str(docx)}), \
                        contextlib.redirect_stdout(buf):
                    pipeline.write_report(
                        {"project": PROJ}, d,
                        pipeline.Options(template=ROOT / "Assets" / "SAMPLE.docx"),
                        no_pdf=False,
                    )
                if "Simulated Word COM lock" not in buf.getvalue():
                    fails.append(f"write_report không in lý do lỗi PDF: {buf.getvalue()!r}")

            with mock.patch.dict(sys.modules, {"win32com": None, "win32com.client": None}):
                res_imp = report.export_pdf(docx)
                if res_imp != "" or "pip install pywin32" not in (report.LAST_PDF_ERROR or ""):
                    fails.append(f"export_pdf không báo thiếu pywin32: {report.LAST_PDF_ERROR!r}")
                ok_miss, err_miss = report.update_toc(docx)
                if ok_miss or "pip install pywin32" not in err_miss:
                    fails.append(f"update_toc khi thiếu pywin32 phải trả (False, msg): {(ok_miss, err_miss)!r}")

            calls: dict[str, object] = {}

            class _FakeToc:
                def Update(self):
                    calls["toc_update"] = True

                def UpdatePageNumbers(self):
                    calls["toc_pages"] = True

            class _FakeDoc:
                TablesOfContents = [_FakeToc()]

                class Fields:
                    @staticmethod
                    def Update():
                        calls["fields"] = True

                @staticmethod
                def Repaginate():
                    calls["repaginate"] = int(calls.get("repaginate") or 0) + 1

                @staticmethod
                def Save():
                    calls["save"] = True

                @staticmethod
                def ExportAsFixedFormat(OutputFileName, ExportFormat):
                    calls["export"] = (OutputFileName, ExportFormat)

                @staticmethod
                def Close(SaveChanges=0):
                    calls["close"] = SaveChanges

            class _FakeWord:
                Visible = True
                DisplayAlerts = 1

                class Documents:
                    @staticmethod
                    def Open(path, ReadOnly=False, AddToRecentFiles=False):
                        calls["open"] = (path, ReadOnly, AddToRecentFiles)
                        return _FakeDoc()

                @staticmethod
                def Quit():
                    calls["quit"] = True

            fake_ok = types.ModuleType("win32com.client")
            fake_ok.DispatchEx = lambda _p: _FakeWord()
            fake_ok_pkg = types.ModuleType("win32com")
            fake_ok_pkg.client = fake_ok
            with mock.patch.dict(sys.modules, {"win32com": fake_ok_pkg, "win32com.client": fake_ok}):
                res_ok = report.export_pdf(docx)
                exp_pdf = str(docx.resolve().with_suffix(".pdf"))
                if res_ok != exp_pdf or report.LAST_PDF_ERROR != "":
                    fails.append(f"export_pdf thành công sai kết quả: {res_ok!r}, err={report.LAST_PDF_ERROR!r}")
                if calls.get("export") != (exp_pdf, 17) or calls.get("close") != 0 or not calls.get("quit"):
                    fails.append(f"export_pdf không dùng ExportAsFixedFormat/Close(0)/Quit đúng chuẩn: {calls!r}")

            # 12. Nhánh CLSIDToPackageMap → fallback sang win32com.client.dynamic.Dispatch + cập nhật TOC
            calls.clear()
            fake_dyn_mod = types.ModuleType("win32com.client.dynamic")

            def _dyn_dispatch(_prog):
                calls["dynamic_dispatch"] = _prog
                return _FakeWord()

            fake_dyn_mod.Dispatch = _dyn_dispatch
            fake_clsid_mod = types.ModuleType("win32com.client")

            def _raise_gen_py(_prog):
                raise AttributeError(
                    "module 'win32com.gen_py.00020905-0000-0000-C000-000000000046x0x8x7' "
                    "has no attribute 'CLSIDToPackageMap'"
                )

            fake_clsid_mod.DispatchEx = _raise_gen_py
            fake_clsid_mod.dynamic = fake_dyn_mod
            fake_clsid_pkg = types.ModuleType("win32com")
            fake_clsid_pkg.client = fake_clsid_mod
            with mock.patch.dict(sys.modules, {
                "win32com": fake_clsid_pkg,
                "win32com.client": fake_clsid_mod,
                "win32com.client.dynamic": fake_dyn_mod,
            }):
                res_dyn = report.export_pdf(docx)
                exp_pdf = str(docx.resolve().with_suffix(".pdf"))
                if res_dyn != exp_pdf or calls.get("dynamic_dispatch") != "Word.Application":
                    fails.append(f"export_pdf không fallback dynamic.Dispatch khi lỗi CLSIDToPackageMap: res={res_dyn!r}, calls={calls!r}")
                if calls.get("repaginate") != 2 or not calls.get("toc_update") \
                        or not calls.get("toc_pages") or not calls.get("fields") or not calls.get("save"):
                    fails.append(f"export_pdf thiếu bước cập nhật TOC/Repaginate/Save: {calls!r}")

                # update_toc chỉ cập nhật TOC + Save, KHÔNG gọi ExportAsFixedFormat
                calls.clear()
                ok_toc, err_toc = report.update_toc(docx)
                if not ok_toc or err_toc or "export" in calls \
                        or calls.get("repaginate") != 2 or not calls.get("toc_update") \
                        or not calls.get("toc_pages") or not calls.get("fields") \
                        or not calls.get("save") or calls.get("close") != 0 or not calls.get("quit"):
                    fails.append(f"update_toc sai hành vi COM: ok={ok_toc}, err={err_toc!r}, calls={calls!r}")

            # write_report mặc định không xuất PDF, chỉ gọi update_toc
            with mock.patch.object(report, "build", return_value={"path": str(docx)}), \
                    mock.patch.object(report, "update_toc", return_value=(True, "")) as m_toc, \
                    mock.patch.object(report, "export_pdf_with_reason") as m_exp:
                pipeline.write_report({"project": PROJ}, d, pipeline.Options(template=ROOT / "Assets" / "SAMPLE.docx"))
                if m_toc.call_count != 1 or m_exp.call_count != 0:
                    fails.append(f"write_report mặc định phải gọi update_toc không xuất PDF: toc={m_toc.call_count}, exp={m_exp.call_count}")

        # 13. Map Hạng mục / Hình thức / Phiên bản (.0) từ Master + mặc định không xuất PDF + đọc lại VA_Grouped
        from src import master_input as _mi_mod
        ver_wb_path = out / "Master_VerCheck.xlsx"
        for raw_ver, exp_ver in ((1.0, "v1.0"), (2.0, "v2.0"), (1, "v1.0"), ("1.0.1", "1.0.1"), ("v2.0", "v2.0")):
            vwb = openpyxl.Workbook()
            vws = vwb.active
            vws.title = _mi_mod.INFO_SHEET
            vws.cell(4, 1, "Phiên bản")
            vws.cell(4, 2, raw_ver)
            vwb.save(str(ver_wb_path))
            vwb.close()
            got_ver = _mi_mod.read_info(ver_wb_path).get("version")
            if got_ver != exp_ver:
                fails.append(f"master_input.read_info version={raw_ver!r} đọc thành {got_ver!r}, cần {exp_ver!r}")

        custom_master = out / "Master_Custom.xlsx"
        wb_cm = openpyxl.load_workbook(str(MASTER))
        ws_cm1 = wb_cm["2. Thông tin chung"]
        for r in range(1, ws_cm1.max_row + 1):
            lbl = str(ws_cm1.cell(r, 1).value or "").strip().lower()
            if lbl == "hạng mục thực hiện":
                ws_cm1.cell(r, 2).value = "Đánh giá an toàn thông tin cụm máy chủ giao dịch nội bộ"
            elif lbl == "hình thức đánh giá":
                ws_cm1.cell(r, 2).value = "Rà quét có xác thực và rà soát cấu hình CIS Level 1"
            elif lbl == "phiên bản":
                ws_cm1.cell(r, 2).value = 1.0
        wb_cm.save(str(custom_master))
        wb_cm.close()

        proj_master_out = d / f"{PROJ}_Master.xlsx"
        wb_mo = openpyxl.load_workbook(str(proj_master_out))
        ws_vg = wb_mo["VA_Grouped"]
        vg_hdr = [str(ws_vg.cell(1, c).value or "").strip() for c in range(1, ws_vg.max_column + 1)]
        title_c = vg_hdr.index("Nguyên nhân gốc") + 1
        desc_c = vg_hdr.index("Mô tả") + 1
        sol_c = vg_hdr.index("Khuyến nghị khắc phục") + 1
        imp_c = vg_hdr.index("Ảnh hưởng") + 1
        code_c = vg_hdr.index("Mã nhóm") + 1
        first_mc = str(ws_vg.cell(2, code_c).value or "").strip()
        expected_title = "Tiêu đề nhóm lỗ hổng đã chỉnh trực tiếp trong VA_Grouped"
        expected_desc = "Mô tả tiếng Việt đã chuẩn hoá trực tiếp trong VA_Grouped cho lỗ hổng MC-01."
        expected_sol = "Khuyến nghị tiếng Việt trực tiếp từ VA_Grouped: cập nhật bản vá bảo mật mới nhất."
        expected_imp = "Ảnh hưởng trực tiếp từ VA_Grouped: có thể chiếm quyền quản trị máy chủ."
        ws_vg.cell(2, title_c).value = expected_title
        ws_vg.cell(2, desc_c).value = expected_desc
        ws_vg.cell(2, sol_c).value = expected_sol
        ws_vg.cell(2, imp_c).value = expected_imp
        wb_mo.save(str(proj_master_out))
        wb_mo.close()

        pdf_out = d / f"{PROJ}_Report.pdf"
        if pdf_out.exists():
            pdf_out.unlink()
        p_re = run("generate_report.py", "--out", str(out), "--system", PROJ,
                   "--master", str(custom_master), "--nessus", str(FIXTURE))
        if p_re.returncode != 0:
            fails.append(f"generate_report lần 2 lỗi rc={p_re.returncode}\n{p_re.stdout}\n{p_re.stderr}")
        if pdf_out.exists():
            fails.append(f"generate_report mặc định không được xuất PDF khi chưa truyền --pdf: {pdf_out}")
        if "đọc lại từ sheet VA_Grouped" not in (p_re.stdout or "") \
                or "Ảnh hưởng" not in (p_re.stdout or "") \
                or "Mô tả" not in (p_re.stdout or "") \
                or "Khuyến nghị" not in (p_re.stdout or ""):
            fails.append(f"generate_report không báo đã đọc lại Ảnh hưởng/Mô tả/Khuyến nghị từ VA_Grouped:\n{p_re.stdout}")

        doc2 = Document(str(docx))
        t0_2 = [t for t in doc2.tables if "Tên tài liệu" in (t.rows[0].cells[0].text or "")][0]
        t0_2_kv = {(r.cells[0].text or "").strip(): (r.cells[1].text or "").strip()
                   for r in t0_2.rows if len(r.cells) >= 2}
        if t0_2_kv.get("Hạng mục") != "Đánh giá an toàn thông tin cụm máy chủ giao dịch nội bộ" \
                or t0_2_kv.get("Hình thức đánh giá") != "Rà quét có xác thực và rà soát cấu hình CIS Level 1" \
                or not t0_2_kv.get("Phiên bản", "").startswith("v1.0 /"):
            fails.append(f"DOCX không map đúng Hạng mục / Hình thức / Phiên bản (v1.0) từ Master: {t0_2_kv}")

        mc_idx = next((i for i, p in enumerate(doc2.paragraphs)
                       if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))
                       and p.text.strip().startswith(f"{first_mc}.")), None)
        if mc_idx is None:
            fails.append(f"Không tìm thấy thẻ {first_mc} sau generate_report lần 2")
        else:
            card_slice = doc2.paragraphs[mc_idx:mc_idx + 8]
            if expected_title not in (card_slice[0].text or ""):
                fails.append(f"Thẻ {first_mc} trong DOCX không nhận 'Nguyên nhân gốc' từ VA_Grouped: {card_slice[0].text!r}")
            if not any(expected_desc in (p.text or "") for p in card_slice):
                fails.append(f"Thẻ {first_mc} trong DOCX không nhận 'Mô tả' từ VA_Grouped")
            if not any(expected_imp in (p.text or "") for p in card_slice):
                fails.append(f"Thẻ {first_mc} trong DOCX không nhận 'Ảnh hưởng' từ VA_Grouped")
            if not any(expected_sol in (p.text or "") for p in card_slice) \
                    or any("khuyến nghị khác trong tệp đính kèm" in (p.text or "") for p in card_slice):
                fails.append(f"Thẻ {first_mc} trong DOCX sai 'Khuyến nghị' hoặc còn nối đuôi cũ từ VA_Grouped")
            for p in card_slice:
                if expected_imp in (p.text or "") and list(p._p.iter(qn("w:highlight"))):
                    fails.append(f"Đoạn Ảnh hưởng của {first_mc} vẫn bị highlight vàng dù đã điền trong VA_Grouped")

        wb_mo2 = openpyxl.load_workbook(str(proj_master_out))
        ws_vg2 = wb_mo2["VA_Grouped"]
        kept_title = str(ws_vg2.cell(2, title_c).value or "").strip()
        kept_desc = str(ws_vg2.cell(2, desc_c).value or "").strip()
        kept_sol = str(ws_vg2.cell(2, sol_c).value or "").strip()
        kept_imp = str(ws_vg2.cell(2, imp_c).value or "").strip()
        wb_mo2.close()
        if (kept_title, kept_desc, kept_sol, kept_imp) != (expected_title, expected_desc, expected_sol, expected_imp):
            fails.append(f"Master VA_Grouped làm mất dữ liệu đã sửa sau khi đồng bộ lại: {(kept_title, kept_desc, kept_sol, kept_imp)!r}")

        # 13b. Chạy generate_report.py với --no-master cũng phải đọc lại VA_Grouped vào DOCX
        sol_nomaster = "Khuyến nghị bổ sung khi chạy --no-master từ VA_Grouped."
        wb_mo3 = openpyxl.load_workbook(str(proj_master_out))
        wb_mo3["VA_Grouped"].cell(2, sol_c).value = sol_nomaster
        wb_mo3.save(str(proj_master_out))
        wb_mo3.close()
        p_nm = run("generate_report.py", "--out", str(out), "--system", PROJ,
                   "--master", str(custom_master), "--nessus", str(FIXTURE), "--no-master", "--no-pdf")
        if p_nm.returncode != 0:
            fails.append(f"generate_report --no-master lỗi rc={p_nm.returncode}\n{p_nm.stdout}\n{p_nm.stderr}")
        doc3 = Document(str(docx))
        mc3_idx = next((i for i, p in enumerate(doc3.paragraphs)
                        if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))
                        and p.text.strip().startswith(f"{first_mc}.")), None)
        if mc3_idx is None or not any(sol_nomaster in (p.text or "") for p in doc3.paragraphs[mc3_idx:mc3_idx + 8]):
            fails.append("generate_report --no-master không đọc lại Khuyến nghị từ VA_Grouped")

        # 14. Bảo vệ description/solutions/title tiếng Việt từ va_groups_vi.json khi Master cũ chỉ có text tiếng Anh thô
        import json as _json
        vi_desc = "Mô tả tiếng Việt từ va_groups_vi.json phải được giữ nguyên, không bị synopsis tiếng Anh cũ ghi đè."
        vi_sol = "Khuyến nghị tiếng Việt từ va_groups_vi.json phải được giữ nguyên, không bị solutions tiếng Anh cũ ghi đè."
        vi_title = "Tiêu đề tiếng Việt từ va_groups_vi.json"
        vi_ctx = {
            "project": PROJ,
            "groups": [{
                "code": first_mc,
                "title": "Raw Nessus English Title",
                "description": "Raw Nessus English description for service XYZ.",
                "synopsis": "Short English synopsis.",
                "solutions": "Raw Nessus English remediation steps.",
                "n_solution": 2,
                "impact": "",
            }],
        }
        vi_json_dir = out / "vi_guard_test"
        vi_json_dir.mkdir(parents=True, exist_ok=True)
        (vi_json_dir / "va_groups_vi.json").write_text(_json.dumps({
            "groups": {first_mc: {"title": vi_title, "description": vi_desc, "solutions": vi_sol}}
        }, ensure_ascii=False), encoding="utf-8")
        wb_old_m = openpyxl.Workbook()
        ws_old = wb_old_m.active
        ws_old.title = "VA_Grouped"
        ws_old.append(["STT", "Mã nhóm", "Nguyên nhân gốc", "Mô tả", "Khuyến nghị khắc phục", "Ảnh hưởng"])
        ws_old.append([1, first_mc, "Raw Nessus English Title", "Short English synopsis.", "Raw Nessus English remediation steps.", ""])
        wb_old_m.save(str(vi_json_dir / f"{PROJ}_Master.xlsx"))
        wb_old_m.close()
        pipeline.apply_va_groups_vi(vi_ctx, vi_json_dir)
        pipeline.apply_master_va_grouped(vi_ctx, vi_json_dir, PROJ)
        if vi_ctx["groups"][0]["description"] != vi_desc \
                or vi_ctx["groups"][0]["solutions"] != vi_sol \
                or vi_ctx["groups"][0]["title"] != vi_title:
            fails.append(f"text tiếng Anh cũ trong Master ghi đè va_groups_vi.json: {vi_ctx['groups'][0]!r}")

        # 15. Chạy generate_report (không truyền --master) phải giữ nguyên 100% chữ điền tay trong Master
        #     (cả VA_Grouped lẫn sheet 1/2), đồng thời vẫn tính lại điểm VA & Audit mới.
        import os as _os
        import time as _time
        hand_title = "Tiêu đề sửa tay nguyên văn (không được tự tính lại)"
        hand_desc = "Mô tả sửa tay nhiều dòng:\n- Dòng 1 giữ nguyên dấu gạch\n- Dòng 2 giữ nguyên"
        hand_sol = "Khuyến nghị sửa tay:\n- Bước 1 giữ nguyên\n- Bước 2 giữ nguyên"
        hand_imp = "Ảnh hưởng sửa tay giữ nguyên 100%"
        hand_conclusion = "Kết luận do người dùng tự nhập trong Master đầu ra."

        wb_h = openpyxl.load_workbook(str(proj_master_out))
        ws_hg = wb_h["VA_Grouped"]
        ws_hg.cell(2, title_c).value = hand_title
        ws_hg.cell(2, desc_c).value = hand_desc
        ws_hg.cell(2, sol_c).value = hand_sol
        ws_hg.cell(2, imp_c).value = hand_imp
        ws_h1 = wb_h["2. Thông tin chung"]
        for r1 in range(1, ws_h1.max_row + 1):
            if str(ws_h1.cell(r1, 1).value or "").strip().lower() == "kết luận":
                ws_h1.cell(r1, 2).value = hand_conclusion
                break
        wb_h.save(str(proj_master_out))
        wb_h.close()

        # Đổi kết quả 1 file Audit và điểm/mức độ trong 1 file VA để kiểm chứng vẫn cập nhật kết quả số liệu
        first_audit = next(p for p in sorted(d.rglob("*_Audit.xlsx"))
                           if p.is_file() and not p.name.startswith("~$"))
        wb_au_edit = openpyxl.load_workbook(str(first_audit))
        ws_ck_edit = wb_au_edit["Checklist"]
        au_hdr_e = [str(ws_ck_edit.cell(6, c).value or "").strip() for c in range(1, ws_ck_edit.max_column + 1)]
        res_col_e = au_hdr_e.index("Kết quả") + 1
        changed_au_row = None
        for r_e in range(7, ws_ck_edit.max_row + 1):
            cur_r = str(ws_ck_edit.cell(r_e, res_col_e).value or "").strip()
            if cur_r and cur_r != "Đạt":
                ws_ck_edit.cell(r_e, res_col_e).value = "Đạt"
                changed_au_row = r_e
                break
        wb_au_edit.save(str(first_audit))
        wb_au_edit.close()

        p_pres = run("generate_report.py", "--out", str(out), "--system", PROJ, "--nessus", str(FIXTURE))
        if p_pres.returncode != 0:
            fails.append(f"generate_report bảo toàn Master lỗi rc={p_pres.returncode}\n{p_pres.stdout}\n{p_pres.stderr}")
        p_pres2 = run("generate_report.py", "--out", str(out), "--system", PROJ, "--nessus", str(FIXTURE))
        if p_pres2.returncode != 0:
            fails.append(f"generate_report lần 2 bảo toàn Master lỗi rc={p_pres2.returncode}")

        wb_h2 = openpyxl.load_workbook(str(proj_master_out))
        ws_hg2 = wb_h2["VA_Grouped"]
        got_hand = (
            ws_hg2.cell(2, title_c).value,
            ws_hg2.cell(2, desc_c).value,
            ws_hg2.cell(2, sol_c).value,
            ws_hg2.cell(2, imp_c).value,
        )
        got_concl = next(
            (wb_h2["2. Thông tin chung"].cell(r1, 2).value
             for r1 in range(1, wb_h2["2. Thông tin chung"].max_row + 1)
             if str(wb_h2["2. Thông tin chung"].cell(r1, 1).value or "").strip().lower() == "kết luận"),
            None,
        )
        n_cf_vg = len(list(ws_hg2.conditional_formatting))
        n_cf_s1 = len(list(wb_h2["2. Thông tin chung"].conditional_formatting))
        pass_tot_after = sum(int(wb_h2["Audit"].cell(r_a, 7).value or 0)
                             for r_a in range(3, wb_h2["Audit"].max_row + 1))
        wb_h2.close()
        if got_hand != (hand_title, hand_desc, hand_sol, hand_imp):
            fails.append(f"generate_report tự ý ghi đè chữ điền tay trong VA_Grouped: {got_hand!r}")
        if got_concl != hand_conclusion:
            fails.append(f"generate_report làm mất 'Kết luận' điền tay trong sheet 1: {got_concl!r}")
        if n_cf_vg > 1 or n_cf_s1 > 1:
            fails.append(f"Conditional Formatting bị nhân đôi sau chạy lại Master: vg={n_cf_vg}, s1={n_cf_s1}")
        if changed_au_row is not None and pass_tot_after <= 0:
            fails.append("Master sheet Audit không cập nhật lại số Pass sau khi sửa _Audit.xlsx")

        # 15b. Nếu xlsx/<Proj>_Master.xlsx mới hơn <Proj>_Master.xlsx (mtime cao hơn), phải nhận bản mới nhất đó
        sub_master = d / "xlsx" / f"{PROJ}_Master.xlsx"
        if sub_master.is_file():
            wb_sm = openpyxl.load_workbook(str(sub_master))
            ws_smg = wb_sm["VA_Grouped"]
            sub_desc = "Mô tả mới hơn sửa trong xlsx/<Proj>_Master.xlsx."
            sub_sol = "Khuyến nghị mới hơn sửa trong xlsx/<Proj>_Master.xlsx."
            ws_smg.cell(2, desc_c).value = sub_desc
            ws_smg.cell(2, sol_c).value = sub_sol
            wb_sm.save(str(sub_master))
            wb_sm.close()
            t_now = _time.time() + 10
            _os.utime(sub_master, (t_now, t_now))
            p_sub = run("generate_report.py", "--out", str(out), "--system", PROJ, "--nessus", str(FIXTURE))
            if p_sub.returncode != 0:
                fails.append(f"generate_report với xlsx/Master mới hơn lỗi rc={p_sub.returncode}")
            wb_h3 = openpyxl.load_workbook(str(proj_master_out))
            got_sub = (wb_h3["VA_Grouped"].cell(2, desc_c).value, wb_h3["VA_Grouped"].cell(2, sol_c).value)
            wb_h3.close()
            if got_sub != (sub_desc, sub_sol):
                fails.append(f"Không nhận nội dung mới hơn từ xlsx/_Master.xlsx: {got_sub!r}")

        # 16. Thẻ MC-xx nhiều đoạn (\n / \n\n) phải tách thành từng <w:p> riêng, không dùng <w:br/> trong Justify
        mp_docx = out / "multi_para_cards.docx"
        mp_groups = [
            {
                "code": "MC-01",
                "title": "Lỗ hổng nhiều đoạn",
                "severity": "Cao",
                "report_level": "Cao",
                "cvss_max": 7.5,
                "cvss_version": "3.1",
                "cvss_vector": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:N/A:N",
                "exposure": "Cao",
                "hosts": ["10.0.0.1", "10.0.0.2"],
                "host_names": ["SRV-01", "SRV-02"],
                "n_hosts": 2,
                "cves": "CVE-2024-0001",
                "mskb": "—",
                "breakdown": "2 phát hiện (2 Cao)",
                "description": "Đoạn mô tả 1 có câu dài.\n\nĐoạn mô tả 2 có câu tiếp.",
                "impact": "Máy 10.0.0.1: Lộ dữ liệu nhạy cảm.\n\nMáy 10.0.0.2: Gián đoạn dịch vụ.\nMáy 10.0.0.3: Leo thang đặc quyền.",
                "solutions": "- Bước 1: Vá bản cập nhật mới nhất.\n- Bước 2: Giới hạn truy cập mạng.",
                "n_solution": 0,
                "_master_locked": {"description", "solutions", "impact"},
            },
            {
                "code": "MC-02",
                "title": "Lỗ hổng kế tiếp",
                "severity": "Trung bình",
                "report_level": "Trung bình",
                "cvss_max": 5.3,
                "cvss_version": "3.1",
                "cvss_vector": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:N/A:N",
                "exposure": "Thấp",
                "hosts": ["10.0.0.2"],
                "host_names": ["SRV-02"],
                "n_hosts": 1,
                "cves": "CVE-2024-0002",
                "mskb": "—",
                "breakdown": "1 phát hiện (1 Trung bình)",
                "description": "Mô tả MC-02 đơn giản.",
                "impact": "Ảnh hưởng mức trung bình.",
                "solutions": "Cập nhật cấu hình an toàn.",
                "n_solution": 0,
            },
        ]
        mp_host = NesHost(ip="10.0.0.1", hostname="SRV-01", os="Windows Server 2022", os_family="WIN")
        report.build({"project": PROJ, "date": "09/12/2026", "hosts": [mp_host],
                      "groups": mp_groups, "checklist": au_ck, "meta": {}},
                     mp_docx, ROOT / "Assets" / "SAMPLE.docx")
        mp_doc = Document(str(mp_docx))
        mp_paras = [p for p in mp_doc.paragraphs
                    if not (p.style is not None and (p.style.name or "").lower().startswith("toc"))]
        p_mc1 = next((i for i, p in enumerate(mp_paras) if p.text.strip().startswith("MC-01.")), None)
        p_mc2 = next((i for i, p in enumerate(mp_paras) if p.text.strip().startswith("MC-02.")), None)
        if p_mc1 is None or p_mc2 is None or p_mc2 <= p_mc1:
            fails.append(f"Thứ tự thẻ MC-01 / MC-02 sai khi có nhiều đoạn: mc1={p_mc1}, mc2={p_mc2}")
        else:
            mc1_slice = mp_paras[p_mc1:p_mc2]
            lbl_idx = {}
            for off, p in enumerate(mc1_slice):
                tx = p.text.strip()
                if tx in ("Mô tả", "Ảnh hưởng", "Khuyến nghị") and tx not in lbl_idx:
                    lbl_idx[tx] = off
            if set(lbl_idx) != {"Mô tả", "Ảnh hưởng", "Khuyến nghị"}:
                fails.append(f"MC-01 thiếu mini-title trong đoạn slice: {[p.text.strip() for p in mc1_slice]!r}")
            else:
                desc_ps = mc1_slice[lbl_idx["Mô tả"] + 1:lbl_idx["Ảnh hưởng"]]
                imp_ps = mc1_slice[lbl_idx["Ảnh hưởng"] + 1:lbl_idx["Khuyến nghị"]]
                rec_ps = mc1_slice[lbl_idx["Khuyến nghị"] + 1:]
                if len(desc_ps) < 3 or len(imp_ps) != 3 or len(rec_ps) != 2:
                    fails.append(
                        f"Số đoạn <w:p> MC-01 sai: desc={len(desc_ps)}, imp={len(imp_ps)}, rec={len(rec_ps)}"
                    )
                for sec_name, sec_ps in (("Mô tả", desc_ps), ("Ảnh hưởng", imp_ps), ("Khuyến nghị", rec_ps)):
                    for sp_idx, p in enumerate(sec_ps):
                        if list(p._p.iter(qn("w:br"))):
                            fails.append(f"MC-01 mục {sec_name} đoạn {sp_idx} vẫn còn <w:br/> làm giãn Justify")
                    if len(sec_ps) >= 2:
                        sp0 = sec_ps[0]._p.find(".//" + qn("w:spacing"))
                        if sp0 is None or int(sp0.get(qn("w:after")) or 0) <= 0:
                            fails.append(f"MC-01 mục {sec_name} thiếu spacing w:after giữa các đoạn tách")
                for p in imp_ps:
                    jc = p._p.find(".//" + qn("w:jc"))
                    if jc is None or jc.get(qn("w:val")) != "both":
                        fails.append("MC-01 Ảnh hưởng mất pPr căn đều Justify (w:jc=both) trên đoạn tách")

        # 17. Đánh số Phụ lục động (A, B, C, D, E...) cho cả 3 kịch bản: chỉ Linux, WIN+LNX, và 4 họ OS
        def _heading_texts(doc_obj):
            out_h = []
            for p in doc_obj.paragraphs:
                if p.style is not None and (p.style.name or "").lower().startswith("toc"):
                    continue
                t = (p.text or "").strip()
                if t.upper().startswith("PHỤ LỤC ") or re.match(r"^[A-Z]\.\d+\.\s*Kết quả chi tiết", t):
                    out_h.append(t)
            return out_h

        # (a) Chỉ có Linux/Ubuntu -> PHỤ LỤC A (LINUX) + A.1 + PHỤ LỤC B (CVSS), không có PHỤ LỤC C
        lnx_only_docx = out / "apx_lnx_only.docx"
        h_lnx = NesHost(
            ip="10.50.0.1", hostname="LNX-ONLY-01",
            os="Ubuntu 24.04", os_family="LNX",
            audits=[NesAudit(code=au_ck.criteria("LNX")[0].code, check_name="L1", result="FAILED")],
        )
        report.build({"project": PROJ, "date": "10/12/2026", "hosts": [h_lnx],
                      "groups": [], "checklist": au_ck, "meta": {}},
                     lnx_only_docx, ROOT / "Assets" / "SAMPLE.docx")
        d_lnx = Document(str(lnx_only_docx))
        h_lnx_list = _heading_texts(d_lnx)
        bms_lnx = {el.get(qn("w:name")) for el in d_lnx.element.body.iter(qn("w:bookmarkStart"))}
        hl_lnx = [el.get(qn("w:anchor")) for el in d_lnx.element.body.iter(qn("w:hyperlink"))
                  if (el.get(qn("w:anchor")) or "").startswith("Appendix_")]
        if not any(t.startswith("PHỤ LỤC A.") and "LINUX" in t.upper() for t in h_lnx_list) \
                or not any(t.startswith("A.1.") for t in h_lnx_list) \
                or not any(t.startswith("PHỤ LỤC B.") and "CVSS" in t.upper() for t in h_lnx_list) \
                or any(t.startswith("PHỤ LỤC C.") for t in h_lnx_list):
            fails.append(f"Phụ lục động (chỉ Linux) sai tiêu đề: {h_lnx_list!r}")
        if "Appendix_A_1" not in bms_lnx or hl_lnx != ["Appendix_A_1"]:
            fails.append(f"Phụ lục động (chỉ Linux) sai bookmark/hyperlink 5.2: bm={bms_lnx!r}, hl={hl_lnx!r}")

        # (b) Windows + Linux -> PHỤ LỤC A (WINDOWS), PHỤ LỤC B (LINUX), PHỤ LỤC C (CVSS)
        win_lnx_docx = out / "apx_win_lnx.docx"
        h_win = NesHost(ip="10.50.0.2", hostname="WIN-01", os="Windows Server 2022", os_family="WIN")
        report.build({"project": PROJ, "date": "10/12/2026", "hosts": [h_win, h_lnx],
                      "groups": [], "checklist": au_ck, "meta": {}},
                     win_lnx_docx, ROOT / "Assets" / "SAMPLE.docx")
        h_wl = _heading_texts(Document(str(win_lnx_docx)))
        if not any(t.startswith("PHỤ LỤC A.") and "WINDOWS" in t.upper() for t in h_wl) \
                or not any(t.startswith("PHỤ LỤC B.") and "LINUX" in t.upper() for t in h_wl) \
                or not any(t.startswith("PHỤ LỤC C.") and "CVSS" in t.upper() for t in h_wl):
            fails.append(f"Phụ lục động (WIN+LNX) sai tiêu đề: {h_wl!r}")

        # (c) 4 họ OS (WIN + LNX + NET + ESXI) -> PHỤ LỤC A..D và CVSS tự nhảy sang PHỤ LỤC E
        four_docx = out / "apx_4fam.docx"
        h_net = NesHost(ip="10.50.0.3", hostname="SW-CORE-01", os="Cisco IOS XE", os_family="NET")
        h_esx = NesHost(ip="10.50.0.4", hostname="ESXI-01", os="VMware ESXi 8.0", os_family="ESXI")
        report.build({"project": PROJ, "date": "10/12/2026", "hosts": [h_win, h_lnx, h_net, h_esx],
                      "groups": [], "checklist": au_ck, "meta": {}},
                     four_docx, ROOT / "Assets" / "SAMPLE.docx")
        d_4 = Document(str(four_docx))
        h_4 = _heading_texts(d_4)
        for want_pfx, want_kw in (
            ("PHỤ LỤC A.", "WINDOWS"),
            ("PHỤ LỤC B.", "LINUX"),
            ("PHỤ LỤC C.", "THIẾT BỊ MẠNG"),
            ("PHỤ LỤC D.", "ESXI"),
            ("PHỤ LỤC E.", "CVSS"),
        ):
            if not any(t.startswith(want_pfx) and want_kw in t.upper() for t in h_4):
                fails.append(f"Phụ lục động (4 họ) thiếu '{want_pfx} ... {want_kw}': {h_4!r}")
        for sub_pfx in ("A.1.", "B.1.", "C.1.", "D.1."):
            if not any(t.startswith(sub_pfx) for t in h_4):
                fails.append(f"Phụ lục động (4 họ) thiếu mục con {sub_pfx}: {h_4!r}")

    shutil.rmtree(out, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — per-host output + MC-xx nhất quán + Audit auto-detect + anti-hardcode OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
