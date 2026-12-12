"""Test v2.0.3: schema Audit động + công thức Đạt/(Tổng−N/A) + recalc-docx — OFFLINE.

    python tests/test_v203_metrics_recalc.py

1. `audit_metrics`: calc_audit_metrics (mẫu số loại N/A), normalize theo config
   (kể cả trạng thái custom), resolve_summary_columns CLI/show-warning.
2. Excel: parse --audit-cols bật cột Cảnh báo ở Tổng hợp nhóm/Summary/Master,
   công thức Tỉ lệ =IF((C−G)=0,"—",D/(C−G)); mặc định không bật vẫn đúng format cũ.
3. Report: --audit-cols chèn cột Cảnh báo vào bảng 2.1 và §5.2/5.3.
4. recalc-docx: detect Phụ lục, xuất XLSX COUNTIFS đúng số liệu, --update-docx
   cập nhật ngược bảng tổng quan/nhóm/theo máy trong DOCX (có backup).
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIX = ROOT / "tests" / "fixtures"
sys.path.insert(0, str(ROOT))


def run_ncs(ws_root: Path, *args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["NCS_ROOT"] = str(ws_root)
    return subprocess.run([PY, "ncs.py", *args], cwd=str(ROOT), env=env,
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def _out_of(p) -> str:
    return f"rc={p.returncode}\nSTDOUT:\n{p.stdout}\nSTDERR:\n{p.stderr}"


def check_metrics_unit(fails: list[str]) -> None:
    from src import audit_metrics as am
    from src import config
    config.load()
    m = am.calc_audit_metrics({"PASSED": 3, "FAILED": 2, "CAUTION": 1, "ERROR": 1,
                                "WARNING": 1, "N/A": 2, "UNASSESSED": 1})
    if (m["total"], m["na"], m["applicable"], m["pass_rate"], m["pass_rate_str"]) != \
            (11, 2, 9, 33.3, "33.3%"):
        fails.append(f"calc_audit_metrics sai (phải Đạt/(Tổng−NA)=3/9): {m}")
    m0 = am.calc_audit_metrics({})
    if m0["applicable"] != 0 or m0["pass_rate"] is not None or m0["pass_rate_str"] != "—":
        fails.append(f"calc rỗng sai: {m0}")
    for raw, want in [("ĐẠT", "PASSED"), ("Pass", "PASSED"), ("KHÔNG ĐẠT", "FAILED"),
                      ("Cảnh báo", "CAUTION"), ("Warning", "WARNING"),
                      ("Lỗi thực thi", "ERROR"), ("Không áp dụng", "N/A"),
                      ("Chưa đánh giá", "UNASSESSED"), ("xyz", None)]:
        got = am.normalize_status_key(raw)
        if got != want:
            fails.append(f"normalize {raw!r}: {got!r} != {want!r}")
    # Trạng thái custom khai báo trong config
    try:
        config.CFG["audit"]["statuses"] = list(am.get_statuses()) + [
            {"key": "CUSTOMX", "label": "Tuỳ chỉnh X", "aliases": ["Tuỳ chỉnh X", "CustomX"],
             "exclude_from_denom": False}]
        if am.normalize_status_key("CustomX") != "CUSTOMX":
            fails.append("normalize không nhận trạng thái custom từ config")
        mc = am.calc_audit_metrics({"PASSED": 1, "CUSTOMX": 1, "N/A": 1})
        if mc["applicable"] != 2 or mc["pass_rate"] != 50.0:
            fails.append(f"calc với custom sai mẫu số: {mc}")
    finally:
        config.load()
    if am.resolve_summary_columns() != ["PASSED", "FAILED"]:
        fails.append(f"mặc định summary_columns sai: {am.resolve_summary_columns()}")
    if am.resolve_summary_columns(show_warning=True) != ["PASSED", "FAILED", "CAUTION"]:
        fails.append(f"--show-warning phải thêm CAUTION sau FAILED: "
                     f"{am.resolve_summary_columns(show_warning=True)}")
    if am.resolve_summary_columns("Đạt,Không đạt,Cảnh báo") != ["PASSED", "FAILED", "CAUTION"]:
        fails.append("resolve từ nhãn tiếng Việt sai")
    disp = am.display_counts({"PASSED": 1, "FAILED": 1, "ERROR": 2, "CAUTION": 3}, ["PASSED", "FAILED"])
    if disp != {"PASSED": 1, "FAILED": 3}:
        fails.append(f"display_counts gộp ERROR->FAILED sai: {disp}")


def _setup_parse_root(tmp: Path, name: str = "DEMO") -> Path:
    if run_ncs(tmp, "init", name).returncode != 0:
        raise RuntimeError(f"init {name} thất bại")
    root = tmp / "projects" / name
    shutil.copy2(FIX / "fixture_small.nessus", root / "input" / "scan.nessus")
    return root


def check_excel_and_report(fails: list[str]) -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_v203_excel_"))
    try:
        root = _setup_parse_root(tmp)
        p = run_ncs(tmp, "parse", "DEMO", "--force", "--audit-cols", "PASSED,FAILED,CAUTION")
        if p.returncode != 0:
            fails.append(f"parse --audit-cols thất bại: {_out_of(p)}")
            return
        audit_xlsx = root / "work" / "xlsx" / "DEMO_Audit.xlsx"
        wb = load_workbook(str(audit_xlsx), data_only=False)
        try:
            ws = wb["Tổng hợp nhóm"]
            headers = [str(ws.cell(6, c).value or "") for c in range(1, 12)]
            if "Cảnh báo" not in headers or "Tỉ lệ Đạt" not in headers:
                fails.append(f"Tổng hợp nhóm thiếu cột Cảnh báo/Tỉ lệ Đạt: {headers}")
            h7 = str(ws.cell(7, 9).value or "")  # I7 khi có CAUTION: A,B,C,D,E,F(CAUTION),G(NA),H,I(rate)
            if "$D7/($C7-$G7)" not in h7 or "($C7-$G7)=0" not in h7:
                fails.append(f"Công thức Tổng cộng phải Đạt/(Tổng−NA) dạng $D7/($C7-$G7): {h7!r}")
            h8 = str(ws.cell(8, 9).value or "")
            if "$D8/($C8-$G8)" not in h8:
                fails.append(f"Công thức dòng nhóm phải $D8/($C8-$G8): {h8[:120]!r}")
            ws_sum = wb["Summary"]
            sub = [str(ws_sum.cell(7, c).value or "") for c in range(1, 14)]
            if "Cảnh báo" not in sub:
                fails.append(f"Summary thiếu cột Cảnh báo: {sub}")
            # Master phải có cột Cảnh báo + % tuân thủ
            ws_m = wb["Audit"] if "Audit" in wb.sheetnames else None
        finally:
            wb.close()
        master_xlsx = root / "work" / "xlsx" / "DEMO_Master.xlsx"
        wb2 = load_workbook(str(master_xlsx), data_only=True)
        try:
            if "Audit" not in wb2.sheetnames:
                fails.append("Master thiếu sheet Audit")
            else:
                hdrs = [str(wb2["Audit"].cell(2, c).value or "") for c in range(1, 16)]
                if "Cảnh báo" not in hdrs or "% tuân thủ" not in hdrs:
                    fails.append(f"sheet Audit (Master) thiếu Cảnh báo/% tuân thủ: {hdrs}")
        finally:
            wb2.close()

        # Report với --audit-cols: bảng 2.1 và §5.2 phải có cột Cảnh báo
        p_rep = run_ncs(tmp, "report", "DEMO", "--audit-cols", "PASSED,FAILED,CAUTION")
        if p_rep.returncode != 0:
            fails.append(f"report --audit-cols thất bại: {_out_of(p_rep)[:1200]}")
            return
        docx_path = root / "report" / "DEMO_Report.docx"
        if not docx_path.is_file():
            fails.append(f"thiếu {docx_path}")
            return
        doc = Document(str(docx_path))
        found21 = found52 = False
        for t in doc.tables:
            head0 = " ".join(c.text for c in t.rows[0].cells) if t.rows else ""
            head1 = " ".join(c.text for c in t.rows[1].cells) if len(t.rows) > 1 else ""
            if "Phạm vi tổng hợp" in head0:
                if "Cảnh báo" in head1 and len(t.rows[1].cells) == 7:
                    found21 = True
            if "Nhóm nội dung" in head0 and "Cảnh báo" in head0:
                found52 = True
        if not found21:
            fails.append("Bảng 2.1 (Phạm vi tổng hợp) không có cột Cảnh báo sau --audit-cols")
        if not found52:
            fails.append("Bảng §5.2/nhóm không có cột Cảnh báo sau --audit-cols")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _add_table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = v
    return t


def _build_recalc_docx(path: Path) -> None:
    doc = Document()
    # Bảng tổng quan theo máy (§7)
    _add_table(doc, ["STT", "Hostname", "IP", "Hệ điều hành", "Tỉ lệ Đạt"],
               [["1", "SRV-01", "10.0.0.1", "Windows Server 2022", "[SL]"],
                ["2", "SRV-02", "10.0.0.2", "Ubuntu 22.04", "[SL]"]])
    # Bảng thống kê theo nhóm (§5.1)
    _add_table(doc, ["STT", "Nhóm nội dung", "ĐẠT", "KHÔNG ĐẠT", "Tỉ lệ Đạt"],
               [["1", "Chính sách tài khoản", "[SL]", "[SL]", "[SL]"],
                ["2", "Truy cập từ xa", "[SL]", "[SL]", "[SL]"],
                ["", "Tổng cộng", "[SL]", "[SL]", "[SL]"]])
    # Bảng theo máy §5.2.1 (SRV-01)
    doc.add_paragraph("5.2.1. Máy chủ SRV-01 – 10.0.0.1", style="Heading 2")
    _add_table(doc, ["STT", "Nhóm nội dung", "ĐẠT", "KHÔNG ĐẠT", "Tỉ lệ Đạt"],
               [["1", "Chính sách tài khoản", "[SL]", "[SL]", "[SL]"],
                ["2", "Truy cập từ xa", "[SL]", "[SL]", "[SL]"],
                ["", "Tổng cộng", "[SL]", "[SL]", "[SL]"]])
    # Phụ lục chi tiết
    doc.add_paragraph("PHỤ LỤC A. KẾT QUẢ KIỂM TRA CẤU HÌNH AN TOÀN", style="Heading 1")
    doc.add_paragraph("A.1. Kết quả chi tiết")
    doc.add_paragraph("SRV-01 (10.0.0.1)")
    _add_table(doc, ["STT", "Cấu hình an toàn", "Kết quả", "Máy chủ ảnh hưởng", "Khuyến nghị"],
               [["1", "Chính sách tài khoản", "Chính sách tài khoản", "Chính sách tài khoản", "Chính sách tài khoản"],
                ["1.1", "Tiêu chí A1", "ĐẠT", "10.0.0.1", "Giữ nguyên"],
                ["1.2", "Tiêu chí A2", "KHÔNG ĐẠT", "10.0.0.1", "Sửa ngay"],
                ["1.3", "Tiêu chí A3", "Cảnh báo", "10.0.0.1", "Theo dõi"],
                ["1.4", "Tiêu chí A4", "Không áp dụng", "10.0.0.1", ""],
                ["2", "Truy cập từ xa", "Truy cập từ xa", "Truy cập từ xa", "Truy cập từ xa"],
                ["2.1", "Tiêu chí B1", "ĐẠT", "", ""],
                ["2.2", "Tiêu chí B2", "ĐẠT", "", ""]])
    doc.add_paragraph("A.2. Kết quả chi tiết")
    doc.add_paragraph("SRV-02 (10.0.0.2)")
    _add_table(doc, ["STT", "Cấu hình an toàn", "Kết quả", "Máy chủ ảnh hưởng", "Khuyến nghị"],
               [["1", "Chính sách tài khoản", "Chính sách tài khoản", "Chính sách tài khoản", "Chính sách tài khoản"],
                ["1.1", "Tiêu chí A1", "KHÔNG ĐẠT", "10.0.0.2", "Sửa ngay"],
                ["1.2", "Tiêu chí A2", "ĐẠT", "10.0.0.2", ""],
                ["2", "Truy cập từ xa", "Truy cập từ xa", "Truy cập từ xa", "Truy cập từ xa"],
                ["2.1", "Tiêu chí B1", "KHÔNG ĐẠT", "", ""],
                ["2.2", "Tiêu chí B2", "Cảnh báo", "", ""]])
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def check_recalc_docx(fails: list[str]) -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_v203_recalc_"))
    try:
        if run_ncs(tmp, "init", "RECALCDEMO").returncode != 0:
            fails.append("init RECALCDEMO thất bại")
            return
        root = tmp / "projects" / "RECALCDEMO"
        docx_path = root / "report" / "RECALCDEMO_Report.docx"
        _build_recalc_docx(docx_path)

        p = run_ncs(tmp, "recalc-docx", "RECALCDEMO", "--docx", str(docx_path),
                    "--audit-cols", "PASSED,FAILED,CAUTION", "--update-docx")
        if p.returncode != 0:
            fails.append(f"recalc-docx thất bại: {_out_of(p)}")
            return
        out_xlsx = root / "work" / "RECALCDEMO_Audit_Recalc.xlsx"
        if not out_xlsx.is_file():
            fails.append(f"thiếu {out_xlsx} (stdout: {(p.stdout or '')[:600]})")
            return
        wb = load_workbook(str(out_xlsx), data_only=False)
        try:
            ws = wb["Checklist"]
            detail = [[str(c.value or "") for c in row] for row in ws.iter_rows(min_row=2)]
            if len(detail) != 10:
                fails.append(f"Checklist recalc phải có 10 dòng chi tiết (bỏ dòng nhóm), có {len(detail)}: {detail}")
            ws_sum = wb["Summary"]
            f_pct = ""
            for row in ws_sum.iter_rows(min_row=2):
                if str(row[1].value or "") == "SRV-01":
                    f_pct = str(row[-1].value or "")
            if "$E2/($D2-$G2)" not in f_pct and "$D2/($C2-$G2)" not in f_pct:
                # Summary: STT,Hostname,Số(total=C),Pass=D,Failed=E,Cảnh=F,NA=G -> % ở cột cuối tham chiếu D/(C-G)
                fails.append(f"Summary % tuân thủ phải dạng Đạt/(Tổng−NA): {f_pct!r}")
            ws_grp = wb["Tổng hợp nhóm"]
            g_formulas = [str(c.value or "") for row in ws_grp.iter_rows(min_row=2) for c in row]
            if not any("COUNTIFS" in f for f in g_formulas):
                fails.append("Tổng hợp nhóm recalc thiếu công thức COUNTIFS")
            if not any("$D" in f and "/($C" in f for f in g_formulas):
                fails.append(f"Tổng hợp nhóm thiếu công thức tỉ lệ Đạt/(Tổng−NA): {g_formulas[:6]}")
        finally:
            wb.close()

        # DOCX đã cập nhật ngược (có backup) và Phụ lục giữ nguyên
        backups = list(docx_path.parent.glob("*_backup_*.docx"))
        if not backups:
            fails.append("thiếu file backup DOCX sau --update-docx")
        doc = Document(str(docx_path))
        overview = group_tbl = per_host_tbl = appendix_tbl = None
        last_heading = ""
        for para in doc.paragraphs:
            t = (para.text or "").strip()
            if t.startswith("5.2."):
                last_heading = t
        # duyệt theo thứ tự bảng: 0 overview, 1 group global, 2 per-host, 3-4 appendix
        if len(doc.tables) >= 3:
            overview, group_tbl, per_host_tbl = doc.tables[0], doc.tables[1], doc.tables[2]
        if overview is not None:
            rates = {row.cells[1].text.strip(): row.cells[4].text.strip()
                     for row in list(overview.rows)[1:]}
            if rates.get("SRV-01") != "60.0%" or rates.get("SRV-02") != "25.0%":
                fails.append(f"Tổng quan theo máy chưa tính lại đúng (SRV-01 3/5=60%, SRV-02 1/4=25%): {rates}")
            hdr = [c.text.strip() for c in overview.rows[0].cells]
            if "Tỉ lệ Đạt" not in hdr:
                fails.append(f"header tổng quan lạ: {hdr}")
        if group_tbl is not None:
            rows_g = [[c.text.strip() for c in row.cells] for row in group_tbl.rows]
            # rows_g[0]=header (có thể đã chèn Cảnh báo), [1]=G1 [2]=G2 [3]=Tổng
            g1 = next((r for r in rows_g if r and "Chính sách tài khoản" in r[1]), None)
            tot = next((r for r in rows_g if r and "Tổng cộng" in r[1]), None)
            if g1 is None or "40.0%" not in " ".join(g1):
                fails.append(f"Nhóm Chính sách tài khoản toàn hệ thống phải 40.0% (2/5): {rows_g}")
            if tot is None or "44.4%" not in " ".join(tot):
                fails.append(f"Dòng Tổng cộng phải 44.4% (4/9): {rows_g}")
            if not any("Cảnh báo" in " ".join(r) for r in rows_g[:1]):
                fails.append(f"Bảng nhóm phải được chèn cột Cảnh báo: {rows_g[0]}")
        if per_host_tbl is not None:
            rows_p = [[c.text.strip() for c in row.cells] for row in per_host_tbl.rows]
            g1 = next((r for r in rows_p if r and "Chính sách tài khoản" in r[1]), None)
            if g1 is None or "33.3%" not in " ".join(g1):
                fails.append(f"Bảng 5.2.1 SRV-01 nhóm Chính sách phải 33.3% (1/3): {rows_p}")
        if len(doc.tables) > 3:
            app = doc.tables[3]
            vals = [c.text.strip() for row in app.rows for c in row.cells]
            if "ĐẠT" not in vals:
                fails.append("Phụ lục bị thay đổi ngoài dự kiến (mất trạng thái ĐẠT gốc)")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main() -> int:
    fails: list[str] = []
    check_metrics_unit(fails)
    check_excel_and_report(fails)
    check_recalc_docx(fails)
    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — audit_metrics + Excel động/% tuân thủ + report động + recalc-docx (COUNTIFS + update DOCX)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
