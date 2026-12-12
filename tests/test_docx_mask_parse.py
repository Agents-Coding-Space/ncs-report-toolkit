"""Unit test DOCX v2.0.2: mask riêng .docx + parse bảng Audit từ DOCX — chạy OFFLINE.

    python tests/test_docx_mask_parse.py

Dùng python-docx tạo file giả lập:
  1. IP bị tách nhiều runs (``192.168.`` + ``1.50``) -> mask sạch 100% (MD + DOCX).
  2. Chuỗi con ``10.0.0.1`` vs ``10.0.0.10`` -> không replace nhầm.
  3. IPv4/email mới gõ tay chưa có trong map -> tự bổ sung token mới + cảnh báo.
  4. ``parse-docx --audit-only`` trên file lẫn bảng VA (CVE/CVSS/Port/Plugin)
     -> chỉ parse bảng Audit, tính đúng Đạt/Không đạt/N/A; kiểm cả --masked.
"""
from __future__ import annotations

import json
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


def run_ncs(ws_root: Path, *args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["NCS_ROOT"] = str(ws_root)
    return subprocess.run(
        [PY, "ncs.py", *args],
        cwd=str(ROOT),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def _out_of(p: subprocess.CompletedProcess) -> str:
    return f"rc={p.returncode}\nSTDOUT:\n{p.stdout}\nSTDERR:\n{p.stderr}"


def _add_table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = v
    return t


def _build_docx(path: Path) -> None:
    doc = Document()
    doc.add_heading("Báo cáo DEMO", level=1)
    # IP bị Word tách nhiều runs
    p = doc.add_paragraph()
    p.add_run("Máy chủ SRV-OLD-01 tại 192.168.")
    p.add_run("1.50 thuộc Tập đoàn Alpha")
    doc.add_paragraph("IP phụ 10.0.0.1 và 10.0.0.10; IP mới 172.16.5.5; liên hệ moi@corp.local")
    # Bảng thông tin chung (phải bị bỏ qua khi parse Audit)
    _add_table(doc, ["Tên hệ thống", "Giá trị"],
               [["Hệ thống ABC", "Demo"], ["IP quản trị", "192.168.1.50"]])
    # Bảng VA (phải bị bỏ qua: có CVE/CVSS/Port/Plugin)
    _add_table(doc, ["Hostname", "IP", "CVE", "CVSS", "Port", "Plugin"],
               [["SRV-OLD-01", "192.168.1.50", "CVE-2024-9999", "9.8", "443", "Plugin X"]])
    # Bảng Audit 1
    _add_table(doc, ["Nhóm", "Mã tiêu chí", "Tiêu chí", "Trạng thái", "Ghi chú", "Khuyến nghị"],
               [["Hệ thống A", "LIC-01", "Kiểm tra bản quyền", "Đạt", "IP 192.168.1.50 OK", "Duy trì"],
                ["Hệ thống A", "LIC-02", "Chính sách mật khẩu", "Không đạt", "", "Bật khóa tài khoản"],
                ["Hệ thống A", "LIC-03", "Sao lưu", "N/A", "", ""],
                ["Hệ thống B", "NET-01", "Tường lửa", "đạt", "", ""],
                ["Hệ thống B", "NET-02", "Mã hóa ổ đĩa", "KHÔNG ĐẠT", "", ""],
                ["Hệ thống B", "NET-03", "Giám sát nhật ký", "", "", ""]])
    # Bảng Audit 2 (header biến thể kiểu mẫu mới: Hạng mục/Mã/Kết quả)
    _add_table(doc, ["Hạng mục", "Mã", "Kết quả", "Khuyến nghị"],
               [["Mạng lưới", "NET-09", "ĐẠT", ""]])
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def _docx_all_text(path: Path) -> str:
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    return "\n".join(parts)


def main() -> int:
    fails: list[str] = []
    tmp = Path(tempfile.mkdtemp(prefix="ncs_docx_"))
    try:
        if run_ncs(tmp, "init", "DEMO").returncode != 0:
            print("FAIL\n - init DEMO thất bại")
            return 1
        demo_root = tmp / "projects" / "DEMO"
        docx_path = demo_root / "report" / "DEMO_Report.docx"
        _build_docx(docx_path)

        # Map sẵn có của dự án cũ (map tổng _shared) với token phân biệt chuỗi con
        gmap_path = tmp / "projects" / "_shared" / ".secret_map.json"
        gmap_path.parent.mkdir(parents=True, exist_ok=True)
        forward = {
            "192.168.1.50": "192.0.2.50",
            "10.0.0.1": "198.51.100.1",
            "10.0.0.10": "203.0.113.10",
            "SRV-OLD-01": "HOST-01",
            "Tập đoàn Alpha": "KHACH_HANG_01",
        }
        cats = {"192.168.1.50": "ip", "10.0.0.1": "ip", "10.0.0.10": "ip",
                "SRV-OLD-01": "host", "Tập đoàn Alpha": "customer"}
        gmap_path.write_text(json.dumps({
            "version": 1, "counters": {"ip": 3},
            "forward": forward,
            "reverse": {v: k for k, v in forward.items()},
            "categories": cats,
        }, ensure_ascii=False, indent=2), encoding="utf-8")

        # ---- 4. parse-docx --audit-only (trước khi mask/đánh số) ----
        p_parse = run_ncs(tmp, "parse-docx", "DEMO", "--docx", str(docx_path), "--audit-only")
        if p_parse.returncode != 0:
            fails.append(f"parse-docx thất bại: {_out_of(p_parse)}")
        out_xlsx = demo_root / "work" / "DEMO_Audit_From_Docx.xlsx"
        if not out_xlsx.is_file():
            fails.append(f"thiếu {out_xlsx} (stdout: {(p_parse.stdout or '')[:500]})")
        else:
            wb = load_workbook(str(out_xlsx), data_only=True)
            try:
                ws = wb["Audit_From_Docx"]
                detail = [[str(c.value or "") for c in row] for row in ws.iter_rows(min_row=2)]
                codes = {r[2] for r in detail}
                if len(detail) != 7:
                    fails.append(f"chi tiết phải có 7 dòng Audit, có {len(detail)}: {detail}")
                if codes != {"LIC-01", "LIC-02", "LIC-03", "NET-01", "NET-02", "NET-03", "NET-09"}:
                    fails.append(f"mã tiêu chí parse sai (lẫn VA?): {sorted(codes)}")
                blob = "\n".join(" ".join(r) for r in detail)
                if "CVE-2024-9999" in blob or "Plugin X" in blob:
                    fails.append("bảng VA bị parse nhầm vào kết quả Audit")
                statuses = [r[4] for r in detail]
                if statuses.count("Đạt") != 3 or statuses.count("Không đạt") != 2 \
                        or statuses.count("N/A") != 1 or statuses.count("Khác") != 1:
                    fails.append(f"chuẩn hoá trạng thái sai: {statuses}")
                ws2 = wb["Summary"]
                srows = [[c.value for c in row] for row in ws2.iter_rows(min_row=2)]
                total_row = next((r for r in srows if str(r[0]).startswith("TỔNG")), None)
                if total_row is None:
                    fails.append(f"thiếu dòng TỔNG TOÀN DỰ ÁN trong Summary: {srows}")
                elif list(total_row[1:]) != [7, 3, 42.9, 2, 28.6, 1, 14.3, 1, 14.3, 6, 50.0]:
                    fails.append(f"tổng thống kê sai (tổng/Đạt/%/Không đạt/%/N/A/%/Khác/%): {total_row}")
                grp_a = next((r for r in srows if r[0] == "Hệ thống A"), None)
                if grp_a is not None and list(grp_a[1:]) != [3, 1, 33.3, 1, 33.3, 1, 33.3, 0, 0.0, 2, 50.0]:
                    fails.append(f"thống kê Hệ thống A sai: {grp_a}")
            finally:
                wb.close()

        # ---- 1+2+3. mask riêng DOCX (dùng lại map cũ) ----
        p_mask = run_ncs(tmp, "mask", "DEMO", "--docx", str(docx_path))
        if p_mask.returncode != 0:
            fails.append(f"mask --docx thất bại: {_out_of(p_mask)}")
            print("FAIL")
            for f in fails:
                print(" -", f)
            return 1
        ai_dir = tmp / "ai_workspace" / "1.SYS-01"
        md_files = sorted(ai_dir.glob("*_masked.md")) if ai_dir.is_dir() else []
        if len(md_files) != 1:
            fails.append(f"phải có đúng 1 file *_masked.md trong ai_workspace/1.SYS-01, có: {md_files}")
            md_text = ""
        else:
            if "SYS-01" not in md_files[0].name:
                fails.append(f"tên file MD phải chứa token hệ thống đã mask: {md_files[0].name}")
            md_text = md_files[0].read_text(encoding="utf-8")
        for leak in ("192.168.1.50", "192.168.", "172.16.5.5", "10.0.0.1", "10.0.0.10",
                     "SRV-OLD-01", "Tập đoàn Alpha", "moi@corp.local", "corp.local"):
            if leak in md_text:
                fails.append(f"MD đã mask còn rò rỉ {leak!r}")
        for keep in ("192.0.2.50", "HOST-01", "KHACH_HANG_01"):
            if keep not in md_text:
                fails.append(f"MD đã mask thiếu token {keep!r}")
        # Chuỗi con: 10.0.0.1 -> 198.51.100.1, 10.0.0.10 -> 203.0.113.10; cấm dạng lai 198.51.100.10
        if "198.51.100.10" in md_text:
            fails.append("replace nhầm chuỗi con: 10.0.0.10 thành dạng lai 198.51.100.10")
        if "198.51.100.1" not in md_text or "203.0.113.10" not in md_text:
            fails.append("thiếu 1 trong 2 token IP chuỗi con 198.51.100.1 / 203.0.113.10")
        # Thực thể mới: tự bổ sung vào map + cảnh báo trên terminal
        gmap_after = json.loads(gmap_path.read_text(encoding="utf-8"))
        fwd = gmap_after.get("forward") or {}
        if not fwd.get("172.16.5.5"):
            fails.append("IP mới 172.16.5.5 chưa được bổ sung vào map")
        elif fwd["172.16.5.5"] in md_text:
            pass
        else:
            fails.append(f"token mới của 172.16.5.5 ({fwd.get('172.16.5.5')!r}) không xuất hiện trong MD")
        if not fwd.get("moi@corp.local"):
            fails.append("email mới moi@corp.local chưa được bổ sung vào map")
        if "[WARN]" not in (p_mask.stdout or "") or "172.16.5.5" not in (p_mask.stdout or ""):
            fails.append(f"mask --docx phải cảnh báo thực thể mới ra terminal: {_out_of(p_mask)[:800]}")
        # Bản DOCX đã mask: IP tách runs cũng phải sạch
        docx_files = sorted(ai_dir.glob("*_masked.docx")) if ai_dir.is_dir() else []
        if len(docx_files) != 1:
            fails.append(f"phải có đúng 1 file *_masked.docx, có: {docx_files}")
        else:
            joined = _docx_all_text(docx_files[0])
            for leak in ("192.168.1.50", "192.168.", "172.16.5.5", "SRV-OLD-01"):
                if leak in joined:
                    fails.append(f"DOCX đã mask còn rò rỉ {leak!r}")
            if "192.0.2.50" not in joined:
                fails.append("DOCX đã mask thiếu token của IP tách runs 192.0.2.50")

        # ---- 4b. parse-docx --masked -> JSON/MD trong ai_workspace ----
        real_after = tmp / "projects" / "1.DEMO" / "report" / "DEMO_Report.docx"
        p_m = run_ncs(tmp, "parse-docx", "1.SYS-01", "--docx", str(real_after),
                      "--audit-only", "--masked")
        if p_m.returncode != 0:
            fails.append(f"parse-docx --masked thất bại: {_out_of(p_m)}")
        else:
            jpath = ai_dir / "1.SYS-01_Audit_From_Docx.json"
            mpath = ai_dir / "1.SYS-01_Audit_From_Docx.md"
            if not jpath.is_file() or not mpath.is_file():
                fails.append(f"thiếu JSON/MD masked trong ai_workspace (có: {list(ai_dir.iterdir()) if ai_dir.is_dir() else 'không có thư mục'})")
            else:
                data = json.loads(jpath.read_text(encoding="utf-8"))
                if len(data.get("rows") or []) != 7:
                    fails.append(f"JSON masked phải có 7 dòng Audit: {data.get('rows')}")
                _counts = data.get("summary", {}).get("total", {}).get("counts") or {}
                if {k: _counts.get(k) for k in ("Đạt", "Không đạt", "N/A", "Khác")} != \
                        {"Đạt": 3, "Không đạt": 2, "N/A": 1, "Khác": 1}:
                    fails.append(f"summary JSON masked sai: {data.get('summary')}")
                blob = jpath.read_text(encoding="utf-8") + mpath.read_text(encoding="utf-8")
                if "192.168.1.50" in blob:
                    fails.append("JSON/MD masked còn IP thật 192.168.1.50")
                if "192.0.2.50" not in blob:
                    fails.append("JSON/MD masked thiếu token giả 192.0.2.50")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — mask DOCX (runs tách + chuỗi con + thực thể mới) + parse-docx Audit (đúng bảng, đúng số liệu, --masked)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
