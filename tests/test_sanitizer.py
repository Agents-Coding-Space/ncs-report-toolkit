"""Unit & integration test cho sanitize.py / src/sanitizer.py — chạy OFFLINE.

    python tests/test_sanitizer.py
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import sanitize as sanitize_cli  # noqa: E402
PY = sys.executable


def run_cli(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run([PY, "sanitize.py", *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def _build_master(path: Path) -> None:
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "2. Thông tin chung"
    ws1.append(["Trường", "Giá trị"])
    ws1.append(["", ""])
    ws1.append(["", ""])
    ws1.append(["Tên khách hàng", "Tập đoàn Alpha Việt Nam"])
    ws1.append(["Hệ thống thông tin", "Hệ thống Cơ sở dữ liệu IDP"])
    ws1.append(["Số hợp đồng", "HD-2026/ALPHA-99"])
    ws1.append(["Nhân sự thực hiện", "Nguyễn Văn An, Trần Thị Bình"])

    ws2 = wb.create_sheet("3. Danh mục tài sản")
    for _ in range(4):
        ws2.append([])
    ws2.append(["STT", "Tên máy chủ / Hostname", "Địa chỉ IP", "Loại thiết bị",
                "Hệ điều hành & phiên bản", "Vai trò / Ứng dụng chạy trên máy",
                "Địa chỉ MAC", "Môi trường", "Mức độ quan trọng", "Vật lý/Ảo hóa",
                "Vùng mạng / VLAN", "Owner", "Loại đánh giá", "Tiêu chuẩn đánh giá", "Ghi chú"])
    ws2.append([])
    ws2.append([1, "IDP-DB01", "10.151.166.40", "Máy chủ", "Ubuntu 22.04",
                "Database", "AA:BB:CC:DD:EE:01", "Production", "Rất quan trọng",
                "VMware", "LAN / Nội bộ", "Nguyễn Văn C", "VA", "CIS", ""])
    wb.save(path)
    wb.close()


def _build_va_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Tổng hợp"
    ws["A7"] = "10.151.166.40"
    ws["A7"].fill = PatternFill("solid", fgColor="FFC6EFCE", bgColor="FFC6EFCE")
    ws["B7"] = "IDP-DB01.idp.gov.vn"
    ws["C7"] = "secops@idp.gov.vn"
    ws["G7"] = 10
    ws["G8"] = 5
    ws["H7"] = "=SUM(G7:G10)"
    ws["I7"] = '=COUNTIFS(A7:A10,"10.151.166.40")'
    ws["J7"] = "CVE-2026-100201 | KB5122882 | 18.6.4.2 | Edge 151.0.4129.86"
    wb.save(path)
    wb.close()


def _build_nessus(path: Path) -> None:
    xml = """<?xml version="1.0" encoding="utf-8"?>
<NessusClientData_v2>
  <Report name="IDP Audit">
    <ReportHost name="10.151.166.40">
      <HostProperties>
        <tag name="host-ip">10.151.166.40</tag>
        <tag name="host-fqdn">IDP-DB01.idp.gov.vn</tag>
        <tag name="netbios-name">IDP-DB01</tag>
        <tag name="mac-address">AA:BB:CC:DD:EE:01</tag>
      </HostProperties>
      <ReportItem port="443" svc_name="www" protocol="tcp" severity="3" pluginID="1001" pluginName="Edge 151.0.4129.86 Vulnerability">
        <cve>CVE-2026-100201</cve>
        <cvss3_vector>CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H</cvss3_vector>
        <see_also>https://www.first.org/cvss/v3.1/specification-document</see_also>
        <plugin_output>Host IDP-DB01 (10.151.166.40) missing KB5122882 for CIS 18.6.4.2 (Edge 151.0.4129.86). Contact: admin@idp.gov.vn</plugin_output>
      </ReportItem>
    </ReportHost>
  </Report>
</NessusClientData_v2>
"""
    path.write_text(xml, encoding="utf-8")


def _build_docx(path: Path) -> None:
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Tập đoàn Alpha Việt Nam - IDP-DB01 (10.151.166.40)"
    doc.sections[0].footer.paragraphs[0].text = "Hợp đồng HD-2026/ALPHA-99 | Liên hệ: secops@idp.gov.vn"

    # Cố tình chia 1 IP và hostname qua nhiều w:r run với định dạng in đậm/nghiêng khác nhau
    p = doc.add_paragraph()
    r1 = p.add_run("Máy chủ ")
    r1.bold = True
    p.add_run("IDP-")
    p.add_run("DB01")
    p.add_run(" địa chỉ 10.151.")
    r_ip2 = p.add_run("166.40")
    r_ip2.italic = True
    p.add_run(" có CVE-2026-100201 và Edge 151.0.4129.86 (18.6.4.2).")

    # Hyperlink nội bộ giữ nguyên cấu trúc w:hyperlink
    hp = doc.add_paragraph()
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), "Appendix_A_1")
    hr = OxmlElement("w:r")
    ht = OxmlElement("w:t")
    ht.text = "Xem IDP-DB01 (10.151.166.40)"
    hr.append(ht)
    hl.append(hr)
    hp._p.append(hl)

    tbl = doc.add_table(rows=2, cols=2)
    tbl.rows[0].cells[0].text = "Khách hàng"
    tbl.rows[0].cells[1].text = "Tập đoàn Alpha Việt Nam"
    tbl.rows[1].cells[0].text = "Tham chiếu"
    tbl.rows[1].cells[1].text = "https://www.first.org/cvss/v3.1/specification-document | KB5122882"
    doc.save(path)


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_san_"))
    fails: list[str] = []
    try:
        src = tmp / "DuAn_IDP-DB01"
        sub = src / "IDP-DB01-10.151.166.40"
        sub.mkdir(parents=True)
        _build_master(src / "Master_Demo.xlsx")
        _build_nessus(src / "IDP-DB01-10.151.166.40.nessus")
        _build_va_xlsx(sub / "IDP-DB01-10.151.166.40_VA.xlsx")
        _build_docx(src / "Report_IDP-DB01.docx")
        (src / "notes_10.151.166.40.txt").write_text(
            "Khách hàng: Tập đoàn Alpha Việt Nam\n"
            "Hệ thống: Hệ thống Cơ sở dữ liệu IDP\n"
            "Hợp đồng: HD-2026/ALPHA-99\n"
            "Host: IDP-DB01 (10.151.166.40 / AA:BB:CC:DD:EE:01)\n"
            "Email: secops@idp.gov.vn | Domain: mail.idp.gov.vn\n"
            "Whitelist: CVE-2026-100201 KB5122882 CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H "
            "18.6.4.2 Edge 151.0.4129.86 https://www.first.org/cvss/v3.1/specification-document\n",
            encoding="utf-8",
        )

        masked = tmp / "masked"
        smap = tmp / "secret_map.json"
        restored = tmp / "restored"

        # 1. Mask
        p = run_cli("mask", str(src), "--out", str(masked), "--map", str(smap),
                    "--keywords", "Tập đoàn Alpha Việt Nam")
        if p.returncode != 0:
            fails.append(f"mask rc={p.returncode}\n{p.stdout}\n{p.stderr}")
        if not smap.is_file():
            fails.append("mask không tạo file secret_map.json")

        # 2. Check sạch 100% (exit 0)
        pc = run_cli("check", str(masked), "--map", str(smap))
        if pc.returncode != 0:
            fails.append(f"check phải exit 0 sau mask, có rc={pc.returncode}\n{pc.stdout}")

        # Kiểm tra tên file và whitelist sau khi mask
        m_files = sorted(f.relative_to(masked).as_posix() for f in masked.rglob("*") if f.is_file())
        if any("10.151.166.40" in f or "IDP-DB01" in f for f in m_files):
            fails.append(f"tên file/thư mục sau mask vẫn còn dữ liệu thật: {m_files}")

        va_masked = next((f for f in masked.rglob("*_VA.xlsx")), None)
        if va_masked is None:
            fails.append(f"không thấy file *_VA.xlsx sau mask: {m_files}")
        else:
            wb = load_workbook(va_masked, data_only=False)
            ws = wb["Tổng hợp"]
            if ws["H7"].value != "=SUM(G7:G10)":
                fails.append(f"công thức =SUM bị hỏng sau mask: {ws['H7'].value!r}")
            i7 = str(ws["I7"].value or "")
            if not i7.startswith("=COUNTIFS(A7:A10,") or "10.151.166.40" in i7:
                fails.append(f"công thức COUNTIFS không giữ/mask đúng literal: {i7!r}")
            j7 = str(ws["J7"].value or "")
            for keep in ("CVE-2026-100201", "KB5122882", "18.6.4.2", "Edge 151.0.4129.86"):
                if keep not in j7:
                    fails.append(f"XLSX đã mask nhầm whitelist '{keep}': {j7!r}")
            if ws["A7"].fill.fgColor.rgb != "FFC6EFCE":
                fails.append("XLSX làm mất màu nền ô khi mask")
            wb.close()

        nes_masked = next((f for f in masked.rglob("*.nessus")), None)
        if nes_masked is not None:
            fails.append(f"mask mặc định phải loại trừ file .nessus nhưng lại thấy: {nes_masked}")

        # Chạy riêng 1 bản mask có --include-nessus để kiểm tra round-trip .nessus khi bật cờ
        masked_inc = tmp / "masked_inc"
        smap_inc = tmp / "secret_map_inc.json"
        restored_inc = tmp / "restored_inc"
        p_inc = run_cli("mask", str(src), "--out", str(masked_inc), "--map", str(smap_inc),
                        "--keywords", "Tập đoàn Alpha Việt Nam", "--include-nessus")
        if p_inc.returncode != 0:
            fails.append(f"mask --include-nessus rc={p_inc.returncode}\n{p_inc.stdout}")
        nes_masked_inc = next((f for f in masked_inc.rglob("*.nessus")), None)
        if nes_masked_inc is None:
            fails.append("mask --include-nessus thiếu file .nessus sau mask")
        else:
            ntxt = nes_masked_inc.read_text(encoding="utf-8")
            for keep in ("CVE-2026-100201", "KB5122882",
                         "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H",
                         "18.6.4.2", "Edge 151.0.4129.86",
                         "https://www.first.org/cvss/v3.1/specification-document"):
                if keep not in ntxt:
                    fails.append(f".nessus đã mask nhầm whitelist '{keep}'")

        doc_masked = next((f for f in masked.rglob("Report_*.docx")), None)
        if doc_masked is None:
            fails.append("thiếu Report_*.docx sau mask")
        else:
            dm = Document(str(doc_masked))
            all_doc_txt = "\n".join(
                [dm.sections[0].header.paragraphs[0].text,
                 dm.sections[0].footer.paragraphs[0].text]
                + [pa.text for pa in dm.paragraphs]
                + [c.text for tbl in dm.tables for r in tbl.rows for c in r.cells]
            )
            for secret in ("Tập đoàn Alpha Việt Nam", "IDP-DB01", "10.151.166.40",
                           "HD-2026/ALPHA-99", "secops@idp.gov.vn"):
                if secret in all_doc_txt:
                    fails.append(f"DOCX sau mask vẫn còn '{secret}' (kể cả split run/header/footer/table)")
            for keep in ("CVE-2026-100201", "Edge 151.0.4129.86", "18.6.4.2",
                         "https://www.first.org/cvss/v3.1/specification-document", "KB5122882"):
                if keep not in all_doc_txt:
                    fails.append(f"DOCX đã mask nhầm whitelist '{keep}'")
            if not list(dm.element.body.iter(qn("w:hyperlink"))):
                fails.append("DOCX mất <w:hyperlink> sau mask")

        # Kiểm tra tái sử dụng --map giữ nhất quán ID qua nhiều lần chạy
        extra = tmp / "extra_note.txt"
        extra.write_text("Kiểm tra thêm cho 10.151.166.40 và IDP-DB01\n", encoding="utf-8")
        extra_out = tmp / "extra_masked.txt"
        pe = run_cli("mask", str(extra), "--out", str(extra_out), "--map", str(smap))
        if pe.returncode != 0 or not extra_out.exists():
            fails.append(f"mask tái sử dụng --map thất bại rc={pe.returncode}")
        else:
            txt_m = next(masked.rglob("notes_*.txt")).read_text(encoding="utf-8")
            txt_e = extra_out.read_text(encoding="utf-8")
            # Cả 2 file phải ánh xạ 10.151.166.40 sang cùng 1 fake IP
            import json
            f_ip = json.loads(smap.read_text(encoding="utf-8"))["forward"]["10.151.166.40"]
            if f_ip not in txt_m or f_ip not in txt_e:
                fails.append(f"tái sử dụng --map không giữ nhất quán fake IP {f_ip}")

        # 3. Restore + kiểm tra round-trip 100%
        pr = run_cli("restore", str(masked), "--map", str(smap), "--out", str(restored))
        if pr.returncode != 0:
            fails.append(f"restore rc={pr.returncode}\n{pr.stdout}\n{pr.stderr}")

        va_res = restored / "IDP-DB01-10.151.166.40" / "IDP-DB01-10.151.166.40_VA.xlsx"
        if not va_res.is_file():
            fails.append("restore không khôi phục đúng tên thư mục/file _VA.xlsx")
        else:
            wbr = load_workbook(va_res, data_only=False)
            wsr = wbr["Tổng hợp"]
            if wsr["A7"].value != "10.151.166.40" or wsr["B7"].value != "IDP-DB01.idp.gov.vn":
                fails.append(f"restore XLSX sai giá trị ô: A7={wsr['A7'].value!r}, B7={wsr['B7'].value!r}")
            if wsr["H7"].value != "=SUM(G7:G10)" or wsr["I7"].value != '=COUNTIFS(A7:A10,"10.151.166.40")':
                fails.append(f"restore XLSX sai công thức: H7={wsr['H7'].value!r}, I7={wsr['I7'].value!r}")
            wbr.close()

        doc_res = restored / "Report_IDP-DB01.docx"
        if not doc_res.is_file():
            fails.append("restore thiếu Report_IDP-DB01.docx")
        else:
            dr = Document(str(doc_res))
            if "10.151.166.40" not in dr.sections[0].header.paragraphs[0].text:
                fails.append("restore DOCX thiếu IP ở header")
            if "HD-2026/ALPHA-99" not in dr.sections[0].footer.paragraphs[0].text \
                    or "secops@idp.gov.vn" not in dr.sections[0].footer.paragraphs[0].text:
                fails.append("restore DOCX sai footer")
            if not any("10.151.166.40" in p.text and "IDP-DB01" in p.text for p in dr.paragraphs):
                fails.append("restore DOCX không khôi phục đầy đủ chuỗi split-run")
            if dr.tables[0].rows[0].cells[1].text.strip() != "Tập đoàn Alpha Việt Nam":
                fails.append("restore DOCX sai bảng")

        # Kiểm tra restore mặc định bỏ qua .nessus, còn --include-nessus mới khôi phục .nessus
        nes_res_default = restored / "IDP-DB01-10.151.166.40.nessus"
        if nes_res_default.exists():
            fails.append(f"restore mặc định không được tạo file .nessus: {nes_res_default}")
        pr_inc = run_cli("restore", str(masked_inc), "--map", str(smap_inc),
                         "--out", str(restored_inc), "--include-nessus")
        if pr_inc.returncode != 0:
            fails.append(f"restore --include-nessus rc={pr_inc.returncode}\n{pr_inc.stdout}")
        nes_res = restored_inc / "IDP-DB01-10.151.166.40.nessus"
        if not nes_res.is_file() or nes_res.read_text(encoding="utf-8") != (src / "IDP-DB01-10.151.166.40.nessus").read_text(encoding="utf-8"):
            fails.append("restore --include-nessus .nessus không khớp nguyên bản gốc")

        txt_res = restored / "notes_10.151.166.40.txt"
        if not txt_res.is_file() or txt_res.read_text(encoding="utf-8") != (src / "notes_10.151.166.40.txt").read_text(encoding="utf-8"):
            fails.append("restore .txt không khớp nguyên bản gốc")

        # 4. Cố tình chèn IP thật vào thư mục đã mask → check phải exit 1 + báo tên file
        leak_file = masked / "leaked_note.txt"
        leak_file.write_text("IP lọt: 10.99.88.77\n", encoding="utf-8")
        pl = run_cli("check", str(masked), "--map", str(smap))
        if pl.returncode != 1 or "leaked_note.txt" not in (pl.stdout or ""):
            fails.append(f"check phải exit 1 và báo leaked_note.txt, có rc={pl.returncode}\n{pl.stdout}")

        # 5. Tự dò inputs/outputs/Masked + Master 3 tầng + --system + --init
        ws = tmp / "ws"
        init_res = subprocess.run(
            [PY, "parse_nessus.py", "--init", "--inputs", str(ws / "inputs"), "--out", str(ws / "outputs")],
            cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        if init_res.returncode != 0 or not (ws / "Masked").is_dir() \
                or not (ws / "Restored").is_dir() \
                or not (ws / "Restored" / "README.md").is_file():
            fails.append(f"parse_nessus.py --init thiếu Masked/ hoặc Restored/: rc={init_res.returncode}\n{init_res.stdout}")

        (ws / "inputs" / "ProjA").mkdir(parents=True)
        (ws / "inputs" / "EmptyDir").mkdir(parents=True)
        (ws / "inputs" / ".hidden").mkdir(parents=True)
        (ws / "outputs" / "ProjA").mkdir(parents=True)
        (ws / "outputs" / "ProjB").mkdir(parents=True)
        (ws / "inputs" / "ProjA" / "a.nessus").write_text("x", encoding="utf-8")
        (ws / "outputs" / "ProjA" / "o.txt").write_text("10.151.166.40\n", encoding="utf-8")
        (ws / "outputs" / "ProjB" / "b.txt").write_text("y", encoding="utf-8")
        (ws / "inputs" / "Master.xlsx").write_text("m_root", encoding="utf-8")

        targets = [(s, n) for s, n, _ in sanitize_cli._discover_mask_targets(ws)]
        if targets != [("inputs", "ProjA"), ("outputs", "ProjA"), ("outputs", "ProjB")]:
            fails.append(f"_discover_mask_targets sai (không bỏ rỗng/ẩn): {targets}")

        # Master tier 3 (inputs/Master.xlsx) -> tier 2 (inputs/ProjA/Master*.xlsx) -> tier 1 (target/Master*.xlsx)
        m3 = sanitize_cli._discover_master(ws / "outputs" / "ProjA", ws)
        if m3 != ws / "inputs" / "Master.xlsx":
            fails.append(f"_discover_master tầng 3 sai: {m3}")
        (ws / "inputs" / "ProjA" / "Master_ProjA.xlsx").write_text("m_in", encoding="utf-8")
        m2 = sanitize_cli._discover_master(ws / "outputs" / "ProjA", ws)
        if m2 != ws / "inputs" / "ProjA" / "Master_ProjA.xlsx":
            fails.append(f"_discover_master tầng 2 sai: {m2}")
        # Hậu tố _v2 ở outputs/ProjA_v2 → tự dò về inputs/ProjA/Master_ProjA.xlsx
        (ws / "outputs" / "ProjA_v2" / "xlsx").mkdir(parents=True)
        m_v2 = sanitize_cli._discover_master(ws / "outputs" / "ProjA_v2", ws)
        if m_v2 != ws / "inputs" / "ProjA" / "Master_ProjA.xlsx":
            fails.append(f"_discover_master bỏ hậu tố _v2 sai: {m_v2}")
        # *_Master.xlsx trong <target>/xlsx/ thắng tầng inputs/
        (ws / "outputs" / "ProjA_v2" / "xlsx" / "ProjA_Master.xlsx").write_text("m_xlsx", encoding="utf-8")
        m_sub = sanitize_cli._discover_master(ws / "outputs" / "ProjA_v2", ws)
        if m_sub != ws / "outputs" / "ProjA_v2" / "xlsx" / "ProjA_Master.xlsx":
            fails.append(f"_discover_master <target>/xlsx/*_Master.xlsx sai: {m_sub}")
        (ws / "outputs" / "ProjA" / "Master_Out.xlsx").write_text("m_out", encoding="utf-8")
        m1 = sanitize_cli._discover_master(ws / "outputs" / "ProjA", ws)
        if m1 != ws / "outputs" / "ProjA" / "Master_Out.xlsx":
            fails.append(f"_discover_master tầng 1 sai: {m1}")

        # --system ưu tiên outputs/<TenDuAn> trước inputs/<TenDuAn>
        sys_a = sanitize_cli._resolve_system_target("ProjA", ws)
        if sys_a != ws / "outputs" / "ProjA":
            fails.append(f"_resolve_system_target không ưu tiên outputs/: {sys_a}")

        # _discover_sanitized bỏ .maps/ và tự ghép map trong Masked/
        (ws / "Masked" / ".maps").mkdir(parents=True)
        (ws / "Masked" / "ProjA").mkdir(parents=True)
        (ws / "Masked" / "ProjA" / "doc.txt").write_text("ok", encoding="utf-8")
        (ws / "Masked" / ".maps" / "ProjA_secret_map.json").write_text("{}", encoding="utf-8")
        san_items = sanitize_cli._discover_sanitized(ws)
        if len(san_items) != 1 or san_items[0][0] != "ProjA" \
                or san_items[0][2] != ws / "Masked" / ".maps" / "ProjA_secret_map.json":
            fails.append(f"_discover_sanitized sai: {san_items}")

        # CLI `mask --system ProjA`
        orig_root = sanitize_cli.ROOT
        try:
            sanitize_cli.ROOT = ws
            (ws / "outputs" / "ProjA" / "Master_Out.xlsx").unlink()
            (ws / "inputs" / "ProjA" / "Master_ProjA.xlsx").unlink()
            (ws / "inputs" / "Master.xlsx").unlink()
            sys_out = tmp / "sys_masked"
            sys_map = tmp / "sys_map.json"
            rc_sys = sanitize_cli.main([
                "mask", "--system", "ProjA", "--out", str(sys_out), "--map", str(sys_map),
            ])
            if rc_sys != 0 or not (sys_out / "o.txt").is_file() \
                    or "10.151.166.40" in (sys_out / "o.txt").read_text(encoding="utf-8"):
                fails.append(f"mask --system thất bại rc={rc_sys}")
        finally:
            sanitize_cli.ROOT = orig_root

        # 6. Tự seed từ manifest.json + <Hostname>-<IPv4> (WIN-AAHQ1TPRTQU) + đồng thời cả --master lẫn *Master*.xlsx nội bộ
        out_sim = tmp / "out_sim"
        win_dir = out_sim / "xlsx" / "WIN-AAHQ1TPRTQU-10.151.120.20"
        win_dir.mkdir(parents=True)
        (out_sim / "manifest.json").write_text(
            '{"project": "HeThong_Secret_2026", "hosts": [{"label": "WEB-APP02", "ip": "10.151.120.21"}]}',
            encoding="utf-8",
        )
        _build_master(out_sim / "HeThong_Master.xlsx")
        ext_master = tmp / "ext_master.xlsx"
        _build_master(ext_master)
        ewb = load_workbook(ext_master)
        ewb["2. Thông tin chung"]["B5"] = "KhachHang_External_Only"
        ewb.save(ext_master)
        ewb.close()

        (win_dir / "WIN-AAHQ1TPRTQU-10.151.120.20_notes.txt").write_text(
            "Dự án: HeThong_Secret_2026\n"
            "Máy: WIN-AAHQ1TPRTQU (10.151.120.20) và WEB-APP02 (10.151.120.21)\n"
            "KH ngoài: KhachHang_External_Only | KH trong: Tập đoàn Alpha Việt Nam\n"
            "Checklist chuẩn giữ nguyên: WIN-AUTH-01\n",
            encoding="utf-8",
        )
        sim_masked = tmp / "sim_masked"
        sim_map = tmp / "sim_map.json"
        pm6 = run_cli("mask", str(out_sim), "--out", str(sim_masked),
                      "--map", str(sim_map), "--master", str(ext_master))
        if pm6.returncode != 0:
            fails.append(f"mask output+manifest thất bại rc={pm6.returncode}\n{pm6.stdout}\n{pm6.stderr}")
        else:
            sim_files = [f.relative_to(sim_masked).as_posix() for f in sim_masked.rglob("*") if f.is_file()]
            if any("WIN-AAHQ1TPRTQU" in p or "10.151.120.20" in p for p in sim_files):
                fails.append(f"tên thư mục/file vẫn còn WIN-AAHQ1TPRTQU/IP: {sim_files}")
            note_m = next((f for f in sim_masked.rglob("*_notes.txt")), None)
            if note_m is None:
                fails.append(f"không thấy file *_notes.txt sau mask: {sim_files}")
            else:
                nt = note_m.read_text(encoding="utf-8")
                for secret in ("WIN-AAHQ1TPRTQU", "10.151.120.20", "WEB-APP02",
                               "10.151.120.21", "HeThong_Secret_2026",
                               "KhachHang_External_Only", "Tập đoàn Alpha Việt Nam"):
                    if secret in nt:
                        fails.append(f"mask output+manifest vẫn sót '{secret}' trong {nt!r}")
                if "WIN-AUTH-01" not in nt:
                    fails.append("mask nhầm whitelist WIN-AUTH-01")

        # 7. Bộ phân tích chuỗi chọn nhiều mục trong menu
        sel_cases = [
            ("1", 5, [1]),
            ("1,3", 5, [1, 3]),
            ("1-4", 5, [1, 2, 3, 4]),
            ("1-2,5", 5, [1, 2, 5]),
            ("3,1-3,5,1", 5, [3, 1, 2, 5]),
            ("all", 5, [1, 2, 3, 4, 5]),
            ("0", 5, None),
            ("1-9", 5, None),
            ("abc", 5, None),
            ("", 5, None),
        ]
        for raw, total, expect in sel_cases:
            got = sanitize_cli._parse_selection(raw, total)
            if got != expect:
                fails.append(f"_parse_selection({raw!r}, {total})={got!r}, cần {expect!r}")

        # 8. Engine tự phát hiện & giải mã tại chỗ (unmask_in_place, dry-run, detect không cần map)
        from src import sanitizer as san_mod
        um_dir = tmp / "um_proj" / "outputs" / "DemoUM"
        (um_dir / "xlsx").mkdir(parents=True)
        um_map_dir = tmp / "um_proj" / "Masked" / ".maps"
        um_map_dir.mkdir(parents=True)
        um_map = um_map_dir / "DemoUM_secret_map.json"
        import json as _json
        um_map.write_text(_json.dumps({
            "version": 1,
            "counters": {"ip": 46, "host": 3},
            "forward": {"10.1.144.46": "192.0.2.46", "WIN-APP03": "HOST-03"},
            "reverse": {"192.0.2.46": "10.1.144.46", "HOST-03": "WIN-APP03"},
            "categories": {"10.1.144.46": "ip", "WIN-APP03": "host"},
        }, ensure_ascii=False, indent=2), encoding="utf-8")

        def _make_xl(path: Path, rec_text: str, note_text: str, formula_ip: str = "10.1.144.46") -> None:
            wb_x = Workbook()
            ws_x = wb_x.active
            ws_x.title = "Checklist"
            ws_x["A1"] = 10
            ws_x["B1"] = "=SUM(A1:A2)"
            ws_x["C1"] = f'=COUNTIFS(D1:D5,"{formula_ip}")'
            ws_x["K7"] = rec_text
            ws_x["J7"] = note_text
            wb_x.save(path)
            wb_x.close()

        dirty_au = um_dir / "xlsx" / "WIN-APP03_Audit.xlsx"
        dirty_va = um_dir / "xlsx" / "WIN-APP03_VA.xlsx"
        clean_va = um_dir / "xlsx" / "Clean_VA.xlsx"
        _make_xl(dirty_au, "Đồng bộ dịch vụ với HOST-03 (192.0.2.46)", "Ghi chú sạch", "192.0.2.46")
        _make_xl(dirty_va, "Kiểm tra kết nối từ 192.0.2.46", "Host HOST-03 chưa vá")
        _make_xl(clean_va, "Không có token giả", "Sạch 100%")
        clean_bytes_before = clean_va.read_bytes()
        clean_mtime_before = clean_va.stat().st_mtime_ns
        dirty_bytes_before = dirty_au.read_bytes()

        # test_detect_masked_tokens_without_map (kèm tôn trọng công thức Excel & bắt token ngoài map)
        no_map_hits = san_mod.detect_masked_tokens(um_dir, map_path=None)
        fakes_found = {h["fake"] for h in no_map_hits}
        if not {"192.0.2.46", "HOST-03"}.issubset(fakes_found):
            fails.append(f"detect_masked_tokens(map=None) sót token giả: {no_map_hits}")

        # test_unmask_in_place_dry_run (CLI + Python API không sửa file trên đĩa)
        dry_res = san_mod.unmask_in_place(um_dir, um_map, dry_run=True)
        if dry_res["replacements"] < 4 or len(dry_res["files_changed"]) != 2:
            fails.append(f"dry_run đếm sai: {dry_res}")
        if dirty_au.read_bytes() != dirty_bytes_before:
            fails.append("dry_run vẫn làm thay đổi nội dung file trên đĩa")
        p_dry = run_cli("unmask", str(um_dir), "--map", str(um_map), "--dry-run")
        if p_dry.returncode != 0 or "192.0.2.46 -> 10.1.144.46" not in (p_dry.stdout or ""):
            fails.append(f"CLI unmask --dry-run sai rc={p_dry.returncode}\n{p_dry.stdout}")

        # test_unmask_in_place_audit_and_va
        res_um = san_mod.unmask_in_place(um_dir, um_map, dry_run=False)
        if sorted(res_um["files_changed"]) != ["xlsx/WIN-APP03_Audit.xlsx", "xlsx/WIN-APP03_VA.xlsx"]:
            fails.append(f"unmask_in_place danh sách file đổi sai: {res_um['files_changed']}")
        if clean_va.read_bytes() != clean_bytes_before or clean_va.stat().st_mtime_ns != clean_mtime_before:
            fails.append("unmask_in_place ghi đè nhầm file sạch không có token giả")
        wb_chk = load_workbook(dirty_au, data_only=False)
        ws_chk = wb_chk["Checklist"]
        if ws_chk["B1"].value != "=SUM(A1:A2)" or "10.1.144.46" not in str(ws_chk["C1"].value or "") \
                or "WIN-APP03" not in str(ws_chk["K7"].value or "") \
                or "10.1.144.46" not in str(ws_chk["K7"].value or ""):
            fails.append("unmask_in_place giải mã Audit sai hoặc làm hỏng công thức Excel")
        wb_chk.close()
        wb_vchk = load_workbook(dirty_va, data_only=False)
        ws_vchk = wb_vchk["Checklist"]
        if "10.1.144.46" not in str(ws_vchk["K7"].value or "") \
                or "WIN-APP03" not in str(ws_vchk["J7"].value or ""):
            fails.append("unmask_in_place giải mã VA sai")
        wb_vchk.close()

        # find_secret_map hỗ trợ tên dự án có dấu chấm và hậu tố _v2
        dot_root = tmp / "dot_ws"
        dot_map = dot_root / "Masked" / ".maps" / "2.XacThucTapTrung_secret_map.json"
        dot_map.parent.mkdir(parents=True)
        dot_map.write_text("{}", encoding="utf-8")
        (dot_root / "outputs" / "2.XacThucTapTrung_v2").mkdir(parents=True)
        for q in ("2.XacThucTapTrung", "outputs/2.XacThucTapTrung_v2", dot_root / "outputs" / "2.XacThucTapTrung_v2"):
            got_m = san_mod.find_secret_map(q, root=dot_root)
            if got_m != dot_map:
                fails.append(f"find_secret_map({q!r}) sai: {got_m!r}, cần {dot_map!r}")

        fails.extend(test_ipv6_mask_restore_unmask_check(tmp, san_mod))
        fails.extend(test_nessus_excluded_by_default(tmp, san_mod))
        fails.extend(test_nessus_extended_seed_and_discover(tmp, san_mod))
        fails.extend(test_docx_inline_breaks_and_splits(tmp, san_mod))
        fails.extend(test_restore_default_goes_to_restored_dir(tmp, san_mod))
        fails.extend(test_large_nessus_performance(tmp, san_mod))
        fails.extend(test_global_secret_map_and_scan_masking())
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — mask → check (0 leak) → restore 4 định dạng + whitelist + công thức Excel + phát hiện rò rỉ OK")
    return 0


def test_ipv6_mask_restore_unmask_check(tmp: Path, san_mod) -> list[str]:
    fails: list[str] = []
    v6_in = tmp / "ipv6_in"
    v6_in.mkdir(parents=True)
    orig = (
        "Host link-local: fe80::1a2b:3c4d:5e6f:7890 at 12:34:56\n"
        "Host ULA: fd12:3456:789a::10 loopback ::1\n"
        "NIC MAC: AA:BB:CC:DD:EE:FF\n"
    )
    (v6_in / "ipv6.txt").write_text(orig, encoding="utf-8")

    masked_dir = tmp / "ipv6_masked"
    mpath = tmp / "ipv6_map.json"
    san_mod.mask_path(v6_in, out_dir=masked_dir, map_path=mpath)

    masked_txt = (masked_dir / "ipv6.txt").read_text(encoding="utf-8")
    for leak in ("fe80::1a2b:3c4d:5e6f:7890", "fd12:3456:789a::10", "AA:BB:CC:DD:EE:FF"):
        if leak in masked_txt:
            fails.append(f"IPv6/MAC chưa được mask: {leak}")
    if "2001:db8::" not in masked_txt:
        fails.append(f"Không thấy dải RFC 3849 2001:db8:: trong bản mask: {masked_txt!r}")
    for keep in ("::1", "12:34:56"):
        if keep not in masked_txt:
            fails.append(f"Bị mask nhầm giá trị loại trừ {keep}: {masked_txt!r}")

    leaks_clean = san_mod.check_path(masked_dir, mpath)
    if leaks_clean:
        fails.append(f"check_path bản mask IPv6 phải rỗng, lại thấy: {leaks_clean}")

    hits_nomap = san_mod.detect_masked_tokens(masked_dir, map_path=None, extensions={".txt"})
    if len([h for h in hits_nomap if h["fake"].lower().startswith("2001:db8::")]) < 2:
        fails.append(f"detect_masked_tokens(map=None) không nhận diện đủ IPv6 giả: {hits_nomap}")

    um_copy = tmp / "ipv6_unmask_copy"
    um_copy.mkdir(parents=True)
    (um_copy / "note.txt").write_text(masked_txt, encoding="utf-8")
    um_res = san_mod.unmask_in_place(um_copy, mpath, extensions={".txt"})
    unmasked_txt = (um_copy / "note.txt").read_text(encoding="utf-8")
    if um_res["replacements"] < 3 or unmasked_txt != orig:
        fails.append(f"unmask_in_place IPv6 sai: res={um_res}, text={unmasked_txt!r}")

    restored_dir = tmp / "ipv6_restored"
    san_mod.restore_path(masked_dir, mpath, out_dir=restored_dir)
    restored_txt = (restored_dir / "ipv6.txt").read_text(encoding="utf-8")
    if restored_txt != orig:
        fails.append(f"restore_path IPv6 không khớp bản gốc: {restored_txt!r}")

    raw_leak_file = tmp / "ipv6_raw_leak.txt"
    raw_leak_file.write_text("Leaked ULA fd12:3456:789a::99 and LL fe80::cafe:babe\n", encoding="utf-8")
    raw_leaks = san_mod.check_path(raw_leak_file, map_path=None)
    v6_kinds = [x for x in raw_leaks if x["kind"] == "ipv6"]
    if len(v6_kinds) != 2:
        fails.append(f"check_path(map=None) phải bắt 2 IPv6 rò rỉ, được: {raw_leaks}")
    return fails


def test_nessus_excluded_by_default(tmp: Path, san_mod) -> list[str]:
    import json as _json

    fails: list[str] = []
    iso = tmp / "nessus_excl"
    src_dir = iso / "inputs" / "ProjExcl"
    src_dir.mkdir(parents=True)
    raw_nessus = (
        '<?xml version="1.0" ?>\n<NessusClientData_v2><Report name="R">'
        '<ReportHost name="10.99.1.10"><HostProperties>'
        '<tag name="host-ip">10.99.1.10</tag>'
        '</HostProperties></ReportHost></Report></NessusClientData_v2>\n'
    )
    nes_in = src_dir / "scan.nessus"
    txt_in = src_dir / "note.txt"
    nes_in.write_text(raw_nessus, encoding="utf-8")
    txt_in.write_text("Host IP 10.99.1.10\n", encoding="utf-8")

    # 1. Mask mặc định loại trừ .nessus (thư mục & file đơn lẻ, API & CLI)
    m_dir = iso / "masked_dir"
    m_map = iso / "excl_map.json"
    res_m = san_mod.mask_path(src_dir, out_dir=m_dir, map_path=m_map)
    if res_m.get("skipped_nessus") != 1 or list(m_dir.rglob("*.nessus")):
        fails.append(f"mask_path(dir) mặc định phải bỏ 1 .nessus: {res_m}")
    if not (m_dir / "note.txt").is_file():
        fails.append("mask_path(dir) mặc định phải giữ và mask note.txt")

    m_single = iso / "masked_single_nes"
    res_single = san_mod.mask_path(nes_in, out_dir=m_single, map_path=m_map)
    if res_single.get("skipped_nessus") != 1 or res_single["files"] or m_single.exists():
        fails.append(f"mask_path(.nessus đơn) mặc định không được tạo file: {res_single}")

    p_cli_m = run_cli("mask", str(nes_in), "--out", str(m_single), "--map", str(m_map))
    if p_cli_m.returncode != 0 or m_single.exists() or "loại trừ 1 file .nessus" not in (p_cli_m.stdout or ""):
        fails.append(f"CLI mask .nessus mặc định sai: rc={p_cli_m.returncode}\n{p_cli_m.stdout}")

    # 2. Unmask mặc định loại trừ .nessus (kể cả khi truyền extensions=None / text+xlsx hoặc file đơn .nessus)
    um_dir = iso / "unmask_dir"
    um_dir.mkdir(parents=True)
    um_map = iso / "um_map.json"
    um_map.write_text(_json.dumps({
        "version": 1,
        "counters": {"ip": 46, "host": 3},
        "forward": {"10.1.144.46": "192.0.2.46", "WIN-APP03": "HOST-03"},
        "reverse": {"192.0.2.46": "10.1.144.46", "HOST-03": "WIN-APP03"},
        "categories": {"10.1.144.46": "ip", "WIN-APP03": "host"},
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    masked_nes_body = '<NessusClientData_v2><ReportHost name="192.0.2.46">HOST-03</ReportHost></NessusClientData_v2>\n'
    um_nes = um_dir / "masked.nessus"
    um_nes.write_text(masked_nes_body, encoding="utf-8")

    hits_default = san_mod.detect_masked_tokens(um_dir, map_path=um_map, extensions=None)
    if hits_default:
        fails.append(f"detect_masked_tokens mặc định phải bỏ .nessus: {hits_default}")

    res_u = san_mod.unmask_in_place(um_dir, um_map, extensions={".nessus", ".xlsx"})
    if res_u.get("skipped_nessus") != 1 or res_u["replacements"] != 0 or um_nes.read_text(encoding="utf-8") != masked_nes_body:
        fails.append(f"unmask_in_place(dir) mặc định không được sửa .nessus: {res_u}")

    res_u_single = san_mod.unmask_in_place(um_nes, um_map, extensions={".nessus"})
    if res_u_single.get("skipped_nessus") != 1 or res_u_single["replacements"] != 0 or um_nes.read_text(encoding="utf-8") != masked_nes_body:
        fails.append(f"unmask_in_place(.nessus đơn) mặc định không được sửa .nessus: {res_u_single}")

    p_cli_u = run_cli("unmask", str(um_nes), "--map", str(um_map))
    if p_cli_u.returncode != 0 or um_nes.read_text(encoding="utf-8") != masked_nes_body:
        fails.append(f"CLI unmask .nessus mặc định sai: rc={p_cli_u.returncode}\n{p_cli_u.stdout}")

    # 3. Restore mặc định loại trừ .nessus (thư mục & file đơn lẻ, API & CLI)
    m_nes_in_dir = m_dir / "leaked_inside.nessus"
    m_nes_in_dir.write_text(masked_nes_body, encoding="utf-8")
    r_dir = iso / "restored_dir"
    res_r = san_mod.restore_path(m_dir, m_map, out_dir=r_dir)
    if res_r.get("skipped_nessus") != 1 or list(r_dir.rglob("*.nessus")):
        fails.append(f"restore_path(dir) mặc định phải bỏ .nessus: {res_r}")

    r_single = iso / "restored_single_nes"
    res_r_single = san_mod.restore_path(um_nes, um_map, out_dir=r_single)
    if res_r_single.get("skipped_nessus") != 1 or res_r_single["files"] or r_single.exists():
        fails.append(f"restore_path(.nessus đơn) mặc định không được tạo file: {res_r_single}")

    p_cli_r = run_cli("restore", str(um_nes), "--map", str(um_map), "--out", str(r_single))
    if p_cli_r.returncode != 0 or r_single.exists() or "loại trừ 1 file .nessus" not in (p_cli_r.stdout or ""):
        fails.append(f"CLI restore .nessus mặc định sai: rc={p_cli_r.returncode}\n{p_cli_r.stdout}")

    # 4. Bật --include-nessus: CLI unmask sửa được .nessus về dữ liệu thật
    p_cli_u_inc = run_cli("unmask", str(um_nes), "--map", str(um_map), "--include-nessus")
    if p_cli_u_inc.returncode != 0 or "10.1.144.46" not in um_nes.read_text(encoding="utf-8") \
            or "WIN-APP03" not in um_nes.read_text(encoding="utf-8"):
        fails.append(f"CLI unmask --include-nessus thất bại: rc={p_cli_u_inc.returncode}\n{p_cli_u_inc.stdout}")
    return fails


def test_nessus_extended_seed_and_discover(tmp: Path, san_mod) -> list[str]:
    fails: list[str] = []
    ext_in = tmp / "nessus_ext_in"
    ext_in.mkdir(parents=True)
    orig_xml = (
        '<?xml version="1.0" ?>\n'
        '<NessusClientData_v2>\n'
        '<Report name="ExtScan">\n'
        '<ReportHost name="10.20.30.40">\n'
        '<HostProperties>\n'
        '<tag name="host-ip">10.20.30.40</tag>\n'
        '<tag name="host-rdns">srv-rdns01.corp.intra</tag>\n'
        '<tag name="system-netbios-name">SYS-NB-01</tag>\n'
        '<tag name="host-ipv6">fd00:10:20::40</tag>\n'
        '<tag name="operating-system">Microsoft Windows Server 2022 Standard</tag>\n'
        '</HostProperties>\n'
        '<ReportItem port="443" svc_name="www" protocol="tcp" severity="2" pluginID="10001" pluginName="TLS Cert">\n'
        '<plugin_output>\n'
        'UNC Share: \\\\CORP-FS01\\Shared\\Reports\n'
        'URLs: https://portal.abc.intra/login and wiki.team.office\n'
        'Subject: CN=portal.abc.intra, O=Cong Ty TNHH Mau Test, C=VN\n'
        'Issuer: O=DigiCert Inc, CN=DigiCert Global G2 TLS RSA SHA256 2020 CA1\n'
        '</plugin_output>\n'
        '</ReportItem>\n'
        '</ReportHost>\n'
        '</Report>\n'
        '</NessusClientData_v2>\n'
    )
    (ext_in / "ext.nessus").write_text(orig_xml, encoding="utf-8")

    masked_dir = tmp / "nessus_ext_masked"
    mpath = tmp / "nessus_ext_map.json"
    san_mod.mask_path(ext_in, out_dir=masked_dir, map_path=mpath, include_nessus=True)

    masked_file = masked_dir / "SCAN-01.nessus"
    try:
        ET.parse(str(masked_file))
    except ET.ParseError as exc:
        fails.append(f".nessus mở rộng sau mask lỗi XML: {exc}")

    masked_txt = masked_file.read_text(encoding="utf-8")
    for secret in (
        "10.20.30.40", "srv-rdns01.corp.intra", "SYS-NB-01", "fd00:10:20::40",
        "CORP-FS01", "portal.abc.intra", "wiki.team.office", "Cong Ty TNHH Mau Test",
    ):
        if secret in masked_txt:
            fails.append(f"Lộ thông tin trong ext.nessus đã mask: {secret}")
    for keep in ("DigiCert Inc", "Microsoft Windows Server 2022 Standard"):
        if keep not in masked_txt:
            fails.append(f"Bị mask nhầm dữ liệu công khai/OS chuẩn: {keep}")

    leaks = san_mod.check_path(masked_dir, mpath)
    if leaks:
        fails.append(f"check_path(ext.nessus) còn rò rỉ: {leaks}")

    restored_dir = tmp / "nessus_ext_restored"
    san_mod.restore_path(masked_dir, mpath, out_dir=restored_dir, include_nessus=True)
    if (restored_dir / "ext.nessus").read_text(encoding="utf-8") != orig_xml:
        fails.append("restore_path(ext.nessus) không khớp 100% XML gốc")
    return fails


def test_large_nessus_performance(tmp: Path, san_mod) -> list[str]:
    fails: list[str] = []
    perf_in = tmp / "perf_in"
    perf_in.mkdir(parents=True)
    header = (
        '<?xml version="1.0" ?>\n<NessusClientData_v2>\n<Report name="PerfScan">\n'
        '<ReportHost name="10.88.1.10"><HostProperties>'
        '<tag name="host-ip">10.88.1.10</tag>'
        '<tag name="host-fqdn">app01.bank.intra</tag>'
        '<tag name="host-ipv6">fd00:88::10</tag>'
        '</HostProperties>\n'
    )
    item_tpl = (
        '<ReportItem port="443" svc_name="www" protocol="tcp" severity="2" '
        'pluginID="{pid}" pluginName="Sample Finding {pid}">'
        '<cve>CVE-2024-12345</cve>'
        '<cvss3_vector>CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H</cvss3_vector>'
        '<cpe>cpe:/a:microsoft:iis:10.0</cpe>'
        '<description>Host 10.88.1.10 (app01.bank.intra, fd00:88::10) on peer 10.88.1.11.</description>'
        '</ReportItem>\n'
    )
    footer = '</ReportHost>\n</Report>\n</NessusClientData_v2>\n'
    nessus_p = perf_in / "large.nessus"
    with nessus_p.open("w", encoding="utf-8") as fh:
        fh.write(header)
        for i in range(7500):
            fh.write(item_tpl.format(pid=20000 + i))
        fh.write(footer)

    size_mb = nessus_p.stat().st_size / (1024 * 1024)
    if size_mb < 2.2:
        fails.append(f"File test hiệu năng quá nhỏ: {size_mb:.2f} MB")

    masked_dir = tmp / "perf_masked"
    mpath = tmp / "perf_map.json"
    t0, c0 = time.perf_counter(), time.process_time()
    san_mod.mask_path(perf_in, out_dir=masked_dir, map_path=mpath, include_nessus=True)
    t1 = time.perf_counter()
    leaks = san_mod.check_path(masked_dir, mpath)
    t2, c2 = time.perf_counter(), time.process_time()
    mask_s = t1 - t0
    check_s = t2 - t1
    total_s = t2 - t0
    cpu_s = c2 - c0
    print(f"  [PERF] {size_mb:.2f} MB .nessus (7500 ReportItem): mask={mask_s:.2f}s check={check_s:.2f}s total={total_s:.2f}s (cpu={cpu_s:.2f}s)")

    if cpu_s >= 5.0:
        fails.append(f"Hiệu năng CPU xử lý .nessus {size_mb:.2f} MB quá chậm: cpu={cpu_s:.2f}s (wall={total_s:.2f}s)")
    if leaks:
        fails.append(f"check_path file lớn còn {len(leaks)} rò rỉ: {leaks[:3]}")
    try:
        ET.parse(str(masked_dir / "SCAN-01.nessus"))
    except (ET.ParseError, FileNotFoundError) as exc:
        fails.append(f"large.nessus sau mask lỗi XML/thiếu file SCAN-01: {exc}")
    return fails


def test_restore_default_goes_to_restored_dir(tmp: Path, san_mod) -> list[str]:
    import contextlib
    import io
    import json as _json

    fails: list[str] = []
    iso = tmp / "restore_iso"
    masked_root = iso / "Masked"
    masked_proj = masked_root / "ProjA"
    sub_host = masked_proj / "HOST-01-192.0.2.10"
    sub_host.mkdir(parents=True)

    map_path = masked_root / ".maps" / "ProjA_secret_map.json"
    map_path.parent.mkdir(parents=True)
    map_path.write_text(_json.dumps({
        "version": 1,
        "counters": {"ip": 1, "host": 1},
        "forward": {"10.20.30.10": "192.0.2.10", "WIN-WEB01": "HOST-01"},
        "reverse": {"192.0.2.10": "10.20.30.10", "HOST-01": "WIN-WEB01"},
        "categories": {"10.20.30.10": "ip", "WIN-WEB01": "host"},
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    wb = Workbook()
    ws = wb.active
    ws.title = "Checklist"
    ws["A1"] = "HOST-01 (192.0.2.10)"
    wb.save(sub_host / "HOST-01-192.0.2.10_Audit.xlsx")
    wb.close()
    (masked_proj / "HOST-01_note.txt").write_text("Target HOST-01 at 192.0.2.10\n", encoding="utf-8")

    # 1) Thư mục trong Masked/ProjA → Restored/ProjA/ (không truyền out_dir)
    res = san_mod.restore_path(masked_proj, map_path)
    exp_dir = (iso / "Restored" / "ProjA").resolve()
    if Path(res["out"]).resolve() != exp_dir:
        fails.append(f"restore_path mặc định sai đích: {res['out']!r}, cần {str(exp_dir)!r}")
    restored_au = exp_dir / "WIN-WEB01-10.20.30.10" / "WIN-WEB01-10.20.30.10_Audit.xlsx"
    if not restored_au.is_file():
        fails.append(f"restore mặc định thiếu file thật trong Restored/: {restored_au}")
    else:
        wb_r = load_workbook(restored_au)
        val_r = wb_r["Checklist"]["A1"].value
        wb_r.close()
        if val_r != "WIN-WEB01 (10.20.30.10)":
            fails.append(f"restore mặc định sai nội dung Excel: {val_r!r}")
    if any("_restored" in p.name or "WIN-WEB01" in p.name for p in masked_root.rglob("*")):
        fails.append("Masked/ không được phép chứa *_restored hay tên thật sau restore mặc định")

    # 2) File đơn trong Masked/ProjA → Restored/ProjA/<tên_thật>
    res_f = san_mod.restore_path(masked_proj / "HOST-01_note.txt", map_path)
    exp_file = (exp_dir / "WIN-WEB01_note.txt").resolve()
    if Path(res_f["out"]).resolve() != exp_file or not exp_file.is_file():
        fails.append(f"restore file mặc định sai đích: {res_f['out']!r}, cần {str(exp_file)!r}")
    elif exp_file.read_text(encoding="utf-8").strip() != "Target WIN-WEB01 at 10.20.30.10":
        fails.append("restore file mặc định sai nội dung khôi phục")

    # 3) Truyền tường minh --out bên trong Masked/ → vẫn chạy nhưng phải cảnh báo [WARN]
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        san_mod.restore_path(masked_proj, map_path, out_dir=masked_root / "explicit_out")
    if "Cảnh báo: thư mục --out đang nằm trong Masked/" not in buf.getvalue():
        fails.append(f"Thiếu cảnh báo khi --out trỏ vào Masked/: {buf.getvalue()!r}")

    # 4) 4 file ignore phải chặn Restored/
    for ig in (".gitignore", ".claudeignore", ".geminiignore", ".cursorignore"):
        lines = [ln.strip() for ln in (ROOT / ig).read_text(encoding="utf-8").splitlines()]
        if "Restored/" not in lines:
            fails.append(f"{ig} chưa chặn 'Restored/'")
    return fails


def test_docx_inline_breaks_and_splits(tmp: Path, san_mod) -> list[str]:
    fails: list[str] = []
    src_dir = tmp / "docx_inline_src"
    src_dir.mkdir(parents=True)
    docx_p = src_dir / "inline.docx"

    d = Document()
    tbl = d.add_table(rows=1, cols=1)
    cell_p = tbl.rows[0].cells[0].paragraphs[0]._element
    r_tbl = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rpr.append(OxmlElement("w:b"))
    r_tbl.append(rpr)
    for idx, ip_val in enumerate(("10.20.30.1", "10.20.30.2", "10.20.30.3")):
        if idx > 0:
            r_tbl.append(OxmlElement("w:br"))
        t = OxmlElement("w:t")
        t.text = ip_val
        r_tbl.append(t)
    cell_p.append(r_tbl)

    # Run chứa <w:tab/>: cả phần trước lẫn sau <w:tab/> đều phải được mask
    p_tab = d.add_paragraph()._element
    r_tab = OxmlElement("w:r")
    t_t1 = OxmlElement("w:t")
    t_t1.text = "10.20.30.6"
    t_t2 = OxmlElement("w:t")
    t_t2.text = "SRV-TAB01"
    r_tab.append(t_t1)
    r_tab.append(OxmlElement("w:tab"))
    r_tab.append(t_t2)
    p_tab.append(r_tab)

    # IP bị cắt đôi qua <w:lastRenderedPageBreak/> trong cùng <w:r>
    p_lrpb = d.add_paragraph()._element
    r_lrpb = OxmlElement("w:r")
    t_l1 = OxmlElement("w:t")
    t_l1.text = "10.20."
    t_l2 = OxmlElement("w:t")
    t_l2.text = "30.4"
    r_lrpb.append(t_l1)
    r_lrpb.append(OxmlElement("w:lastRenderedPageBreak"))
    r_lrpb.append(t_l2)
    p_lrpb.append(r_lrpb)

    # IP bị cắt đôi qua <w:proofErr/> giữa 2 <w:r>
    p_proof = d.add_paragraph()._element
    r_p1 = OxmlElement("w:r")
    t_p1 = OxmlElement("w:t")
    t_p1.text = "10.20."
    r_p1.append(t_p1)
    pe_start = OxmlElement("w:proofErr")
    pe_start.set(qn("w:type"), "spellStart")
    r_p2 = OxmlElement("w:r")
    t_p2 = OxmlElement("w:t")
    t_p2.text = "30.5"
    r_p2.append(t_p2)
    pe_end = OxmlElement("w:proofErr")
    pe_end.set(qn("w:type"), "spellEnd")
    p_proof.extend([r_p1, pe_start, r_p2, pe_end])

    d.save(str(docx_p))

    masked_dir = tmp / "docx_inline_masked"
    mpath = tmp / "docx_inline_map.json"
    san_mod.mask_path(src_dir, out_dir=masked_dir, map_path=mpath, keywords=["SRV-TAB01"])

    masked_docx = masked_dir / "inline.docx"
    if not masked_docx.is_file():
        return [f"mask_path không tạo {masked_docx}"]

    dm = Document(str(masked_docx))
    joined_all = "".join(t.text or "" for t in dm.element.body.iter(qn("w:t")))
    secrets = ("10.20.30.1", "10.20.30.2", "10.20.30.3", "10.20.30.4", "10.20.30.5", "10.20.30.6", "SRV-TAB01")
    for sec in secrets:
        if sec in joined_all:
            fails.append(f"DOCX sau mask vẫn còn '{sec}' sau <w:br/>/<w:tab/>/<w:lastRenderedPageBreak/>/<w:proofErr/>")

    br_cnt = len(list(dm.element.body.iter(qn("w:br"))))
    tab_cnt = len(list(dm.element.body.iter(qn("w:tab"))))
    lrpb_cnt = len(list(dm.element.body.iter(qn("w:lastRenderedPageBreak"))))
    if br_cnt != 2 or tab_cnt != 1 or lrpb_cnt != 1:
        fails.append(f"DOCX mất thẻ cấu trúc sau mask: br={br_cnt}, tab={tab_cnt}, lrpb={lrpb_cnt}")

    leaks = san_mod.check_path(masked_dir, mpath)
    if leaks:
        fails.append(f"check_path(inline.docx) vẫn báo rò rỉ: {leaks}")

    # Kiểm tra unmask_in_place trên .docx
    um_dir = tmp / "docx_inline_unmask"
    shutil.copytree(masked_dir, um_dir)
    um_res = san_mod.unmask_in_place(um_dir, mpath, extensions={".docx"})
    if um_res.get("files_changed") != ["inline.docx"]:
        fails.append(f"unmask_in_place(.docx) danh sách file đổi sai: {um_res}")
    du = Document(str(um_dir / "inline.docx"))
    du_txt = "".join(t.text or "" for t in du.element.body.iter(qn("w:t")))
    for sec in secrets:
        if sec not in du_txt:
            fails.append(f"unmask_in_place(.docx) thiếu giá trị gốc '{sec}'")
    if len(list(du.element.body.iter(qn("w:br")))) != 2:
        fails.append("unmask_in_place(.docx) làm mất <w:br/>")

    # Kiểm tra restore_path trên .docx
    restored_dir = tmp / "docx_inline_restored"
    san_mod.restore_path(masked_dir, mpath, out_dir=restored_dir)
    dr = Document(str(restored_dir / "inline.docx"))
    dr_txt = "".join(t.text or "" for t in dr.element.body.iter(qn("w:t")))
    for sec in secrets:
        if sec not in dr_txt:
            fails.append(f"restore_path(.docx) thiếu giá trị gốc '{sec}'")
    if len(list(dr.element.body.iter(qn("w:br")))) != 2:
        fails.append("restore_path(.docx) làm mất <w:br/>")
    return fails


def test_global_secret_map_and_scan_masking() -> list[str]:
    """v2.0.1+: 2 hệ thống dùng chung 1 IP → cùng 1 IP giả trong map tổng;
    stem file .nessus luôn thành SCAN-NN và giải mã ngược 1-to-1."""
    import json as _json

    fails: list[str] = []
    tmp = Path(tempfile.mkdtemp(prefix="ncs_v202_global_"))
    try:
        from src import workspace as ws_mod

        ws_mod.ensure_workspace(tmp)
        shared_map = tmp / "projects" / "_shared" / ".secret_map.json"

        # Hai hệ thống dùng chung 1 IP thật + cùng 1 stem .nessus.
        for proj in ("1.AlphaSys", "2.BetaSys"):
            root = tmp / "projects" / proj
            (root / "work").mkdir(parents=True)
            (root / "work" / "note.txt").write_text(
                "Host SRV-SHARED01 IP 10.77.66.55\n", encoding="utf-8"
            )
            (root / "input").mkdir(parents=True, exist_ok=True)
            _build_nessus(root / "input" / "KhachHangABC_CoreDB.nessus")

        # Dùng CLI qua subprocess để đúng đường env NCS_ROOT.
        import os as _os

        def _run(*args: str) -> subprocess.CompletedProcess:
            env = dict(_os.environ)
            env["NCS_ROOT"] = str(tmp)
            return subprocess.run([PY, "ncs.py", *args], cwd=str(ROOT), env=env,
                                  capture_output=True, text=True, encoding="utf-8", errors="replace")

        for proj in ("1.AlphaSys", "2.BetaSys"):
            p = _run("mask", proj)
            if p.returncode != 0:
                fails.append(f"mask {proj} rc={p.returncode}\n{p.stdout}\n{p.stderr}")
                return fails
        if not shared_map.is_file():
            fails.append("chưa tạo map tổng projects/_shared/.secret_map.json")
            return fails

        sm_data = _json.loads(shared_map.read_text(encoding="utf-8"))
        fwd = sm_data.get("forward") or {}
        fake_ip = fwd.get("10.77.66.55")
        if not fake_ip:
            fails.append(f"map tổng thiếu IP dùng chung 10.77.66.55: {fwd}")
            return fails
        # Cả hai thư mục mask phải chứa cùng fake IP (SYS-NN theo thứ tự đăng ký).
        notes = sorted((tmp / "ai_workspace").rglob("note.txt"))
        if len(notes) != 2:
            fails.append(f"mask dùng chung IP: kỳ vọng 2 note.txt, có {notes}")
        for n in notes:
            if fake_ip not in n.read_text(encoding="utf-8"):
                fails.append(f"note {n} không chứa fake IP dùng chung {fake_ip}: {n.read_text(encoding='utf-8')!r}")

        # SCAN: stem gốc → SCAN-NN, không sót KhachHangABC ở tên lẫn nội dung.
        p_nes = _run("mask", "1.AlphaSys", "--nessus-only")
        if p_nes.returncode != 0:
            fails.append(f"mask --nessus-only rc={p_nes.returncode}\n{p_nes.stdout}\n{p_nes.stderr}")
        else:
            nes_files = sorted((tmp / "ai_workspace").rglob("*.nessus"))
            if not nes_files:
                fails.append("mask --nessus-only không tạo file .nessus trong ai_workspace/")
            for nf in nes_files:
                if "KhachHangABC" in nf.name:
                    fails.append(f"tên file .nessus sau mask vẫn lộ KhachHangABC: {nf.name}")
                if "KhachHangABC" in nf.read_text(encoding="utf-8", errors="replace"):
                    fails.append(f"nội dung .nessus sau mask vẫn lộ KhachHangABC: {nf}")
            sm_data2 = _json.loads(shared_map.read_text(encoding="utf-8"))
            scan_fake = (sm_data2.get("forward") or {}).get("KhachHangABC_CoreDB")
            if not scan_fake or not str(scan_fake).startswith("SCAN-"):
                fails.append(f"map thiếu stem→SCAN: {scan_fake!r}")
            elif not any(f.name == f"{scan_fake}.nessus" for f in nes_files):
                fails.append(f"không thấy file {scan_fake}.nessus, có {[f.name for f in nes_files]}")
        return fails
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
