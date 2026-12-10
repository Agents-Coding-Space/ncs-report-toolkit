"""Integration test toàn vòng đời CLI thống nhất (`ncs.py`) — chạy OFFLINE.

    python tests/test_cli_unified.py
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIX = ROOT / "tests" / "fixtures"
MASTER_TPL = ROOT / "Assets" / "Master.xlsx"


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


def _project_root(ws_root: Path, bare: str) -> Path:
    """Thư mục thật của project sau khi init tự gắn tiền tố số (vd `1.DEMO`)."""
    exact = ws_root / "projects" / bare
    if exact.is_dir():
        return exact
    proj_root = ws_root / "projects"
    if proj_root.is_dir():
        cands = sorted(
            (p for p in proj_root.iterdir()
             if p.is_dir() and (p.name == bare or p.name.endswith(f".{bare}"))),
            key=lambda p: p.name.casefold(),
        )
        if cands:
            return cands[0]
    return exact


def _ai_root(ws_root: Path, prefix_num: int) -> Path:
    """Thư mục ai_workspace/<N.SYS-NN> theo tiền tố số N (không phụ thuộc thứ tự SYS)."""
    ai = ws_root / "ai_workspace"
    for cand in sorted(ai.glob(f"{prefix_num}.*")):
        if cand.is_dir():
            return cand
    return ai / f"{prefix_num}.SYS-01"


def _prepare_master(dst: Path) -> None:
    shutil.copy2(MASTER_TPL, dst)
    wb = load_workbook(dst)
    ws1 = wb["2. Thông tin chung"]
    ws1["B4"] = "Tập đoàn Alpha"
    ws1["B5"] = "Hệ thống Core Demo"
    ws1["B6"] = "HD-2026/ALPHA-01"
    ws1["B7"] = "Nguyễn Văn An"
    ws2 = wb["3. Danh mục tài sản"]
    ws2["B7"] = "SRV-LNX01"
    ws2["C7"] = "10.0.0.1"
    ws2["K7"] = "DMZ"
    ws2["B8"] = "SRV-WIN02"
    ws2["C8"] = "10.0.0.2"
    ws2["K8"] = "LAN"
    wb.save(dst)
    wb.close()


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_v2_cli_"))
    fails: list[str] = []
    try:
        # 1. init chung + init DEMO
        p0 = run_ncs(tmp, "init")
        if p0.returncode != 0 or not (tmp / "projects" / "_shared").is_dir() or not (tmp / "ai_workspace").is_dir():
            fails.append(f"ncs.py init thất bại: {_out_of(p0)}")

        p1 = run_ncs(tmp, "init", "DEMO")
        demo_root = tmp / "projects" / "1.DEMO"
        pjson = demo_root / "input" / "project.json"
        if p1.returncode != 0 or not pjson.is_file():
            fails.append(f"ncs.py init DEMO thất bại: {_out_of(p1)}")
        for sub in ("input", "work", "report"):
            if not (demo_root / sub).is_dir():
                fails.append(f"init DEMO thiếu thư mục {sub}/")

        cfg = json.loads(pjson.read_text(encoding="utf-8"))
        for key in ("customer", "system_name", "period", "staff", "date",
                    "zone_default", "zones", "checklist", "master", "assets", "keywords"):
            if key not in cfg:
                fails.append(f"project.json thiếu trường '{key}'")
        cfg["customer"] = "Tập đoàn Alpha"
        cfg["keywords"] = ["Tập đoàn Alpha", "Core Demo Secret"]
        cfg["zones"] = {"10.0.0.1": "DMZ", "10.0.0.2": "LAN"}
        pjson.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")

        shutil.copy2(FIX / "fixture_small.nessus", demo_root / "input" / "scan.nessus")
        _prepare_master(demo_root / "input" / "Master_DEMO.xlsx")

        # 2. parse DEMO --mask
        p2 = run_ncs(tmp, "parse", "DEMO", "--mask")
        if p2.returncode != 0:
            fails.append(f"ncs.py parse DEMO --mask thất bại: {_out_of(p2)}")

        work_dir = demo_root / "work"
        ai_dir = tmp / "ai_workspace" / "1.SYS-01"
        smap_path = tmp / "projects" / "_shared" / ".secret_map.json"
        unified_audit = work_dir / "xlsx" / "1.DEMO_Audit.xlsx"
        if not (work_dir / "manifest.json").is_file():
            fails.append("parse không tạo work/manifest.json")
        if not list((work_dir / "xlsx").rglob("*_VA.xlsx")):
            fails.append("parse không tạo *_VA.xlsx trong work/xlsx/")
        if not unified_audit.is_file():
            fails.append("parse không tạo file gộp work/xlsx/DEMO_Audit.xlsx")
        split_audits = [p for p in (work_dir / "xlsx").glob("*/*_Audit.xlsx")]
        if split_audits:
            fails.append(f"parse mới không được đẻ thêm <Host>-<IP>_Audit.xlsx lẻ: {split_audits}")
        if not ai_dir.is_dir() or not list(ai_dir.rglob("*_VA.xlsx")) or not list(ai_dir.rglob("*_Audit.xlsx")):
            fails.append("parse --mask không tạo đủ _VA/_Audit sạch trong ai_workspace/1.SYS-01/")
        if not smap_path.is_file():
            fails.append("parse --mask không tạo projects/_shared/.secret_map.json (map tổng)")
        if list(ai_dir.rglob("*.nessus")):
            fails.append("ai_workspace/1.SYS-01/ không được chứa .nessus")
        if (tmp / "Restored").exists() or (tmp / "Masked").exists():
            fails.append("Luồng mới không được tạo Restored/ hay Masked/")

        # Kiểm tra cấu trúc chống lag + COUNTIFS đa máy trên DEMO_Audit.xlsx
        if unified_audit.is_file():
            wb_u = load_workbook(unified_audit, data_only=False)
            ws_u_ck = wb_u["Checklist"]
            ck_hdrs = [str(ws_u_ck.cell(6, c).value or "").strip() for c in range(1, ws_u_ck.max_column + 1)]
            if ck_hdrs[1:4] != ["Hostname", "IP", "Mã kiểm tra"]:
                fails.append(f"Checklist gộp thiếu cột Hostname/IP ngay sau STT: {ck_hdrs[:5]}")
            ck_ips = {str(ws_u_ck.cell(rr, 3).value or "").strip()
                      for rr in range(7, ws_u_ck.max_row + 1) if ws_u_ck.cell(rr, 3).value}
            if ck_ips != {"10.0.0.1", "10.0.0.2"}:
                fails.append(f"Checklist gộp thiếu đủ 2 IP host: {ck_ips}")
            if ws_u_ck.freeze_panes != "D7" or not str(ws_u_ck.auto_filter.ref or "").startswith("A6:Q"):
                fails.append(f"Checklist gộp sai FreezePanes/AutoFilter: freeze={ws_u_ck.freeze_panes}, af={ws_u_ck.auto_filter.ref}")
            dvs_u = ws_u_ck.data_validations.dataValidation
            res_dvs = [dv for dv in dvs_u if "J7:" in str(dv.sqref)]
            if len(res_dvs) != 1 or len(dvs_u) != 3:
                fails.append(f"Checklist gộp phải có đúng 3 DV dải (1 DV cho cột J Kết quả), có {len(dvs_u)}: {[str(d.sqref) for d in dvs_u]}")
            tall_u = [rr for rr in range(7, ws_u_ck.max_row + 1) if (ws_u_ck.row_dimensions[rr].height or 0) > 90]
            if tall_u:
                fails.append(f"Checklist gộp có dòng vượt cap chiều cao: {tall_u[:5]}")
            ws_u_sum = wb_u["Summary"]
            sum_ips = [str(ws_u_sum.cell(rr, 3).value or "").strip() for rr in (8, 9)]
            f_pass = str(ws_u_sum["G8"].value or "")
            if sum_ips != ["10.0.0.1", "10.0.0.2"] or "Checklist!$C$" not in f_pass or "Checklist!$J$" not in f_pass:
                fails.append(f"Summary gộp sai IP hoặc COUNTIFS tham chiếu C/J: ips={sum_ips}, G8={f_pass!r}")
            wb_u.close()

        smap_before = json.loads(smap_path.read_text(encoding="utf-8"))
        ip1_fake = smap_before["forward"].get("10.0.0.1")
        ip2_fake = smap_before["forward"].get("10.0.0.2")
        if not ip1_fake or not ip2_fake:
            fails.append(f".secret_map.json thiếu IP thật: {smap_before['forward']}")

        va_ai = next(ai_dir.rglob("*_VA.xlsx"))
        va_ai_mtime_before = va_ai.stat().st_mtime_ns

        # parse lại không --force phải tạo DEMO_v2 (không ghi đè DEMO/work/)
        p2_v2 = run_ncs(tmp, "parse", "DEMO")
        if p2_v2.returncode != 0 or not (tmp / "projects" / "1.DEMO_v2" / "work" / "manifest.json").is_file():
            fails.append(f"parse lại không --force phải tạo DEMO_v2: {_out_of(p2_v2)}")
        shutil.rmtree(tmp / "projects" / "1.DEMO_v2", ignore_errors=True)

        # 3. review DEMO --mask (incremental + giữ nguyên ánh xạ cũ + chỉ check 1 file mới)
        time.sleep(0.05)
        p3 = run_ncs(tmp, "review", "DEMO", "--mask")
        if p3.returncode != 0:
            fails.append(f"ncs.py review DEMO --mask thất bại: {_out_of(p3)}")
        elif "cập nhật 1 file" not in (p3.stdout or "") or "Kiểm tra chống rò rỉ (1 file): 0 rò rỉ" not in (p3.stdout or ""):
            fails.append(f"review --mask phải chỉ check đúng 1 file mới sinh: {_out_of(p3)}")
        rev_work = work_dir / "1.DEMO_Audit_Review.xlsx"
        if not rev_work.is_file():
            fails.append(f"review không tạo {rev_work}")
        rev_ai = next((f for f in ai_dir.glob("*_Audit_Review.xlsx")), None)
        if rev_ai is None:
            fails.append("review --mask không đẩy Audit_Review.xlsx sang ai_workspace/1.SYS-01/")

        smap_after_rev = json.loads(smap_path.read_text(encoding="utf-8"))
        if smap_after_rev["forward"].get("10.0.0.1") != ip1_fake or smap_after_rev["forward"].get("10.0.0.2") != ip2_fake:
            fails.append("mask lần 2 làm đổi ánh xạ IP giả cũ")
        if va_ai.stat().st_mtime_ns != va_ai_mtime_before:
            fails.append("incremental mask đã ghi đè lại *_VA.xlsx không thay đổi trong ai_workspace/")

        # 4. Sửa bản masked trong ai_workspace + dán token giả vào *_Audit.xlsx trong work/
        if rev_ai is not None:
            wb_ai = load_workbook(rev_ai)
            ws_det = wb_ai["Chi tiết từng máy"]
            edited_code = ""
            for rr in range(7, ws_det.max_row + 1):
                cval = str(ws_det.cell(rr, 5).value or "").strip()
                if cval:
                    edited_code = cval
                    ws_det.cell(rr, 13, "Cảnh báo")
                    ws_det.cell(rr, 16, f"AI kiểm tra trên {ip1_fake} thuộc KHACH_HANG_01")
                    break
            wb_ai.save(rev_ai)
            wb_ai.close()
        else:
            edited_code = ""

        real_audit = unified_audit
        wb_au = load_workbook(real_audit)
        ws_au = wb_au["Checklist"]
        au_hdr_map = {str(ws_au.cell(6, c).value or "").strip(): c for c in range(1, ws_au.max_column + 1)}
        target_au_row = 7
        for rr in range(7, ws_au.max_row + 1):
            if str(ws_au.cell(rr, au_hdr_map["IP"]).value or "").strip() == "10.0.0.2" \
                    and str(ws_au.cell(rr, au_hdr_map["Mã kiểm tra"]).value or "").strip():
                ws_au.cell(rr, au_hdr_map["Ghi chú"], f"Tham chiếu từ {ip2_fake}")
                target_au_row = rr
                break
        wb_au.save(real_audit)
        wb_au.close()

        # 5. status DEMO cảnh báo ai_workspace mới + token giả trong work/
        pst = run_ncs(tmp, "status", "DEMO")
        if pst.returncode != 0 or "ai_workspace có" not in (pst.stdout or "") or "token giả" not in (pst.stdout or ""):
            fails.append(f"status DEMO thiếu cảnh báo: {_out_of(pst)}")

        # 6. unmask DEMO --dry-run (không sửa file) -> unmask DEMO
        rev_bytes_before = rev_work.read_bytes()
        au_bytes_before = real_audit.read_bytes()
        p_dry = run_ncs(tmp, "unmask", "DEMO", "--dry-run")
        if p_dry.returncode != 0 or f"{ip2_fake} -> 10.0.0.2" not in (p_dry.stdout or ""):
            fails.append(f"unmask --dry-run sai: {_out_of(p_dry)}")
        if rev_work.read_bytes() != rev_bytes_before or real_audit.read_bytes() != au_bytes_before:
            fails.append("unmask --dry-run đã sửa file trên đĩa")

        p_um = run_ncs(tmp, "unmask", "DEMO")
        if p_um.returncode != 0:
            fails.append(f"unmask DEMO thất bại: {_out_of(p_um)}")
        if (tmp / "Restored").exists():
            fails.append("unmask không được tạo Restored/")

        wb_rev_chk = load_workbook(rev_work, data_only=True)
        ws_det_chk = wb_rev_chk["Chi tiết từng máy"]
        synced_txt = next(
            (str(ws_det_chk.cell(rr, 16).value or "")
             for rr in range(7, ws_det_chk.max_row + 1)
             if str(ws_det_chk.cell(rr, 5).value or "").strip() == edited_code),
            "",
        )
        wb_rev_chk.close()
        if "10.0.0.1" not in synced_txt or "Tập đoàn Alpha" not in synced_txt or ip1_fake in synced_txt:
            fails.append(f"unmask đồng bộ Audit_Review từ ai_workspace sai: {synced_txt!r}")

        wb_au_chk = load_workbook(real_audit, data_only=False)
        in_place_txt = str(wb_au_chk["Checklist"].cell(target_au_row, au_hdr_map["Ghi chú"]).value or "")
        wb_au_chk.close()
        if "10.0.0.2" not in in_place_txt or ip2_fake in in_place_txt:
            fails.append(f"unmask giải mã tại chỗ DEMO_Audit.xlsx sai: {in_place_txt!r}")

        # 7. review DEMO --apply -> touch Audit_Review mới hơn -> status + report DEMO
        p_app = run_ncs(tmp, "review", "DEMO", "--apply")
        if p_app.returncode != 0:
            fails.append(f"review DEMO --apply thất bại: {_out_of(p_app)}")

        time.sleep(0.05)
        os.utime(rev_work, None)
        pst2 = run_ncs(tmp, "status", "DEMO")
        if pst2.returncode != 0 or "chưa --apply" not in (pst2.stdout or ""):
            fails.append(f"status DEMO phải cảnh báo Audit_Review mới hơn *_Audit.xlsx: {_out_of(pst2)}")

        p_rep = run_ncs(tmp, "report", "DEMO")
        if p_rep.returncode != 0:
            fails.append(f"report DEMO thất bại: {_out_of(p_rep)}")
        if "chưa --apply" not in (p_rep.stdout or ""):
            fails.append(f"report DEMO phải in [WARN] Audit_Review chưa --apply: {_out_of(p_rep)}")

        rep_docx = demo_root / "report" / "1.DEMO_Report.docx"
        rep_master = demo_root / "report" / "1.DEMO_Master.xlsx"
        rep_pdf = demo_root / "report" / "1.DEMO_Report.pdf"
        if not rep_docx.is_file() or rep_docx.stat().st_size < 1000:
            fails.append("report không sinh DEMO_Report.docx trong projects/1.DEMO/report/")
        if rep_master.exists():
            fails.append("report mặc định không được sinh bản DEMO_Master.xlsx thứ hai trong report/")
        if rep_pdf.exists():
            fails.append("report mặc định không được sinh DEMO_Report.pdf khi không truyền --pdf")
        if rep_docx.is_file():
            doc = Document(str(rep_docx))
            txt_blob = "\n".join(
                [pa.text or "" for pa in doc.paragraphs]
                + [c.text or "" for t in doc.tables for r in t.rows for c in r.cells]
            )
            for fake in (ip1_fake, ip2_fake, "KHACH_HANG_01"):
                if fake in txt_blob:
                    fails.append(f"DEMO_Report.docx vẫn còn token giả '{fake}'")
            if "Tập đoàn Alpha" not in txt_blob or "10.0.0.1" not in txt_blob:
                fails.append("DEMO_Report.docx thiếu dữ liệu thật từ project.json / Master")

        man = json.loads((work_dir / "manifest.json").read_text(encoding="utf-8"))
        if "report" not in (man.get("stages_done") or []):
            fails.append(f"manifest.json thiếu stage 'report': {man.get('stages_done')}")

        # 8. cis subcommands
        cis_seed = tmp / "ck_seed.xlsx"
        cis_map = tmp / "ck_mapped.xlsx"
        cis_cache = tmp / "cis_cache.json"
        pc1 = run_ncs(tmp, "cis", "seed", "--checklist", str(FIX / "checklist_cis.xlsx"), "--out", str(cis_seed))
        pc2 = run_ncs(tmp, "cis", "map", "--checklist", str(cis_seed),
                      "--source", str(FIX / "cis_v2.audit"), "--out", str(cis_map), "--cache", str(cis_cache))
        pc3 = run_ncs(tmp, "cis", "learn", str(cis_map), "--cache", str(cis_cache))
        for label, proc in (("cis seed", pc1), ("cis map", pc2), ("cis learn", pc3)):
            if proc.returncode != 0:
                fails.append(f"{label} thất bại: {_out_of(proc)}")

        # 9. Edge case: thêm --keywords mới lúc mask lại (không --force) phải re-mask toàn bộ file cũ
        extra_note = work_dir / "note_extra.txt"
        extra_note.write_text("Bí mật cũ chưa đổi hash với từ khoá CoreDemoExtraSecret\n", encoding="utf-8")
        p_m1 = run_ncs(tmp, "mask", "DEMO")
        if p_m1.returncode != 0:
            fails.append(f"mask DEMO trước khi thêm keyword thất bại: {_out_of(p_m1)}")
        p_m2 = run_ncs(tmp, "mask", "DEMO", "--keywords", "CoreDemoExtraSecret")
        if p_m2.returncode != 0:
            fails.append(f"mask DEMO --keywords CoreDemoExtraSecret thất bại: {_out_of(p_m2)}")
        elif "giữ nguyên 0 file không đổi" not in (p_m2.stdout or ""):
            fails.append(f"mask thêm keyword mới phải bỏ qua incremental và mask lại toàn bộ: {_out_of(p_m2)}")
        masked_extra = ai_dir / "note_extra.txt"
        if not masked_extra.is_file() or "CoreDemoExtraSecret" in masked_extra.read_text(encoding="utf-8"):
            fails.append("note_extra.txt trong ai_workspace chưa được mask từ khoá mới CoreDemoExtraSecret")
        smap_kw = json.loads(smap_path.read_text(encoding="utf-8"))
        if smap_kw["forward"].get("10.0.0.1") != ip1_fake:
            fails.append("mask thêm keyword mới làm đổi ánh xạ IP giả cũ")

        # 10. Menu tương tác: giữ vòng lặp sau mỗi thao tác và hỏi --mask / --pdf
        sys.path.insert(0, str(ROOT))
        from unittest.mock import patch
        from src import cli as cli_mod

        calls: list[tuple[str, object]] = []

        def _fake_parse(ns, _r):
            calls.append(("parse", ns.mask))
            return 0

        def _fake_report(ns, _r, interactive=False):
            calls.append(("report", ns.pdf, interactive))
            return 0

        # Thứ tự input: chọn dự án 1 -> chọn 1 (parse) -> y (mask) -> chọn 6 (report, không hỏi --pdf) -> Enter (về DS) -> Enter (thoát)
        seq = iter(["1", "1", "y", "6", "", ""])
        with patch("builtins.input", lambda _p="": next(seq)), \
                patch.object(cli_mod, "cmd_parse", _fake_parse), \
                patch.object(cli_mod, "cmd_report", _fake_report):
            rc_menu = cli_mod._interactive_menu(tmp)
        if rc_menu != 0 or calls != [("parse", True), ("report", False, True)]:
            fails.append(f"_interactive_menu vòng lặp / hỏi --mask / tắt --pdf sai: rc={rc_menu}, calls={calls}")

        # 11. Tính tất định (workers=1 vs workers=2) + in-memory leak detection + --workers CLI
        from openpyxl import Workbook
        from src import audit_review as ar_mod, sanitizer as san_mod

        det_src = tmp / "det_src"
        det_src.mkdir(parents=True)
        for idx in range(1, 7):
            wb_d = Workbook()
            ws_d = wb_d.active
            ws_d.title = "Data"
            ws_d["A1"] = f"10.20.{idx}.10"
            ws_d["B1"] = f"APP-SRV-{idx:02d}"
            ws_d["C1"] = f"ops{idx}@alpha-corp.vn"
            wb_d.save(det_src / f"APP-SRV-{idx:02d}-10.20.{idx}.10.xlsx")
            wb_d.close()

        out_w1, map_w1 = tmp / "det_out_w1", tmp / "det_map_w1.json"
        out_w2, map_w2 = tmp / "det_out_w2", tmp / "det_map_w2.json"
        res_w1 = san_mod.mask_path(det_src, out_dir=out_w1, map_path=map_w1, track_state=True, workers=1)
        res_w2 = san_mod.mask_path(det_src, out_dir=out_w2, map_path=map_w2, track_state=True, workers=2)
        if res_w1.get("checked_files") != 6 or res_w2.get("checked_files") != 6:
            fails.append(f"checked_files phải = 6: w1={res_w1.get('checked_files')}, w2={res_w2.get('checked_files')}")
        sm1 = json.loads(map_w1.read_text(encoding="utf-8"))
        sm2 = json.loads(map_w2.read_text(encoding="utf-8"))
        for k in ("forward", "reverse", "counters", "categories"):
            if sm1.get(k) != sm2.get(k):
                fails.append(f"mask determinism sai ở '{k}': w1!={k}(w2)")
        files_w1 = sorted(p.relative_to(out_w1).as_posix() for p in out_w1.rglob("*.xlsx"))
        files_w2 = sorted(p.relative_to(out_w2).as_posix() for p in out_w2.rglob("*.xlsx"))
        if files_w1 != files_w2:
            fails.append(f"tên file mask w1 != w2: {files_w1} vs {files_w2}")
        else:
            for rel_f in files_w1:
                wba = load_workbook(out_w1 / rel_f, data_only=False)
                wbb = load_workbook(out_w2 / rel_f, data_only=False)
                va = [wba["Data"][c].value for c in ("A1", "B1", "C1")]
                vb = [wbb["Data"][c].value for c in ("A1", "B1", "C1")]
                wba.close()
                wbb.close()
                if va != vb:
                    fails.append(f"nội dung file {rel_f} khác nhau giữa w1 và w2: {va} vs {vb}")

        # In-memory leak check (dự kiến bắt IP nội bộ nếu replacer không thay) + check_path song song
        leak_src = tmp / "leak_in"
        leak_src.mkdir()
        wb_lk = Workbook()
        wb_lk.active["A1"] = "10.99.77.66"
        wb_lk.save(leak_src / "leak.xlsx")
        wb_lk.close()
        inmem_leaks: list[dict] = []
        san_mod._transform_xlsx(
            leak_src / "leak.xlsx", tmp / "leak_out.xlsx",
            lambda s: s, secret_regex=None, rel_label="leak.xlsx", leaks=inmem_leaks,
        )
        if not any(lk["kind"] == "private_ip" and lk["value"] == "10.99.77.66" for lk in inmem_leaks):
            fails.append(f"in-memory leak check không bắt được 10.99.77.66: {inmem_leaks}")
        chk_w1 = san_mod.check_path(leak_src, workers=1)
        chk_w2 = san_mod.check_path(leak_src, workers=2)
        if chk_w1 != chk_w2 or not chk_w1:
            fails.append(f"check_path w1 vs w2 không khớp: {chk_w1} vs {chk_w2}")

        # Parallel export_review & apply_review trên 4 file *_Audit.xlsx lẻ cũ (w1 vs w2) + file gộp
        from src import build_audit as ba_mod, checklist as ck_mod, nessus as nes_mod
        par_ck = ck_mod.load(ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx")
        par_win = par_ck.criteria("WIN")
        par_au_1 = tmp / "par_au_1"
        par_au_2 = tmp / "par_au_2"
        for root_au in (par_au_1, par_au_2):
            for idx in range(1, 5):
                sub_h = root_au / "xlsx" / f"SRV-WIN{idx:02d}-10.30.0.{idx}"
                sub_h.mkdir(parents=True)
                dst_au = sub_h / f"SRV-WIN{idx:02d}-10.30.0.{idx}_Audit.xlsx"
                h_obj = nes_mod.Host(
                    ip=f"10.30.0.{idx}", hostname=f"SRV-WIN{idx:02d}",
                    os="Windows Server 2022", os_family="WIN",
                    audits=[nes_mod.Audit(code=par_win[0].code, check_name=par_win[0].title, result="FAILED")],
                )
                ba_mod.build({"project": "PAR", "date": "10/12/2026", "hosts": [h_obj],
                              "checklist": par_ck, "meta": {}, "note": ""}, dst_au, unified=False)

        rev1 = ar_mod.export_review(par_au_1, include_failed=True, project_name="PAR", workers=1)
        rev2 = ar_mod.export_review(par_au_2, include_failed=True, project_name="PAR", workers=2)
        if (rev1["hosts"], rev1["grouped_rows"], rev1["detail_rows"]) != (
            rev2["hosts"], rev2["grouped_rows"], rev2["detail_rows"]
        ) or rev1["hosts"] != 4:
            fails.append(f"export_review w1 vs w2 sai: {rev1} vs {rev2}")

        for rpath_cur in (Path(rev1["path"]), Path(rev2["path"])):
            wbr = load_workbook(rpath_cur)
            wsg = wbr["Gộp theo tiêu chí"]
            for rr in range(7, wsg.max_row + 1):
                if str(wsg.cell(rr, 3).value or "").strip():
                    wsg.cell(rr, 12, "Đạt")
                    wsg.cell(rr, 15, "Khuyến nghị song song OK")
                    break
            wbr.save(rpath_cur)
            wbr.close()

        app1 = ar_mod.apply_review(rev1["path"], sys_dir=par_au_1, project_name="PAR", workers=1)
        app2 = ar_mod.apply_review(rev2["path"], sys_dir=par_au_2, project_name="PAR", workers=2)
        if (app1["files"], app1["rows"]) != (app2["files"], app2["rows"]) or app1["files"] != 4:
            fails.append(f"apply_review w1 vs w2 sai: {app1} vs {app2}")

        # CLI --workers 2 smoke trên mask / unmask / review
        for cmd_args in (("mask", "DEMO", "--workers", "2"),
                         ("unmask", "DEMO", "--dry-run", "--workers", "2"),
                         ("review", "DEMO", "--workers", "2")):
            pw = run_ncs(tmp, *cmd_args)
            if pw.returncode != 0:
                fails.append(f"CLI {' '.join(cmd_args)} thất bại: {_out_of(pw)}")

        # 12. mask --include-nessus gói trọn *.nessus từ input/ sang ai_workspace/<DuAn>/input/
        test_mask_include_nessus_masks_input_dir(
            tmp, demo_root, ai_dir, smap_path, ip1_fake, ip2_fake, san_mod, fails,
        )

        # 13. Bảo toàn Master, Numbers-Only --update-master, tô vàng thiết bị FFFFEB9C, bộ cờ --*-only
        test_master_safe_update_highlight_and_only_flags(san_mod, fails)

        # 14. Luồng AI Sandbox khép kín (--masked) + unmask toàn diện .xlsx & .docx
        test_masked_pipeline_and_unmask_docx(san_mod, fails)

        # 15. Lệnh ncs.py assets trích xuất sheet 3. Danh mục tài sản từ .nessus
        test_assets_command(fails)

        # 16. Sửa Host A trực tiếp trong DEMO_Audit.xlsx + Benchmark hiệu năng 50 host (~5.000 dòng)
        test_unified_audit_and_50host_benchmark(fails)

        # 17. Đánh số thư mục hệ thống + mask N.SYS-NN + cột Scan trong Master (v2.0.1+)
        test_numbering_masked_dirs_and_scan_column(fails)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — ncs.py init → parse --mask → review --mask → unmask (--dry-run & sync) → review --apply → status → report → cis OK")
    return 0


def test_mask_include_nessus_masks_input_dir(
    tmp: Path,
    demo_root: Path,
    ai_dir: Path,
    smap_path: Path,
    ip1_fake: str,
    ip2_fake: str,
    san_mod,
    fails: list[str],
) -> None:
    # A. Sau parse: mask DEMO --include-nessus mask cả input/*.nessus sang ai_workspace/1.SYS-01/input/
    pm = run_ncs(tmp, "mask", "DEMO", "--include-nessus")
    ai_in = ai_dir / "input"
    masked_nes = ai_in / "SCAN-01.nessus"
    if pm.returncode != 0 or not masked_nes.is_file():
        fails.append(f"mask DEMO --include-nessus không sinh ai_workspace/1.SYS-01/input/scan.nessus: {_out_of(pm)}")
        return
    if (ai_in / "project.json").exists() or (ai_in / "Master_DEMO.xlsx").exists():
        fails.append("ai_workspace/1.SYS-01/input/ chỉ được chứa *.nessus, không được copy project.json hay Master*.xlsx")

    nes_txt = masked_nes.read_text(encoding="utf-8", errors="replace")
    try:
        ET.fromstring(nes_txt)
    except ET.ParseError as exc:
        fails.append(f"scan.nessus sau mask bị lỗi XML: {exc}")

    if ip1_fake not in nes_txt or ip2_fake not in nes_txt:
        fails.append(f"scan.nessus sau mask không dùng lại IP giả từ .secret_map.json ({ip1_fake}, {ip2_fake})")
    for real_tok in ("10.0.0.1", "10.0.0.2", "Tập đoàn Alpha"):
        if real_tok in nes_txt:
            fails.append(f"scan.nessus sau mask vẫn lộ dữ liệu thật: {real_tok!r}")
    leaks_nes = san_mod.check_path(ai_in, smap_path)
    if leaks_nes:
        fails.append(f"check_path ai_workspace/1.SYS-01/input/ báo rò rỉ: {leaks_nes}")

    pst_after = run_ncs(tmp, "status", "DEMO")
    if pst_after.returncode != 0 or "ai_workspace có" in (pst_after.stdout or ""):
        fails.append(f"status DEMO không được coi input/scan.nessus là file AI chỉnh sửa: {_out_of(pst_after)}")

    # Incremental check khi review --mask sau đó phải giữ 1 file, không quét lại toàn bộ vì input/scan.nessus
    time.sleep(0.05)
    pr_inc = run_ncs(tmp, "review", "DEMO", "--include-failed", "--mask")
    if pr_inc.returncode != 0 or "Kiểm tra chống rò rỉ (1 file): 0 rò rỉ." not in (pr_inc.stdout or ""):
        fails.append(f"review --mask sau --include-nessus phải chỉ check 1 file incremental: {_out_of(pr_inc)}")

    pu_dry = run_ncs(tmp, "unmask", "DEMO", "--include-nessus", "--dry-run")
    if pu_dry.returncode != 0 or "SCAN-01.nessus" in (pu_dry.stdout or "") or (demo_root / "work" / "input").exists():
        fails.append(f"unmask DEMO --include-nessus không được đồng bộ input/scan.nessus về work/: {_out_of(pu_dry)}")

    # B. Trước parse: chỉ có projects/PREPARSE/input/scan.nessus vẫn chạy được mask PREPARSE --include-nessus
    p_pre_init = run_ncs(tmp, "init", "PREPARSE")
    if p_pre_init.returncode != 0:
        fails.append(f"init PREPARSE thất bại: {_out_of(p_pre_init)}")
        return
    pre_root = _project_root(tmp, "PREPARSE")
    shutil.copy2(FIX / "fixture_small.nessus", pre_root / "input" / "scan.nessus")
    p_pre_mask = run_ncs(tmp, "mask", "PREPARSE", "--include-nessus")
    ai_pre_nes = _ai_root(tmp, int(pre_root.name.split(".")[0])) / "input" / "SCAN-01.nessus"
    smap_pre = tmp / "projects" / "_shared" / ".secret_map.json"
    if p_pre_mask.returncode != 0 or not ai_pre_nes.is_file() or not smap_pre.is_file():
        fails.append(f"mask PREPARSE --include-nessus trước parse thất bại: {_out_of(p_pre_mask)}")
        return
    leaks_pre = san_mod.check_path(_ai_root(tmp, int(pre_root.name.split(".")[0])), smap_pre)
    if leaks_pre:
        fails.append(f"PREPARSE --include-nessus còn rò rỉ: {leaks_pre}")

    # C. --nessus-only trước parse: chỉ mask input/*.nessus, không cần parse trước, không tạo xlsx/
    if run_ncs(tmp, "init", "NES_ONLY").returncode != 0:
        fails.append("init NES_ONLY thất bại")
        return
    nes_root = _project_root(tmp, "NES_ONLY")
    shutil.copy2(FIX / "fixture_small.nessus", nes_root / "input" / "scan.nessus")
    p_no = run_ncs(tmp, "mask", "NES_ONLY", "--nessus-only")
    ai_no_dir = _ai_root(tmp, int(nes_root.name.split(".")[0]))
    ai_no_nes = ai_no_dir / "input" / "SCAN-01.nessus"
    smap_no = tmp / "projects" / "_shared" / ".secret_map.json"
    if p_no.returncode != 0 or not ai_no_nes.is_file() or not smap_no.is_file():
        fails.append(f"mask NES_ONLY --nessus-only thất bại: {_out_of(p_no)}")
        return
    if (ai_no_dir / "xlsx").exists():
        fails.append("mask NES_ONLY --nessus-only không được tạo ai_workspace/NES_ONLY/xlsx/")
    try:
        ET.fromstring(ai_no_nes.read_text(encoding="utf-8", errors="replace"))
    except ET.ParseError as exc:
        fails.append(f"NES_ONLY scan.nessus sau mask bị lỗi XML: {exc}")
    if san_mod.check_path(ai_no_dir, smap_no):
        fails.append("NES_ONLY --nessus-only còn rò rỉ trong ai_workspace/NES_ONLY/")

    # D. --nessus-only trên DEMO đã có work/ & .secret_map.json: giữ map cũ và không đụng ai_workspace/1.SYS-01/xlsx/
    masked_nes.unlink()
    xlsx_mtimes = {
        p: p.stat().st_mtime_ns
        for p in sorted((ai_dir / "xlsx").rglob("*"))
        if p.is_file()
    }
    time.sleep(0.05)
    p_demo_no = run_ncs(tmp, "mask", "DEMO", "--nessus-only")
    if p_demo_no.returncode != 0 or not masked_nes.is_file():
        fails.append(f"mask DEMO --nessus-only thất bại: {_out_of(p_demo_no)}")
        return
    demo_no_txt = masked_nes.read_text(encoding="utf-8", errors="replace")
    if ip1_fake not in demo_no_txt or ip2_fake not in demo_no_txt:
        fails.append("mask DEMO --nessus-only không giữ nguyên ánh xạ IP giả cũ")
    if san_mod.check_path(ai_in, smap_path):
        fails.append("mask DEMO --nessus-only còn rò rỉ trong ai_workspace/1.SYS-01/input/")
    for p, mt_before in xlsx_mtimes.items():
        if not p.exists() or p.stat().st_mtime_ns != mt_before:
            fails.append(f"mask DEMO --nessus-only đã đụng vào ai_workspace/1.SYS-01/xlsx/{p.name}")
            break

    # E. --nessus-only khi dự án chưa có *.nessus phải báo lỗi rõ & trả exit code 2
    if run_ncs(tmp, "init", "EMPTY_NES").returncode == 0:
        p_emp = run_ncs(tmp, "mask", "EMPTY_NES", "--nessus-only")
        if p_emp.returncode != 2:
            fails.append(f"mask EMPTY_NES --nessus-only phải trả rc=2, có rc={p_emp.returncode}: {_out_of(p_emp)}")


def test_master_safe_update_highlight_and_only_flags(san_mod, fails: list[str]) -> None:
    ws = Path(tempfile.mkdtemp(prefix="ncs_v2_master_"))
    try:
        if run_ncs(ws, "init", "SAFE").returncode != 0:
            fails.append("init SAFE thất bại")
            return
        s_root = _project_root(ws, "SAFE")
        shutil.copy2(FIX / "fixture_small.nessus", s_root / "input" / "scan.nessus")

        # Master có 5 thiết bị nhưng .nessus chỉ quét 2 host (10.0.0.1, 10.0.0.2)
        ms_in = s_root / "input" / "Master_SAFE.xlsx"
        _prepare_master(ms_in)
        wbm = load_workbook(ms_in)
        ws2 = wbm["3. Danh mục tài sản"]
        extra_assets = [
            (9, "10.0.0.101", "SRV-DB03", "LAN"),
            (10, "10.0.0.102", "SRV-APP04", "DMZ"),
            (11, "10.0.0.103", "SRV-BAK05", "LAN"),
        ]
        for r_idx, ip_v, hn_v, vlan_v in extra_assets:
            ws2.cell(r_idx, 1, r_idx - 6)
            ws2.cell(r_idx, 2, hn_v)
            ws2.cell(r_idx, 3, ip_v)
            ws2.cell(r_idx, 11, vlan_v)
        wbm.save(ms_in)
        wbm.close()

        # A. parse -> kiểm tra tô vàng đúng 2 dòng thuộc phạm vi báo cáo
        if run_ncs(ws, "parse", "SAFE").returncode != 0:
            fails.append("parse SAFE thất bại")
            return
        work_master = s_root / "work" / "xlsx" / f"{s_root.name}_Master.xlsx"
        if not work_master.is_file():
            fails.append("parse SAFE không sinh work/xlsx/SAFE_Master.xlsx")
            return

        def _check_asset_highlight(mpath: Path, tag: str) -> None:
            wb_chk = load_workbook(mpath)
            ws_a = wb_chk["3. Danh mục tài sản"]
            for r_chk in (7, 8):
                for c_chk in range(1, 17):
                    rgb = str(ws_a.cell(r_chk, c_chk).fill.fgColor.rgb or "").upper()
                    if not rgb.endswith("FFEB9C"):
                        fails.append(f"{tag}: dòng {r_chk} cột {c_chk} phải tô FFFFEB9C, có {rgb}")
                        break
            for r_chk in (9, 10, 11):
                for c_chk in range(1, 17):
                    rgb = str(ws_a.cell(r_chk, c_chk).fill.fgColor.rgb or "").upper()
                    if rgb.endswith("FFEB9C"):
                        fails.append(f"{tag}: dòng ngoài phạm vi {r_chk} cột {c_chk} không được tô FFFFEB9C")
                        break
            for r_chk, ip_v, hn_v, vlan_v in extra_assets:
                if (str(ws_a.cell(r_chk, 2).value or "").strip() != hn_v
                        or str(ws_a.cell(r_chk, 3).value or "").strip() != ip_v):
                    fails.append(f"{tag}: mất giá trị gốc dòng {r_chk}")
            wb_chk.close()

        _check_asset_highlight(work_master, "after parse")

        # B. Điền tay Master + thêm sheet tùy biến + cột phụ VA_Grouped -> chạy report mặc định
        wb_ed = load_workbook(work_master)
        ws1 = wb_ed["2. Thông tin chung"]
        for rr in range(4, ws1.max_row + 1):
            if str(ws1.cell(rr, 1).value or "").strip().lower() == "tên khách hàng":
                ws1.cell(rr, 2, "Ngân hàng An Toàn Test")
                break
        ws_custom = wb_ed.create_sheet("Ghi chú khách hàng")
        ws_custom["A1"] = "Không được mất sheet này"

        ws_vg = wb_ed["VA_Grouped"]
        vg_hdr = {str(ws_vg.cell(1, c).value or "").strip(): c for c in range(1, ws_vg.max_column + 1)}
        extra_col = ws_vg.max_column + 1
        ws_vg.cell(1, extra_col, "Ghi chú nội bộ")
        edited_code = str(ws_vg.cell(2, vg_hdr["Mã nhóm"]).value or "").strip()
        ws_vg.cell(2, vg_hdr["Nguyên nhân gốc"], "Nguyên nhân gốc đã biên tập tay")
        ws_vg.cell(2, vg_hdr["Mô tả"], "Mô tả tiếng Việt đã biên tập tay.")
        ws_vg.cell(2, vg_hdr["Ảnh hưởng"], "Ảnh hưởng đã biên tập tay.")
        ws_vg.cell(2, vg_hdr["Khuyến nghị khắc phục"], "Khuyến nghị khắc phục đã biên tập tay.")
        ws_vg.cell(2, extra_col, "Note riêng của auditor")
        wb_ed.save(work_master)
        wb_ed.close()

        master_sha_before = hashlib.sha256(work_master.read_bytes()).hexdigest()
        pr_def = run_ncs(ws, "report", "SAFE")
        if pr_def.returncode != 0:
            fails.append(f"report SAFE mặc định thất bại: {_out_of(pr_def)}")
            return
        master_sha_after = hashlib.sha256(work_master.read_bytes()).hexdigest()
        if master_sha_after != master_sha_before:
            fails.append("report mặc định đã sửa/ghi đè work/xlsx/SAFE_Master.xlsx!")
        safe_docx = s_root / "report" / f"{s_root.name}_Report.docx"
        if not safe_docx.is_file():
            fails.append("report SAFE mặc định không sinh SAFE_Report.docx")
        if (s_root / "report" / f"{s_root.name}_Report.pdf").exists() or (s_root / "report" / f"{s_root.name}_Master.xlsx").exists():
            fails.append("report SAFE mặc định không được sinh PDF hay Master bản thứ hai trong report/")
        if safe_docx.is_file():
            doc_s = Document(str(safe_docx))
            txt_s = "\n".join(
                [p.text or "" for p in doc_s.paragraphs]
                + [c.text or "" for t in doc_s.tables for r in t.rows for c in r.cells]
            )
            for must in (
                "Ngân hàng An Toàn Test",
                "Nguyên nhân gốc đã biên tập tay",
                "Mô tả tiếng Việt đã biên tập tay.",
                "Ảnh hưởng đã biên tập tay.",
                "Khuyến nghị khắc phục đã biên tập tay.",
            ):
                if must not in txt_s:
                    fails.append(f"SAFE_Report.docx thiếu nội dung từ work/xlsx/SAFE_Master.xlsx: {must!r}")

        # C. Sửa *_VA.xlsx & SAFE_Audit.xlsx -> chạy report --update-master --master-only (Numbers-Only)
        au_f = s_root / "work" / "xlsx" / f"{s_root.name}_Audit.xlsx"
        wb_au = load_workbook(au_f)
        ws_au = wb_au["Checklist"]
        au_hdr = {str(ws_au.cell(6, c).value or "").strip(): c for c in range(1, ws_au.max_column + 1)}
        c_ip_au = au_hdr["IP"]
        c_res_au = au_hdr["Kết quả"]
        for rr in range(7, ws_au.max_row + 1):
            if str(ws_au.cell(rr, c_ip_au).value or "").strip() == "10.0.0.2":
                cur_res = str(ws_au.cell(rr, c_res_au).value or "").strip()
                if cur_res == "Không đạt":
                    ws_au.cell(rr, c_res_au, "Đạt")
                    break
        wb_au.save(au_f)
        wb_au.close()

        va_f = next((s_root / "work").rglob("*10.0.0.1*_VA.xlsx"))
        wb_va = load_workbook(va_f)
        ws_vdet = wb_va["Chi tiết lỗ hổng"]
        vhdr_det = {str(ws_vdet.cell(6, c).value or "").strip(): c for c in range(1, ws_vdet.max_column + 1)}
        for rr in range(7, ws_vdet.max_row + 1):
            if str(ws_vdet.cell(rr, vhdr_det["Mã nhóm"]).value or "").strip() == edited_code:
                ws_vdet.cell(rr, vhdr_det["AV"], "L")
                ws_vdet.cell(rr, vhdr_det["C"], "H")
                ws_vdet.cell(rr, vhdr_det["I"], "H")
                ws_vdet.cell(rr, vhdr_det["A"], "H")
        wb_va.save(va_f)
        wb_va.close()

        docx_mtime_before = safe_docx.stat().st_mtime_ns
        time.sleep(0.05)
        pu_m = run_ncs(ws, "report", "SAFE", "--update-master", "--master-only")
        if pu_m.returncode != 0:
            fails.append(f"report SAFE --update-master --master-only thất bại: {_out_of(pu_m)}")
            return
        if safe_docx.stat().st_mtime_ns != docx_mtime_before:
            fails.append("--master-only không được tạo lại SAFE_Report.docx")
        if not list((s_root / "work" / "xlsx").glob(f"{s_root.name}_Master_backup_*.xlsx")):
            fails.append("--update-master phải tạo backup SAFE_Master_backup_*.xlsx")
        _check_asset_highlight(work_master, "after --update-master")

        wb_after = load_workbook(work_master, data_only=True)
        if "Ghi chú khách hàng" not in wb_after.sheetnames or wb_after["Ghi chú khách hàng"]["A1"].value != "Không được mất sheet này":
            fails.append("--update-master làm mất sheet custom 'Ghi chú khách hàng'")
        ws1_a = wb_after["2. Thông tin chung"]
        cust_a = next((ws1_a.cell(rr, 2).value for rr in range(4, ws1_a.max_row + 1)
                       if str(ws1_a.cell(rr, 1).value or "").strip().lower() == "tên khách hàng"), None)
        if cust_a != "Ngân hàng An Toàn Test":
            fails.append(f"--update-master làm đổi Tên khách hàng: {cust_a!r}")
        ws_vg_a = wb_after["VA_Grouped"]
        vg_hdr_a = {str(ws_vg_a.cell(1, c).value or "").strip(): c for c in range(1, ws_vg_a.max_column + 1)}
        if (ws_vg_a.cell(2, vg_hdr_a["Nguyên nhân gốc"]).value != "Nguyên nhân gốc đã biên tập tay"
                or ws_vg_a.cell(2, vg_hdr_a["Mô tả"]).value != "Mô tả tiếng Việt đã biên tập tay."
                or ws_vg_a.cell(2, vg_hdr_a["Ảnh hưởng"]).value != "Ảnh hưởng đã biên tập tay."
                or ws_vg_a.cell(2, vg_hdr_a["Khuyến nghị khắc phục"]).value != "Khuyến nghị khắc phục đã biên tập tay."
                or ws_vg_a.cell(2, vg_hdr_a["Ghi chú nội bộ"]).value != "Note riêng của auditor"):
            fails.append("--update-master đã ghi đè cột biên tập tay hoặc cột phụ trong VA_Grouped")
        new_cvss = ws_vg_a.cell(2, vg_hdr_a["CVSS cao nhất"]).value
        if float(new_cvss) != 8.4:
            fails.append(f"--update-master chưa cập nhật CVSS cao nhất mới (kỳ vọng 8.4, nhận {new_cvss!r})")
        ws_aud_a = wb_after["Audit"]
        pass_10_2 = next((ws_aud_a.cell(rr, 7).value for rr in range(3, ws_aud_a.max_row + 1)
                          if str(ws_aud_a.cell(rr, 3).value or "").strip() == "10.0.0.2"), None)
        if not pass_10_2 or int(pass_10_2) < 1:
            fails.append(f"--update-master chưa cập nhật Audit Pass cho 10.0.0.2: {pass_10_2!r}")
        wb_after.close()

        # D. Bộ cờ --*-only cho parse / mask / report
        va_f_mtime = va_f.stat().st_mtime_ns
        au_f_mtime = au_f.stat().st_mtime_ns
        ms_f_mtime = work_master.stat().st_mtime_ns
        time.sleep(0.05)
        if run_ncs(ws, "parse", "SAFE", "--va-only").returncode != 0:
            fails.append("parse SAFE --va-only thất bại")
        if (ws / "projects" / f"{s_root.name}_v2").exists():
            fails.append("parse --va-only không được tạo SAFE_v2")
        if va_f.stat().st_mtime_ns == va_f_mtime or au_f.stat().st_mtime_ns != au_f_mtime or work_master.stat().st_mtime_ns != ms_f_mtime:
            fails.append("parse --va-only không được đụng *_Audit.xlsx hay *_Master.xlsx")

        va_f_mtime = va_f.stat().st_mtime_ns
        time.sleep(0.05)
        if run_ncs(ws, "parse", "SAFE", "--audit-only").returncode != 0:
            fails.append("parse SAFE --audit-only thất bại")
        if au_f.stat().st_mtime_ns == au_f_mtime or va_f.stat().st_mtime_ns != va_f_mtime or work_master.stat().st_mtime_ns != ms_f_mtime:
            fails.append("parse --audit-only không được đụng *_VA.xlsx hay *_Master.xlsx")

        au_f_mtime = au_f.stat().st_mtime_ns
        time.sleep(0.05)
        if run_ncs(ws, "parse", "SAFE", "--master-only").returncode != 0:
            fails.append("parse SAFE --master-only thất bại")
        if work_master.stat().st_mtime_ns == ms_f_mtime or va_f.stat().st_mtime_ns != va_f_mtime or au_f.stat().st_mtime_ns != au_f_mtime:
            fails.append("parse --master-only không được đụng *_VA.xlsx hay *_Audit.xlsx")

        # mask --*-only
        if run_ncs(ws, "review", "SAFE").returncode != 0:
            fails.append("review SAFE thất bại")
        if run_ncs(ws, "mask", "SAFE", "--master-only").returncode != 0:
            fails.append("mask SAFE --master-only thất bại")
        ai_safe = _ai_root(ws, int(s_root.name.split(".")[0]))
        if not list((ai_safe / "xlsx").glob("*_Master.xlsx")) or list(ai_safe.rglob("*_VA.xlsx")) or list(ai_safe.glob("*_Audit_Review.xlsx")):
            fails.append("mask SAFE --master-only chỉ được sinh *_Master.xlsx trong ai_workspace/SAFE/")
        if run_ncs(ws, "mask", "SAFE", "--review-only").returncode != 0:
            fails.append("mask SAFE --review-only thất bại")
        if not list(ai_safe.glob("*_Audit_Review.xlsx")) or list(ai_safe.rglob("*_VA.xlsx")):
            fails.append("mask SAFE --review-only chỉ được thêm *_Audit_Review.xlsx")
        if run_ncs(ws, "mask", "SAFE", "--va-only").returncode != 0 or not list(ai_safe.rglob("*_VA.xlsx")):
            fails.append("mask SAFE --va-only thất bại")
        if run_ncs(ws, "mask", "SAFE", "--audit-only").returncode != 0 or not list((ai_safe / "xlsx").glob("*_Audit.xlsx")):
            fails.append("mask SAFE --audit-only thất bại")
        if list(ai_safe.glob("*_Audit_Review.xlsx")) and False:
            pass
        audit_masked_hits = [p for p in ai_safe.rglob("*_Audit.xlsx") if not p.name.endswith("_Audit_Review.xlsx")]
        if len(audit_masked_hits) != 1:
            fails.append(f"mask SAFE --audit-only phải có đúng 1 file *_Audit.xlsx gộp, có: {audit_masked_hits}")
        leaks_safe = san_mod.check_path(ai_safe, ws / "projects" / "_shared" / ".secret_map.json")
        if leaks_safe:
            fails.append(f"ai_workspace/SAFE sau các lần mask --*-only còn rò rỉ: {leaks_safe[:5]}")

        # report --docx-only & --pdf-only
        ms_before_dx = work_master.stat().st_mtime_ns
        time.sleep(0.05)
        pr_dx = run_ncs(ws, "report", "SAFE", "--docx-only")
        if pr_dx.returncode != 0 or work_master.stat().st_mtime_ns != ms_before_dx or (s_root / "report" / f"{s_root.name}_Report.pdf").exists():
            fails.append(f"report --docx-only sai: {_out_of(pr_dx)}")

        if run_ncs(ws, "init", "NO_DOCX").returncode == 0:
            p_pdf_miss = run_ncs(ws, "report", "NO_DOCX", "--pdf-only")
            if p_pdf_miss.returncode == 0:
                fails.append("report --pdf-only khi thiếu _Report.docx phải trả về exit code != 0")
    finally:
        shutil.rmtree(ws, ignore_errors=True)


def test_masked_pipeline_and_unmask_docx(san_mod, fails: list[str]) -> None:
    ws = Path(tempfile.mkdtemp(prefix="ncs_v2_masked_"))
    try:
        if run_ncs(ws, "init", "DEMO").returncode != 0:
            fails.append("init DEMO (masked pipeline) thất bại")
            return
        demo_root = ws / "projects" / "1.DEMO"
        scan_in = demo_root / "input" / "scan.nessus"
        shutil.copy2(FIX / "fixture_small.nessus", scan_in)
        _prepare_master(demo_root / "input" / "Master_DEMO.xlsx")
        pjson = demo_root / "input" / "project.json"
        cfg = json.loads(pjson.read_text(encoding="utf-8"))
        cfg["customer"] = "Tập đoàn Alpha"
        cfg["keywords"] = ["Tập đoàn Alpha", "Core Demo Secret"]
        pjson.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")

        in_sha_before = hashlib.sha256(scan_in.read_bytes()).hexdigest()

        # 1. mask --nessus-only -> parse --masked -> review --masked (--apply) -> report --masked
        if run_ncs(ws, "mask", "DEMO", "--nessus-only").returncode != 0:
            fails.append("masked flow: mask DEMO --nessus-only thất bại")
            return
        if (demo_root / "work" / "manifest.json").exists():
            fails.append("masked flow: trước parse không được có work/manifest.json")

        p_pm = run_ncs(ws, "parse", "DEMO", "--masked")
        ai_root = ws / "ai_workspace" / "1.SYS-01"
        if p_pm.returncode != 0 or not (ai_root / "manifest.json").is_file() \
                or not list((ai_root / "xlsx").rglob("*_VA.xlsx")) \
                or not (ai_root / "xlsx" / "1.DEMO_Audit.xlsx").is_file():
            fails.append(f"masked flow: parse DEMO --masked thất bại hoặc thiếu DEMO_Audit.xlsx gộp: {_out_of(p_pm)}")
            return
        if (demo_root / "work" / "manifest.json").exists() or list((demo_root / "work").rglob("*.xlsx")):
            fails.append("masked flow: parse --masked không được ghi vào projects/DEMO/work/")

        p_rm = run_ncs(ws, "review", "DEMO", "--masked")
        if p_rm.returncode != 0 or not (ai_root / "1.SYS-01_Audit_Review.xlsx").is_file():
            fails.append(f"masked flow: review DEMO --masked thất bại: {_out_of(p_rm)}")
            return
        p_ram = run_ncs(ws, "review", "DEMO", "--masked", "--apply")
        if p_ram.returncode != 0:
            fails.append(f"masked flow: review DEMO --masked --apply thất bại: {_out_of(p_ram)}")
            return

        p_repm = run_ncs(ws, "report", "DEMO", "--masked")
        ai_docx = ai_root / "report" / "1.SYS-01_Report.docx"
        if p_repm.returncode != 0 or not ai_docx.is_file() or ai_docx.stat().st_size < 1000:
            fails.append(f"masked flow: report DEMO --masked thất bại: {_out_of(p_repm)}")
            return
        if (demo_root / "report" / "1.DEMO_Report.docx").exists():
            fails.append("masked flow: report --masked không được ghi vào projects/DEMO/report/")

        smap_p = ws / "projects" / "_shared" / ".secret_map.json"
        leaks_doc = san_mod.check_path(ai_docx, smap_p)
        if leaks_doc:
            fails.append(f"masked flow: ai_workspace/DEMO/report/DEMO_Report.docx còn rò rỉ: {leaks_doc[:5]}")

        # 2. unmask --dry-run liệt kê cả work/ lẫn report/DOCX, chưa ghi file
        p_ud = run_ncs(ws, "unmask", "DEMO", "--dry-run")
        if p_ud.returncode != 0 or "DEMO_Report.docx" not in (p_ud.stdout or ""):
            fails.append(f"masked flow: unmask --dry-run thiếu DEMO_Report.docx: {_out_of(p_ud)}")
        if (demo_root / "report" / "1.DEMO_Report.docx").exists():
            fails.append("masked flow: unmask --dry-run không được tạo projects/DEMO/report/DEMO_Report.docx")

        # 3. unmask -> tạo projects/DEMO/report/DEMO_Report.docx bản thật & không đụng input/scan.nessus
        p_u = run_ncs(ws, "unmask", "DEMO")
        real_docx = demo_root / "report" / "1.DEMO_Report.docx"
        if p_u.returncode != 0 or not real_docx.is_file():
            fails.append(f"masked flow: unmask DEMO thất bại hoặc thiếu DEMO_Report.docx thật: {_out_of(p_u)}")
            return
        if hashlib.sha256(scan_in.read_bytes()).hexdigest() != in_sha_before:
            fails.append("masked flow: unmask đã ghi đè projects/DEMO/input/scan.nessus!")
        if not list((demo_root / "work" / "xlsx").rglob("*_VA.xlsx")):
            fails.append("masked flow: unmask chưa đồng bộ *_VA.xlsx về projects/DEMO/work/xlsx/")

        smap = json.loads(smap_p.read_text(encoding="utf-8"))
        ip1_f = smap["forward"].get("10.0.0.1")
        ip2_f = smap["forward"].get("10.0.0.2")
        h1_f = smap["forward"].get("fixture-lnx-01")
        h2_f = smap["forward"].get("fixture-win-01")

        doc_real = Document(str(real_docx))
        blob = "\n".join(
            [p.text or "" for p in doc_real.paragraphs]
            + [c.text or "" for t in doc_real.tables for r in t.rows for c in r.cells]
        )
        for real_tok in ("10.0.0.1", "10.0.0.2", "fixture-lnx-01", "fixture-win-01"):
            if real_tok not in blob:
                fails.append(f"masked flow: DEMO_Report.docx sau unmask thiếu dữ liệu thật {real_tok!r}")
        for fake_tok in (ip1_f, ip2_f, h1_f, h2_f):
            if fake_tok and fake_tok in blob:
                fails.append(f"masked flow: DEMO_Report.docx sau unmask vẫn còn token giả {fake_tok!r}")
    finally:
        shutil.rmtree(ws, ignore_errors=True)


def test_assets_command(fails: list[str]) -> None:
    from src import master_input

    ws = Path(tempfile.mkdtemp(prefix="ncs_v2_assets_"))
    try:
        out_xlsx = ws / "assets_only.xlsx"
        p_as = run_ncs(ws, "assets", "--nessus", str(FIX / "fixture_small.nessus"), "--out", str(out_xlsx))
        if p_as.returncode != 0 or not out_xlsx.is_file():
            fails.append(f"ncs.py assets --nessus thất bại: {_out_of(p_as)}")
            return

        wb_out = load_workbook(out_xlsx)
        wb_tpl = load_workbook(MASTER_TPL)
        try:
            if wb_out.sheetnames != ["3. Danh mục tài sản"]:
                fails.append(f"assets_only.xlsx phải có đúng 1 sheet '3. Danh mục tài sản', có {wb_out.sheetnames}")
                return
            ws_o = wb_out["3. Danh mục tài sản"]
            ws_t = wb_tpl["3. Danh mục tài sản"]
            hdr_o = [ws_o.cell(5, c).value for c in range(1, 16)]
            hdr_t = [ws_t.cell(5, c).value for c in range(1, 16)]
            if hdr_o != hdr_t or ws_o.cell(5, 16).value != "Asset_ID":
                fails.append(f"assets header dòng 5 không khớp Master.xlsx: {hdr_o!r} vs {hdr_t!r}, P5={ws_o.cell(5, 16).value!r}")

            if not any("FFFFC7CE" in str(r.dxf.fill.bgColor.rgb or "")
                       for cf in ws_o.conditional_formatting for r in cf.rules
                       if r.dxf and r.dxf.fill and r.dxf.fill.bgColor):
                fails.append("assets_only.xlsx thiếu CF tô đỏ nhạt FFFFC7CE")
            dvs = {str(d.sqref): d for d in ws_o.data_validations.dataValidation}
            for col in ("D", "H", "I", "J", "K", "M"):
                if not any(k.startswith(f"{col}7:") for k in dvs):
                    fails.append(f"assets_only.xlsx thiếu dropdown cột {col}")

            if not str(ws_o.cell(7, 1).value or "").startswith("="):
                fails.append(f"assets_only.xlsx dòng 7 STT phải là công thức, có {ws_o.cell(7, 1).value!r}")
            if not str(ws_o.cell(7, 16).value or "").startswith("M"):
                fails.append(f"assets_only.xlsx dòng 7 thiếu Asset_ID: {ws_o.cell(7, 16).value!r}")
            ip_fill = str(ws_o.cell(7, 3).fill.fgColor.rgb or "").upper()
            if not ip_fill.endswith("E8F4FD"):
                fails.append(f"assets_only.xlsx ô IP dòng 7 phải tô AUTOFILL E8F4FD, có {ip_fill}")
        finally:
            wb_out.close()
            wb_tpl.close()

        read_back = master_input.read_assets(out_xlsx)
        ips = {a["ip"] for a in read_back}
        if ips != {"10.0.0.1", "10.0.0.2"}:
            fails.append(f"master_input.read_assets(assets_only.xlsx) trả sai IP: {ips!r}")

        # Chế độ project + --base giữ nguyên dữ liệu đã điền sẵn
        if run_ncs(ws, "init", "PROJ_A").returncode != 0:
            fails.append("init PROJ_A thất bại")
            return
        shutil.copy2(FIX / "fixture_small.nessus", _project_root(ws, "PROJ_A") / "input" / "scan.nessus")
        base_ms = ws / "base_partial.xlsx"
        _prepare_master(base_ms)
        wb_b = load_workbook(base_ms)
        wb_b["3. Danh mục tài sản"].cell(7, 6, "Web Proxy Core")
        wb_b["3. Danh mục tài sản"].cell(7, 12, "Team Ops Alpha")
        wb_b.save(base_ms)
        wb_b.close()

        p_pa = run_ncs(ws, "assets", "PROJ_A", "--base", str(base_ms))
        pa_out = _project_root(ws, "PROJ_A") / "work" / f"{_project_root(ws, 'PROJ_A').name}_Assets.xlsx"
        if p_pa.returncode != 0 or not pa_out.is_file():
            fails.append(f"ncs.py assets PROJ_A --base thất bại: {_out_of(p_pa)}")
            return
        pa_assets = {a["ip"]: a for a in master_input.read_assets(pa_out)}
        if pa_assets.get("10.0.0.1", {}).get("role") != "Web Proxy Core" or pa_assets.get("10.0.0.1", {}).get("owner") != "Team Ops Alpha":
            fails.append(f"ncs.py assets --base không bảo toàn cột đã điền sẵn: {pa_assets.get('10.0.0.1')!r}")
    finally:
        shutil.rmtree(ws, ignore_errors=True)


def test_unified_audit_and_50host_benchmark(fails: list[str]) -> None:
    from src import audit_read, build_audit, checklist as ck_mod, nessus as nes_mod

    ws = Path(tempfile.mkdtemp(prefix="ncs_v2_uni_"))
    try:
        # A. Sửa tay riêng Host A (10.0.0.1) trực tiếp trong DEMO_Audit.xlsx -> report chỉ cập nhật Host A
        if run_ncs(ws, "init", "UNI").returncode != 0:
            fails.append("init UNI thất bại")
            return
        u_root = _project_root(ws, "UNI")
        shutil.copy2(FIX / "fixture_small.nessus", u_root / "input" / "scan.nessus")
        _prepare_master(u_root / "input" / "Master_UNI.xlsx")
        if run_ncs(ws, "parse", "UNI").returncode != 0:
            fails.append("parse UNI thất bại")
            return
        au_path = u_root / "work" / "xlsx" / f"{u_root.name}_Audit.xlsx"
        if not au_path.is_file():
            fails.append("parse UNI không tạo UNI_Audit.xlsx")
            return

        # Kiểm tra trước sửa trên 10.0.0.1 và 10.0.0.2 trong checklist
        wb = load_workbook(au_path)
        ws_ck = wb["Checklist"]
        hdr = {str(ws_ck.cell(6, c).value or "").strip(): c for c in range(1, ws_ck.max_column + 1)}
        target_code = ""
        for rr in range(7, ws_ck.max_row + 1):
            if str(ws_ck.cell(rr, hdr["IP"]).value or "").strip() == "10.0.0.1":
                cur = str(ws_ck.cell(rr, hdr["Kết quả"]).value or "").strip()
                if cur in ("Không đạt", "Cần kiểm tra thủ công"):
                    target_code = str(ws_ck.cell(rr, hdr["Mã kiểm tra"]).value or "").strip()
                    ws_ck.cell(rr, hdr["Kết quả"], "Đạt")
                    ws_ck.cell(rr, hdr["Khuyến nghị khắc phục"], "Khuyến nghị riêng Host A")
                    break
        wb.save(au_path)
        wb.close()

        # report --update-master -> Master & DOCX phản ánh thay đổi của riêng 10.0.0.1
        pr = run_ncs(ws, "report", "UNI", "--update-master")
        if pr.returncode != 0:
            fails.append(f"report UNI --update-master thất bại: {_out_of(pr)}")
            return
        wb_m = load_workbook(u_root / "work" / "xlsx" / f"{u_root.name}_Master.xlsx", data_only=True)
        ws_aud = wb_m["Audit"]
        pass_map = {str(ws_aud.cell(rr, 3).value or "").strip(): int(ws_aud.cell(rr, 7).value or 0)
                    for rr in range(3, ws_aud.max_row + 1) if ws_aud.cell(rr, 3).value}
        wb_m.close()
        if not target_code or pass_map.get("10.0.0.1", 0) < 2:
            fails.append(f"report không cập nhật Pass riêng Host A (10.0.0.1): {pass_map}")

        # A2. Regression: tồn tại cả <DuAn>_Audit.xlsx gộp lẫn <Host>-<IP>_Audit.xlsx lẻ cũ cùng lúc
        host1_dir = next((u_root / "work" / "xlsx").glob("*10.0.0.1"))
        stale_au = host1_dir / f"{host1_dir.name}_Audit.xlsx"
        stale_ck = ck_mod.load(ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx")
        stale_h = nes_mod.Host(
            ip="10.0.0.1", hostname="fixture-lnx-01",
            os="Ubuntu 22.04", os_family="LNX",
            audits=[nes_mod.Audit(code=target_code, check_name="Stale", result="ERROR",
                                  actual_value="Stale evidence", host_ip="10.0.0.1")],
        )
        build_audit.build({"project": "UNI", "date": "10/12/2026", "hosts": [stale_h],
                           "checklist": stale_ck, "meta": {}, "note": ""}, stale_au, unified=False)

        found_w = audit_read.find_audit_workbooks(u_root / "work")
        found_x = audit_read.find_audit_workbooks(u_root / "work" / "xlsx")
        if [p.resolve() for p in found_w] != [au_path.resolve()] or [p.resolve() for p in found_x] != [au_path.resolve()]:
            fails.append(f"find_audit_workbooks phải chỉ trả về file gộp {au_path}, có: work={found_w}, xlsx={found_x}")

        stale_bytes_before = stale_au.read_bytes()
        pr_rev = run_ncs(ws, "review", "UNI")
        if pr_rev.returncode != 0:
            fails.append(f"review UNI khi có file lẻ cũ thất bại: {_out_of(pr_rev)}")
        else:
            rev_u = u_root / "work" / f"{u_root.name}_Audit_Review.xlsx"
            wbr_u = load_workbook(rev_u, data_only=True)
            ws_det_u = wbr_u["Chi tiết từng máy"]
            det_keys = [
                (str(ws_det_u.cell(rr, 3).value or "").strip(), str(ws_det_u.cell(rr, 5).value or "").strip())
                for rr in range(7, ws_det_u.max_row + 1) if ws_det_u.cell(rr, 5).value
            ]
            wbr_u.close()
            if len(det_keys) != len(set(det_keys)):
                fails.append(f"review UNI bị nhân đôi dòng do đọc lẫn file lẻ cũ: {det_keys}")
            if ("10.0.0.1", target_code) in det_keys:
                fails.append(f"review UNI đọc nhầm trạng thái ERROR từ file lẻ cũ cho {target_code}")

        pr_app_u = run_ncs(ws, "review", "UNI", "--apply")
        if pr_app_u.returncode != 0:
            fails.append(f"review UNI --apply khi có file lẻ cũ thất bại: {_out_of(pr_app_u)}")
        if stale_au.read_bytes() != stale_bytes_before:
            fails.append("review UNI --apply không được đụng vào file lẻ cũ")

        pr_rep_u = run_ncs(ws, "report", "UNI", "--update-master")
        if pr_rep_u.returncode != 0:
            fails.append(f"report UNI --update-master khi có file lẻ cũ thất bại: {_out_of(pr_rep_u)}")
        else:
            wb_m2 = load_workbook(u_root / "work" / "xlsx" / f"{u_root.name}_Master.xlsx", data_only=True)
            ws_aud2 = wb_m2["Audit"]
            p_after = next((int(ws_aud2.cell(rr, 7).value or 0) for rr in range(3, ws_aud2.max_row + 1)
                            if str(ws_aud2.cell(rr, 3).value or "").strip() == "10.0.0.1"), 0)
            wb_m2.close()
            if p_after != pass_map.get("10.0.0.1", 0):
                fails.append(f"report UNI bị file lẻ cũ ghi đè Pass 10.0.0.1: {p_after} != {pass_map.get('10.0.0.1')}")

        pr_pa_warn = run_ncs(ws, "parse", "UNI", "--audit-only")
        if pr_pa_warn.returncode != 0 or "file *_Audit.xlsx lẻ cũ" not in (pr_pa_warn.stdout or ""):
            fails.append(f"parse UNI --audit-only thiếu cảnh báo file *_Audit.xlsx lẻ cũ: {_out_of(pr_pa_warn)}")

        # B. Benchmark 50 host (~5.000 dòng): 50 host x 100 tiêu chí = 5.000 dòng
        from openpyxl import Workbook as _WB
        ck_xl = ws / "bench_ck.xlsx"
        wb_ck = _WB()
        ws_bck = wb_ck.active
        ws_bck.title = "Linux"
        ws_bck.append(["Nhóm", "Mã kiểm tra", "Tiêu chí", "Mức độ rủi ro", "Tiêu chí đạt",
                       "Cách thức đánh giá", "Khuyến nghị", "Tham chiếu", "CIS ID", "Hình thức"])
        for ci in range(1, 101):
            ws_bck.append([f"Nhóm {(ci - 1) // 10 + 1}", f"LNX-BM-{ci:03d}", f"Tiêu chí kiểm tra {ci}",
                           "Cao", "Đạt yêu cầu", "Automated", f"Khắc phục {ci}", f"CIS {ci}.1", f"1.{ci}", "Automated"])
        wb_ck.save(ck_xl)
        wb_ck.close()
        bench_ck = ck_mod.load(str(ck_xl))
        bench_hosts = []
        for hi in range(1, 51):
            hip = f"10.80.{hi // 250}.{(hi % 250) + 1}"
            au_items = [
                nes_mod.Audit(
                    code=f"LNX-BM-{ci:03d}", check_name=f"Tiêu chí {ci}",
                    result=("FAILED" if ci % 5 == 0 else "PASSED"),
                    actual_value=f"Evidence host {hi} item {ci}", host_ip=hip,
                )
                for ci in range(1, 101)
            ]
            bench_hosts.append(nes_mod.Host(
                ip=hip, hostname=f"SRV-BENCH-{hi:02d}",
                os="Ubuntu 24.04 LTS", os_family="LNX", audits=au_items,
            ))

        bench_out = ws / "BENCH_50hosts_Audit.xlsx"
        t0 = time.perf_counter()
        bres = build_audit.build(
            {"project": "BENCH50", "date": "10/12/2026", "hosts": bench_hosts,
             "checklist": bench_ck, "meta": {}, "note": "Benchmark 50 hosts x 100 criteria"},
            bench_out, unified=True,
        )
        t1 = time.perf_counter()
        rb = audit_read.read(bench_out)
        t2 = time.perf_counter()
        gen_s, read_s = t1 - t0, t2 - t1
        size_kb = bench_out.stat().st_size / 1024.0
        print(f"  [BENCH 50 hosts x 100 criteria = {bres['rows']} rows] "
              f"build={gen_s:.2f}s read={read_s:.2f}s size={size_kb:.1f} KB")
        if bres["rows"] != 5000 or len(rb["rows"]) != 5000:
            fails.append(f"Benchmark 50 host thiếu dòng: built={bres['rows']}, read={len(rb['rows'])}")
        if gen_s > 25.0 or read_s > 10.0:
            fails.append(f"Benchmark 50 host quá chậm: build={gen_s:.2f}s, read={read_s:.2f}s")
    finally:
        shutil.rmtree(ws, ignore_errors=True)


def _scan_col_values(master_path: Path) -> dict[str, str]:
    """Đọc cột Scan (nếu có) ở cuối sheet Danh mục tài sản → {IP: giá trị Scan}."""
    from src import master_input

    wb = load_workbook(master_path, data_only=True)
    try:
        name = master_input.find_asset_sheet(wb) or master_input.ASSET_SHEET
        ws = wb[name]
        hdr = master_input.ASSET_HDR_ROW
        scan_col = None
        ip_col = master_input.ASSET_COL["ip"]
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(hdr, c).value or "").strip()
            if v.casefold() == "scan":
                scan_col = c
            if v == "Địa chỉ IP":
                ip_col = c
        if scan_col is None:
            return {}
        out: dict[str, str] = {}
        for r in range(master_input.ASSET_FIRST, ws.max_row + 1):
            ip = str(ws.cell(r, ip_col).value or "").strip()
            if ip:
                out[ip] = str(ws.cell(r, scan_col).value or "").strip()
        return out
    finally:
        wb.close()


def test_numbering_masked_dirs_and_scan_column(fails: list[str]) -> None:
    from src import workspace as ws_mod

    ws = Path(tempfile.mkdtemp(prefix="ncs_v202_num_"))
    try:
        if run_ncs(ws, "init").returncode != 0:
            fails.append("init (numbering test) thất bại")
            return
        proj_root = ws / "projects"
        # 1.CoreApp đã có số; AlphaSys/BetaSys chưa có số -> A-Z: AlphaSys=2, BetaSys=3.
        for name in ("BetaSys", "AlphaSys", "1.CoreApp"):
            (proj_root / name / "input").mkdir(parents=True, exist_ok=True)
            (proj_root / name / "work").mkdir(parents=True, exist_ok=True)
            (proj_root / name / "work" / "note.txt").write_text(
                f"Host trong {name} IP 10.88.77.66\n", encoding="utf-8"
            )
        renamed = ws_mod.ensure_numbered_project_dirs(ws)
        expected = {"AlphaSys": "2.AlphaSys", "BetaSys": "3.BetaSys"}
        if renamed != expected:
            fails.append(f"ensure_numbered_project_dirs sai: {renamed!r}, cần {expected!r}")
        for new_name in ("2.AlphaSys", "3.BetaSys", "1.CoreApp"):
            if not (proj_root / new_name).is_dir():
                fails.append(f"thiếu thư mục đã đánh số {new_name}/")

        # Manifest cũ trỏ đường dẫn cũ phải được cập nhật sang tên mới.
        man_path = proj_root / "2.AlphaSys" / "work" / "manifest.json"
        man_path.write_text(json.dumps(
            {"project": "AlphaSys", "nessus_paths": ["projects/AlphaSys/input/scan.nessus"]},
            ensure_ascii=False,
        ), encoding="utf-8")
        # (manifest vừa tạo sau rename không nằm trong diện rewrite; tạo lại scenario rename)
        (proj_root / "GammaSys").mkdir()
        (proj_root / "GammaSys" / "work").mkdir(parents=True, exist_ok=True)
        (proj_root / "GammaSys" / "work" / "manifest.json").write_text(json.dumps(
            {"project": "GammaSys", "nessus_paths": ["projects/GammaSys/input/scan.nessus"]},
            ensure_ascii=False,
        ), encoding="utf-8")
        ws_mod.ensure_numbered_project_dirs(ws)
        gamma_man = proj_root / "4.GammaSys" / "work" / "manifest.json"
        if not gamma_man.is_file():
            fails.append("rename GammaSys không tạo 4.GammaSys/work/manifest.json")
        else:
            g = json.loads(gamma_man.read_text(encoding="utf-8"))
            if "4.GammaSys" not in str(g.get("nessus_paths")):
                fails.append(f"manifest chưa cập nhật đường dẫn sau rename: {g}")

        # Mask cả 3 hệ thống -> ai_workspace/1.SYS-01, 2.SYS-02, 3.SYS-03 (giữ số N).
        for proj in ("1.CoreApp", "2.AlphaSys", "3.BetaSys"):
            p = run_ncs(ws, "mask", proj)
            if p.returncode != 0:
                fails.append(f"mask {proj} (numbering) rc={p.returncode}\n{p.stdout}\n{p.stderr}")
                return
        ai_root = ws / "ai_workspace"
        masked_dirs = sorted(d.name for d in ai_root.iterdir() if d.is_dir())
        # SYS-NN theo thứ tự đăng ký mask đầu tiên; kiểm tra đủ 3 thư mục N.SYS-NN với N=1,2,3.
        nums = sorted(int(d.split(".")[0]) for d in masked_dirs if re.fullmatch(r"\d+\.SYS-\d+", d))
        if nums != [1, 2, 3] or len(masked_dirs) != 3:
            fails.append(f"thư mục mask sai: {masked_dirs}")
        # Unmask theo tên mask phải trả đúng file về thư mục thật tương ứng.
        a_masked = next(d for d in ai_root.iterdir() if d.name.startswith("2.SYS-"))
        p_u = run_ncs(ws, "unmask", a_masked.name)
        if p_u.returncode != 0:
            fails.append(f"unmask theo tên mask {a_masked.name} rc={p_u.returncode}\n{p_u.stdout}\n{p_u.stderr}")
        else:
            restored = proj_root / "2.AlphaSys" / "work" / "note.txt"
            if not restored.is_file() or "AlphaSys" not in restored.read_text(encoding="utf-8"):
                fails.append("unmask theo tên mask không khôi phục đúng 2.AlphaSys/work/note.txt")

        # ---- Cột Scan trong Master: parse + assets + round-trip masked ------
        ws2 = Path(tempfile.mkdtemp(prefix="ncs_v202_scan_"))
        try:
            if run_ncs(ws2, "init", "SCAN").returncode != 0:
                fails.append("init (scan test) thất bại")
                return
            s_root = _project_root(ws2, "SCAN")
            shutil.copy2(FIX / "fixture_small.nessus", s_root / "input" / "KhachHangABC_CoreDB.nessus")
            _prepare_master(s_root / "input" / "Master_SCAN.xlsx")
            p_parse = run_ncs(ws2, "parse", "SCAN", "--force")
            if p_parse.returncode != 0:
                fails.append(f"parse SCAN rc={p_parse.returncode}\n{p_parse.stdout}\n{p_parse.stderr}")
                return
            master_out = s_root / "work" / "xlsx" / f"{s_root.name}_Master.xlsx"
            scan_vals = _scan_col_values(master_out)
            if not scan_vals:
                fails.append("Master sau parse thiếu cột Scan hoặc ô Scan trống")
            elif any("KhachHangABC_CoreDB.nessus" not in v for v in scan_vals.values()):
                fails.append(f"cột Scan sau parse sai tên file nguồn: {scan_vals}")

            assets_out = ws2 / "assets_scan.xlsx"
            p_assets = run_ncs(ws2, "assets", "--nessus", str(s_root / "input" / "KhachHangABC_CoreDB.nessus"),
                               "--out", str(assets_out))
            if p_assets.returncode != 0:
                fails.append(f"assets SCAN rc={p_assets.returncode}\n{p_assets.stdout}\n{p_assets.stderr}")
            else:
                av = _scan_col_values(assets_out)
                if not av or any("KhachHangABC_CoreDB.nessus" not in v for v in av.values()):
                    fails.append(f"cột Scan sau assets sai: {av}")

            # Round-trip masked: mask --nessus-only -> parse --masked -> unmask.
            p_mask_nes = run_ncs(ws2, "mask", "SCAN", "--nessus-only")
            if p_mask_nes.returncode != 0:
                fails.append(f"mask --nessus-only SCAN rc={p_mask_nes.returncode}\n{p_mask_nes.stdout}\n{p_mask_nes.stderr}")
                return
            masked_nes = sorted((ws2 / "ai_workspace").rglob("SCAN-*.nessus"))
            if not masked_nes or any("KhachHangABC" in f.name for f in masked_nes):
                fails.append(f"mask --nessus-only không sinh SCAN-*.nessus sạch: {[f.name for f in masked_nes]}")
                return
            p_pm = run_ncs(ws2, "parse", "SCAN", "--masked")
            if p_pm.returncode != 0:
                fails.append(f"parse --masked SCAN rc={p_pm.returncode}\n{p_pm.stdout}\n{p_pm.stderr}")
                return
            # Master masked nằm trong ai_workspace/<N.SYS-NN>/ hoặc ai_workspace/SCAN (legacy fallback).
            masked_masters = sorted((ws2 / "ai_workspace").rglob("*_Master.xlsx"))
            if not masked_masters:
                fails.append("parse --masked không sinh Master trong ai_workspace/")
                return
            mvals = _scan_col_values(masked_masters[0])
            # SCAN token phải xuất hiện, KHÔNG còn tên gốc.
            if mvals and any("KhachHangABC" in v for v in mvals.values()):
                fails.append(f"Master masked vẫn lộ tên .nessus gốc trong cột Scan: {mvals}")
            if mvals and not any("SCAN-" in v for v in mvals.values()):
                fails.append(f"Cột Scan masked thiếu token SCAN-*: {mvals}")

            p_um = run_ncs(ws2, "unmask", "SCAN")
            if p_um.returncode != 0:
                fails.append(f"unmask SCAN rc={p_um.returncode}\n{p_um.stdout}\n{p_um.stderr}")
            else:
                # Sau unmask, Master thật phải khôi phục tên file gốc trong cột Scan.
                # (sync có thể ghi đè work/xlsx/SCAN_Master.xlsx từ bản masked đã giải mã)
                back = _scan_col_values(master_out)
                if back and any("KhachHangABC" not in v for v in back.values()):
                    fails.append(f"unmask không khôi phục tên .nessus gốc trong cột Scan: {back}")
        finally:
            shutil.rmtree(ws2, ignore_errors=True)
    finally:
        shutil.rmtree(ws, ignore_errors=True)
    return


if __name__ == "__main__":
    raise SystemExit(main())
