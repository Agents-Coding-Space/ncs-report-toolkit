"""Integration test toàn vòng đời CLI thống nhất (`ncs.py`) — chạy OFFLINE.

    python tests/test_cli_unified.py
"""
from __future__ import annotations

import json
import os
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


def _prepare_master(dst: Path) -> None:
    shutil.copy2(MASTER_TPL, dst)
    wb = load_workbook(dst)
    ws1 = wb["1. Thông tin khách hàng"]
    ws1["B4"] = "Tập đoàn Alpha"
    ws1["B5"] = "Hệ thống Core Demo"
    ws1["B6"] = "HD-2026/ALPHA-01"
    ws1["B7"] = "Nguyễn Văn An"
    ws2 = wb["2. Danh mục tài sản"]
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
        demo_root = tmp / "projects" / "DEMO"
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
        ai_dir = tmp / "ai_workspace" / "DEMO"
        smap_path = demo_root / ".secret_map.json"
        if not (work_dir / "manifest.json").is_file():
            fails.append("parse không tạo work/manifest.json")
        if not list((work_dir / "xlsx").rglob("*_VA.xlsx")):
            fails.append("parse không tạo *_VA.xlsx trong work/xlsx/")
        if not ai_dir.is_dir() or not list(ai_dir.rglob("*_VA.xlsx")):
            fails.append("parse --mask không tạo file sạch trong ai_workspace/DEMO/")
        if not smap_path.is_file():
            fails.append("parse --mask không tạo projects/DEMO/.secret_map.json")
        if list(ai_dir.rglob("*.nessus")):
            fails.append("ai_workspace/DEMO/ không được chứa .nessus")
        if (tmp / "Restored").exists() or (tmp / "Masked").exists():
            fails.append("Luồng mới không được tạo Restored/ hay Masked/")

        smap_before = json.loads(smap_path.read_text(encoding="utf-8"))
        ip1_fake = smap_before["forward"].get("10.0.0.1")
        ip2_fake = smap_before["forward"].get("10.0.0.2")
        if not ip1_fake or not ip2_fake:
            fails.append(f".secret_map.json thiếu IP thật: {smap_before['forward']}")

        va_ai = next(ai_dir.rglob("*_VA.xlsx"))
        va_ai_mtime_before = va_ai.stat().st_mtime_ns

        # parse lại không --force phải tạo DEMO_v2 (không ghi đè DEMO/work/)
        p2_v2 = run_ncs(tmp, "parse", "DEMO")
        if p2_v2.returncode != 0 or not (tmp / "projects" / "DEMO_v2" / "work" / "manifest.json").is_file():
            fails.append(f"parse lại không --force phải tạo DEMO_v2: {_out_of(p2_v2)}")
        shutil.rmtree(tmp / "projects" / "DEMO_v2", ignore_errors=True)

        # 3. review DEMO --mask (incremental + giữ nguyên ánh xạ cũ + chỉ check 1 file mới)
        time.sleep(0.05)
        p3 = run_ncs(tmp, "review", "DEMO", "--mask")
        if p3.returncode != 0:
            fails.append(f"ncs.py review DEMO --mask thất bại: {_out_of(p3)}")
        elif "cập nhật 1 file" not in (p3.stdout or "") or "Kiểm tra chống rò rỉ (1 file): 0 rò rỉ" not in (p3.stdout or ""):
            fails.append(f"review --mask phải chỉ check đúng 1 file mới sinh: {_out_of(p3)}")
        rev_work = work_dir / "DEMO_Audit_Review.xlsx"
        if not rev_work.is_file():
            fails.append(f"review không tạo {rev_work}")
        rev_ai = next((f for f in ai_dir.glob("*_Audit_Review.xlsx")), None)
        if rev_ai is None:
            fails.append("review --mask không đẩy Audit_Review.xlsx sang ai_workspace/DEMO/")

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

        real_audit = next(work_dir.rglob("*10.0.0.2*_Audit.xlsx"))
        wb_au = load_workbook(real_audit)
        ws_au = wb_au["Checklist"]
        for rr in range(7, ws_au.max_row + 1):
            if str(ws_au.cell(rr, 2).value or "").strip():
                ws_au.cell(rr, 10, f"Tham chiếu từ {ip2_fake}")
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
        in_place_txt = str(wb_au_chk["Checklist"].cell(7, 10).value or "")
        wb_au_chk.close()
        if "10.0.0.2" not in in_place_txt or ip2_fake in in_place_txt:
            fails.append(f"unmask giải mã tại chỗ *_Audit.xlsx sai: {in_place_txt!r}")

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

        rep_docx = demo_root / "report" / "DEMO_Report.docx"
        rep_master = demo_root / "report" / "DEMO_Master.xlsx"
        if not rep_docx.is_file() or rep_docx.stat().st_size < 1000:
            fails.append("report không sinh DEMO_Report.docx trong projects/DEMO/report/")
        if not rep_master.is_file():
            fails.append("report không sinh DEMO_Master.xlsx trong projects/DEMO/report/")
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

        # Thứ tự input: chọn dự án 1 -> chọn 1 (parse) -> y (mask) -> chọn 6 (report) -> y (pdf) -> Enter (về DS) -> Enter (thoát)
        seq = iter(["1", "1", "y", "6", "y", "", ""])
        with patch("builtins.input", lambda _p="": next(seq)), \
                patch.object(cli_mod, "cmd_parse", _fake_parse), \
                patch.object(cli_mod, "cmd_report", _fake_report):
            rc_menu = cli_mod._interactive_menu(tmp)
        if rc_menu != 0 or calls != [("parse", True), ("report", True, True)]:
            fails.append(f"_interactive_menu vòng lặp / hỏi --mask,--pdf sai: rc={rc_menu}, calls={calls}")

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

        # Parallel export_review & apply_review trên 4 file *_Audit.xlsx (w1 vs w2)
        tpl_au = next(work_dir.rglob("*10.0.0.2*_Audit.xlsx"))
        par_au_1 = tmp / "par_au_1"
        par_au_2 = tmp / "par_au_2"
        for root_au in (par_au_1, par_au_2):
            for idx in range(1, 5):
                sub_h = root_au / "xlsx" / f"SRV-WIN{idx:02d}-10.30.0.{idx}"
                sub_h.mkdir(parents=True)
                dst_au = sub_h / f"SRV-WIN{idx:02d}-10.30.0.{idx}_Audit.xlsx"
                shutil.copy2(tpl_au, dst_au)
                wb_h = load_workbook(dst_au)
                wb_h["Summary"]["B8"] = f"SRV-WIN{idx:02d}"
                wb_h["Summary"]["C8"] = f"10.30.0.{idx}"
                wb_h.save(dst_au)
                wb_h.close()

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
    # A. Sau parse: mask DEMO --include-nessus mask cả input/*.nessus sang ai_workspace/DEMO/input/
    pm = run_ncs(tmp, "mask", "DEMO", "--include-nessus")
    ai_in = ai_dir / "input"
    masked_nes = ai_in / "scan.nessus"
    if pm.returncode != 0 or not masked_nes.is_file():
        fails.append(f"mask DEMO --include-nessus không sinh ai_workspace/DEMO/input/scan.nessus: {_out_of(pm)}")
        return
    if (ai_in / "project.json").exists() or (ai_in / "Master_DEMO.xlsx").exists():
        fails.append("ai_workspace/DEMO/input/ chỉ được chứa *.nessus, không được copy project.json hay Master*.xlsx")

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
        fails.append(f"check_path ai_workspace/DEMO/input/ báo rò rỉ: {leaks_nes}")

    pst_after = run_ncs(tmp, "status", "DEMO")
    if pst_after.returncode != 0 or "ai_workspace có" in (pst_after.stdout or ""):
        fails.append(f"status DEMO không được coi input/scan.nessus là file AI chỉnh sửa: {_out_of(pst_after)}")

    # Incremental check khi review --mask sau đó phải giữ 1 file, không quét lại toàn bộ vì input/scan.nessus
    time.sleep(0.05)
    pr_inc = run_ncs(tmp, "review", "DEMO", "--include-failed", "--mask")
    if pr_inc.returncode != 0 or "Kiểm tra chống rò rỉ (1 file): 0 rò rỉ." not in (pr_inc.stdout or ""):
        fails.append(f"review --mask sau --include-nessus phải chỉ check 1 file incremental: {_out_of(pr_inc)}")

    pu_dry = run_ncs(tmp, "unmask", "DEMO", "--include-nessus", "--dry-run")
    if pu_dry.returncode != 0 or "scan.nessus" in (pu_dry.stdout or "") or (demo_root / "work" / "input").exists():
        fails.append(f"unmask DEMO --include-nessus không được đồng bộ input/scan.nessus về work/: {_out_of(pu_dry)}")

    # B. Trước parse: chỉ có projects/PREPARSE/input/scan.nessus vẫn chạy được mask PREPARSE --include-nessus
    p_pre_init = run_ncs(tmp, "init", "PREPARSE")
    if p_pre_init.returncode != 0:
        fails.append(f"init PREPARSE thất bại: {_out_of(p_pre_init)}")
        return
    pre_root = tmp / "projects" / "PREPARSE"
    shutil.copy2(FIX / "fixture_small.nessus", pre_root / "input" / "scan.nessus")
    p_pre_mask = run_ncs(tmp, "mask", "PREPARSE", "--include-nessus")
    ai_pre_nes = tmp / "ai_workspace" / "PREPARSE" / "input" / "scan.nessus"
    smap_pre = pre_root / ".secret_map.json"
    if p_pre_mask.returncode != 0 or not ai_pre_nes.is_file() or not smap_pre.is_file():
        fails.append(f"mask PREPARSE --include-nessus trước parse thất bại: {_out_of(p_pre_mask)}")
        return
    leaks_pre = san_mod.check_path(tmp / "ai_workspace" / "PREPARSE", smap_pre)
    if leaks_pre:
        fails.append(f"PREPARSE --include-nessus còn rò rỉ: {leaks_pre}")


if __name__ == "__main__":
    raise SystemExit(main())
