"""Test hợp đồng Skill ↔ Toolkit — chạy OFFLINE, tự dọn thư mục tạm.

    python tests/test_skills_contract.py

Kiểm tra toàn bộ chuỗi:
  1. ncs-checklist-builder sinh Checklist_demo_contract.xlsx → validate 0 FAIL.
  2. parse_nessus.py chỉ --inputs/--system/--out (KHÔNG --checklist) → tự dò checklist
     của dự án + sinh manifest.json đủ khoá.
  3. 4 script ncs-va-grouper → validate_va_enrichment 0 FAIL + manifest va_groups_vi=true.
  4. generate_report.py chỉ --out/--system (KHÔNG --nessus/--checklist) → đọc manifest,
     nạp va_groups_vi.json, xuất Master.xlsx + Report.docx.
  5. Không BOM + không lỗi cú pháp Python 3.10/3.11 trên toàn bộ .py của repo.
"""
from __future__ import annotations

import ast
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIX = ROOT / "tests" / "fixtures"
SK = ROOT / "Skills" / "ncs-checklist-builder" / "scripts"
VG = ROOT / "Skills" / "ncs-va-grouper" / "scripts"
PROJ = "demo_contract"
SKIP_DIRS = {"__pycache__", ".git", "99-work", "assets", "catalog", "outputs", "Outputs"}


def run(script: str, *args) -> subprocess.CompletedProcess:
    return subprocess.run([PY, script, *[str(a) for a in args]], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def out_of(p: subprocess.CompletedProcess) -> str:
    return f"rc={p.returncode}\n{p.stdout}\n{p.stderr}"


def check_py_files(fails: list[str]) -> int:
    """Không BOM + ast.parse được bằng Python 3.10/3.11."""
    n = 0
    for path in ROOT.rglob("*.py"):
        if any(part in SKIP_DIRS for part in path.relative_to(ROOT).parts):
            continue
        raw = path.read_bytes()
        rel = path.relative_to(ROOT).as_posix()
        if raw.startswith(b"\xef\xbb\xbf"):
            fails.append(f"BOM UTF-8: {rel}")
        text = raw.decode("utf-8", errors="replace")
        for ver in ((3, 10), (3, 11)):
            try:
                ast.parse(text, filename=rel, feature_version=ver)
            except SyntaxError as exc:
                fails.append(f"SyntaxError py{ver[0]}.{ver[1]}: {rel}:{exc.lineno} {exc.msg}")
        n += 1
    return n


def main() -> int:
    fails: list[str] = []
    for name in ("cis_v1.audit", "fixture_small.nessus"):
        if not (FIX / name).exists():
            print(f"FAIL — thiếu fixture {name}")
            return 1

    tmp = Path(tempfile.mkdtemp(prefix="ncs_contract_"))
    try:
        inputs = tmp / "inputs" / PROJ
        outs = tmp / "outputs"
        inputs.mkdir(parents=True)
        catalog = tmp / "catalog.json"
        checklist = inputs / f"Checklist_{PROJ}.xlsx"
        shutil.copy2(FIX / "fixture_small.nessus", inputs / "fixture_small.nessus")
        shared_master = tmp / "inputs" / "Master.xlsx"
        shutil.copy2(ROOT / "Assets" / "Master.xlsx", shared_master)

        # ---------------------------------------------------------------- (1) builder
        p = run(str(SK / "extract_audit.py"), "--audit", FIX / "cis_v1.audit",
                "--sheet", "Checklist_WindowsServer", "--os", "Windows Server 2022",
                "--role", "MS", "--out", catalog)
        if p.returncode != 0 or not catalog.exists():
            fails.append(f"extract_audit: {out_of(p)}")
        p = run(str(SK / "build_checklist_xlsx.py"), "--catalog", catalog, "--out", checklist)
        if p.returncode != 0 or not checklist.exists():
            fails.append(f"build_checklist_xlsx: {out_of(p)}")
        if checklist.exists():
            p = run(str(SK / "validate_checklist.py"), checklist, "--toolkit", ROOT)
            if p.returncode != 0 or "0 FAIL" not in (p.stdout or ""):
                fails.append(f"validate_checklist (cần 0 FAIL): {out_of(p)}")
            if "toolkit đọc file thành công" not in (p.stdout or ""):
                fails.append("validate_checklist: toolkit không đọc được checklist")

        # ------------------------------------------- (2) parse auto-discover + manifest
        p = run("parse_nessus.py", "--inputs", tmp / "inputs", "--system", PROJ,
                "--out", outs, "--overwrite")
        if p.returncode != 0:
            fails.append(f"parse_nessus: {out_of(p)}")
        std = p.stdout or ""
        if "[INFO] dùng checklist" not in std or f"Checklist_{PROJ}.xlsx" not in std:
            fails.append("parse_nessus không tự dò checklist của dự án:\n" + std[:1200])
        if "dự án (" not in std:
            fails.append("parse_nessus không báo nguồn checklist là 'dự án':\n" + std[:1200])
        if "dùng chung (inputs/)" not in std:
            fails.append("parse_nessus không báo nguồn master là 'dùng chung (inputs/)':\n" + std[:1200])

        sd = outs / PROJ
        man_path = sd / "manifest.json"
        man: dict = {}
        if not man_path.exists():
            fails.append("thiếu outputs/<DuAn>/manifest.json")
        else:
            man = json.loads(man_path.read_text(encoding="utf-8"))
            for key in ("project", "created_at", "nessus_paths", "checklist", "master",
                        "config", "hosts", "va_groups_vi", "stages_done"):
                if key not in man:
                    fails.append(f"manifest thiếu khoá '{key}'")
            if man.get("stages_done") != ["parse"]:
                fails.append(f"manifest.stages_done phải ['parse'], có {man.get('stages_done')}")
            if man.get("va_groups_vi") is not False:
                fails.append(f"manifest.va_groups_vi phải false sau parse, có {man.get('va_groups_vi')}")
            if not str(man.get("checklist", "")).replace("\\", "/").endswith(
                    f"inputs/{PROJ}/Checklist_{PROJ}.xlsx"):
                fails.append(f"manifest.checklist sai: {man.get('checklist')}")
            if not str(man.get("master", "")).replace("\\", "/").endswith("inputs/Master.xlsx"):
                fails.append(f"manifest.master sai: {man.get('master')}")
            if len(man.get("nessus_paths") or []) != 1:
                fails.append(f"manifest.nessus_paths sai: {man.get('nessus_paths')}")
            hosts = man.get("hosts") or []
            if len(hosts) != 2:
                fails.append(f"manifest.hosts phải 2 máy, có {len(hosts)}")
            for h in hosts:
                for key in ("label", "ip", "os_family", "va", "audit"):
                    if key not in h:
                        fails.append(f"manifest.hosts thiếu '{key}': {h}")
                for key in ("va", "audit"):
                    if h.get(key) and not (sd / h[key]).exists():
                        fails.append(f"manifest.hosts.{key} trỏ file không tồn tại: {h[key]}")

        # --------------------------------------------------- (3) chuỗi ncs-va-grouper
        if sd.exists():
            extracted = tmp / "va_extracted.json"
            cached = tmp / "va_cached.json"
            todo = tmp / "todo_for_llm.json"
            steps = [
                ("extract_va_groups.py", ["--system-dir", sd, "--out", extracted]),
                ("apply_va_cache.py", ["--in", extracted, "--out-cached", cached,
                                       "--out-todo", todo]),
                ("apply_va_edits.py", ["--system-dir", sd, "--cached", cached,
                                       "--enriched", tmp / "va_enriched.json"]),
                ("validate_va_enrichment.py", ["--system-dir", sd, "--catalog", extracted]),
            ]
            for script, args in steps:
                p = run(str(VG / script), *args)
                if p.returncode != 0:
                    fails.append(f"{script}: {out_of(p)}")
                if script == "validate_va_enrichment.py" and "0 FAIL" not in (p.stdout or ""):
                    fails.append(f"validate_va_enrichment (cần 0 FAIL): {out_of(p)}")
            if not (sd / "va_groups_vi.json").exists():
                fails.append("thiếu va_groups_vi.json sau apply_va_edits")
            if man_path.exists():
                man = json.loads(man_path.read_text(encoding="utf-8"))
                if man.get("va_groups_vi") is not True:
                    fails.append("manifest chưa bật va_groups_vi=true sau apply_va_edits")
                if "va_enrich" not in (man.get("stages_done") or []):
                    fails.append(f"manifest thiếu stage 'va_enrich': {man.get('stages_done')}")

        # ------------------------------------------------ (4) report đọc manifest.json
        p = run("generate_report.py", "--out", outs, "--system", PROJ, "--no-pdf")
        if p.returncode != 0:
            fails.append(f"generate_report: {out_of(p)}")
        std = p.stdout or ""
        if ".nessus từ manifest.json" not in std:
            fails.append("generate_report không đọc .nessus từ manifest.json:\n" + std[:1200])
        if "(manifest.json)" not in std:
            fails.append("generate_report không lấy checklist/master từ manifest.json:\n" + std[:1200])
        if "nạp" not in std or "nhóm tiếng Việt từ va_groups_vi.json" not in std:
            fails.append("generate_report không nạp va_groups_vi.json:\n" + std[:1200])
        for name in (f"{PROJ}_Master.xlsx", f"{PROJ}_Report.docx"):
            f = sd / name
            if not f.exists() or f.stat().st_size < 1000:
                fails.append(f"thiếu/rỗng: {name}")
        mfile = sd / f"{PROJ}_Master.xlsx"
        if mfile.exists():
            import openpyxl as _ox
            mwb = _ox.load_workbook(mfile, data_only=True)
            try:
                if "VA_Grouped" in mwb.sheetnames:
                    vws = mwb["VA_Grouped"]
                    vhdr = [vws.cell(1, c).value for c in range(1, vws.max_column + 1)]
                    if len(vhdr) != 20 or vhdr[15] != "Mô tả" or vhdr[17] != "Ảnh hưởng":
                        fails.append(f"Master/VA_Grouped phải có 20 cột với P='Mô tả', R='Ảnh hưởng', có {vhdr!r}")
                    elif vws.max_row >= 2 and not str(vws.cell(2, 18).value or "").strip():
                        fails.append("Master/VA_Grouped cột 'Ảnh hưởng' (R2) phải nạp nội dung từ va_groups_vi.json")
            finally:
                mwb.close()
        if man_path.exists():
            man = json.loads(man_path.read_text(encoding="utf-8"))
            if "report" not in (man.get("stages_done") or []):
                fails.append(f"manifest thiếu stage 'report': {man.get('stages_done')}")

        # --------------------------------------- (5) BOM + cú pháp Python 3.10/3.11
        n_py = check_py_files(fails)
        if n_py < 10:
            fails.append(f"chỉ quét được {n_py} file .py — đường dẫn ROOT sai?")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — checklist builder → auto-discover inputs/<DuAn>/ → manifest.json → "
          "va-grouper (va_groups_vi=true) → report đọc manifest · không BOM · py3.10 OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
