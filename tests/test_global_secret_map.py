"""Test File SecretMap tổng + đánh số/SYS + SCAN + cột Scan — chạy OFFLINE, không pytest.

    python tests/test_global_secret_map.py

4 kịch bản:
  1. Global SecretMap: 2 hệ thống dùng chung 1 IP → cùng 1 IP giả, map ở
     `projects/_shared/.secret_map.json`; seed từ Master tổng + merge map cục bộ cũ.
  2. Tự động đánh số A–Z (`BetaSys`/`AlphaSys` + `1.CoreApp`) và mask thư mục
     sang `ai_workspace/1.SYS-01|2.SYS-02|3.SYS-03`, unmask bằng tên thật lẫn tên mask.
  3. Mask tên file `.nessus` (`KhachHangABC_CoreDB.nessus` → `SCAN-01.nessus`).
  4. Cột `Scan` cuối sheet Danh mục tài sản: `parse --masked` + `assets` đều sinh,
     round-trip unmask khôi phục đúng tên `.nessus` gốc.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIX = ROOT / "tests" / "fixtures"
MASTER_TPL = ROOT / "Assets" / "Master.xlsx"
SHARED_IP = "10.20.30.40"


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


def _sheet_texts(path: Path) -> list[str]:
    wb = load_workbook(str(path), data_only=True)
    try:
        out: list[str] = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if v is not None:
                        out.append(str(v))
        return out
    finally:
        wb.close()


def _asset_scan_values(path: Path) -> tuple[list[str], list[str]]:
    wb = load_workbook(str(path), data_only=True)
    try:
        name = next((n for n in ("3. Danh mục tài sản", "2. Danh mục tài sản")
                     if n in wb.sheetnames), None)
        if name is None:
            return [], []
        ws = wb[name]
        headers = [str(ws.cell(5, c).value or "").strip()
                   for c in range(1, ws.max_column + 1)]
        if "Scan" not in headers:
            return headers, []
        col = headers.index("Scan") + 1
        vals = [str(ws.cell(r, col).value or "").strip()
                for r in range(7, ws.max_row + 1)]
        return headers, [v for v in vals if v]
    finally:
        wb.close()


# ---------------------------------------------------------------- kịch bản 1+2
def scenario_global_map_and_numbering(fails: list[str]) -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_global_map_"))
    try:
        if run_ncs(tmp, "init").returncode != 0:
            fails.append("init workspace thất bại")
            return
        for name in ("BetaSys", "AlphaSys", "1.CoreApp"):
            p = run_ncs(tmp, "init", name)
            if p.returncode != 0:
                fails.append(f"init {name} thất bại: {_out_of(p)}")
                return
            work = tmp / "projects" / name / "work"
            (work / "note.txt").write_text(
                f"Project {name} host SharedHost01 ip {SHARED_IP}\n", encoding="utf-8")

        # Master tổng dùng chung chứa IP dùng chung -> seed map tổng trước khi quét hệ thống
        shared_master = tmp / "projects" / "_shared" / "Master.xlsx"
        shutil.copy2(MASTER_TPL, shared_master)
        wb = load_workbook(str(shared_master))
        ws = wb["3. Danh mục tài sản"]
        ws["B7"] = "SharedHost01"
        ws["C7"] = SHARED_IP
        wb.save(shared_master)
        wb.close()

        # Map cục bộ cũ của AlphaSys (chưa có trong map tổng) -> phải được merge, không lệch mapping
        legacy = tmp / "projects" / "AlphaSys" / ".secret_map.json"
        legacy.write_text(json.dumps({
            "version": 1, "counters": {"ip": 5},
            "forward": {"10.99.99.99": "203.0.113.99"},
            "reverse": {"203.0.113.99": "10.99.99.99"},
            "categories": {"10.99.99.99": "ip"},
        }, indent=2), encoding="utf-8")

        p = run_ncs(tmp, "mask", "--all")
        if p.returncode != 0:
            fails.append(f"mask --all thất bại: {_out_of(p)}")
            return

        # --- Đánh số A-Z: 1.CoreApp giữ nguyên; AlphaSys -> 2., BetaSys -> 3.
        for expect in ("1.CoreApp", "2.AlphaSys", "3.BetaSys"):
            if not (tmp / "projects" / expect).is_dir():
                fails.append(f"thiếu thư mục đã đánh số projects/{expect}")
        for gone in ("AlphaSys", "BetaSys"):
            if (tmp / "projects" / gone).exists():
                fails.append(f"thư mục chưa đánh số projects/{gone} vẫn tồn tại")

        # --- Mask thư mục sang ai_workspace/<N.SYS-NN>/
        ai_map = {"1.CoreApp": "1.SYS-01", "2.AlphaSys": "2.SYS-02", "3.BetaSys": "3.SYS-03"}
        for real, masked_name in ai_map.items():
            if not (tmp / "ai_workspace" / masked_name).is_dir():
                fails.append(f"thiếu thư mục mask ai_workspace/{masked_name} (từ {real})")

        # --- Map tổng dùng chung
        gmap_path = tmp / "projects" / "_shared" / ".secret_map.json"
        if not gmap_path.is_file():
            fails.append("thiếu projects/_shared/.secret_map.json")
            return
        gmap = json.loads(gmap_path.read_text(encoding="utf-8"))
        forward = gmap.get("forward") or {}
        if forward.get(SHARED_IP) is None:
            fails.append(f"map tổng chưa seed IP dùng chung {SHARED_IP}: {forward}")
        fake_ip = forward.get(SHARED_IP) or ""
        if forward.get("10.99.99.99") != "203.0.113.99":
            fails.append(f"map cục bộ cũ chưa được merge nguyên vẹn: {forward.get('10.99.99.99')!r}")
        for real, masked_name in ai_map.items():
            if forward.get(real) != masked_name:
                fails.append(f"map tổng: {real} -> {masked_name!r}, có {forward.get(real)!r}")
            bare = real.split(".", 1)[-1]
            tok = masked_name.split(".", 1)[-1]
            if forward.get(bare) != tok:
                fails.append(f"map tổng bare: {bare} -> {tok!r}, có {forward.get(bare)!r}")

        # --- Cùng 1 IP giả cho 2 hệ thống; không rò rỉ tên thật trong ai_workspace
        masked_notes: dict[str, str] = {}
        for real, masked_name in ai_map.items():
            note = tmp / "ai_workspace" / masked_name / "note.txt"
            if not note.is_file():
                fails.append(f"thiếu file mask {note}")
                continue
            masked_notes[real] = note.read_text(encoding="utf-8")
            if SHARED_IP in masked_notes[real]:
                fails.append(f"rò rỉ IP thật trong ai_workspace/{masked_name}/note.txt")
            if real in masked_notes[real] or real.split(".", 1)[-1] in masked_notes[real]:
                fails.append(f"rò rỉ tên hệ thống thật trong ai_workspace/{masked_name}/note.txt")
        if len(masked_notes) == 3 and fake_ip:
            if fake_ip not in masked_notes["2.AlphaSys"] or fake_ip not in masked_notes["3.BetaSys"]:
                fails.append(f"2 hệ thống dùng chung IP phải ra cùng 1 IP giả {fake_ip}: {masked_notes}")

        # --- Master tổng đã mask sang ai_workspace/_shared/
        ai_shared = tmp / "ai_workspace" / "_shared" / "Master.xlsx"
        if not ai_shared.is_file():
            fails.append("thiếu ai_workspace/_shared/Master.xlsx đã mask")
        elif SHARED_IP in _sheet_texts(ai_shared):
            fails.append("ai_workspace/_shared/Master.xlsx còn IP thật")

        # --- Unmask bằng TÊN ĐÃ MASK và bằng TÊN THẬT đều về đúng thư mục thật
        p_u1 = run_ncs(tmp, "unmask", "2.SYS-02")
        if p_u1.returncode != 0:
            fails.append(f"unmask bằng tên mask 2.SYS-02 thất bại: {_out_of(p_u1)}")
        else:
            restored = tmp / "projects" / "2.AlphaSys" / "work" / "note.txt"
            txt = restored.read_text(encoding="utf-8") if restored.is_file() else ""
            if SHARED_IP not in txt or "AlphaSys" not in txt:
                fails.append(f"unmask 2.SYS-02 chưa khôi phục đúng nội dung thật: {txt!r} ({restored})")
        p_u2 = run_ncs(tmp, "unmask", "3.BetaSys")
        if p_u2.returncode != 0:
            fails.append(f"unmask bằng tên thật 3.BetaSys thất bại: {_out_of(p_u2)}")
        else:
            restored = tmp / "projects" / "3.BetaSys" / "work" / "note.txt"
            txt = restored.read_text(encoding="utf-8") if restored.is_file() else ""
            if SHARED_IP not in txt or "BetaSys" not in txt:
                fails.append(f"unmask 3.BetaSys chưa khôi phục đúng nội dung thật: {txt!r}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------------- kịch bản 3+4
def scenario_scan_and_master_column(fails: list[str]) -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ncs_scan_col_"))
    try:
        if run_ncs(tmp, "init").returncode != 0 or run_ncs(tmp, "init", "CoreDB").returncode != 0:
            fails.append("init CoreDB thất bại")
            return
        real_root = tmp / "projects" / "CoreDB"
        nessus_text = (FIX / "fixture_small.nessus").read_text(encoding="utf-8")
        nessus_text = nessus_text.replace(
            "</NessusClientData_v2>", "<!-- KhachHangABC_CoreDB --></NessusClientData_v2>")
        (real_root / "input" / "KhachHangABC_CoreDB.nessus").write_text(
            nessus_text, encoding="utf-8")

        # --- Mask .nessus: đổi tên hoàn toàn sang SCAN-01.nessus, không rò rỉ tên khách
        p = run_ncs(tmp, "mask", "CoreDB", "--nessus-only")
        if p.returncode != 0:
            fails.append(f"mask --nessus-only thất bại: {_out_of(p)}")
            return
        ai_input = tmp / "ai_workspace" / "1.SYS-01" / "input"
        masked_nessus = ai_input / "SCAN-01.nessus"
        if not masked_nessus.is_file():
            fails.append(f"thiếu {masked_nessus} (có: {list(ai_input.glob('*')) if ai_input.is_dir() else 'không có thư mục'})")
            return
        body = masked_nessus.read_text(encoding="utf-8", errors="replace")
        if "KhachHangABC" in masked_nessus.name or "KhachHangABC" in body:
            fails.append("rò rỉ 'KhachHangABC' trong tên file/nội dung .nessus đã mask")

        gmap = json.loads((tmp / "projects" / "_shared" / ".secret_map.json").read_text(encoding="utf-8"))
        if (gmap.get("forward") or {}).get("KhachHangABC_CoreDB") != "SCAN-01":
            fails.append(f"map tổng chưa đăng ký scan token: {(gmap.get('forward') or {}).get('KhachHangABC_CoreDB')!r}")
        if (gmap.get("categories") or {}).get("KhachHangABC_CoreDB") != "scan":
            fails.append("category của stem .nessus phải là 'scan'")

        # --- parse --masked bằng tên thật: Master trong ai_workspace có cột Scan = SCAN-01.nessus
        p = run_ncs(tmp, "parse", "1.CoreDB", "--masked")
        if p.returncode != 0:
            fails.append(f"parse 1.CoreDB --masked (tên thật) thất bại: {_out_of(p)}")
            return
        ai_master = tmp / "ai_workspace" / "1.SYS-01" / "xlsx" / "1.SYS-01_Master.xlsx"
        if not ai_master.is_file():
            fails.append(f"thiếu Master đã mask {ai_master}")
            return
        headers, scan_vals = _asset_scan_values(ai_master)
        if not headers or headers[-1] != "Scan":
            fails.append(f"cột Scan phải ở cuối bảng Danh mục tài sản (masked), headers={headers}")
        if not any("SCAN-01.nessus" in v for v in scan_vals):
            fails.append(f"Master masked thiếu SCAN-01.nessus trong cột Scan: {scan_vals}")
        if any("KhachHangABC" in v for v in scan_vals):
            fails.append(f"cột Scan masked rò rỉ tên .nessus thật: {scan_vals}")

        # --- assets (vùng thật): export_assets_sheet cũng tự thêm cột Scan với tên thật
        p = run_ncs(tmp, "assets", "1.CoreDB")
        if p.returncode != 0:
            fails.append(f"assets 1.CoreDB thất bại: {_out_of(p)}")
            return
        assets_xlsx = tmp / "projects" / "1.CoreDB" / "work" / "1.CoreDB_Assets.xlsx"
        if not assets_xlsx.is_file():
            fails.append(f"thiếu {assets_xlsx}")
        else:
            headers, scan_vals = _asset_scan_values(assets_xlsx)
            if not headers or headers[-1] != "Scan":
                fails.append(f"assets: cột Scan phải ở cuối bảng, headers={headers}")
            if not any("KhachHangABC_CoreDB.nessus" in v for v in scan_vals):
                fails.append(f"assets: cột Scan thiếu tên .nessus thật: {scan_vals}")

        # --- Round-trip: unmask bằng tên mask -> cột Scan + manifest khôi phục tên gốc 1-to-1
        p = run_ncs(tmp, "unmask", "1.SYS-01")
        if p.returncode != 0:
            fails.append(f"unmask 1.SYS-01 thất bại: {_out_of(p)}")
            return
        real_master = tmp / "projects" / "1.CoreDB" / "work" / "xlsx" / "1.CoreDB_Master.xlsx"
        if not real_master.is_file():
            fails.append(f"unmask chưa đồng bộ Master thật về {real_master}")
        else:
            headers, scan_vals = _asset_scan_values(real_master)
            if not any(v.strip() == "KhachHangABC_CoreDB.nessus" or "KhachHangABC_CoreDB.nessus" in v
                       for v in scan_vals):
                fails.append(f"round-trip: cột Scan chưa khôi phục tên .nessus gốc: {scan_vals}")
            if any("SCAN-01" in v for v in scan_vals):
                fails.append(f"round-trip: cột Scan còn sót SCAN-01: {scan_vals}")
        man_path = tmp / "projects" / "1.CoreDB" / "work" / "manifest.json"
        if not man_path.is_file():
            fails.append("thiếu manifest.json sau unmask")
        else:
            man = json.loads(man_path.read_text(encoding="utf-8"))
            paths = [str(x).replace("\\", "/") for x in man.get("nessus_paths") or []]
            if not any(x.endswith("KhachHangABC_CoreDB.nessus") for x in paths):
                fails.append(f"manifest.nessus_paths chưa khôi phục tên gốc: {paths}")
            hosts = man.get("hosts") or []
            if not hosts or not any("KhachHangABC_CoreDB.nessus" in (h.get("source_files") or [])
                                    for h in hosts):
                fails.append(f"manifest.hosts.source_files thiếu tên .nessus gốc: {hosts}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main() -> int:
    fails: list[str] = []
    scenario_global_map_and_numbering(fails)
    scenario_scan_and_master_column(fails)
    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — Global SecretMap + đánh số/SYS + SCAN + cột Scan round-trip")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
