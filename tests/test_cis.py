"""Test PART 5 — map CIS đa phiên bản (Tech_Key/Policy_Key/Fuzzy/cache) + join .nessus.

    python tests/test_cis.py

Dùng fixture thuần trong tests/fixtures/ (không phụ thuộc dữ liệu thật):
  · cis_v1.audit / cis_v2.audit      — 2 phiên bản CIS, 18.9.x đổi thành 18.10.x
  · checklist_cis.xlsx               — checklist tiếng Việt 6 dòng (2 dòng Manual)
  · fixture_cis.nessus               — 2 host, 9 compliance item + preamble + UUID
"""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
FIX = ROOT / "tests" / "fixtures"
PROJ = "FIXCIS"


def run(script: str, *args) -> subprocess.CompletedProcess:
    return subprocess.run([PY, script, *args], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def main() -> int:
    fails: list[str] = []
    for name in ("cis_v1.audit", "cis_v2.audit", "checklist_cis.xlsx", "fixture_cis.nessus"):
        if not (FIX / name).exists():
            print(f"FAIL — thiếu fixture {name}")
            return 1

    tmp = Path(tempfile.mkdtemp(prefix="ncs_cis_"))
    seed = tmp / "ck_seed.xlsx"
    mapped = tmp / "ck_mapped.xlsx"
    cache = tmp / "cis_cache.json"

    # ---------------------------------------------------------------- (a) --seed
    p = run("map_cis_checklist.py", "--checklist", str(FIX / "checklist_cis.xlsx"),
            "--seed", "--out", str(seed))
    if p.returncode != 0:
        fails.append(f"seed rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if not seed.exists():
        print("FAIL — không sinh được file seed")
        return 1

    import openpyxl
    from openpyxl.utils import get_column_letter

    wb = openpyxl.load_workbook(str(seed))
    ws = wb["Checklist_WindowsServer"]
    hdr = {str(ws.cell(8, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    for need in ("Policy_Key", "Tech_Key"):
        if need not in hdr:
            fails.append(f"--seed thiếu cột '{need}'")
    for need in ("Cấp độ từ", "Mức độ rủi ro", "Hạng mục kiểm tra"):
        if need not in hdr:
            fails.append(f"--seed làm mất cột gốc '{need}'")
    if all(n in hdr for n in ("Policy_Key", "Tech_Key", "Cấp độ từ", "Mức độ rủi ro",
                              "Hạng mục kiểm tra")):
        if ws.cell(9, hdr["Mức độ rủi ro"]).value != "Cao" or ws.cell(9, hdr["Cấp độ từ"]).value != "L1":
            fails.append("--seed ghi đè 'Cấp độ từ' / 'Mức độ rủi ro'")
        if ws.cell(9, hdr["Hạng mục kiểm tra"]).value != "Đổi tên tài khoản Administrator mặc định":
            fails.append("--seed làm đổi nội dung tiếng Việt")
        if not str(ws.cell(9, hdr["Tech_Key"]).value or "").strip():
            fails.append("--seed không sinh Tech_Key")
        if not str(ws.cell(9, hdr["Policy_Key"]).value or "").strip():
            fails.append("--seed không sinh Policy_Key")
        for letter in ("Policy_Key", "Tech_Key"):
            if not ws.column_dimensions[get_column_letter(hdr[letter])].hidden:
                fails.append(f"cột {letter} phải ẩn")

    # ------------------------------------------------- (b) map chéo phiên bản v1 → v2
    p = run("map_cis_checklist.py", "--checklist", str(seed),
            "--source", str(FIX / "cis_v2.audit"), "--out", str(mapped),
            "--cache", str(cache))
    if p.returncode != 0:
        fails.append(f"map rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if not mapped.exists():
        print("FAIL — không sinh được file mapped")
        return 1

    wb = openpyxl.load_workbook(str(mapped))
    if "_CIS_Catalog" not in wb.sheetnames:
        fails.append("thiếu sheet '_CIS_Catalog'")
    ws = wb["Checklist_WindowsServer"]
    hdr = {str(ws.cell(8, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    need_hdr = ("CIS ID", "Cấp độ CIS", "Hình thức", "Trạng thái Mapping")
    for need in need_hdr:
        if need not in hdr:
            fails.append(f"file mapped thiếu cột '{need}'")
    if all(n in hdr for n in need_hdr):
        rows = {ws.cell(r, hdr["Mã kiểm tra"]).value: r for r in range(9, 15)}
        # 18.9.53.1.1 của v1 KHÔNG có trong catalog v2 → phải khớp 18.10.90.1.1 nhờ Tech_Key
        r11 = rows.get("WIN-AUTH-03")
        if not r11:
            fails.append("thiếu dòng WIN-AUTH-03")
        else:
            got = str(ws.cell(r11, hdr["CIS ID"]).value or "")
            if "18.10.90.1.1" not in got:
                fails.append(f"WIN-AUTH-03 phải map sang 18.10.90.1.1 (v2), có '{got}'")
            fill = ws.cell(r11, hdr["CIS ID"]).fill.fgColor.rgb
            if str(fill)[-6:] != "E2EFDA":
                fails.append(f"dòng khớp chắc chắn phải xanh E2EFDA, có {fill}")
        # 1 tiêu chí ↔ nhiều CIS ID
        r_aud = rows.get("WIN-AUD-01")
        if r_aud:
            got = str(ws.cell(r_aud, hdr["CIS ID"]).value or "")
            if "1.1.1" not in got or "17.1.1" not in got:
                fails.append(f"WIN-AUD-01 phải giữ 2 CIS ID (1-nhiều), có '{got}'")
        # Manual: không bịa mã + vàng đậm
        for code in ("WIN-MAN-01", "WIN-MAN-02"):
            r = rows.get(code)
            if not r:
                continue
            if str(ws.cell(r, hdr["CIS ID"]).value or "").strip():
                fails.append(f"{code}: Manual không được tự bịa CIS ID")
            fill = ws.cell(r, hdr["CIS ID"]).fill.fgColor.rgb
            if str(fill)[-6:] != "FFE699":
                fails.append(f"{code}: Manual phải tô vàng đậm FFE699, có {fill}")
            if str(ws.cell(r, hdr["Hình thức"]).value or "") != "Manual":
                fails.append(f"{code}: Hình thức phải là Manual")
        if str(ws.cell(9, hdr["Cấp độ từ"]).value) != "L1":
            fails.append("map làm hỏng cột 'Cấp độ từ'")

    # --learn → cache, map lại phải có T0
    p = run("map_cis_checklist.py", "--learn", str(mapped), "--cache", str(cache))
    if p.returncode != 0 or not cache.exists():
        fails.append(f"--learn thất bại rc={p.returncode}\n{p.stdout}")
    else:
        data = json.loads(cache.read_text(encoding="utf-8"))
        entries = data.get("entries") or {}
        if not any("win-auth-01" in str(k).lower() for v in entries.values() for k in v):
            fails.append("cache không lưu WIN-AUTH-01")
        mapped2 = tmp / "ck_mapped2.xlsx"
        p = run("map_cis_checklist.py", "--checklist", str(seed),
                "--source", str(FIX / "cis_v2.audit"), "--out", str(mapped2),
                "--cache", str(cache))
        if "T0" not in (p.stdout or ""):
            fails.append("map lại từ cache phải có tầng T0")

    # ------------------------------------------- (c) join .nessus: 1-1, 1-nhiều, lọc rác
    out = tmp / "out"
    p = run("parse_nessus.py", "--nessus", str(FIX / "fixture_cis.nessus"), "--name", PROJ,
            "--master", str(ROOT / "Assets" / "Master.xlsx"),
            "--checklist", str(mapped), "--out", str(out), "--overwrite")
    if p.returncode != 0:
        fails.append(f"parse rc={p.returncode}\n{p.stdout}\n{p.stderr}")
    if "2 host · 9 ReportItem" not in (p.stdout or ""):
        fails.append("không đọc đúng 2 host / 9 ReportItem")
    if "item compliance (Audit)  : 7" not in (p.stdout or ""):
        fails.append("preamble + UUID phải bị loại, còn đúng 7 item compliance")
    x = out / PROJ / "xlsx"
    au = x / "fixture-cis-win-01-192.0.2.11" / "fixture-cis-win-01-192.0.2.11_Audit.xlsx"
    if not au.exists():
        fails.append("thiếu _Audit.xlsx của host 192.0.2.11")
    else:
        wb = openpyxl.load_workbook(str(au))
        ws = wb["Checklist"]
        res = {}
        for r in range(7, ws.max_row + 1):
            code = ws.cell(r, 2).value
            if code:
                res[str(code)] = (ws.cell(r, 8).value, ws.cell(r, 8).fill.fgColor.rgb)
        if res.get("WIN-AUTH-01", ("",))[0] != "Đạt":
            fails.append(f"WIN-AUTH-01 (1.1.1) phải Đạt, có {res.get('WIN-AUTH-01')}")
        if res.get("WIN-AUTH-02", ("",))[0] != "Không đạt":
            fails.append(f"WIN-AUTH-02 (1.1.4) phải Không đạt, có {res.get('WIN-AUTH-02')}")
        if res.get("WIN-AUTH-03", ("",))[0] != "Đạt":
            fails.append(f"WIN-AUTH-03 (18.10.90.1.1) phải Đạt, có {res.get('WIN-AUTH-03')}")
        if res.get("WIN-AUD-01", ("",))[0] != "Đạt":
            fails.append(f"WIN-AUD-01 (1.1.1;17.1.1) phải gộp Đạt, có {res.get('WIN-AUD-01')}")
        for code in ("WIN-MAN-01", "WIN-MAN-02"):
            got, fill = res.get(code, ("", ""))
            if got != "Cần kiểm tra thủ công":
                fails.append(f"{code}: Manual phải 'Cần kiểm tra thủ công', có '{got}'")
            if str(fill)[-6:] != "FFF2CC":
                fails.append(f"{code}: Manual phải tô vàng FFF2CC, có {fill}")

    # ---------------------------------------- (d) Master: auto-fill xanh nhạt, chiều cao đủ
    mp = x / f"{PROJ}_Master.xlsx"
    if not mp.exists():
        fails.append("thiếu Master.xlsx")
    else:
        wb = openpyxl.load_workbook(str(mp))
        if "Audit" not in wb.sheetnames:
            fails.append("Master thiếu sheet Audit")
        else:
            ws = wb["Audit"]
            for r in range(3, 5):
                if ws.cell(r, 2).value not in ("fixture-cis-win-01", "fixture-cis-win-02"):
                    fails.append(f"Master/Audit dòng {r}: hostname sai ({ws.cell(r, 2).value})")
                fill = ws.cell(r, 6).fill.fgColor.rgb
                if str(fill)[-6:] != "E8F4FD":
                    fails.append(f"Master/Audit dòng {r}: benchmark auto-fill phải E8F4FD, có {fill}")
            if (ws.row_dimensions[3].height or 0) < 30:
                fails.append(
                    f"Master/Audit dòng 3 cao {ws.row_dimensions[3].height} — chữ HĐH sẽ bị cắt")

    shutil.rmtree(tmp, ignore_errors=True)
    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — seed không phá cột gốc · map chéo phiên bản (Tech_Key) · Manual vàng · "
          "1-nhiều CIS ID · cache T0 · join .nessus lọc preamble/UUID · Master auto-fill")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
