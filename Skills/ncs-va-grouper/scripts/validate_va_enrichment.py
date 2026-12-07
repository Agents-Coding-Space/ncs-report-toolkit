#!/usr/bin/env python3
"""B5 — Kiểm định chất lượng sau khi Việt hoá VA (cổng bàn giao).

    python scripts/validate_va_enrichment.py --system-dir outputs/HeThong

6 chốt:
  1. Zero-Miss: mọi mã MC-xx trong Excel đều có trong va_groups_vi.json.
  2. Toàn vẹn Excel: công thức T..X / AD..AI / Sheet 1, dropdown, `_CVSS`, protect.
  3. Không placeholder / tiếng Anh thô; 4 trường đều có tiếng Việt.
  4. Chống bịa: CVE/KB/USN trong nội dung phải tồn tại trong dữ liệu gốc của nhóm.
  5. Cache không rò rỉ IP/hostname nội bộ.
  6. Exit 0 = PASS, 1 = FAIL.
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import MultiCellRange

from _common import (CVSS_SHEET, DETAIL_COLS, DETAIL_SHEET, GROUP_COLS,
                     GROUPS_SHEET, GROUPS_SHEET_OLD, HDR_ROW, INFO_SHEET,
                     clean, col_of, cves_in, find_va_files,
                     formula_cols_groups, has_vietnamese, header_map, kbs_in,
                     load_json, looks_placeholder, private_ips, resolve_path,
                     setup_stdout, usns_in)

FORMULA_COLS_S1 = ("F", "G", "H", "I", "J", "K")
RAW_SUFFIXES = ("— Chỉnh cấu hình", "– Chỉnh cấu hình",
                "— Lỗ hổng đặc thù", "– Lỗ hổng đặc thù",
                "— Thiếu bản vá / phiên bản lỗi thời",
                "– Thiếu bản vá / phiên bản lỗi thời")
HOSTNAME_LEAK = re.compile(r"\b(?:WIN|DESKTOP|SRV|UBUNTU|CENTOS)-[A-Z0-9]{4,}\b")
ALLOWED_PLACEHOLDERS = {"product", "n_hosts", "n_vulns", "n_cve", "ports",
                       "kb", "usn", "cves", "zone"}


class Report:
    def __init__(self) -> None:
        self.fails: list[str] = []
        self.warns: list[str] = []

    def fail(self, check: str, msg: str) -> None:
        self.fails.append(f"[{check}] {msg}")

    def warn(self, check: str, msg: str) -> None:
        self.warns.append(f"[{check}] {msg}")


def scan_files(files: list[Path], rep: Report) -> tuple[dict[str, dict], dict[str, set]]:
    """Đọc Excel 1 lượt: trả (nội dung theo mã, tập CVE/KB/USN gốc)."""
    content: dict[str, dict] = {}
    source: dict[str, set] = {"cve": set(), "kb": set(), "usn": set()}

    for path in files:
        try:
            wb = load_workbook(str(path), data_only=False)
        except Exception as exc:
            rep.fail("1", f"{path.name}: không mở được ({exc})")
            continue
        try:
            for sheet in (GROUPS_SHEET, DETAIL_SHEET, INFO_SHEET, CVSS_SHEET):
                if sheet not in wb.sheetnames:
                    rep.fail("2", f"{path.name}: thiếu sheet '{sheet}'")
            if CVSS_SHEET in wb.sheetnames and wb[CVSS_SHEET].sheet_state not in ("visible", "veryHidden"):
                rep.fail("2", f"{path.name}: _CVSS sheet_state không hợp lệ ({wb[CVSS_SHEET].sheet_state})")
            if not getattr(wb.calculation, "fullCalcOnLoad", False):
                rep.fail("2", f"{path.name}: thiếu fullCalcOnLoad")

            name = GROUPS_SHEET if GROUPS_SHEET in wb.sheetnames else (
                GROUPS_SHEET_OLD if GROUPS_SHEET_OLD in wb.sheetnames else "")
            if not name:
                rep.fail("1", f"{path.name}: thiếu sheet '{GROUPS_SHEET}'")
                continue
            ws = wb[name]
            hdr = header_map(ws)
            c_code = hdr.get(GROUP_COLS["code"])
            c_title = hdr.get(GROUP_COLS["title"])
            c_sol = hdr.get(GROUP_COLS["solutions"])
            c_impact = hdr.get(GROUP_COLS["impact"])
            c_cve = hdr.get(GROUP_COLS["cves"])
            c_kb = hdr.get(GROUP_COLS["kb"])
            if not all((c_code, c_title, c_sol, c_impact)):
                rep.fail("1", f"{path.name}: thiếu cột bắt buộc")
                continue
            if not ws.protection.sheet:
                rep.fail("2", f"{path.name}: sheet nhóm chưa protect")

            grp_formula_cols = formula_cols_groups(ws)
            for row in range(HDR_ROW + 1, ws.max_row + 1):
                code = clean(ws.cell(row, c_code).value)
                if not code:
                    continue
                for letter in grp_formula_cols:
                    if not str(ws[f"{letter}{row}"].value or "").startswith("="):
                        rep.fail("2", f"{path.name}!{code}: cột {letter} mất công thức")
                        break
                if ws.cell(row, c_title).protection.locked is False:
                    rep.fail("2", f"{path.name}!{code}: cột Nguyên nhân gốc bị mở khoá")
                if ws.cell(row, c_impact).protection.locked is True:
                    rep.fail("2", f"{path.name}!{code}: cột Ảnh hưởng bị khoá")

                title = clean(ws.cell(row, c_title).value)
                impact = clean(ws.cell(row, c_impact).value)
                sol = clean(ws.cell(row, c_sol).value)
                rec = content.setdefault(code, {"titles": set(), "impacts": set(),
                                                "solutions": set()})
                rec["titles"].add(title)
                rec["impacts"].add(impact)
                rec["solutions"].add(sol)
                source["cve"].update(cves_in(ws.cell(row, c_cve).value if c_cve else ""))
                source["kb"].update(kbs_in(ws.cell(row, c_kb).value if c_kb else ""))
                source["kb"].update(re.findall(r"\b\d{6,8}\b",
                                               clean(ws.cell(row, c_kb).value) if c_kb else ""))
                source["usn"].update(usns_in(sol))

                if not impact:
                    rep.fail("3", f"{path.name}!{code}: cột Ảnh hưởng để trống")
                elif looks_placeholder(impact) or impact.startswith("[Ảnh hưởng tới máy chủ"):
                    rep.fail("3", f"{path.name}!{code}: Ảnh hưởng còn placeholder")
                elif not has_vietnamese(impact):
                    rep.fail("3", f"{path.name}!{code}: Ảnh hưởng chưa Việt hoá")
                if not sol:
                    rep.fail("3", f"{path.name}!{code}: thiếu Khuyến nghị khắc phục")
                elif not has_vietnamese(sol):
                    rep.fail("3", f"{path.name}!{code}: Khuyến nghị chưa Việt hoá")
                if not title:
                    rep.fail("3", f"{path.name}!{code}: thiếu Nguyên nhân gốc")
                else:
                    if any(suffix in title for suffix in RAW_SUFFIXES):
                        rep.fail("3", f"{path.name}!{code}: tên còn chuỗi thô '{title[-45:]}'")
                    if not has_vietnamese(title):
                        rep.fail("3", f"{path.name}!{code}: tên nhóm chưa Việt hoá")
                    if len(title) > 120:
                        rep.warn("3", f"{code}: tên dài {len(title)} ký tự (> 120)")

            if DETAIL_SHEET in wb.sheetnames:
                ws3 = wb[DETAIL_SHEET]
                hdr3 = header_map(ws3)
                c3_code = hdr3.get(DETAIL_COLS["code"])
                c3_cve = hdr3.get(DETAIL_COLS["cves"])
                c3_kb = hdr3.get(DETAIL_COLS["kb"])
                c3_sol = hdr3.get(DETAIL_COLS["solution"])
                # Mỗi cột nhập liệu phải có dropdown riêng (8 metric + Exposure + Loại xử lý + Mức CVSS)
                dv_list = list(ws3.data_validations.dataValidation)

                def _has_dv(col_idx: int) -> bool:
                    target_row = HDR_ROW + 1
                    for dv in dv_list:
                        for cr in MultiCellRange(str(dv.sqref)).ranges:
                            if cr.min_col <= col_idx <= cr.max_col and cr.min_row <= target_row <= cr.max_row:
                                return True
                    return False

                expected_dv_names = ("Loại xử lý", "Mức CVSS", "AV", "AC", "PR", "UI",
                                     "S", "C", "I", "A", "Khả năng khai thác thực tế")
                missing = [name for name in expected_dv_names
                           if hdr3.get(name) and not _has_dv(hdr3[name])]
                if missing:
                    rep.fail("2", f"{path.name}: thiếu dropdown cột {', '.join(missing)}")
                min_dv = 15 if ("Khả năng khai thác (gốc)" in hdr3 or "Exposure" in hdr3) else 11
                if len(dv_list) < min_dv:
                    rep.fail("2", f"{path.name}: cần ít nhất {min_dv} dropdown, có {len(dv_list)}")

                helper_names = ("wAV", "wAC", "wPR", "wUI", "ISC", "Impact",
                                "Exploitability", "Base", "Score", "ExpRank", "LvlRank")
                helper_cols = [hdr3[h] for h in helper_names if h in hdr3]
                if not helper_cols:
                    helper_cols = [31, 40]
                for col in (helper_cols[0], helper_cols[-1]):
                    letter = get_column_letter(col)
                    if not ws3.column_dimensions[letter].hidden:
                        rep.fail("2", f"{path.name}: cột helper {letter} phải ẩn")
                if not ws3.protection.sheet:
                    rep.fail("2", f"{path.name}: sheet chi tiết chưa protect")

                c_score_det = col_of(hdr3, "Điểm CVSS sau review", "Điểm CVSS (tính lại)")
                c_exp_det = col_of(hdr3, "Khả năng khai thác thực tế", "Exposure (tính lại)")
                if ws3.max_row > HDR_ROW:
                    if c_score_det and ws3.cell(HDR_ROW + 1, c_score_det).protection.locked is False:
                        rep.fail("2", f"{path.name}: cột {get_column_letter(c_score_det)} (công thức) bị mở khoá")
                    if c_exp_det and ws3.cell(HDR_ROW + 1, c_exp_det).protection.locked is True:
                        rep.fail("2", f"{path.name}: cột {get_column_letter(c_exp_det)} (Exposure) bị khoá")
                for row in range(HDR_ROW + 1, ws3.max_row + 1):
                    code = clean(ws3.cell(row, c3_code).value) if c3_code else ""
                    if code and c_score_det and not str(ws3.cell(row, c_score_det).value or "").startswith("="):
                        rep.fail("2", f"{path.name}: dòng {row} mất công thức {get_column_letter(c_score_det)}")
                        break
                    if code:
                        source["cve"].update(cves_in(ws3.cell(row, c3_cve).value if c3_cve else ""))
                        source["kb"].update(kbs_in(ws3.cell(row, c3_kb).value if c3_kb else ""))
                        source["usn"].update(usns_in(ws3.cell(row, c3_sol).value if c3_sol else ""))

            if INFO_SHEET in wb.sheetnames:
                ws1 = wb[INFO_SHEET]
                for row in range(7, ws1.max_row + 1):
                    if not clean(ws1.cell(row, 2).value):
                        continue
                    for letter in FORMULA_COLS_S1:
                        if not str(ws1[f"{letter}{row}"].value or "").startswith("="):
                            rep.fail("2", f"{path.name}: Sheet1 mất công thức {letter}{row}")
                            break
                    break
        finally:
            wb.close()
    return content, source


def check_json(json_path: Path, content: dict, source: dict[str, set], rep: Report,
               catalog: dict | None) -> dict:
    data = load_json(json_path, default=None)
    if not data:
        rep.fail("1", f"thiếu {json_path.name} — chạy apply_va_edits.py trước")
        return {}
    groups = data.get("groups") or {}
    missing = sorted(set(content) - set(groups))
    if missing:
        rep.fail("1", f"Zero-Miss: {len(missing)} mã thiếu trong JSON: {', '.join(missing[:8])}")
    orphan = sorted(set(groups) - set(content))
    if orphan:
        rep.warn("1", f"{len(orphan)} mã trong JSON không còn trong Excel: {', '.join(orphan[:8])}")
    if catalog:
        codes = {g.get("code") for g in (catalog.get("groups") or [])}
        lost = sorted(codes - set(content))
        if lost:
            rep.fail("1", f"Zero-Miss so với catalog: mất {len(lost)} mã: {', '.join(lost[:8])}")

    allowed_cve, allowed_kb, allowed_usn = source["cve"], source["kb"], source["usn"]
    allowed_kb = {re.sub(r"\D", "", k) for k in allowed_kb}
    for code, item in groups.items():
        title = clean(item.get("title"))
        desc = clean(item.get("description"))
        impact = clean(item.get("impact"))
        sol = clean(item.get("solutions"))
        for field, value in (("title", title), ("description", desc),
                             ("impact", impact), ("solutions", sol)):
            if not value:
                rep.fail("3", f"{code}: JSON thiếu '{field}'")
            elif looks_placeholder(value):
                rep.fail("3", f"{code}: '{field}' còn placeholder")
            elif field != "description" and not has_vietnamese(value):
                rep.fail("3", f"{code}: '{field}' chưa Việt hoá")
        if desc and len(desc) > 900:
            rep.warn("3", f"{code}: mô tả dài {len(desc)} ký tự")

        blob = " ".join((title, desc, impact, sol))
        bad_cve = [c for c in cves_in(blob) if c not in allowed_cve]
        bad_kb = [k for k in kbs_in(blob) if re.sub(r"\D", "", k) not in allowed_kb]
        bad_usn = [u for u in usns_in(blob) if u not in allowed_usn]
        if bad_cve:
            rep.fail("4", f"{code}: CVE không có trong dữ liệu gốc: {', '.join(bad_cve[:4])}")
        if bad_kb:
            rep.fail("4", f"{code}: KB không có trong dữ liệu gốc: {', '.join(bad_kb[:4])}")
        if bad_usn:
            rep.fail("4", f"{code}: USN không có trong dữ liệu gốc: {', '.join(bad_usn[:4])}")
    return groups


def check_cache(cache_path: Path, rep: Report) -> None:
    cache = load_json(cache_path, default=None)
    if not cache:
        rep.warn("5", f"không thấy {cache_path}")
        return
    entries = cache.get("entries") or {}
    if not entries:
        rep.warn("5", "cache rỗng")
        return
    for key, entry in entries.items():
        blob = " ".join(str(entry.get(f, "")) for f in
                        ("title_vi", "description_vi", "impact_vi", "solution_vi"))
        ips = [ip for ip in private_ips(blob) if not ip.startswith("127.")]
        if ips:
            rep.fail("5", f"cache '{key}' chứa IP nội bộ: {', '.join(ips[:3])}")
        hosts = HOSTNAME_LEAK.findall(blob)
        if hosts:
            rep.fail("5", f"cache '{key}' chứa hostname nội bộ: {', '.join(hosts[:3])}")
        bad = [p for p in re.findall(r"\{(\w+)\}", entry.get("title_vi", ""))
               if p not in ALLOWED_PLACEHOLDERS]
        if bad:
            rep.fail("5", f"cache '{key}' dùng placeholder lạ trong title_vi: {', '.join(bad)}")


def main() -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(description="Kiểm định kết quả Việt hoá VA.")
    ap.add_argument("--system-dir", required=True)
    ap.add_argument("--cache", default="assets/va_glossary_cache.json")
    ap.add_argument("--json", default="", help="Mặc định <system-dir>/va_groups_vi.json")
    ap.add_argument("--catalog", default="", help="va_extracted.json để đối soát Zero-Miss.")
    args = ap.parse_args()

    base = Path(args.system_dir)
    files = find_va_files(base)
    rep = Report()
    if not files:
        print(f"[FAIL] không thấy *_VA.xlsx trong {base}")
        return 1

    content, source = scan_files(files, rep)
    if not content:
        rep.fail("1", "không đọc được nhóm nào từ Excel")
    json_path = Path(args.json) if args.json else base / "va_groups_vi.json"
    groups = check_json(json_path, content, source, rep,
                        load_json(args.catalog, default=None) if args.catalog else None)
    check_cache(resolve_path(args.cache), rep)

    failed_checks = sorted({f.split("]")[0].lstrip("[") for f in rep.fails})
    print(f"\n=== VALIDATE VA ENRICHMENT · {base.name} ===")
    print(f"  File: {len(files)} · mã nhóm trong Excel: {len(content)} · "
          f"mã trong JSON: {len(groups)}")
    print(f"  Chốt lỗi: {', '.join(failed_checks) if failed_checks else 'không'} · "
          f"FAIL {len(rep.fails)} · WARN {len(rep.warns)}")
    for item in rep.fails[:25]:
        print(f"  FAIL {item}")
    if len(rep.fails) > 25:
        print(f"  … (+{len(rep.fails) - 25} lỗi khác)")
    for item in rep.warns[:10]:
        print(f"  WARN {item}")
    if len(rep.warns) > 10:
        print(f"  … (+{len(rep.warns) - 10} cảnh báo khác)")

    if rep.fails:
        print("\nKẾT LUẬN: FAIL — chưa bàn giao.")
        return 1
    print("\nKẾT LUẬN: PASS — 0 FAIL, sẵn sàng chạy generate_report.py.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
