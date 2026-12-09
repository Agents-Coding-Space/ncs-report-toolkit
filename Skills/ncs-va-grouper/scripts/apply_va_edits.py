#!/usr/bin/env python3
"""B4 — Ghi ngược nội dung tiếng Việt vào MỌI `<Host>-<IP>_VA.xlsx`.

    python scripts/apply_va_edits.py --system-dir outputs/HeThong \
        --cached catalog/va_cached.json --enriched catalog/va_enriched.json \
        [--learn] [--overrides-out catalog/suggested_overrides.json]

Bảo toàn tuyệt đối:
  - Sheet 2 chỉ ghi Nguyên nhân gốc, Khuyến nghị khắc phục, Ảnh hưởng.
  - Sheet 3 chỉ ghi Nguyên nhân gốc.
  - Không đụng các cột công thức trên Sheet 2, Sheet 3 và toàn bộ Sheet 1.
  - Giữ dropdown, `_CVSS`, `ws.protection`, trạng thái khoá ô.
  - `fullCalcOnLoad = True` + tự tính lại chiều cao dòng.

Sau khi lưu, script mở lại file để đối soát công thức/dropdown/protection; nếu
lệch → khôi phục bản gốc và báo lỗi (không để lại file hỏng).
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from _common import (CVSS_SHEET, DETAIL_COLS, DETAIL_SHEET, GROUP_COLS,
                     GROUPS_SHEET, GROUPS_SHEET_OLD, HDR_ROW, INFO_SHEET,
                     MAX_CELL, autofit_row, clean, col_of, cves_in, dump_json,
                     find_va_files, formula_cols_detail, formula_cols_groups,
                     header_map, kbs_in, load_json, private_ips,
                     resolve_product, setup_stdout, usns_in)

FORMULA_COLS_S1 = ("F", "G", "H", "I", "J", "K")


# ---------------------------------------------------------------- merge
def merge_groups(cached: list[dict], enriched: list[dict]) -> tuple[dict[str, dict], list[str]]:
    """Gộp theo MC-xx; `enriched` thắng từng trường nếu có nội dung."""
    merged: dict[str, dict] = {}
    warns: list[str] = []
    for src in (cached, enriched):
        for item in src or []:
            code = clean(item.get("code"))
            if not code:
                continue
            cur = merged.setdefault(code, {"code": code, "source": item.get("source", "")})
            for field in ("title", "description", "impact", "solutions"):
                value = clean(item.get(field))
                if value:
                    cur[field] = value
                    if src is enriched:
                        cur["source"] = "llm"
            for field in ("product", "action", "severity", "cvss_max", "n_hosts", "cache_key"):
                if item.get(field) not in (None, "") and not cur.get(field):
                    cur[field] = item[field]
    for code, item in merged.items():
        missing = [f for f in ("title", "impact", "solutions") if not clean(item.get(f))]
        if missing:
            warns.append(f"{code}: thiếu {', '.join(missing)} — giữ nguyên giá trị cũ trong Excel")
    return merged, warns


# ---------------------------------------------------------------- integrity
def snapshot(wb) -> dict:
    """Chụp nhanh các yếu tố dễ bị openpyxl làm hỏng khi ghi lại."""
    snap = {"sheets": list(wb.sheetnames), "formulas": {}, "dv": 0,
            "protect": {}, "cvss_state": "", "locked": {}}

    def count_formulas(ws, cols, last_row):
        total = 0
        for letter in cols:
            for row in range(HDR_ROW + 1, last_row + 1):
                if str(ws[f"{letter}{row}"].value or "").startswith("="):
                    total += 1
        return total

    if GROUPS_SHEET in wb.sheetnames or GROUPS_SHEET_OLD in wb.sheetnames:
        name = GROUPS_SHEET if GROUPS_SHEET in wb.sheetnames else GROUPS_SHEET_OLD
        ws = wb[name]
        snap["formulas"]["groups"] = count_formulas(ws, formula_cols_groups(ws), ws.max_row)
        snap["protect"]["groups"] = bool(ws.protection.sheet)
        col_impact = col_of(header_map(ws), GROUP_COLS["impact"])
        if col_impact:
            snap["locked"]["impact"] = ws.cell(HDR_ROW + 1, col_impact).protection.locked
    if DETAIL_SHEET in wb.sheetnames:
        ws = wb[DETAIL_SHEET]
        hdr3 = header_map(ws)
        snap["formulas"]["detail"] = count_formulas(ws, formula_cols_detail(ws), ws.max_row)
        snap["dv"] = len(ws.data_validations.dataValidation)
        snap["protect"]["detail"] = bool(ws.protection.sheet)
        c_score = col_of(hdr3, "Điểm CVSS sau review", "Điểm CVSS (tính lại)")
        c_exp = col_of(hdr3, "Khả năng khai thác thực tế", "Exposure (tính lại)")
        if c_score:
            snap["locked"]["detail_formula"] = ws.cell(HDR_ROW + 1, c_score).protection.locked
        if c_exp:
            snap["locked"]["detail_exposure"] = ws.cell(HDR_ROW + 1, c_exp).protection.locked
    if INFO_SHEET in wb.sheetnames:
        ws = wb[INFO_SHEET]
        snap["formulas"]["info"] = count_formulas(ws, FORMULA_COLS_S1, ws.max_row)
    if CVSS_SHEET in wb.sheetnames:
        snap["cvss_state"] = wb[CVSS_SHEET].sheet_state
    return snap


def compare(before: dict, after: dict) -> list[str]:
    fails = []
    for group in ("groups", "detail", "info"):
        if before["formulas"].get(group) != after["formulas"].get(group):
            fails.append(f"công thức {group}: {before['formulas'].get(group)} → "
                         f"{after['formulas'].get(group)}")
    if before["dv"] != after["dv"]:
        fails.append(f"dropdown: {before['dv']} → {after['dv']}")
    for key, value in before["protect"].items():
        if after["protect"].get(key) != value:
            fails.append(f"protection {key}: {value} → {after['protect'].get(key)}")
    for key, value in before["locked"].items():
        if after["locked"].get(key) != value:
            fails.append(f"khoá ô {key}: {value} → {after['locked'].get(key)}")
    if before["cvss_state"] != after["cvss_state"]:
        fails.append(f"_CVSS: {before['cvss_state']} → {after['cvss_state']}")
    return fails


# ---------------------------------------------------------------- write
def write_file(path: Path, groups: dict[str, dict]) -> tuple[int, int, list[str]]:
    """Ghi 1 file; trả (số nhóm cập nhật, số dòng chi tiết, danh sách lỗi)."""
    backup = path.with_suffix(path.suffix + ".tmpbak")
    shutil.copy2(path, backup)
    try:
        wb = load_workbook(str(path), data_only=False)
        before = snapshot(wb)

        name = GROUPS_SHEET if GROUPS_SHEET in wb.sheetnames else (
            GROUPS_SHEET_OLD if GROUPS_SHEET_OLD in wb.sheetnames else "")
        if not name:
            return 0, 0, [f"{path.name}: thiếu sheet '{GROUPS_SHEET}'"]
        ws = wb[name]
        hdr = header_map(ws)
        c_code = hdr.get(GROUP_COLS["code"])
        c_title = hdr.get(GROUP_COLS["title"])
        c_sol = hdr.get(GROUP_COLS["solutions"])
        c_impact = hdr.get(GROUP_COLS["impact"])
        if not all((c_code, c_title, c_sol, c_impact)):
            return 0, 0, [f"{path.name}: thiếu cột bắt buộc (Mã nhóm/Nguyên nhân gốc/"
                          f"Khuyến nghị khắc phục/Ảnh hưởng)"]

        seen: set[str] = set()
        for row in range(HDR_ROW + 1, ws.max_row + 1):
            code = clean(ws.cell(row, c_code).value)
            if not code or code not in groups:
                continue
            item = groups[code]
            for col, field in ((c_title, "title"), (c_sol, "solutions"), (c_impact, "impact")):
                value = clean(item.get(field))
                if value:
                    ws.cell(row, col).value = value[:MAX_CELL]
            autofit_row(ws, row, size=10, ncols=max(len(hdr), 1), cap=50)
            seen.add(code)

        detail_rows = 0
        if DETAIL_SHEET in wb.sheetnames:
            ws3 = wb[DETAIL_SHEET]
            hdr3 = header_map(ws3)
            c3_code = hdr3.get(DETAIL_COLS["code"])
            c3_title = hdr3.get(DETAIL_COLS["title"])
            if c3_code and c3_title:
                for row in range(HDR_ROW + 1, ws3.max_row + 1):
                    code = clean(ws3.cell(row, c3_code).value)
                    if not code or code not in groups:
                        continue
                    title = clean(groups[code].get("title"))
                    if title:
                        ws3.cell(row, c3_title).value = title[:MAX_CELL]
                        autofit_row(ws3, row, size=9, ncols=max(len(hdr3), 1), cap=50)
                    detail_rows += 1

        wb.calculation.fullCalcOnLoad = True
        tmp = path.with_suffix(path.suffix + ".tmp")
        wb.save(str(tmp))
        wb.close()
        os.replace(tmp, path)

        wb2 = load_workbook(str(path), data_only=False)
        after = snapshot(wb2)
        wb2.close()
        fails = compare(before, after)
        if fails:
            raise RuntimeError("; ".join(fails))
        return len(seen), detail_rows, []
    except Exception as exc:
        shutil.copy2(backup, path)
        return 0, 0, [f"{path.name}: {exc} — đã khôi phục bản gốc"]
    finally:
        backup.unlink(missing_ok=True)


# ---------------------------------------------------------------- learn
def _has_dynamic(text: str) -> bool:
    return bool(cves_in(text) or kbs_in(text) or usns_in(text) or private_ips(text))


def learn(cache_path: Path, groups: dict[str, dict], llm_codes: set[str]) -> tuple[int, int]:
    """Lưu nhóm mới vào cache — chỉ khung tổng quát, chặn dữ liệu khách hàng."""
    cache = load_json(cache_path, default=None)
    if not cache:
        return 0, 0
    entries = cache.setdefault("entries", {})
    aliases = cache.setdefault("product_aliases", {})
    added = skipped = 0
    for code in sorted(llm_codes):
        item = groups.get(code)
        if not item:
            continue
        title = clean(item.get("title"))
        desc = clean(item.get("description"))
        impact = clean(item.get("impact"))
        sol = clean(item.get("solutions"))
        if not (title and desc and impact and sol):
            skipped += 1
            continue
        blob = " ".join((title, desc, impact, sol))
        if _has_dynamic(blob) or re.search(r"_VA\b|xlsx|Khách hàng|hostname", blob, re.I):
            skipped += 1
            continue
        product = clean(item.get("product")) or title.split("–")[0].strip()
        action = clean(item.get("action")) or "Specific"
        canonical = resolve_product(product, aliases) or product
        variant = ""
        if item.get("is_eol") or re.search(r"hết vòng đời|\bEoL\b", title, re.I):
            variant = "eol"
        key = f"{canonical}||{action}||{variant}" if variant else f"{canonical}||{action}"
        if key in entries:
            skipped += 1
            continue
        entries[key] = {
            "title_vi": title,
            "description_vi": desc,
            "impact_vi": impact,
            "solution_vi": sol,
            "verified": True,
            "learned_at": datetime.now().isoformat(timespec="seconds"),
        }
        aliases.setdefault(canonical, [])
        if product != canonical and not re.search(r"\d", product):
            if product not in aliases[canonical]:
                aliases[canonical].append(product)
        added += 1
    if added:
        cache["entries"] = dict(sorted(entries.items()))
        cache.setdefault("_meta", {})["updated_at"] = datetime.now().isoformat(timespec="seconds")
        cache["_meta"]["entries"] = len(cache["entries"])
        dump_json(cache_path, cache)
    return added, skipped


def update_manifest(system_dir: Path, payload: dict) -> Path | None:
    """Cập nhật `manifest.json` (ở `system_dir` hoặc thư mục cha `work/`): va_groups_vi=true + stage 'va_enrich'."""
    base = Path(system_dir)
    path = base / "manifest.json"
    if not path.exists() and (base.parent / "manifest.json").exists():
        path = base.parent / "manifest.json"
    if not path.exists():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        print(f"  [WARN] manifest.json lỗi: {exc}")
        return None
    if not isinstance(data, dict):
        return None
    stages = list(data.get("stages_done") or [])
    for stage in ("va_enrich",):
        if stage not in stages:
            stages.append(stage)
    data["stages_done"] = stages
    data["va_groups_vi"] = True
    data["va_groups"] = len(payload.get("groups") or {})
    data["updated_at"] = datetime.now().isoformat(timespec="seconds")
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return path


# ---------------------------------------------------------------- main
def main() -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(description="Ghi nội dung Việt hoá vào các file *_VA.xlsx.")
    ap.add_argument("--system-dir", required=True)
    ap.add_argument("--cached", default="catalog/va_cached.json")
    ap.add_argument("--enriched", default="catalog/va_enriched.json")
    ap.add_argument("--out-json", default="", help="Mặc định <system-dir>/va_groups_vi.json")
    ap.add_argument("--learn", action="store_true", help="Lưu nhóm mới vào va_glossary_cache.json.")
    ap.add_argument("--cache", default="assets/va_glossary_cache.json")
    ap.add_argument("--overrides-out", default="", help="Xuất đề xuất overrides cho ncs_config.json.")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    base = Path(args.system_dir)
    files = find_va_files(base)
    if not files:
        print(f"[ERR] không thấy *_VA.xlsx trong {base}")
        return 2

    cached_data = load_json(args.cached, default={}) or {}
    enriched_data = load_json(args.enriched, default={}) or {}
    if not cached_data and not enriched_data:
        print(f"[ERR] không có dữ liệu: {args.cached} và {args.enriched} đều trống.")
        return 2

    cached = cached_data.get("groups") or []
    enriched = enriched_data.get("groups") or []
    groups, warns = merge_groups(cached, enriched)
    if not groups:
        print("[ERR] không có nhóm nào để ghi.")
        return 2
    for w in warns:
        print(f"  [WARN] {w}")

    system = cached_data.get("system") or enriched_data.get("system") or base.name
    out_json = Path(args.out_json) if args.out_json else base / "va_groups_vi.json"

    if args.dry_run:
        print(f"[DRY-RUN] sẽ ghi {len(groups)} nhóm vào {len(files)} file · {out_json}")
        return 0

    total_groups = total_detail = 0
    errors: list[str] = []
    for path in files:
        n_groups, n_detail, fails = write_file(path, groups)
        total_groups += n_groups
        total_detail += n_detail
        errors.extend(fails)
        print(f"      {path.parent.name}: {n_groups} nhóm · {n_detail} dòng chi tiết")

    if errors:
        for err in errors:
            print(f"  [FAIL] {err}")
        return 1

    payload = {
        "schema": 1,
        "system": system,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "source_files": len(files),
        "groups": {code: {
            "title": clean(item.get("title")),
            "description": clean(item.get("description")),
            "impact": clean(item.get("impact")),
            "solutions": clean(item.get("solutions")),
            "product": clean(item.get("product")),
            "action": clean(item.get("action")),
            "severity": item.get("severity", ""),
            "cvss_max": item.get("cvss_max"),
            "n_hosts": item.get("n_hosts", 0),
            "source": item.get("source", ""),
        } for code, item in sorted(groups.items())},
    }
    dump_json(out_json, payload)
    manifest = update_manifest(base, payload)
    if manifest:
        print(f"      manifest: {manifest}  (va_groups_vi=true)")

    overrides = [ov for item in enriched for ov in (item.get("overrides") or []) if ov]
    if args.overrides_out and overrides:
        dump_json(args.overrides_out, {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "note": "Đề xuất — chỉ áp vào Assets/config/ncs_config.json sau khi người dùng xác nhận.",
            "by_plugin_id": {str(ov.get("plugin_id")): {
                "product": ov.get("product", ""), "action": ov.get("action", "")}
                for ov in overrides if ov.get("plugin_id")},
        })
        print(f"      Overrides đề xuất: {len(overrides)} → {args.overrides_out}")

    added = skipped = 0
    if args.learn:
        llm_codes = {g["code"] for g in enriched if g.get("code")}
        added, skipped = learn(Path(args.cache), groups, llm_codes)
        print(f"      Học cache: +{added} mục · bỏ qua {skipped} (đã có hoặc chứa dữ liệu động)")

    print(f"[OK] {len(files)} file · {len(groups)} nhóm · {total_groups} lượt ghi sheet nhóm · "
          f"{total_detail} dòng chi tiết")
    print(f"     JSON cho bước 2: {out_json}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
