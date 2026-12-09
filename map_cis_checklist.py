"""Gắn Tech_Key/Policy_Key vào Checklist gốc và map sang CIS ID của đời OS dự án.

Ví dụ
-----
    # 1 lần cho Checklist gốc: sinh 2 cột ẩn Tech_Key / Policy_Key
    python map_cis_checklist.py --seed

    # Map cho dự án cụ thể (đọc .audit / .nessus / CIS .xlsx)
    python map_cis_checklist.py --source Assets/portal_audits/Windows/CIS_..._L1_MS.audit

    # Duyệt xong → lưu vào cache để lần sau khớp 100%
    python map_cis_checklist.py --learn Checklist_Mapped.xlsx

Màu trạng thái: xanh = chắc chắn (cache/CIS ID/Tech_Key/Policy_Key),
vàng nhạt = gợi ý fuzzy cần duyệt, vàng đậm = Manual (không bịa mã).
"""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from src import audit_src, checklist as ck_mod, cis_map, cis_workbook, pipeline  # noqa: E402


def _say(msg: str = "") -> None:
    print(msg)


def _load_catalog(source: str | Path):
    cat = audit_src.load_source(str(source))
    if not cat.items:
        _say(f"[WARN] Không đọc được CIS item nào từ: {source}")
        _say("       (MSCT/DISA baseline không có số mục CIS → bỏ qua, không phải lỗi)")
    return cat


def cmd_seed(args) -> int:
    """Gắn 2 cột ẩn Policy_Key / Tech_Key vào Checklist gốc."""
    src = Path(args.checklist)
    out = Path(args.out) if args.out else src.with_name(f"{src.stem}_Seeded.xlsx")
    if out.resolve() == src.resolve():
        _say("[ERR] --out trùng file nguồn; chọn tên khác để không ghi đè.")
        return 2

    wb = cis_workbook.open_book(src)
    sheets = cis_workbook.find_sheets(wb)
    if not sheets:
        _say("[ERR] Không tìm thấy sheet nào có cột 'Mã kiểm tra' hoặc 'CIS ID'.")
        return 2

    total = 0
    for sh in sheets:
        cis_workbook.ensure_columns(sh, cis_workbook.SEED_COLS, cis_workbook.HIDDEN_COLS)
        rows = cis_workbook.read_rows(sh)
        for row in rows:
            policy, tech = cis_map.seed_keys(row)
            cis_workbook.write_cell(sh, row.row, "policy_key", policy, size=9)
            cis_workbook.write_cell(sh, row.row, "tech_key", tech, size=9)
            total += 1
        _say(f"  {sh.name}: {len(rows)} dòng · đã gắn Policy_Key + Tech_Key")

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    _say(f"\nXong: {out}  ({total} dòng, 2 cột ẩn)")
    return 0


def _sheet_out_name(src: Path) -> Path:
    return src.with_name(f"{src.stem}_Mapped.xlsx")


def cmd_map(args) -> int:
    """Map Checklist → CIS ID của benchmark trong --source."""
    src = Path(args.checklist)
    out = Path(args.out) if args.out else _sheet_out_name(src)
    if out.resolve() == src.resolve():
        _say("[ERR] --out trùng file nguồn; chọn tên khác.")
        return 2

    cat = _load_catalog(args.source)
    if not cat.items:
        return 3
    label = cis_workbook.bench_label(cat)
    _say(f"Catalog: {len(cat.items)} CIS item · {label or 'không rõ benchmark'} "
         f"· chuẩn {cat.standard or '?'}")

    cache = cis_map.Cache(Path(args.cache) if args.cache else cis_map.CACHE_PATH).load()
    matcher = cis_map.Matcher(cat, cache)

    wb = cis_workbook.open_book(src)
    sheets = cis_workbook.find_sheets(wb)
    if not sheets:
        _say("[ERR] Không tìm thấy sheet checklist nào.")
        return 2

    tiers = Counter()
    per_sheet: dict[str, Counter] = {}
    manual_rows: list[tuple[str, str, str]] = []
    mapped_ids: set[str] = set()
    total = 0
    skipped: list[str] = []
    cat_fam = ck_mod.detect_family(cat.benchmark_name, cat.benchmark_version)

    for sh in sheets:
        sheet_fam = ck_mod.detect_family(sh.name)
        if cat_fam != "OTHER" and sheet_fam != "OTHER" and sheet_fam != cat_fam:
            skipped.append(f"{sh.name} ({sheet_fam}) != benchmark ({cat_fam})")
            continue
        cis_workbook.ensure_columns(sh, cis_workbook.MAP_COLS, cis_workbook.HIDDEN_COLS)
        rows = cis_workbook.read_rows(sh)
        cnt = Counter()
        for row in rows:
            got = matcher.match(row)
            cis_workbook.write_cell(sh, row.row, "cis_id", got.cis_ids or "", got.fill)
            cis_workbook.write_cell(sh, row.row, "cis_level", got.level, got.fill)
            cis_workbook.write_cell(sh, row.row, "form", got.form, got.fill)
            cis_workbook.write_cell(sh, row.row, "status", got.status, got.fill)
            cis_workbook.write_cell(sh, row.row, "policy_key",
                                    got.policy_key or row.policy_key, size=9)
            cis_workbook.write_cell(sh, row.row, "tech_key",
                                    got.tech_key or row.tech_key, size=9)
            tiers[got.tier] += 1
            cnt[got.tier] += 1
            total += 1
            for cid in (got.cis_ids or "").replace(",", ";").split(";"):
                cid = cid.strip()
                if cid:
                    mapped_ids.add(cid)
            if got.tier == 4:
                manual_rows.append((sh.name, row.code or f"dòng {row.row}", row.title))
        per_sheet[sh.name] = cnt

    cis_workbook.write_version(wb, label)
    cis_workbook.add_catalog_sheet(wb, cat, mapped_ids)

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    _report(tiers, total, per_sheet, manual_rows, out, label)
    for item in skipped:
        _say(f"  [BO QUA] {item} - khac ho HDH")
    return 0


def _report(tiers: Counter, total: int, per_sheet: dict, manual: list, out: Path,
            label: str) -> None:
    _say("")
    _say(f"Kết quả mapping ({total} dòng) — {label or 'benchmark ?'}:")
    for tier in (0, 1, 2, 3, 4):
        n = tiers.get(tier, 0)
        if not n:
            continue
        pct = n * 100.0 / total if total else 0
        _say(f"  T{tier}  {cis_map.TIER_LABEL[tier]:<28} {n:>4}  ({pct:.0f}%)")
    auto = sum(tiers.get(t, 0) for t in (0, 1, 2))
    _say(f"  → Tự động khớp: {auto}/{total} "
         f"({auto * 100.0 / total if total else 0:.1f}%) · cần duyệt: {tiers.get(3, 0)}"
         f" · Manual: {tiers.get(4, 0)}")
    for name, cnt in per_sheet.items():
        bits = ", ".join(f"T{t}:{cnt[t]}" for t in (0, 1, 2, 3, 4) if cnt.get(t))
        _say(f"  · {name}: {bits}")
    if manual:
        _say("\n  Dòng Manual (cần chọn CIS ID tay — script KHÔNG bịa mã):")
        for name, code, title in manual[:40]:
            _say(f"    {name:<28} {code:<14} {title[:60]}")
        if len(manual) > 40:
            _say(f"    … và {len(manual) - 40} dòng nữa")
    _say(f"\nXong: {out}")
    _say("Mở file, rà các dòng vàng, sửa CIS ID nếu cần rồi chạy --learn để lần sau khớp 100%.")


def cmd_learn(args) -> int:
    """Lưu các dòng đã duyệt vào cache cis_mapping_cache.json."""
    path = Path(args.learn)
    if not path.exists():
        _say(f"[ERR] Không thấy file: {path}")
        return 2
    rows, bench = cis_workbook.read_mapped(path)
    if not rows:
        _say("[ERR] Không có dòng nào có CIS ID để học.")
        return 3
    if not bench:
        _say("[WARN] Không đọc được 'Phiên bản CIS' trong sheet Thông tin chung.")
        bench = path.stem
    key = cis_map.norm_text(bench)

    cache = cis_map.Cache(Path(args.cache) if args.cache else cis_map.CACHE_PATH).load()
    n = 0
    for _sheet, row, rec in rows:
        if not row.code:
            continue
        status = rec.get("status", "")
        if not (status.startswith("✓") or status.startswith("⚠")):
            continue
        cache.put(key, row.code, {
            "cis_ids": rec["cis_ids"], "level": rec.get("level", ""),
            "form": rec.get("form", "Automated"),
            "policy_key": rec.get("policy_key", ""),
            "tech_key": rec.get("tech_key", ""),
        })
        n += 1
    saved = cache.save()
    _say(f"Đã học {n} dòng → {saved}")
    _say(f"  khóa benchmark: {key}")
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        description="Gắn Tech_Key/Policy_Key và map Checklist tiếng Việt → CIS ID đa phiên bản.",
        epilog=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--checklist", default=str(pipeline.default_checklist()[0]),
                   help="Checklist gốc (mặc định Assets/Checklist_Danh_gia_Goc.xlsx)")
    p.add_argument("--source", help="File/thư mục .audit | .nessus | CIS .xlsx")
    p.add_argument("--out", help="File xuất (mặc định <tên>_Seeded.xlsx / <tên>_Mapped.xlsx)")
    p.add_argument("--cache", help="File cache JSON (mặc định Assets/config/cis_mapping_cache.json)")
    p.add_argument("--seed", action="store_true", help="Chỉ gắn Policy_Key + Tech_Key")
    p.add_argument("--learn", metavar="MAPPED_XLSX",
                   help="Học từ file Checklist_Mapped đã duyệt → ghi cache")
    args = p.parse_args(argv)

    if args.learn:
        return cmd_learn(args)
    if args.seed:
        return cmd_seed(args)
    if not args.source:
        p.error("cần --source khi map (hoặc dùng --seed / --learn)")
    return cmd_map(args)


if __name__ == "__main__":
    print("[TIP] Có thể dùng lệnh gọn mới: python ncs.py cis <seed|map|learn>")
    raise SystemExit(main())
