#!/usr/bin/env python3
"""BƯỚC 2 — Đọc Excel đã review → đồng bộ Master → xuất báo cáo DOCX/PDF.

Chạy không tham số để chọn hệ thống bằng menu:

    python generate_report.py

Hoặc chỉ định trực tiếp:

    python generate_report.py --all
    python generate_report.py --system 1.DEMO_SYSTEM
    python generate_report.py --va "outputs/X/xlsx/X_VA.xlsx" --no-pdf

Trước khi chạy: mở <TenHeThong>_VA.xlsx, chỉnh dropdown CVSS/Exposure, nhập cột
"Ảnh hưởng" rồi Ctrl+S (để Excel lưu giá trị công thức đã tính).
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from ncs import config, pipeline  # noqa: E402
from ncs.menu import select  # noqa: E402


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="generate_report.py",
        description="Đọc _VA.xlsx đã review → Master + DOCX/PDF (bước 2/2).",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    p.add_argument("--out", default=str(pipeline.OUTPUTS), metavar="DIR",
                   help="Thư mục chứa kết quả parse (mặc định outputs/).")
    p.add_argument("--va", action="append", metavar="XLSX",
                   help="File _VA.xlsx cụ thể (bỏ qua menu).")
    p.add_argument("--nessus", action="append", metavar="PATH",
                   help="Nguồn .nessus (file/thư mục) cho hệ thống đang xuất — "
                        "dùng khi nguồn không nằm trong inputs/ hay Evidence/.nessus/.")
    p.add_argument("--system", metavar="NAME", help="Tên hệ thống cần xuất báo cáo.")
    p.add_argument("--all", action="store_true", help="Xuất mọi hệ thống, không hỏi.")
    p.add_argument("--checklist", default=str(pipeline.DEFAULT_CHECKLIST), metavar="XLSX")
    p.add_argument("--master", default=str(pipeline.DEFAULT_MASTER), metavar="XLSX")
    p.add_argument("--template", default=str(pipeline.DEFAULT_TEMPLATE), metavar="DOCX")
    p.add_argument("--config", default=str(pipeline.DEFAULT_CONFIG), metavar="JSON")
    p.add_argument("--assets", metavar="XLSX")
    p.add_argument("--zones", metavar="JSON")
    p.add_argument("--zone-default", default="", metavar="ZONE")
    p.add_argument("--date", metavar="DD/MM/YYYY")
    p.add_argument("--customer", metavar="TEXT")
    p.add_argument("--system-name", metavar="TEXT")
    p.add_argument("--period", metavar="TEXT")
    p.add_argument("--staff", metavar="TEXT")
    p.add_argument("--no-pdf", action="store_true", help="Không xuất PDF.")
    p.add_argument("--no-master", action="store_true", help="Không đồng bộ lại Master.")
    return p


def find_va_files(base: Path) -> list[Path]:
    return sorted(base.glob("*/xlsx/*_VA.xlsx"))


def find_source(name: str) -> list[Path]:
    """Tìm .nessus nguồn theo tên hệ thống (bỏ hậu tố _v2, _v3)."""
    base = re.sub(r"_v\d+$", "", name)
    for root in (pipeline.INPUTS, pipeline.INPUTS_LEGACY):
        for cand in (root / name, root / base):
            if cand.is_dir():
                files = sorted(cand.rglob("*.nessus"))
                if files:
                    return files
        f = root / f"{base}.nessus"
        if f.exists():
            return [f]
    return []


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    config.load(args.config)
    config.apply()
    for w in config.WARNED:
        print(f"[WARN] config: {w}")

    opts = pipeline.Options(
        checklist=Path(args.checklist), master=Path(args.master),
        template=Path(args.template), config_path=Path(args.config),
        zones=args.zones, assets=args.assets, zone_default=args.zone_default,
        customer=args.customer or "", system=args.system_name or "",
        period=args.period or "", staff=args.staff or "", date=args.date or "")

    if args.va:
        vas = [Path(v) for v in args.va]
    else:
        vas = find_va_files(Path(args.out))
        if not vas:
            print(f"[ERR] không thấy file *_VA.xlsx trong {args.out}/*/xlsx/ — "
                  f"chạy parse_nessus.py trước.")
            return 2
        if not (args.all or args.system):
            vas = select(vas, "HỆ THỐNG CẦN XUẤT BÁO CÁO")
            if not vas:
                print("Không chọn gì — thoát.")
                return 0
        elif args.system:
            vas = [v for v in vas if v.stem == f"{args.system}_VA"
                   or v.parent.parent.name == args.system]
            if not vas:
                print(f"[ERR] không có {args.system}_VA.xlsx trong {args.out}")
                return 2

    rc = 0
    for va_path in vas:
        name = va_path.stem[:-3] if va_path.stem.endswith("_VA") else va_path.stem
        out_dir = va_path.parent.parent
        print(f"\n{'=' * 70}\n### {name}  ({va_path})\n{'=' * 70}")

        paths = find_source(name)
        if not paths and args.nessus:
            paths = [p for raw in args.nessus for p in
                     (sorted(Path(raw).rglob("*.nessus")) if Path(raw).is_dir()
                      else [Path(raw)] if Path(raw).exists() else [])]
        if not paths:
            print(f"[ERR] không tìm thấy .nessus nguồn cho '{name}' trong "
                  f"{pipeline.INPUTS} / {pipeline.INPUTS_LEGACY}")
            rc = 1
            continue

        try:
            ctx = pipeline.load_system(pipeline.System(name, paths), opts, out_dir)
        except Exception as exc:
            print(f"[ERR] {name}: {exc}")
            rc = 1
            continue

        for w in pipeline.apply_va_edits(ctx, va_path):
            print(f"  [WARN] {w}")

        if not args.no_master:
            print("[1/3] Đồng bộ Master …")
            from ncs import build_master
            res = build_master.build(ctx, va_path.parent / f"{name}_Master.xlsx",
                                     template=Path(args.master))
            print(f"      {res['path']}")

        pipeline.write_report(ctx, out_dir, opts, no_pdf=args.no_pdf)
        print(f"\nXong: {out_dir}")
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
