#!/usr/bin/env python3
"""BƯỚC 1 — Đọc .nessus → xuất Excel (VA / Audit / Master) để review.

Chạy không tham số để chọn hệ thống bằng menu:

    python parse_nessus.py

Hoặc chỉ định trực tiếp (dùng cho CI / chạy hàng loạt):

    python parse_nessus.py --all
    python parse_nessus.py --system DEMO_SYSTEM
    python parse_nessus.py --nessus "Evidence/.nessus/DEMO_SYSTEM" --name DEMO

Đầu ra:  outputs/<TenHeThong>/<Hostname>-<IP>/<Hostname>-<IP>_{VA,Audit}.xlsx
         outputs/<TenHeThong>/<TenHeThong>_Master.xlsx
         (nếu thư mục đã tồn tại → tự tạo <TenHeThong>_v2, _v3, …)
"""
from __future__ import annotations

import argparse
import sys
import warnings
from dataclasses import replace
from pathlib import Path

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from src import config, pipeline  # noqa: E402
from src.menu import select  # noqa: E402


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="parse_nessus.py",
        description="Đọc .nessus + checklist → VA/Audit/Master xlsx (bước 1/2).",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    p.add_argument("--inputs", default=str(pipeline.INPUTS), metavar="DIR",
                   help="Thư mục dữ liệu vào (mặc định inputs/).")
    p.add_argument("--out", default=str(pipeline.OUTPUTS), metavar="DIR",
                   help="Thư mục xuất (mặc định outputs/).")
    p.add_argument("--nessus", action="append", metavar="PATH",
                   help="File/thư mục .nessus cụ thể (bỏ qua menu).")
    p.add_argument("--name", metavar="NAME", help="Tên hệ thống khi dùng --nessus.")
    p.add_argument("--system", metavar="NAME", help="Tên hệ thống cần xử lý (bỏ qua menu).")
    p.add_argument("--all", action="store_true", help="Xử lý mọi hệ thống, không hỏi.")
    p.add_argument("--checklist", metavar="XLSX",
                   help="Checklist cụ thể (mặc định: tự dò inputs/<DuAn>/Checklist*.xlsx).")
    p.add_argument("--master", metavar="XLSX",
                   help="Master cụ thể (mặc định: tự dò inputs/<DuAn>/Master*.xlsx).")
    p.add_argument("--config", default=str(pipeline.DEFAULT_CONFIG), metavar="JSON")
    p.add_argument("--assets", metavar="XLSX", help="Excel/JSON phụ trợ điền thông tin tài sản.")
    p.add_argument("--zones", metavar="JSON", help='{"192.0.2.10": "DMZ"}')
    p.add_argument("--zone-default", default="", metavar="ZONE")
    p.add_argument("--date", metavar="DD/MM/YYYY")
    p.add_argument("--customer", metavar="TEXT")
    p.add_argument("--system-name", metavar="TEXT", help="Tên hệ thống trong báo cáo.")
    p.add_argument("--period", metavar="TEXT")
    p.add_argument("--staff", metavar="TEXT")
    p.add_argument("--qa-only", action="store_true", help="Chỉ in đối soát, không ghi file.")
    p.add_argument("--init", action="store_true",
                   help="Chỉ tạo inputs/, outputs/, Masked/, Restored/ kèm hướng dẫn rồi thoát.")
    p.add_argument("--overwrite", action="store_true",
                   help="Ghi vào outputs/<name> kể cả khi đã tồn tại (không tạo _v2).")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    config.load(args.config)
    config.apply()
    for w in config.WARNED:
        print(f"[WARN] config: {w}")

    if args.init:
        ins, outs = pipeline.ensure_dirs(args.inputs, args.out)
        masked = ins.parent / "Masked"
        masked.mkdir(parents=True, exist_ok=True)
        restored = ins.parent / "Restored"
        restored.mkdir(parents=True, exist_ok=True)
        restored_readme = restored / "README.md"
        if not restored_readme.exists():
            restored_readme.write_text(
                "# Restored/\n\n"
                "Thư mục chứa bản khôi phục dữ liệu thật từ `sanitize.py restore`.\n"
                "**KHÔNG** đưa thư mục này cho AI / Agent CLI (đã bị chặn trong "
                "`.gitignore`, `.claudeignore`, `.geminiignore`, `.cursorignore`).\n",
                encoding="utf-8",
            )
        print(f"[OK] dữ liệu vào : {ins}")
        print(f"[OK] sản phẩm ra : {outs}")
        print(f"[OK] bản đã mask : {masked}")
        print(f"[OK] bản khôi phục: {restored}")
        print(f"     1. tạo thư mục dự án: {ins / '<DuAn>'}")
        print("     2. bỏ file .nessus vào đó")
        print("     3. chạy: python parse_nessus.py")
        print(f"     (hướng dẫn chi tiết: {ins / 'README.md'})")
        return 0

    opts = pipeline.Options(
        config_path=Path(args.config), zones=args.zones, assets=args.assets,
        zone_default=args.zone_default, customer=args.customer or "",
        system=args.system_name or "", period=args.period or "",
        staff=args.staff or "", date=args.date or "")

    if args.nessus:
        name = args.name or Path(args.nessus[0]).stem
        picked = [pipeline.System(name, [Path(x) for x in args.nessus])]
    else:
        pipeline.ensure_dirs(args.inputs, args.out)
        found = pipeline.discover(Path(args.inputs))
        if not found:
            print(f"[ERR] không thấy .nessus nào trong {args.inputs}")
            print("      Cần bố trí: inputs/<DuAn>/*.nessus")
            print("      (xem inputs/README.md vừa tạo)")
            return 2
        if args.all:
            picked = found
        elif args.system:
            picked = [s for s in found if s.name == args.system]
            if not picked:
                print(f"[ERR] không có hệ thống '{args.system}'. Có: "
                      + ", ".join(s.name for s in found))
                return 2
        else:
            picked = select(found, "HỆ THỐNG CẦN XỬ LÝ")
            if not picked:
                print("Không chọn gì — thoát.")
                return 0

    base_out = Path(args.out)
    rc = 0
    for sysobj in picked:
        print(f"\n{'=' * 70}\n### {sysobj.name}\n{'=' * 70}")
        out_dir = (base_out / sysobj.name if args.overwrite
                   else pipeline.next_output_dir(base_out, sysobj.name))
        # Checklist/Master: CLI > manifest cũ > inputs/<DuAn>/ > inputs/ dùng chung > mặc định
        prev = pipeline.read_manifest(out_dir)
        ck_path, ck_src = pipeline.resolve_checklist(args.checklist, args.inputs,
                                                     sysobj.name, prev, sysobj.paths)
        ms_path, ms_src = pipeline.resolve_master(args.master, args.inputs,
                                                  sysobj.name, prev, sysobj.paths)
        print(f"[INFO] dùng checklist: {ck_path}  ({ck_src})")
        print(f"[INFO] dùng master   : {ms_path}  ({ms_src})")
        opts = replace(opts, checklist=ck_path, master=ms_path)
        try:
            ctx = pipeline.load_system(sysobj, opts, out_dir)
        except Exception as exc:
            print(f"[ERR] {sysobj.name}: {exc}")
            rc = 1
            continue
        pipeline.print_recon(ctx, opts)

        if args.qa_only:
            rc |= pipeline.print_qa(ctx, opts)
            continue

        xlsx_dir = out_dir / "xlsx"
        xlsx_dir.mkdir(parents=True, exist_ok=True)
        outputs = pipeline.write_workbooks(ctx, xlsx_dir, opts)
        manifest = pipeline.write_manifest(ctx, out_dir, sysobj.paths, outputs, opts)
        print(f"[INFO] manifest: {manifest}")
        print(f"\nXong: {out_dir}")
        print("Bước tiếp theo: mở Excel, chỉnh dropdown CVSS/Exposure + cột 'Ảnh hưởng', "
              "Ctrl+S rồi chạy generate_report.py")
        rc |= pipeline.print_qa(ctx, opts)
    return rc


if __name__ == "__main__":
    print("[TIP] Có thể dùng lệnh gọn mới: python ncs.py parse <DuAn>")
    raise SystemExit(main())

