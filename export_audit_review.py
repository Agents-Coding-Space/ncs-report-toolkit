#!/usr/bin/env python3
"""Trích xuất & nhập ngược các tiêu chí Audit cần review thủ công (*_Audit_Review.xlsx).

Cách dùng:
    python export_audit_review.py
    python export_audit_review.py --system DEMO
    python export_audit_review.py --all
    python export_audit_review.py --system DEMO --include-failed
    python export_audit_review.py --apply outputs/DEMO/DEMO_Audit_Review.xlsx
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from src import audit_review, pipeline, sanitizer  # noqa: E402
from src.menu import select  # noqa: E402


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="export_audit_review.py",
        description="Xuất file Excel tổng hợp các tiêu chí Audit cần review thủ công và nhập ngược kết quả.",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    p.add_argument("--dir", default=str(pipeline.OUTPUTS), metavar="DIR",
                   help="Thư mục gốc outputs/ chứa dữ liệu dự án (mặc định outputs/).")
    p.add_argument("--system", metavar="NAME", help="Tên dự án cần xuất file review.")
    p.add_argument("--all", action="store_true", help="Xuất cho mọi dự án, không hỏi.")
    p.add_argument("--out", metavar="XLSX", help="Đường dẫn file *_Audit_Review.xlsx xuất ra.")
    p.add_argument("--include-failed", action="store_true",
                   help="Gồm cả mục 'Không đạt' bên cạnh Cần kiểm tra thủ công / Lỗi / Chưa đánh giá.")
    p.add_argument("--apply", metavar="REVIEW_XLSX",
                   help="Nhập ngược kết quả từ file *_Audit_Review.xlsx về từng *_Audit.xlsx.")
    p.add_argument("--no-unmask", action="store_true",
                   help="Tắt tự động giải mã token ẩn danh khi --apply.")
    p.add_argument("--map", metavar="JSON",
                   help="File secret_map.json dùng giải mã tại chỗ (mặc định tự dò Masked/.maps/).")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    if args.apply:
        sys_dir = (Path(args.dir) / args.system) if args.system else None
        sanitizer.auto_unmask_xlsx(
            args.apply, map_arg=args.map, no_unmask=args.no_unmask, root=ROOT,
        )
        res = audit_review.apply_review(args.apply, sys_dir=sys_dir)
        print(f"[OK] Đã cập nhật {res['rows']} dòng trên {res['files']} file *_Audit.xlsx "
              f"(Gộp: {res['grouped_applied']}, Chi tiết ưu tiên: {res['detail_overrides']})")
        print(f"Bước tiếp theo: python generate_report.py --system {res['system']}")
        return 0

    found = audit_review.find_audit_systems(args.dir)
    if not found:
        print(f"[ERR] Không thấy file *_Audit.xlsx nào trong {args.dir}")
        return 2

    if args.all:
        targets = found
    elif args.system:
        if args.system not in found:
            print(f"[ERR] Không có dự án '{args.system}' trong {args.dir}. Có: " + ", ".join(found))
            return 2
        targets = {args.system: found[args.system]}
    else:
        picked = select(list(found), "DỰ ÁN CẦN XUẤT FILE REVIEW AUDIT")
        if not picked:
            print("Không chọn gì — thoát.")
            return 0
        targets = {name: found[name] for name in picked}

    for name, sdir in targets.items():
        out_p = args.out if (args.out and len(targets) == 1) else None
        res = audit_review.export_review(sdir, out_path=out_p, include_failed=args.include_failed)
        print(f"[OK] {name}: {res['detail_rows']} dòng cần review ({res['grouped_rows']} tiêu chí gộp, "
              f"{res['hosts']} máy) → {res['path']}")
    return 0


if __name__ == "__main__":
    print("[TIP] Có thể dùng lệnh gọn mới: python ncs.py review <DuAn>")
    raise SystemExit(main())
