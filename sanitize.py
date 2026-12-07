#!/usr/bin/env python3
"""Công cụ ẩn danh dữ liệu 2 chiều hoàn toàn offline (Mask / Restore / Check).

Chạy không tham số để mở menu tương tác:

    python sanitize.py

Hoặc dùng trực tiếp qua CLI:

    python sanitize.py mask <file_hoac_thu_muc> [--out <dir>] [--map <secret_map.json>] [--master <Master.xlsx>] [--keywords "TenKH,DuAn,SoHD"]
    python sanitize.py restore <file_hoac_thu_muc_da_mask> --map <secret_map.json> [--out <dir>]
    python sanitize.py check <file_hoac_thu_muc_da_mask> --map <secret_map.json>
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from src import sanitizer  # noqa: E402


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="sanitize.py",
        description="Ẩn danh / khôi phục dữ liệu 2 chiều hoàn toàn offline cho Web AI & Agent CLI.",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = p.add_subparsers(dest="cmd")

    pm = sub.add_parser("mask", help="Ẩn danh file hoặc thư mục và sinh bảng ánh xạ bí mật.")
    pm.add_argument("target", help="File hoặc thư mục nguồn cần ẩn danh.")
    pm.add_argument("--out", help="Thư mục/file đích (mặc định sanitized/<ten_goc>/).")
    pm.add_argument("--map", help="File JSON ánh xạ (mặc định sanitized/.maps/<ten_goc>_secret_map.json).")
    pm.add_argument("--master", help="Đường dẫn Master.xlsx để ưu tiên seed thông tin khách hàng/tài sản.")
    pm.add_argument("--keywords", default="", help="Các từ khoá nhạy cảm phân tách bằng dấu phẩy.")

    pr = sub.add_parser("restore", help="Khôi phục dữ liệu thật từ bản đã mask và bảng ánh xạ.")
    pr.add_argument("target", help="File hoặc thư mục đã mask.")
    pr.add_argument("--map", required=True, help="File secret_map.json đã sinh lúc mask.")
    pr.add_argument("--out", help="Thư mục/file khôi phục đích.")

    pc = sub.add_parser("check", help="Kiểm tra chống rò rỉ trên file/thư mục đã mask.")
    pc.add_argument("target", help="File hoặc thư mục đã mask cần kiểm tra.")
    pc.add_argument("--map", help="File secret_map.json để đối chiếu không còn sót chuỗi thật.")
    return p


def _run_mask(target: str, out: str | None, map_file: str | None,
              master: str | None, keywords: str) -> int:
    kws = [k.strip() for k in (keywords or "").split(",") if k.strip()]
    res = sanitizer.mask_path(target, out_dir=out, map_path=map_file,
                              master_path=master, keywords=kws)
    print(f"[OK] Đã ẩn danh {len(res['files'])} file ({res['entries']} mục ánh xạ)")
    print(f"     Bản sạch : {res['out']}")
    print(f"     SecretMap: {res['map']}")
    leaks = sanitizer.check_path(res["out"], res["map"])
    if leaks:
        print(f"[WARN] Phát hiện {len(leaks)} cảnh báo sau khi mask:")
        for lk in leaks[:10]:
            print(f"  - {lk['file']} ({lk['location']}): [{lk['kind']}] {lk['value']}")
        return 1
    print("[OK] Kiểm tra chống rò rỉ: 0 rò rỉ.")
    return 0


def _run_restore(target: str, map_file: str, out: str | None) -> int:
    res = sanitizer.restore_path(target, map_path=map_file, out_dir=out)
    print(f"[OK] Đã khôi phục {len(res['files'])} file → {res['out']}")
    return 0


def _run_check(target: str, map_file: str | None) -> int:
    leaks = sanitizer.check_path(target, map_path=map_file)
    if leaks:
        print(f"[FAIL] Phát hiện {len(leaks)} nguy cơ rò rỉ:")
        for lk in leaks:
            print(f"  - {lk['file']} ({lk['location']}): [{lk['kind']}] {lk['value']}")
        return 1
    print("[PASS] Sạch 100% — không phát hiện rò rỉ dữ liệu thật.")
    return 0


def _interactive_menu() -> int:
    print("\n=== CÔNG CỤ ẨN DANH DỮ LIỆU 2 CHIỀU (OFFLINE) ===")
    print("  1. Mask    — Ẩn danh file/thư mục trước khi đưa AI")
    print("  2. Restore — Khôi phục dữ liệu thật từ bản đã mask")
    print("  3. Check   — Quét chống rò rỉ dữ liệu thật")
    choice = input("\nChọn chức năng (1/2/3, Enter để thoát): ").strip()
    if not choice:
        return 0
    if choice == "1":
        target = input("Đường dẫn file/thư mục cần mask: ").strip()
        if not target:
            return 0
        out = input("Thư mục/file xuất [Enter = mặc định sanitized/]: ").strip() or None
        map_file = input("File secret_map.json [Enter = mặc định sanitized/.maps/]: ").strip() or None
        master = input("File Master.xlsx bổ sung [Enter = tự dò]: ").strip() or None
        keywords = input("Từ khoá nhạy cảm cách nhau bởi dấu phẩy [Enter = bỏ qua]: ").strip()
        return _run_mask(target, out, map_file, master, keywords)
    if choice == "2":
        target = input("Đường dẫn file/thư mục đã mask: ").strip()
        map_file = input("Đường dẫn secret_map.json: ").strip()
        if not target or not map_file:
            print("[ERR] Cần đủ đường dẫn nguồn và file secret_map.json.")
            return 2
        out = input("Thư mục/file khôi phục [Enter = mặc định]: ").strip() or None
        return _run_restore(target, map_file, out)
    if choice == "3":
        target = input("Đường dẫn file/thư mục đã mask cần kiểm tra: ").strip()
        if not target:
            return 0
        map_file = input("Đường dẫn secret_map.json [Enter = quét IP/MAC/email]: ").strip() or None
        return _run_check(target, map_file)
    print(f"[ERR] Lựa chọn không hợp lệ: {choice}")
    return 2


def main(argv: list[str] | None = None) -> int:
    if argv is None and len(sys.argv) == 1:
        return _interactive_menu()
    args = build_parser().parse_args(argv)
    if not args.cmd:
        return _interactive_menu()
    try:
        if args.cmd == "mask":
            return _run_mask(args.target, args.out, args.map, args.master, args.keywords)
        if args.cmd == "restore":
            return _run_restore(args.target, args.map, args.out)
        if args.cmd == "check":
            return _run_check(args.target, args.map)
    except Exception as exc:
        print(f"[ERR] {exc}")
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
