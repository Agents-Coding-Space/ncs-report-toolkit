#!/usr/bin/env python3
"""Công cụ ẩn danh dữ liệu 2 chiều hoàn toàn offline (Mask / Restore / Check).

Chạy không tham số để mở menu tương tác:

    python sanitize.py

Hoặc dùng trực tiếp qua CLI:

    python sanitize.py mask <file_hoac_thu_muc> [--out <dir>] [--map <secret_map.json>] [--master <Master.xlsx>] [--keywords "TenKH,DuAn,SoHD"]
    python sanitize.py mask --system <TenDuAn> [--out <dir>] [--map <secret_map.json>] [--master <Master.xlsx>] [--keywords "TenKH,DuAn,SoHD"]
    python sanitize.py restore <file_hoac_thu_muc_da_mask> --map <secret_map.json> [--out <dir>]
    python sanitize.py check <file_hoac_thu_muc_da_mask> [--map <secret_map.json>]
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

from src import sanitizer  # noqa: E402


# ---------------------------------------------------------------- tự dò dự án
def _is_nonempty_dir(p: Path) -> bool:
    if not p.is_dir():
        return False
    try:
        return any(not child.name.startswith((".", "~$")) for child in p.iterdir())
    except OSError:
        return False


def _discover_mask_targets(root: Path = ROOT) -> list[tuple[str, str, Path]]:
    """Quét thư mục con không rỗng trong inputs/ và outputs/ (bỏ file/thư mục ẩn)."""
    out: list[tuple[str, str, Path]] = []
    for source in ("inputs", "outputs"):
        base = root / source
        if not base.is_dir():
            continue
        subs = sorted(
            (p for p in base.iterdir()
             if not p.name.startswith((".", "~$")) and _is_nonempty_dir(p)),
            key=lambda p: p.name.lower(),
        )
        for p in subs:
            out.append((source, p.name, p))
    return out


def _find_master_in(folder: Path) -> Path | None:
    """Tìm Master*.xlsx hoặc *_Master.xlsx trong `folder/` trước, rồi `folder/xlsx/`."""
    for sub in (folder, folder / "xlsx"):
        if not sub.is_dir():
            continue
        cands = sorted(
            {p for pat in ("Master*.xlsx", "*_Master.xlsx") for p in sub.glob(pat)
             if p.is_file() and not p.name.startswith("~$")},
            key=lambda p: p.name.lower(),
        )
        if cands:
            return cands[0]
    return None


def _discover_master(target: Path, root: Path = ROOT) -> Path | None:
    """Tự dò Master*.xlsx / *_Master.xlsx: <target>(/xlsx) → inputs/<TenDuAn>[bỏ _vN] → inputs/."""
    target_dir = target if target.is_dir() else target.parent
    project_name = target.name if target.is_dir() else target.parent.name
    base_name = re.sub(r"_v\d+$", "", project_name)
    candidates = [target_dir, root / "inputs" / project_name]
    if base_name and base_name != project_name:
        candidates.append(root / "inputs" / base_name)
    candidates.append(root / "inputs")
    seen: set[Path] = set()
    for folder in candidates:
        try:
            key = folder.resolve()
        except OSError:
            key = folder
        if key in seen:
            continue
        seen.add(key)
        hit = _find_master_in(folder)
        if hit is not None:
            return hit
    return None


def _discover_sanitized(root: Path = ROOT) -> list[tuple[str, Path, Path | None]]:
    """Quét các bản đã mask trong Masked/ (bỏ .maps/), tự ghép secret_map mặc định."""
    san_dir = root / "Masked"
    if not san_dir.is_dir():
        return []
    maps_dir = san_dir / ".maps"
    items: list[tuple[str, Path, Path | None]] = []
    entries = sorted(
        (p for p in san_dir.iterdir() if not p.name.startswith((".", "~$"))),
        key=lambda p: (0 if p.is_dir() else 1, p.name.lower()),
    )
    for p in entries:
        if p.is_dir() and not _is_nonempty_dir(p):
            continue
        if not p.is_dir() and not p.is_file():
            continue
        stem = p.name if p.is_dir() else p.stem
        cand = maps_dir / f"{stem}_secret_map.json"
        items.append((p.name, p, cand if cand.is_file() else None))
    return items


def _resolve_system_target(system: str, root: Path = ROOT) -> Path | None:
    """Ưu tiên outputs/<TenDuAn>, không có thì inputs/<TenDuAn>."""
    name = (system or "").strip()
    if not name:
        return None
    for source in ("outputs", "inputs"):
        cand = root / source / name
        if _is_nonempty_dir(cand):
            return cand
    for source in ("outputs", "inputs"):
        cand = root / source / name
        if cand.is_dir():
            return cand
    return None


def _is_workspace_project_path(target: Path, root: Path = ROOT) -> bool:
    try:
        rt = target.resolve()
        return any(rt.is_relative_to((root / s).resolve()) for s in ("inputs", "outputs"))
    except OSError:
        return False


# ---------------------------------------------------------------- CLI
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="sanitize.py",
        description="Ẩn danh / khôi phục dữ liệu 2 chiều hoàn toàn offline cho Web AI & Agent CLI.",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = p.add_subparsers(dest="cmd")

    pm = sub.add_parser("mask", help="Ẩn danh file hoặc thư mục và sinh bảng ánh xạ bí mật.")
    pm.add_argument("target", nargs="?", help="File hoặc thư mục nguồn cần ẩn danh.")
    pm.add_argument("--system", help="Tên dự án: tự tìm trong outputs/<TenDuAn> hoặc inputs/<TenDuAn>.")
    pm.add_argument("--out", help="Thư mục/file đích (mặc định Masked/<ten_goc>/).")
    pm.add_argument("--map", help="File JSON ánh xạ (mặc định Masked/.maps/<ten_goc>_secret_map.json).")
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


# ---------------------------------------------------------------- Menu tương tác
def _clean_input(prompt: str) -> str:
    return input(prompt).strip().strip('"').strip("'")


def _pick_mask_target(root: Path = ROOT) -> str | None:
    items = _discover_mask_targets(root)
    if items:
        print("\nNguồn dự án hiện có:")
        for idx, (source, name, _) in enumerate(items, 1):
            print(f"  {idx}. [{source}] {' ' if source == 'inputs' else ''}{name}")
        print("  0. Nhập đường dẫn file/thư mục khác")
        sel = input("\nChọn số (Enter để thoát): ").strip()
        if not sel:
            return None
        if sel == "0":
            return _clean_input("Đường dẫn file/thư mục cần mask: ") or None
        if sel.isdigit() and 1 <= int(sel) <= len(items):
            chosen = items[int(sel) - 1][2]
            print(f"  → Chọn: {chosen}")
            return str(chosen)
        p = Path(sel.strip('"').strip("'"))
        if p.exists():
            return str(p)
        print(f"[ERR] Lựa chọn không hợp lệ: {sel}")
        return None
    return _clean_input("Đường dẫn file/thư mục cần mask: ") or None


def _pick_sanitized_target(root: Path = ROOT) -> tuple[str, str | None] | None:
    items = _discover_sanitized(root)
    if items:
        print("\nBản đã mask trong Masked/:")
        for idx, (name, _, map_path) in enumerate(items, 1):
            hint = f"map: {map_path.name}" if map_path else "chưa có map mặc định"
            print(f"  {idx}. {name} ({hint})")
        print("  0. Nhập đường dẫn khác")
        sel = input("\nChọn số (Enter để thoát): ").strip()
        if not sel:
            return None
        if sel == "0":
            target = _clean_input("Đường dẫn file/thư mục đã mask: ")
            if not target:
                return None
            tp = Path(target)
            stem = tp.name if tp.is_dir() else tp.stem
            cand = root / "Masked" / ".maps" / f"{stem}_secret_map.json"
            return target, (str(cand) if cand.is_file() else None)
        if sel.isdigit() and 1 <= int(sel) <= len(items):
            _, target_path, map_path = items[int(sel) - 1]
            print(f"  → Chọn: {target_path}")
            return str(target_path), (str(map_path) if map_path else None)
        p = Path(sel.strip('"').strip("'"))
        if p.exists():
            return str(p), None
        print(f"[ERR] Lựa chọn không hợp lệ: {sel}")
        return None
    target = _clean_input("Đường dẫn file/thư mục đã mask: ")
    return (target, None) if target else None


def _interactive_menu() -> int:
    print("\n=== CÔNG CỤ ẨN DANH DỮ LIỆU 2 CHIỀU (OFFLINE) ===")
    print("  1. Mask    — Ẩn danh file/thư mục trước khi đưa AI")
    print("  2. Restore — Khôi phục dữ liệu thật từ bản đã mask")
    print("  3. Check   — Quét chống rò rỉ dữ liệu thật")
    choice = input("\nChọn chức năng (1/2/3, Enter để thoát): ").strip()
    if not choice:
        return 0
    if choice == "1":
        target = _pick_mask_target(ROOT)
        if not target:
            return 0
        auto_master = _discover_master(Path(target), ROOT)
        hint = f"tự dò: {auto_master}" if auto_master else "không thấy — bỏ qua"
        master_in = _clean_input(f"File Master.xlsx bổ sung [Enter = {hint}]: ")
        master = master_in or (str(auto_master) if auto_master else None)
        out = _clean_input("Thư mục/file xuất [Enter = mặc định Masked/]: ") or None
        map_file = _clean_input("File secret_map.json [Enter = mặc định Masked/.maps/]: ") or None
        keywords = input("Từ khoá nhạy cảm cách nhau bởi dấu phẩy [Enter = bỏ qua]: ").strip()
        return _run_mask(target, out, map_file, master, keywords)
    if choice == "2":
        picked = _pick_sanitized_target(ROOT)
        if not picked:
            return 0
        target, auto_map = picked
        if auto_map:
            print(f"[INFO] Dùng map mặc định: {auto_map}")
            map_file = auto_map
        else:
            map_file = _clean_input("Đường dẫn secret_map.json: ")
        if not map_file:
            print("[ERR] Cần đường dẫn file secret_map.json.")
            return 2
        out = _clean_input("Thư mục/file khôi phục [Enter = mặc định]: ") or None
        return _run_restore(target, map_file, out)
    if choice == "3":
        picked = _pick_sanitized_target(ROOT)
        if not picked:
            return 0
        target, auto_map = picked
        if auto_map:
            print(f"[INFO] Dùng map mặc định: {auto_map}")
            map_file = auto_map
        else:
            map_file = _clean_input("Đường dẫn secret_map.json [Enter = quét IP/MAC/email]: ") or None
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
            target = args.target
            if not target and args.system:
                resolved = _resolve_system_target(args.system, ROOT)
                if resolved is None:
                    print(f"[ERR] Không thấy dự án '{args.system}' trong outputs/ hoặc inputs/.")
                    return 2
                target = str(resolved)
                print(f"[INFO] Chọn nguồn: {target}")
            if not target:
                print("[ERR] Cần truyền đường dẫn nguồn hoặc --system <TenDuAn>.")
                return 2
            master = args.master
            if not master and (args.system or _is_workspace_project_path(Path(target), ROOT)):
                found = _discover_master(Path(target), ROOT)
                if found:
                    master = str(found)
                    print(f"[INFO] Tự dò Master: {master}")
            return _run_mask(target, args.out, args.map, master, args.keywords)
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
