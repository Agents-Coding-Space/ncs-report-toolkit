#!/usr/bin/env python3
"""Công cụ ẩn danh dữ liệu 2 chiều hoàn toàn offline (Mask / Restore / Check).

Chạy không tham số để mở menu tương tác:

    python sanitize.py

Hoặc dùng trực tiếp qua CLI:

    python sanitize.py mask <file_hoac_thu_muc> [--out <dir>] [--map <secret_map.json>] [--master <Master.xlsx>] [--keywords "TenKH,DuAn,SoHD"]
    python sanitize.py mask --system <TenDuAn> [--out <dir>] [--map <secret_map.json>] [--master <Master.xlsx>] [--keywords "TenKH,DuAn,SoHD"]
    python sanitize.py unmask --system <TenDuAn> [--map <secret_map.json>] [--dry-run]
    python sanitize.py unmask <file_hoac_thu_muc> --map <secret_map.json> [--dry-run]
    python sanitize.py restore <file_hoac_thu_muc_da_mask> --map <secret_map.json> [--out <dir>]   # mặc định Restored/<ten_du_an>/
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

    pm = sub.add_parser("mask", help="Ẩn danh file hoặc thư mục và sinh bảng ánh xạ bí mật (mặc định loại trừ .nessus).")
    pm.add_argument("target", nargs="?", help="File hoặc thư mục nguồn cần ẩn danh.")
    pm.add_argument("--system", help="Tên dự án: tự tìm trong outputs/<TenDuAn> hoặc inputs/<TenDuAn>.")
    pm.add_argument("--out", help="Thư mục/file đích (mặc định Masked/<ten_goc>/).")
    pm.add_argument("--map", help="File JSON ánh xạ (mặc định Masked/.maps/<ten_goc>_secret_map.json).")
    pm.add_argument("--master", help="Đường dẫn Master.xlsx để ưu tiên seed thông tin khách hàng/tài sản.")
    pm.add_argument("--keywords", default="", help="Các từ khoá nhạy cảm phân tách bằng dấu phẩy.")
    pm.add_argument("--include-nessus", action="store_true",
                    help="Bao gồm cả file .nessus (mặc định luôn loại trừ file .nessus).")

    pr = sub.add_parser("restore", help="Khôi phục dữ liệu thật từ bản đã mask và bảng ánh xạ (mặc định loại trừ .nessus).")
    pr.add_argument("target", help="File hoặc thư mục đã mask.")
    pr.add_argument("--map", required=True, help="File secret_map.json đã sinh lúc mask.")
    pr.add_argument("--out", help="Thư mục/file khôi phục đích (mặc định Restored/<ten_du_an>/).")
    pr.add_argument("--include-nessus", action="store_true",
                    help="Bao gồm cả file .nessus (mặc định luôn loại trừ file .nessus).")

    pc = sub.add_parser("check", help="Kiểm tra chống rò rỉ trên file/thư mục đã mask.")
    pc.add_argument("target", help="File hoặc thư mục đã mask cần kiểm tra.")
    pc.add_argument("--map", help="File secret_map.json để đối chiếu không còn sót chuỗi thật.")

    pu = sub.add_parser("unmask", help="Giải mã tại chỗ token ẩn danh trong outputs/ hoặc file Excel (mặc định loại trừ .nessus).")
    pu.add_argument("target", nargs="?", help="File hoặc thư mục cần giải mã (vd outputs/<TenDuAn>).")
    pu.add_argument("--system", help="Tên dự án: ưu tiên tìm outputs/<TenDuAn> và tự dò Masked/.maps/.")
    pu.add_argument("--map", help="File secret_map.json (mặc định tự dò Masked/.maps/<TenDuAn>_secret_map.json).")
    pu.add_argument("--dry-run", action="store_true", help="Chỉ liệt kê token phát hiện được, không sửa file.")
    pu.add_argument("--include-nessus", action="store_true",
                    help="Bao gồm cả file .nessus (mặc định luôn loại trừ file .nessus).")
    return p


def _run_mask(target: str, out: str | None, map_file: str | None,
              master: str | None, keywords: str,
              include_nessus: bool = False) -> int:
    kws = [k.strip() for k in (keywords or "").split(",") if k.strip()]
    res = sanitizer.mask_path(target, out_dir=out, map_path=map_file,
                              master_path=master, keywords=kws,
                              include_nessus=include_nessus)
    if res.get("skipped_nessus"):
        print(f"[INFO] Đã loại trừ {res['skipped_nessus']} file .nessus "
              "(mặc định; dùng --include-nessus nếu muốn xử lý).")
    if not res["files"]:
        print("[INFO] Không có file nào được ẩn danh.")
        return 0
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


def _run_restore(target: str, map_file: str, out: str | None,
                 include_nessus: bool = False) -> int:
    res = sanitizer.restore_path(target, map_path=map_file, out_dir=out,
                                 include_nessus=include_nessus)
    if res.get("skipped_nessus"):
        print(f"[INFO] Đã loại trừ {res['skipped_nessus']} file .nessus "
              "(mặc định; dùng --include-nessus nếu muốn xử lý).")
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


def _run_unmask(target: str, map_file: str | None, dry_run: bool = False,
                root: Path = ROOT, include_nessus: bool = False) -> int:
    tpath = Path(target)
    mpath = sanitizer._resolve_map_for_target(tpath, map_file, root)
    if mpath is None:
        print(f"[ERR] Không tìm thấy secret_map.json cho '{target}' — truyền thêm --map.")
        return 2
    exts = ({tpath.suffix.lower()} if tpath.is_file()
            else ({".xlsx", ".nessus"} if include_nessus else {".xlsx"}))
    res = sanitizer.unmask_in_place(tpath, mpath, dry_run=dry_run,
                                    extensions=exts, include_nessus=include_nessus)
    if res.get("skipped_nessus"):
        print(f"[INFO] Đã loại trừ {res['skipped_nessus']} file .nessus "
              "(mặc định; dùng --include-nessus nếu muốn xử lý).")
    if dry_run:
        print(f"[DRY-RUN] Quét {res['files_scanned']} file (map: {res['map']}):")
        for h in res["hits"]:
            print(f"  - {h['file']} ({h['location']}): {h['fake']} -> {h['real']}")
        for u in res["unresolved"]:
            print(f"  - [UNRESOLVED] {u['file']} ({u['location']}): {u['fake']}")
        print(f"Tổng: {res['replacements']} token sẽ giải mã trên {len(res['files_changed'])} file.")
        return 0

    print(f"[OK] Đã giải mã {res['replacements']} token trên "
          f"{len(res['files_changed'])}/{res['files_scanned']} file (map: {res['map']})")
    if res["locked"]:
        print(f"[WARN] File đang mở Excel (không ghi được): {', '.join(res['locked'])}")
        return 1
    if res["unresolved"]:
        print(f"[WARN] Còn {len(res['unresolved'])} token dạng giả chưa có trong secret_map:")
        for u in res["unresolved"][:10]:
            print(f"  - {u['file']} ({u['location']}): {u['fake']}")
    return 0


# ---------------------------------------------------------------- Menu tương tác
def _clean_input(prompt: str) -> str:
    return input(prompt).strip().strip('"').strip("'")


def _parse_selection(raw: str, total: int) -> list[int] | None:
    """Phân tích chuỗi chọn nhiều mục ('1', '1,3,5', '1-4', '1-3,6', 'all'/'a').

    Trả danh sách số thứ tự 1-based đã khử trùng, giữ nguyên thứ tự chọn;
    trả None nếu rỗng, sai cú pháp hoặc vượt phạm vi [1, total].
    """
    txt = (raw or "").strip().lower()
    if not txt or total <= 0:
        return None
    if txt in ("all", "a"):
        return list(range(1, total + 1))

    picked: list[int] = []
    for part in txt.replace(" ", "").split(","):
        if not part:
            continue
        if "-" in part:
            a, _, b = part.partition("-")
            if not (a.isdigit() and b.isdigit()):
                return None
            lo, hi = sorted((int(a), int(b)))
            picked.extend(range(lo, hi + 1))
        elif part.isdigit():
            picked.append(int(part))
        else:
            return None

    if not picked or any(p < 1 or p > total for p in picked):
        return None

    out: list[int] = []
    seen: set[int] = set()
    for p in picked:
        if p not in seen:
            seen.add(p)
            out.append(p)
    return out


def _select_from_menu(labels: list[str], title: str,
                      manual_prompt: str) -> tuple[list[int], str | None]:
    """Hiển thị danh sách đánh số, trả (chỉ số 1-based, đường dẫn nhập tay nếu có)."""
    if not labels:
        custom = _clean_input(manual_prompt)
        return [], (custom or None)

    print(f"\n{title}")
    for idx, text in enumerate(labels, 1):
        print(f"  {idx:>2}. {text}")
    print("   0. Nhập đường dẫn khác")

    while True:
        sel = input("\nChọn (vd 1 / 1,3 / 1-4 / all · 0 để nhập đường dẫn khác · Enter để thoát): ").strip()
        if not sel:
            return [], None
        if sel == "0":
            custom = _clean_input(manual_prompt)
            return [], (custom or None)
        indices = _parse_selection(sel, len(labels))
        if indices is not None:
            return indices, None
        p = Path(sel.strip('"').strip("'"))
        if p.exists():
            return [], str(p)
        print(f"  [!] Nhập lại: số 1..{len(labels)}, dấu phẩy (1,3), khoảng (1-4), all hoặc 0.")


def _pick_mask_targets(root: Path = ROOT) -> list[str]:
    items = _discover_mask_targets(root)
    labels = [f"[{source}] {' ' if source == 'inputs' else ''}{name}" for source, name, _ in items]
    indices, custom = _select_from_menu(
        labels, "Nguồn dự án hiện có:", "Đường dẫn file/thư mục cần mask: ",
    )
    if custom:
        return [custom]
    chosen = [str(items[i - 1][2]) for i in indices]
    for c in chosen:
        print(f"  → Chọn: {c}")
    return chosen


def _default_map_for(target: str | Path, root: Path = ROOT) -> str | None:
    tp = Path(target)
    stem = tp.name if tp.is_dir() else tp.stem
    cand = root / "Masked" / ".maps" / f"{stem}_secret_map.json"
    return str(cand) if cand.is_file() else None


def _pick_sanitized_targets(root: Path = ROOT) -> list[tuple[str, str | None]]:
    items = _discover_sanitized(root)
    labels = [
        f"{name} ({f'map: {mp.name}' if mp else 'chưa có map mặc định'})"
        for name, _, mp in items
    ]
    indices, custom = _select_from_menu(
        labels, "Bản đã mask trong Masked/:", "Đường dẫn file/thư mục đã mask: ",
    )
    if custom:
        return [(custom, _default_map_for(custom, root))]
    picked: list[tuple[str, str | None]] = []
    for i in indices:
        _, target_path, map_path = items[i - 1]
        print(f"  → Chọn: {target_path}")
        picked.append((str(target_path), (str(map_path) if map_path else None)))
    return picked


def _discover_unmask_targets(root: Path = ROOT) -> list[tuple[str, Path, Path]]:
    """Quét các dự án trong outputs/ có sẵn secret_map.json trong Masked/.maps/."""
    out_dir = root / "outputs"
    if not out_dir.is_dir():
        return []
    items: list[tuple[str, Path, Path]] = []
    subs = sorted(
        (p for p in out_dir.iterdir()
         if not p.name.startswith((".", "~$")) and _is_nonempty_dir(p)),
        key=lambda p: p.name.lower(),
    )
    for p in subs:
        mp = sanitizer.find_secret_map(p, root=root)
        if mp is not None:
            items.append((p.name, p, mp))
    return items


def _pick_unmask_targets(root: Path = ROOT) -> list[tuple[str, str | None]]:
    items = _discover_unmask_targets(root)
    labels = [f"{name} (map: {mp.name})" for name, _, mp in items]
    indices, custom = _select_from_menu(
        labels, "Dự án trong outputs/ có secret_map.json:",
        "Đường dẫn file/thư mục cần giải mã tại chỗ: ",
    )
    if custom:
        cp = Path(custom)
        mp = sanitizer.find_secret_map(cp if cp.is_dir() else cp.parent, root=root)
        return [(custom, str(mp) if mp else None)]
    picked: list[tuple[str, str | None]] = []
    for i in indices:
        _, target_path, map_path = items[i - 1]
        print(f"  → Chọn: {target_path}")
        picked.append((str(target_path), str(map_path)))
    return picked


def _interactive_menu() -> int:
    print("\n=== CÔNG CỤ ẨN DANH DỮ LIỆU 2 CHIỀU (OFFLINE) ===")
    print("  1. Mask    — Ẩn danh file/thư mục trước khi đưa AI")
    print("  2. Restore — Khôi phục dữ liệu thật từ bản đã mask")
    print("  3. Check   — Quét chống rò rỉ dữ liệu thật")
    print("  4. Unmask  — Giải mã tại chỗ token ẩn danh trên outputs/")
    choice = input("\nChọn chức năng (1/2/3/4, Enter để thoát): ").strip()
    if not choice:
        return 0
    if choice == "1":
        targets = _pick_mask_targets(ROOT)
        if not targets:
            return 0
        if len(targets) == 1:
            target = targets[0]
            auto_master = _discover_master(Path(target), ROOT)
            hint = f"tự dò: {auto_master}" if auto_master else "không thấy — bỏ qua"
            master_in = _clean_input(f"File Master.xlsx bổ sung [Enter = {hint}]: ")
            master = master_in or (str(auto_master) if auto_master else None)
            out = _clean_input("Thư mục/file xuất [Enter = mặc định Masked/]: ") or None
            map_file = _clean_input("File secret_map.json [Enter = mặc định Masked/.maps/]: ") or None
            keywords = input("Từ khoá nhạy cảm cách nhau bởi dấu phẩy [Enter = bỏ qua]: ").strip()
            return _run_mask(target, out, map_file, master, keywords)

        keywords = input("\nTừ khoá nhạy cảm dùng chung cách nhau bởi dấu phẩy [Enter = bỏ qua]: ").strip()
        ok = 0
        for idx, target in enumerate(targets, 1):
            print(f"\n[{idx}/{len(targets)}] Mask: {target}")
            auto_master = _discover_master(Path(target), ROOT)
            if auto_master:
                print(f"[INFO] Tự dò Master: {auto_master}")
            try:
                rc = _run_mask(target, None, None,
                               str(auto_master) if auto_master else None, keywords)
                if rc == 0:
                    ok += 1
            except Exception as exc:
                print(f"[ERR] {target}: {exc}")
        print(f"\n[TỔNG KẾT] Mask: {ok}/{len(targets)} thành công.")
        return 0 if ok == len(targets) else 1

    if choice == "2":
        picked = _pick_sanitized_targets(ROOT)
        if not picked:
            return 0
        if len(picked) == 1:
            target, auto_map = picked[0]
            if auto_map:
                print(f"[INFO] Dùng map mặc định: {auto_map}")
                map_file = auto_map
            else:
                map_file = _clean_input("Đường dẫn secret_map.json: ")
            if not map_file:
                print("[ERR] Cần đường dẫn file secret_map.json.")
                return 2
            out = _clean_input("Thư mục/file khôi phục [Enter = mặc định Restored/]: ") or None
            return _run_restore(target, map_file, out)

        ok = 0
        for idx, (target, auto_map) in enumerate(picked, 1):
            print(f"\n[{idx}/{len(picked)}] Restore: {target}")
            map_file = auto_map or _clean_input(
                f"Đường dẫn secret_map.json cho {Path(target).name} [Enter = bỏ qua]: "
            )
            if not map_file:
                print(f"[SKIP] {target}: thiếu secret_map.json.")
                continue
            if auto_map:
                print(f"[INFO] Dùng map mặc định: {auto_map}")
            try:
                if _run_restore(target, map_file, None) == 0:
                    ok += 1
            except Exception as exc:
                print(f"[ERR] {target}: {exc}")
        print(f"\n[TỔNG KẾT] Restore: {ok}/{len(picked)} thành công.")
        return 0 if ok == len(picked) else 1

    if choice == "3":
        picked = _pick_sanitized_targets(ROOT)
        if not picked:
            return 0
        if len(picked) == 1:
            target, auto_map = picked[0]
            if auto_map:
                print(f"[INFO] Dùng map mặc định: {auto_map}")
                map_file = auto_map
            else:
                map_file = _clean_input("Đường dẫn secret_map.json [Enter = quét IP/MAC/email]: ") or None
            return _run_check(target, map_file)

        ok = 0
        for idx, (target, auto_map) in enumerate(picked, 1):
            print(f"\n[{idx}/{len(picked)}] Check: {target}")
            if auto_map:
                print(f"[INFO] Dùng map mặc định: {auto_map}")
            try:
                if _run_check(target, auto_map) == 0:
                    ok += 1
            except Exception as exc:
                print(f"[ERR] {target}: {exc}")
        print(f"\n[TỔNG KẾT] Check: {ok}/{len(picked)} sạch 100%.")
        return 0 if ok == len(picked) else 1

    if choice == "4":
        picked = _pick_unmask_targets(ROOT)
        if not picked:
            return 0
        if len(picked) == 1:
            target, auto_map = picked[0]
            map_file = auto_map or _clean_input("Đường dẫn secret_map.json: ")
            if not map_file:
                print("[ERR] Cần đường dẫn file secret_map.json.")
                return 2
            if auto_map:
                print(f"[INFO] Dùng map mặc định: {auto_map}")
            dry = input("Chạy thử không ghi đè file? (y/N): ").strip().lower() in ("y", "yes")
            return _run_unmask(target, map_file, dry_run=dry, root=ROOT)

        ok = 0
        for idx, (target, auto_map) in enumerate(picked, 1):
            print(f"\n[{idx}/{len(picked)}] Unmask: {target}")
            map_file = auto_map or _clean_input(
                f"Đường dẫn secret_map.json cho {Path(target).name} [Enter = bỏ qua]: "
            )
            if not map_file:
                print(f"[SKIP] {target}: thiếu secret_map.json.")
                continue
            try:
                if _run_unmask(target, map_file, dry_run=False, root=ROOT) == 0:
                    ok += 1
            except Exception as exc:
                print(f"[ERR] {target}: {exc}")
        print(f"\n[TỔNG KẾT] Unmask: {ok}/{len(picked)} thành công.")
        return 0 if ok == len(picked) else 1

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
            return _run_mask(target, args.out, args.map, master, args.keywords,
                             include_nessus=args.include_nessus)
        if args.cmd == "restore":
            return _run_restore(args.target, args.map, args.out,
                                include_nessus=args.include_nessus)
        if args.cmd == "check":
            return _run_check(args.target, args.map)
        if args.cmd == "unmask":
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
            return _run_unmask(target, args.map, dry_run=args.dry_run, root=ROOT,
                               include_nessus=args.include_nessus)
    except Exception as exc:
        print(f"[ERR] {exc}")
        return 2
    return 0


if __name__ == "__main__":
    print("[TIP] Có thể dùng lệnh gọn mới: python ncs.py mask|unmask <DuAn>")
    raise SystemExit(main())
