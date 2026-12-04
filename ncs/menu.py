"""Chọn nhiều mục trong menu CLI (dùng chung cho 2 script)."""
from __future__ import annotations


def select(items: list, label: str, allow_all: bool = True) -> list:
    """In menu đánh số và trả danh sách mục được chọn.

    Nhập: "1" · "1,3,5" · "1-4" · "all"/"a" (nếu allow_all) · rỗng = thoát.
    """
    if not items:
        return []
    print(f"\n=== {label} ===")
    for i, it in enumerate(items, 1):
        name = getattr(it, "name", None) or str(it)
        extra = ""
        paths = getattr(it, "paths", None)
        if paths:
            extra = f"  ({len(paths)} file .nessus)"
        print(f"  {i:>2}. {name}{extra}")
    if allow_all:
        print("   0. Tất cả")

    while True:
        raw = input("\nChọn (vd 1 / 1,3 / 1-4 / all): ").strip().lower()
        if not raw:
            return []
        if raw in ("all", "a", "0") and allow_all:
            return list(items)
        picked, ok = [], True
        for part in raw.replace(" ", "").split(","):
            if not part:
                continue
            if "-" in part:
                a, _, b = part.partition("-")
                if not (a.isdigit() and b.isdigit()):
                    ok = False
                    break
                lo, hi = sorted((int(a), int(b)))
                picked.extend(range(lo, hi + 1))
            elif part.isdigit():
                picked.append(int(part))
            else:
                ok = False
                break
        if not ok or not picked:
            print("  [!] Nhập lại: số thứ tự, dải 1-3, hoặc all.")
            continue
        bad = [p for p in picked if p < 1 or p > len(items)]
        if bad:
            print(f"  [!] Không có mục {bad}. Chọn 1..{len(items)}.")
            continue
        out, seen = [], set()
        for p in picked:
            if p not in seen:
                seen.add(p)
                out.append(items[p - 1])
        return out
