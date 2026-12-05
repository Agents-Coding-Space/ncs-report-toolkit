#!/usr/bin/env python3
"""B2 — Tra cache Việt hoá (0 token) và tách riêng nhóm cần LLM xử lý.

    python scripts/apply_va_cache.py \
        --in catalog/va_extracted.json \
        --cache assets/va_glossary_cache.json \
        --out-cached catalog/va_cached.json \
        --out-todo catalog/todo_for_llm.json

- Nhóm khớp `va_glossary_cache.json` → điền sẵn 4 trường tiếng Việt, chèn thông
  số động (số host, KB, USN, port, CVE) bằng placeholder.
- Nhóm chưa có trong cache → chỉ nhóm đó vào `todo_for_llm.json` (siêu gọn).
- In thống kê tiết kiệm token: % nhóm khớp cache + % ký tự giảm so với file gốc.
"""
from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path

from _common import (clean, dump_json, jaccard, load_json, norm,
                     render_template, resolve_product, setup_stdout)

# Biến thể nội dung: cùng sản phẩm + hành động nhưng vấn đề khác nhau
_VARIANTS = (
    ("sweet32", re.compile(r"sweet\s*32|64-bit block cipher|3des|blowfish", re.I)),
    ("cert", re.compile(r"certificate|self[- ]signed|expired|untrusted|chain of trust", re.I)),
    ("hsts", re.compile(r"\bhsts\b|strict-transport", re.I)),
    ("trace", re.compile(r"http\s*(trace|track)|\btrace method\b|\btrack method\b", re.I)),
    ("listing", re.compile(r"directory listing|directory browsing", re.I)),
    ("smbv1", re.compile(r"smbv1|smb\s*v1|smb version 1", re.I)),
    ("anon", re.compile(r"anonymous|unauthenticated|no authentication|default (?:account|password|credential)", re.I)),
    ("relay", re.compile(r"open relay|relay", re.I)),
)


def variants_of(group: dict) -> list[str]:
    text = " ".join([group.get("title_raw", ""), *group.get("plugins", [])])
    found = [name for name, pattern in _VARIANTS if pattern.search(text)]
    if group.get("is_eol"):
        found.append("eol")
    if group.get("has_esm"):
        found.append("esm")
    return found


def lookup(entries: dict, product: str, action: str, variants: list[str]) -> tuple[str, dict] | tuple[str, None]:
    """Ưu tiên biến thể cụ thể → biến thể EoL/ESM → bản base."""
    ordered = list(dict.fromkeys([*variants, ""]))
    for variant in ordered:
        key = f"{product}||{action}||{variant}" if variant else f"{product}||{action}"
        entry = entries.get(key)
        if entry and entry.get("title_vi"):
            return key, entry
    return "", None


def _kb_list(group: dict) -> str:
    items = [k for k in (group.get("kb") or []) if k and k != "—"]
    return ", ".join(k if k.upper().startswith("KB") else f"KB{k}" for k in items)


def template_values(group: dict, canonical: str, context: dict) -> dict:
    return {
        "product": canonical or group.get("product", ""),
        "n_hosts": group.get("n_hosts") or "",
        "n_vulns": group.get("n_vulns") or "",
        "n_cve": group.get("n_cve") or "",
        "ports": ", ".join(group.get("ports") or []),
        "kb": _kb_list(group),
        "usn": ", ".join(group.get("usn") or []),
        "cves": ", ".join((group.get("cves") or [])[:3]),
        "zone": context.get("zone", ""),
    }


def build_cached(group: dict, key: str, entry: dict, values: dict) -> dict:
    rendered = {field: render_template(entry.get(field, ""), values)
                for field in ("title_vi", "description_vi", "impact_vi", "solution_vi")}
    return {
        "code": group["code"],
        "product": group.get("product", ""),
        "action": group.get("action", ""),
        "title": rendered["title_vi"] or group.get("title_raw", ""),
        "description": rendered["description_vi"],
        "impact": rendered["impact_vi"],
        "solutions": rendered["solution_vi"],
        "source": "cache",
        "cache_key": key,
        "severity": group.get("severity", ""),
        "cvss_max": group.get("cvss_max"),
        "n_hosts": group.get("n_hosts", 0),
    }


def hint_keys(group: dict, entries: dict, limit: int = 3) -> list[str]:
    """Gợi ý key gần nhất để LLM tham chiếu văn phong (không tự áp dụng)."""
    scored = []
    for key, entry in entries.items():
        product, action = key.split("||")[:2]
        if action != group.get("action"):
            continue
        score = jaccard(product + " " + entry.get("title_vi", ""), group.get("title_raw", ""))
        if score > 0:
            scored.append((score, key))
    scored.sort(reverse=True)
    return [key for _, key in scored[:limit]]


def main() -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(description="Tra cache Việt hoá VA và tạo todo cho LLM.")
    ap.add_argument("--in", dest="src", default="catalog/va_extracted.json")
    ap.add_argument("--cache", default="assets/va_glossary_cache.json")
    ap.add_argument("--out-cached", default="catalog/va_cached.json")
    ap.add_argument("--out-todo", default="catalog/todo_for_llm.json")
    ap.add_argument("--profile", default="", help="JSON ngữ cảnh do intake sinh ra.")
    args = ap.parse_args()

    data = load_json(args.src)
    if not data:
        print(f"[ERR] không đọc được {args.src} — chạy extract_va_groups.py trước.")
        return 2
    cache = load_json(args.cache) or {}
    entries = cache.get("entries") or {}
    aliases = cache.get("product_aliases") or {}
    profile = load_json(args.profile, default={}) or {}
    context = {
        "system": data.get("system", ""),
        "detail_level": profile.get("detail_level", "technical"),
        "zone": profile.get("zone", ""),
        "report_tone": profile.get("report_tone", ""),
        "merge_split_groups": profile.get("merge_split_groups", True),
    }
    length = profile.get("length") or ("2–4 câu" if context["detail_level"] != "executive" else "1–2 câu")

    if not entries:
        print(f"[WARN] {args.cache} rỗng — toàn bộ nhóm sẽ sang todo.")

    cached: list[dict] = []
    todo: list[dict] = []
    for group in data.get("groups") or []:
        canonical = resolve_product(group.get("product", ""), aliases) or group.get("product", "")
        key, entry = lookup(entries, canonical, group.get("action", ""), variants_of(group))
        if entry:
            cached.append(build_cached(group, key, entry, template_values(group, canonical, context)))
            continue

        item = {
            "code": group["code"],
            "product": group.get("product", ""),
            "action": group.get("action", ""),
            "title_raw": group.get("title_raw", ""),
            "severity": group.get("severity", ""),
            "cvss_max": group.get("cvss_max"),
            "n_hosts": group.get("n_hosts", 0),
            "n_vulns": group.get("n_vulns", 0),
            "cves": group.get("cves") or [],
            "kb": group.get("kb") or [],
            "ports": group.get("ports") or [],
            "svcs": group.get("svcs") or [],
            "os": group.get("os") or [],
            "plugins": group.get("plugins") or [],
            "is_eol": group.get("is_eol", False),
            "has_esm": group.get("has_esm", False),
            "raw_description": group.get("raw_description", ""),
            "raw_solution": group.get("raw_solution", ""),
            "anomalies": group.get("anomalies") or [],
        }
        if group.get("split_suspect"):
            item["split_suspect"] = group["split_suspect"]
        hints = hint_keys(group, entries)
        if hints:
            item["style_hints"] = hints
        todo.append(item)

    cached_payload = {
        "schema": 1,
        "system": data.get("system", ""),
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "cache": str(Path(args.cache).resolve()),
        "context": context,
        "groups": cached,
    }
    todo_payload = {
        "schema": 1,
        "system": data.get("system", ""),
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "style_guide": "references/va_style_guide.md",
        "output_file": "catalog/va_enriched.json",
        "output_schema": {
            "groups": [{
                "code": "MC-xx", "title": "Sản phẩm – Vấn đề (≤ 90 ký tự)",
                "description": "2–4 câu", "impact": "1–3 câu", "solutions": "1–3 ý hành động",
                "overrides": [{"plugin_id": "12345", "product": "Tên sản phẩm", "action": "Patch"}],
            }]
        },
        "context": {**context, "length": length},
        "rules": [
            "Chỉ sinh cho các mã trong groups; KHÔNG đổi mã, KHÔNG bịa CVE/KB/phiên bản.",
            "Giữ nguyên thuật ngữ kỹ thuật: RCE, DoS, MITM, TLS, SMB Signing, EoL, CVE, KB.",
            "overrides chỉ khi phát hiện plugin bị xếp sai sản phẩm/loại xử lý.",
        ],
        "groups": todo,
    }

    dump_json(args.out_cached, cached_payload)
    dump_json(args.out_todo, todo_payload)

    total = len(cached) + len(todo)
    pct = (len(cached) / total * 100) if total else 0
    src_size = len(Path(args.src).read_text(encoding="utf-8"))
    todo_size = len(Path(args.out_todo).read_text(encoding="utf-8"))
    saved = (1 - todo_size / src_size) * 100 if src_size else 0
    print(f"[OK] {total} nhóm → {len(cached)} khớp cache (0 token, {pct:.1f}%) · "
          f"{len(todo)} nhóm cần LLM → {args.out_todo}")
    print(f"     Kích thước todo: {todo_size:,} / {src_size:,} ký tự "
          f"(≈ {todo_size // 4:,} token) — tiết kiệm {saved:.1f}% so với dữ liệu gốc.")
    if todo:
        print("     Cần xử lý: " + ", ".join(g["code"] for g in todo[:15]) +
              (" …" if len(todo) > 15 else ""))
    else:
        print("     [ZERO-TOKEN] 100% nhóm đã có trong cache — bỏ qua bước LLM.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
