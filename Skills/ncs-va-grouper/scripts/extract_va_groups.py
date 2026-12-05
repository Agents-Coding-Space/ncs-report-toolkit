#!/usr/bin/env python3
"""B1 — Trích xuất nhóm VA từ mọi `<Host>-<IP>_VA.xlsx` thành JSON siêu gọn.

    python scripts/extract_va_groups.py --system-dir outputs/HeThong \
        --out catalog/va_extracted.json

- Gộp trùng theo `Mã nhóm` (MC-xx) trên toàn bộ máy: cùng lỗ hổng gốc → cùng mã.
- Cắt gọn mọi trường để LLM đọc ít token nhất: mô tả/khuyến nghị ≤ 350 ký tự,
  tối đa 3 plugin, 5 CVE, 12 host, 4 cổng.
- Gắn cờ `anomalies` cho nhóm `Khác` / `Specific`, nhóm nghi bị tách lẻ, nhóm
  thiếu `Ảnh hưởng` hoặc tên còn chuỗi thô mặc định.

Script này KHÔNG đọc .nessus và KHÔNG sinh nội dung tiếng Việt.
"""
from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from _common import (ACTION_RAW_LABEL, SEV_ORDER, clean, cves_in, cvss_value,
                     dump_json, find_va_files, has_esm, is_eol, jaccard,
                     kbs_in, list_items, load_json, product_root, read_workbook,
                     setup_stdout, split_title, system_of, truncate, usns_in)

DESC_LIMIT = 350
SOL_LIMIT = 350
MAX_PLUGINS = 3
MAX_CVES = 5
MAX_HOSTS = 12
MAX_PORTS = 4


def _add_unique(bucket: list[str], values, limit: int) -> None:
    for value in values:
        value = clean(value)
        if not value or value == "—" or value in bucket:
            continue
        if len(bucket) >= limit:
            return
        bucket.append(value)


def _split_ports(text: str) -> tuple[str, str]:
    """Cột O chứa '443/tcp\\nHTTP' → (ports, services)."""
    parts = [p.strip() for p in clean(text).split("\n") if p.strip()]
    return (parts[0] if parts else ""), (parts[1] if len(parts) > 1 else "")


def _empty_group(code: str) -> dict:
    return {
        "code": code, "titles": [], "severities": [], "report_levels": [],
        "cvss": [], "hosts": [], "n_vulns": 0, "n_instances": 0,
        "cves": [], "n_cve": 0, "kb": [], "usn": [], "os": [], "plugins": [],
        "ports": [], "svcs": [], "raw_solutions": [], "impact_current": "",
        "actions": [],
        "raw_description": "", "is_eol": False, "has_esm": False, "files": 0,
    }


def _prior_map(base: Path) -> dict[str, dict]:
    """Đọc `va_groups_vi.json` của lần chạy trước (nếu có).

    Excel đã Việt hoá thì tên nhóm không còn nhãn hành động — dùng lại
    `product`/`action` đã lưu để lần chạy sau vẫn khớp cache (idempotent).
    """
    for path in (base / "va_groups_vi.json", *sorted(base.glob("*/va_groups_vi.json"))):
        if not path.exists():
            continue
        data = load_json(path, default=None) or {}
        groups = data.get("groups") or {}
        if isinstance(groups, list):
            return {g.get("code"): g for g in groups if g.get("code")}
        return groups
    return {}


def aggregate(files: list[Path]) -> tuple[dict[str, dict], list[str]]:
    """Gộp mọi dòng MC-xx của mọi file thành 1 record / mã nhóm."""
    groups: dict[str, dict] = {}
    warnings: list[str] = []

    for path in files:
        rows, details, raw_desc = read_workbook(path)
        if not rows:
            warnings.append(f"{path.name}: không có nhóm nào trong sheet '{GROUPS_SHEET}'")
            continue

        rcves: dict[str, set[str]] = {}
        rkb: dict[str, set[str]] = {}
        rusn: dict[str, set[str]] = {}
        rsol: dict[str, list[str]] = {}
        rplug: dict[str, list[str]] = {}
        for row in details:
            code = row["code"]
            rcves.setdefault(code, set()).update(cves_in(row.get("cves", "")))
            rkb.setdefault(code, set()).update(kbs_in(row.get("kb", "")))
            rusn.setdefault(code, set()).update(usns_in(row.get("solution", "")))
            if row.get("solution"):
                rsol.setdefault(code, []).append(row["solution"])
            if row.get("plugin"):
                rplug.setdefault(code, []).append(row["plugin"])
            if row.get("action"):
                groups.setdefault(code, _empty_group(code))["actions"].append(row["action"])

        for row in rows:
            code = row["code"]
            g = groups.setdefault(code, _empty_group(code))
            g["files"] += 1
            _add_unique(g["titles"], [row.get("title", "")], 5)
            _add_unique(g["severities"], [row.get("severity", "")], 1)
            _add_unique(g["report_levels"], [row.get("report_level", "")], 1)
            score = cvss_value(row.get("cvss", ""))
            if score is not None:
                g["cvss"].append(score)
            _add_unique(g["hosts"], list_items(row.get("hosts", "")), MAX_HOSTS)
            try:
                g["n_vulns"] += int(float(row.get("n_vulns") or 0))
                g["n_instances"] += int(float(row.get("n_instances") or 0))
            except ValueError:
                pass
            _add_unique(g["kb"], list_items(row.get("kb", "")), 8)
            _add_unique(g["os"], list_items(row.get("os", "")), 3)
            _add_unique(g["plugins"], list_items(row.get("plugin_names", "")), MAX_PLUGINS)
            ports, svcs = _split_ports(row.get("ports", ""))
            _add_unique(g["ports"], list_items(ports), MAX_PORTS)
            _add_unique(g["svcs"], list_items(svcs), 4)
            if row.get("solutions"):
                g["raw_solutions"].append(row["solutions"])
            if not g["impact_current"] and row.get("impact"):
                g["impact_current"] = truncate(row["impact"], 200)

            cves = set(rcves.get(code) or ())
            cves.update(cves_in(row.get("cves", "")))
            g["n_cve"] = max(g["n_cve"], len(cves))
            _add_unique(g["cves"], sorted(cves), MAX_CVES)
            _add_unique(g["kb"], sorted(rkb.get(code) or []), 8)
            _add_unique(g["usn"], sorted(rusn.get(code) or []), 6)
            _add_unique(g["plugins"], rplug.get(code) or [], MAX_PLUGINS)
            for sol in (rsol.get(code) or [])[:2]:
                if sol not in g["raw_solutions"]:
                    g["raw_solutions"].append(sol)

            for name in (rplug.get(code) or [])[:MAX_PLUGINS]:
                info = raw_desc.get(name.lower())
                if info and len(info["description"]) > len(g["raw_description"]):
                    g["raw_description"] = info["description"]
            g["is_eol"] = g["is_eol"] or is_eol(row.get("title"),
                                                row.get("plugin_names"),
                                                row.get("plugins"))
            g["has_esm"] = g["has_esm"] or has_esm(row.get("solutions"), row.get("kb"))

    return groups, warnings


def finalize(groups: dict[str, dict], prior: dict[str, dict] | None = None) -> list[dict]:
    prior = prior or {}
    out: list[dict] = []
    for code in sorted(groups, key=lambda c: (len(c), c)):
        g = groups[code]
        title = g["titles"][0] if g["titles"] else ""
        product, action = split_title(title)
        # `Loại xử lý` ở sheet chi tiết là nguồn chuẩn (Patch/Config/Specific) —
        # tên nhóm có thể đã được Việt hoá nên không còn nhãn hành động.
        detail_action = next((a for a in g["actions"] if a), "")
        action = detail_action or action
        keep = prior.get(code) or {}
        product = clean(keep.get("product")) or product
        action = clean(keep.get("action")) or action
        raw_solution = max(g["raw_solutions"], key=len) if g["raw_solutions"] else ""
        raw_desc = g["raw_description"] or " | ".join(g["plugins"][:3])
        sev = min(g["severities"], key=lambda s: SEV_ORDER.get(s, 9)) if g["severities"] else ""
        rep = min(g["report_levels"], key=lambda s: SEV_ORDER.get(s, 9)) if g["report_levels"] else ""

        out.append({
            "code": code,
            "product": product,
            "action": action or "Specific",
            "title_raw": title,
            "title_variants": len(g["titles"]),
            "severity": sev,
            "report_level": rep or sev,
            "cvss_max": round(max(g["cvss"]), 1) if g["cvss"] else None,
            "n_hosts": len(g["hosts"]),
            "n_vulns": g["n_vulns"],
            "n_instances": g["n_instances"],
            "hosts": g["hosts"],
            "cves": g["cves"],
            "n_cve": g["n_cve"],
            "kb": g["kb"],
            "usn": g["usn"],
            "os": g["os"],
            "plugins": g["plugins"],
            "ports": g["ports"],
            "svcs": g["svcs"],
            "is_eol": bool(g["is_eol"]),
            "has_esm": bool(g["has_esm"]),
            "raw_description": truncate(raw_desc, DESC_LIMIT),
            "raw_solution": truncate(raw_solution, SOL_LIMIT),
            "impact_current": truncate(g["impact_current"], 200),
            "files": g["files"],
        })

    _mark_anomalies(out)
    return out


def _has_raw_label(title: str) -> bool:
    """Tên còn kết thúc bằng nhãn hành động thô của công cụ quét."""
    text = clean(title).lower()
    return (not text) or any(text.endswith(label.lower())
                             for label in ACTION_RAW_LABEL.values())


def _mark_anomalies(groups: list[dict]) -> None:
    """Gắn cờ bất thường + quan hệ tách lẻ ngay trong từng record."""
    raw_labels = {v.lower() for v in ACTION_RAW_LABEL.values()}
    raw_labels = {v.lower() for v in ACTION_RAW_LABEL.values()}
    for g in groups:
        anomalies = []
        if not clean(g["product"]) or g["product"] == "Khác":
            anomalies.append("product_khac")
        if g["action"] == "Specific":
            anomalies.append("action_specific")
        if not g["impact_current"]:
            anomalies.append("missing_impact")
        if _has_raw_label(g["title_raw"]):
            anomalies.append("title_raw")
        if g["title_variants"] > 1:
            anomalies.append("title_conflict")
        g["anomalies"] = anomalies

    for i, a in enumerate(groups):
        related = []
        for j, b in enumerate(groups):
            if i == j:
                continue
            root_a, root_b = product_root(a["product"]), product_root(b["product"])
            same_root = bool(root_a) and root_a == root_b
            similar = jaccard(a["product"], b["product"]) >= 0.6
            if same_root and a["action"] != b["action"]:
                related.append({"code": b["code"], "reason": "cùng sản phẩm, khác loại xử lý"})
            elif similar and a["action"] == b["action"] and a["product"] != b["product"]:
                related.append({"code": b["code"], "reason": "tên sản phẩm gần trùng"})
        a["split_suspect"] = related[:4]


def main() -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(description="Trích xuất nhóm VA từ các file *_VA.xlsx.")
    ap.add_argument("--system-dir", required=True, help="Thư mục hệ thống (chứa các thư mục máy).")
    ap.add_argument("--out", default="catalog/va_extracted.json")
    ap.add_argument("--name", default="", help="Tên hệ thống (mặc định lấy tên thư mục).")
    args = ap.parse_args()

    base = Path(args.system_dir)
    files = find_va_files(base)
    if not files:
        print(f"[ERR] không thấy *_VA.xlsx trong {base}")
        return 2

    groups, warnings = aggregate(files)
    items = finalize(groups, _prior_map(base))
    system = args.name or (system_of(files).name if files else base.name)

    counts = {
        "files": len(files),
        "groups": len(items),
        "product_khac": sum("product_khac" in g["anomalies"] for g in items),
        "action_specific": sum("action_specific" in g["anomalies"] for g in items),
        "missing_impact": sum("missing_impact" in g["anomalies"] for g in items),
        "title_raw": sum("title_raw" in g["anomalies"] for g in items),
        "title_conflict": sum("title_conflict" in g["anomalies"] for g in items),
        "split_suspect": sum(bool(g["split_suspect"]) for g in items),
    }
    payload = {
        "schema": 1,
        "system": system,
        "system_dir": str(base.resolve()),
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "counts": counts,
        "warnings": warnings[:10],
        "groups": items,
    }
    out = dump_json(args.out, payload)

    print(f"[OK] {len(files)} file · {len(items)} nhóm · {out}")
    print(f"     Khác/Specific: {counts['product_khac']}/{counts['action_specific']} · "
          f"thiếu Ảnh hưởng: {counts['missing_impact']} · tên thô: {counts['title_raw']} · "
          f"nghi tách lẻ: {counts['split_suspect']}")
    for warn in warnings[:5]:
        print(f"     [WARN] {warn}")
    suspects = [g for g in items if g["split_suspect"]][:6]
    if suspects:
        print("     Nghi tách lẻ: " + ", ".join(
            f"{g['code']}↔{','.join(x['code'] for x in g['split_suspect'])}" for g in suspects))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
