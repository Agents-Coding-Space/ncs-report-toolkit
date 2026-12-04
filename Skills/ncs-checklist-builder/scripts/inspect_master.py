#!/usr/bin/env python3
"""Đọc Master.xlsx → tóm tắt danh mục tài sản, phát hiện ô thiếu, gợi ý bộ checklist.

Chỉ ĐỌC Master, không bao giờ ghi. Kết quả in ra console (mặc định) hoặc JSON
(`--json`) để các script sau dùng lại.

Ví dụ
-----
    python scripts/inspect_master.py Assets/Master.xlsx
    python scripts/inspect_master.py Assets/Master.xlsx --json master_summary.json
    python scripts/inspect_master.py Assets/Master.xlsx --json - --quiet
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter, OrderedDict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import _common as C  # noqa: E402

INFO_SHEET = "1. Thông tin khách hàng"
ASSET_SHEET = "2. Danh mục tài sản"
INFO_FIRST = 4
ASSET_HDR_ROW = 5
ASSET_FIRST = 7
ASSET_COLS = {
    "stt": 1, "hostname": 2, "ip": 3, "device": 4, "os": 5, "role": 6,
    "mac": 7, "env": 8, "critical": 9, "virt": 10, "vlan": 11,
    "owner": 12, "kind": 13, "standard": 14, "note": 15,
}
ASSET_ID_COL = 16

# Nhãn sheet 1 → khoá nội bộ (khớp src/master_input.py của toolkit)
INFO_KEYS = {
    "tên khách hàng": "customer",
    "đơn vị sử dụng hệ thống": "unit",
    "hệ thống thông tin": "system",
    "hạng mục thực hiện": "scope",
    "đối tượng đánh giá": "target",
    "đơn vị thực hiện": "vendor",
    "hình thức đánh giá": "method",
    "số hợp đồng": "contract_no",
    "ngày bắt đầu đánh giá": "start",
    "ngày kết thúc đánh giá": "end",
    "nhân sự thực hiện": "staff",
    "đầu mối phía khách hàng": "contact",
    "công cụ": "tools",
    "rà quét lỗ hổng": "va_tool",
    "kiểm tra cấu hình": "audit_tool",
    "tiêu chuẩn": "standard",
    "benchmark áp dụng": "benchmark",
    "thang điểm": "score_scale",
}

# Cột bắt buộc để dựng được checklist
ASSET_REQUIRED = ("hostname", "ip", "os", "role")

# Suy ra vai trò Windows từ chuỗi vai trò
DC_HINTS = ("domain controller", "ad ds", "active directory", "dc ", "dc-", "primary dc")
MS_HINTS = ("member server", "member", "file server", "web server", "sql", "iis", "application server")


def _clean(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        try:
            return v.strftime("%d/%m/%Y")
        except Exception:
            pass
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).replace("\u00a0", " ").strip()
    s = re.sub(r"\s+", " ", s)
    return "" if s in ("—", "-", "…", "N/A", "n/a") else s


def _norm_label(s: str) -> str:
    return C.norm_key(s)


def read_info(wb) -> dict[str, str]:
    if INFO_SHEET not in wb.sheetnames:
        return {}
    ws = wb[INFO_SHEET]
    out: dict[str, str] = {}
    for r in range(INFO_FIRST, ws.max_row + 1):
        label = _clean(ws.cell(r, 1).value)
        if not label:
            continue
        key = INFO_KEYS.get(label.lower())
        if not key:
            continue
        val = _clean(ws.cell(r, 2).value)
        if val:
            out[key] = val
    return out


def read_assets(wb) -> list[dict]:
    if ASSET_SHEET not in wb.sheetnames:
        return []
    ws = wb[ASSET_SHEET]
    rows: list[dict] = []
    for r in range(ASSET_FIRST, ws.max_row + 1):
        vals = {k: _clean(ws.cell(r, col).value) for k, col in ASSET_COLS.items()}
        vals["asset_id"] = _clean(ws.cell(r, ASSET_ID_COL).value)
        vals["row"] = r
        if not vals["ip"]:
            continue
        if vals["stt"].lower() in ("vd", "ví dụ", "vi du"):
            continue
        if not any(vals[k] for k in ("hostname", "os", "role", "device")):
            continue
        rows.append(vals)
    return rows


def guess_role(asset: dict) -> str:
    """Suy ra DC / MS / Standalone cho Windows, Server/Workstation cho Linux."""
    fam = C.detect_family(asset.get("os", ""), asset.get("device", ""))
    role = C.norm_key(asset.get("role", ""))
    if fam == "WIN":
        if any(h in role for h in DC_HINTS):
            return "DC"
        if any(h in role for h in MS_HINTS):
            return "MS"
        return "UNKNOWN"
    if fam == "LNX":
        if "workstation" in role or "desktop" in role:
            return "Workstation"
        return "Server"
    return ""


def missing_fields(asset: dict) -> list[str]:
    return [k for k in ASSET_REQUIRED if not asset.get(k)]


OS_SHORT = (
    (r"windows server (\d{4})", r"Win\1"),
    (r"windows (\d{4})", r"Win\1"),
    (r"windows server", "WinServer"),
    (r"ubuntu ([\d.]+)", None),
    (r"ubuntu server", "UbuntuServer"),
    (r"ubuntu", "Ubuntu"),
    (r"centos ?(\d+)", r"CentOS\1"),
    (r"red ?hat ?(\d+)", r"RHEL\1"),
    (r"rocky ?(\d+)", r"Rocky\1"),
    (r"debian ?(\d+)?", r"Debian\1"),
    (r"esxi ?([\d.]+)?", r"ESXi\1"),
    (r"fortigate|fortios", "Fortigate"),
    (r"cisco ios ?xe", "CiscoIOSXE"),
    (r"cisco ios", "CiscoIOS"),
    (r"cisco asa", "CiscoASA"),
    (r"aix ?([\d.]+)?", r"AIX\1"),
    (r"oracle linux ?(\d+)?", r"OracleLinux\1"),
)


def short_os(os_text: str) -> str:
    """`Windows Server 2022 Standard` → `Win2022`; `Ubuntu 24.04 LTS` → `Ubuntu2404`."""
    low = C.norm_space(os_text).lower()
    for pat, repl in OS_SHORT:
        m = re.search(pat, low)
        if not m:
            continue
        if repl is None:
            ver = re.sub(r"[^0-9]", "", m.group(1) or "")[:4]
            return f"Ubuntu{ver}"
        out = m.expand(repl) if "\\" in repl else repl
        return re.sub(r"[^A-Za-z0-9]+", "", out)
    return "".join(w.capitalize() for w in re.findall(r"[A-Za-z0-9]+", os_text))[:16] or "OS"


def build_targets(assets: list[dict]) -> list[dict]:
    """Gom tài sản thành các nhóm cần bộ tiêu chí riêng."""
    buckets: "OrderedDict[tuple, list[dict]]" = OrderedDict()
    for a in assets:
        fam = C.detect_family(a.get("os", ""), a.get("device", ""))
        role = guess_role(a)
        key = (fam, a.get("os", ""), role)
        buckets.setdefault(key, []).append(a)

    targets = []
    for i, ((fam, os_text, role), group) in enumerate(buckets.items(), 1):
        os_part = short_os(os_text)
        label = f"Checklist_{os_part}"
        if role and role.lower() not in os_part.lower():
            label += f"_{role}"
        targets.append({
            "index": i,
            "suggested_sheet": C.clean_sheet_name(label),
            "os_family": fam,
            "os": os_text,
            "role": role,
            "device": group[0].get("device", ""),
            "count": len(group),
            "hosts": [{"hostname": g.get("hostname", ""), "ip": g.get("ip", ""),
                       "env": g.get("env", ""), "vlan": g.get("vlan", ""),
                       "critical": g.get("critical", ""), "virt": g.get("virt", ""),
                       "standard": g.get("standard", "")} for g in group],
        })
    return targets


def summarise(path: Path) -> dict:
    from openpyxl import load_workbook

    wb = load_workbook(str(path), data_only=True, read_only=False)
    try:
        info = read_info(wb)
        assets = read_assets(wb)
        sheets = list(wb.sheetnames)
    finally:
        wb.close()

    targets = build_targets(assets)
    gaps = []
    for a in assets:
        miss = missing_fields(a)
        if miss:
            gaps.append({"row": a["row"], "hostname": a.get("hostname") or a.get("ip"),
                         "ip": a.get("ip"), "missing": miss})
    info_gaps = [k for k in ("customer", "system", "standard", "benchmark") if not info.get(k)]

    return {
        "master": str(path),
        "sheets": sheets,
        "info": info,
        "info_missing": info_gaps,
        "asset_count": len(assets),
        "assets": assets,
        "targets": targets,
        "asset_gaps": gaps,
        "families": dict(Counter(t["os_family"] for t in targets for _ in range(t["count"]))),
    }


def print_report(data: dict) -> None:
    C.hr("MASTER.XLSX — TÓM TẮT KHẢO SÁT")
    C.say(f"File: {data['master']}")
    C.say(f"Sheet: {', '.join(data['sheets'])}")

    C.hr("1. Thông tin khách hàng")
    labels = {
        "customer": "Khách hàng", "unit": "Đơn vị sử dụng", "system": "Hệ thống",
        "scope": "Hạng mục", "target": "Đối tượng", "vendor": "Đơn vị thực hiện",
        "method": "Hình thức", "start": "Bắt đầu", "end": "Kết thúc",
        "staff": "Nhân sự", "contact": "Đầu mối KH", "tools": "Công cụ",
        "va_tool": "Rà quét lỗ hổng", "audit_tool": "Kiểm tra cấu hình",
        "standard": "Tiêu chuẩn", "benchmark": "Benchmark áp dụng",
    }
    if not data["info"]:
        C.warn("sheet '1. Thông tin khách hàng' trống hoặc không có nhãn khớp.")
    for key, label in labels.items():
        val = data["info"].get(key, "")
        mark = "" if val else "   <-- THIẾU"
        C.say(f"  {label:<20}: {val or '(trống)'}{mark}")

    C.hr(f"2. Danh mục tài sản — {data['asset_count']} dòng có IP")
    if not data["asset_count"]:
        C.warn("sheet '2. Danh mục tài sản' không có dòng nào có IP.")
        C.say("  → DỪNG: cần bổ sung danh sách máy (hostname, IP, OS, vai trò) trước khi đi tiếp.")
        return

    C.say(f"  Phân bố họ HĐH: {data['families']}")
    for t in data["targets"]:
        role = t["role"] or "?"
        C.say(f"\n  [{t['index']}] {t['os'] or '(thiếu HĐH)'} · vai trò {role} "
              f"· {t['count']} máy · họ {t['os_family']}")
        C.say(f"      sheet gợi ý: {t['suggested_sheet']}")
        for h in t["hosts"][:6]:
            extra = " ".join(x for x in (h["env"], h["vlan"], h["critical"]) if x)
            C.say(f"        - {h['hostname'] or '(no hostname)':<24} {h['ip']:<16} {extra}")
        if t["count"] > 6:
            C.say(f"        … và {t['count'] - 6} máy nữa")

    C.hr("3. Ô còn thiếu trong Danh mục tài sản")
    if not data["asset_gaps"]:
        C.ok("không có dòng nào thiếu hostname / IP / HĐH / vai trò.")
    else:
        for g in data["asset_gaps"]:
            C.say(f"  dòng {g['row']:<4} {str(g['hostname'])[:26]:<26} "
                  f"thiếu: {', '.join(g['missing'])}")
        C.warn(f"{len(data['asset_gaps'])} dòng cần bổ sung trước khi chốt bộ tiêu chí.")

    C.hr("4. Ma trận bộ checklist cần xây")
    for t in data["targets"]:
        C.say(f"  · {t['suggested_sheet']:<32} ← {t['count']} máy "
              f"({t['os'] or '?'} / {t['role'] or '?'})")
    C.say("\nBước tiếp theo: hỏi 6 nhóm câu hỏi trong references/intake_questions.md "
          "(bỏ qua mục đã có ở trên).")


def main(argv: list[str] | None = None) -> int:
    C.ensure_utf8()
    p = argparse.ArgumentParser(
        description="Đọc Master.xlsx → tóm tắt tài sản, ô thiếu, ma trận checklist cần xây.",
        epilog=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("master", help="Đường dẫn Assets/Master.xlsx")
    p.add_argument("--json", metavar="PATH", help="Ghi kết quả JSON ('-' = stdout)")
    p.add_argument("--quiet", action="store_true", help="Không in báo cáo, chỉ ghi JSON")
    args = p.parse_args(argv)

    path = Path(args.master)
    if not path.exists():
        C.err(f"không thấy file: {path}")
        return 2
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        C.err(f"không phải Excel: {path.name}")
        return 2

    try:
        data = summarise(path)
    except Exception as exc:
        C.err(f"không đọc được Master: {exc}")
        return 3

    if not args.quiet:
        print_report(data)

    if args.json:
        payload = json.dumps(data, ensure_ascii=False, indent=2)
        if args.json == "-":
            print(payload)
        else:
            out = Path(args.json)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(payload, encoding="utf-8")
            C.ok(f"JSON: {out}")

    return 0 if data["asset_count"] else 4


if __name__ == "__main__":
    raise SystemExit(main())
