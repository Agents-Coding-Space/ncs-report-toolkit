#!/usr/bin/env python3
"""NCS Report Toolkit — một điểm vào duy nhất.

Ví dụ:
  python ncs_report.py --nessus "Evidence/.nessus/1.DEMO_SYSTEM" --project 1.DEMO_SYSTEM
  python ncs_report.py --nessus a.nessus --nessus b.nessus --stage va
  python ncs_report.py --nessus DIR --stage report --no-pdf
  python ncs_report.py --nessus DIR --zones zones.json --out Outputs/XYZ

Sản phẩm (mặc định, --stage all):
  Outputs/<project>/<project>_VA.xlsx
  Outputs/<project>/<project>_Audit.xlsx
  Outputs/<project>/<project>_Master.xlsx
  Outputs/<project>/<project>_BaoCao.docx (+ .pdf nếu có Word)
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from ncs import build_audit, build_master, build_va, checklist as ck_mod, grouping, nessus, report, risk  # noqa: E402

DEFAULT_CHECKLIST = ROOT / "Assets" / "Checklists" / "Checklist_Danh_gia_Goc.xlsx"
DEFAULT_MASTER = ROOT / "Assets" / "Master.xlsx"
DEFAULT_TEMPLATE = ROOT / "Assets" / "SAMPLE.docx"
DEFAULT_OUT = ROOT / "Outputs"


# ---------------------------------------------------------------- CLI
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="ncs_report.py",
        description="Chuyển .nessus + checklist → VA/Audit/Master xlsx → DOCX/PDF.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    p.add_argument("--nessus", action="append", metavar="PATH",
                   help="File hoặc thư mục .nessus (lặp lại được).")
    p.add_argument("--checklist", default=str(DEFAULT_CHECKLIST), metavar="XLSX",
                   help="Checklist gốc (mặc định Assets/Checklists/Checklist_Danh_gia_Goc.xlsx).")
    p.add_argument("--master", default=str(DEFAULT_MASTER), metavar="XLSX",
                   help="Master template (mặc định Assets/Master.xlsx).")
    p.add_argument("--assets", metavar="XLSX", help="Excel/JSON phụ trợ điền thông tin tài sản.")
    p.add_argument("--zones", metavar="JSON",
                   help='{"10.0.0.1": "DMZ"} — vùng mạng theo IP (ưu tiên cao nhất).')
    p.add_argument("--template", default=str(DEFAULT_TEMPLATE), metavar="DOCX",
                   help="SAMPLE.docx dùng để sinh báo cáo.")
    p.add_argument("--out", default=str(DEFAULT_OUT), metavar="DIR", help="Thư mục xuất.")
    p.add_argument("--project", metavar="NAME", help="Tên dự án (mặc định = tên thư mục .nessus).")
    p.add_argument("--date", metavar="DD/MM/YYYY", help="Ngày báo cáo (mặc định hôm nay).")
    p.add_argument("--customer", metavar="TEXT", help="Tên khách hàng.")
    p.add_argument("--system", metavar="TEXT", help="Tên hệ thống thông tin.")
    p.add_argument("--period", metavar="TEXT", help="Thời gian đánh giá.")
    p.add_argument("--staff", metavar="TEXT", help="Nhân sự thực hiện.")
    p.add_argument("--stage", default="all",
                   choices=["all", "va", "audit", "master", "report"],
                   help="Dừng sau bước chỉ định (mặc định all).")
    p.add_argument("--no-pdf", action="store_true", help="Không xuất PDF.")
    p.add_argument("--skip-report", action="store_true", help="Bỏ bước DOCX/PDF.")
    p.add_argument("--qa-only", action="store_true", help="Chỉ in đối soát, không ghi file.")
    p.add_argument("--force", action="store_true", help="Ghi đè kể cả khi file đang mở.")
    return p


# ---------------------------------------------------------------- helpers
def _pick_project(args) -> str:
    if args.project:
        return args.project
    for raw in args.nessus or []:
        p = Path(raw)
        if p.is_dir():
            return p.name
    return "DuAn"


def _zone_from_master(path: Path) -> dict[str, str]:
    """Đọc cột K (Vùng mạng / VLAN) của sheet '2. Danh mục tài sản'."""
    out: dict[str, str] = {}
    if not path or not Path(path).exists():
        return out
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(path), data_only=True)
        if "2. Danh mục tài sản" not in wb.sheetnames:
            return out
        ws = wb["2. Danh mục tài sản"]
        for r in range(7, ws.max_row + 1):
            ip = ws.cell(r, 3).value
            vlan = ws.cell(r, 11).value
            if ip and vlan and str(vlan).strip() not in ("—", "-", "N/A", ""):
                out.setdefault(str(ip).strip(), str(vlan).strip())
    except Exception as exc:
        print(f"[WARN] đọc Master để lấy vùng mạng: {exc}")
    return out


def _zone_from_assets(assets: dict) -> dict[str, str]:
    """Lấy 'vlan' / 'zone' từ --assets (JSON hoặc Excel)."""
    out: dict[str, str] = {}
    for ip, rec in (assets or {}).items():
        if not isinstance(rec, dict):
            continue
        z = rec.get("vlan") or rec.get("zone") or rec.get("vùng mạng")
        if z:
            out[str(ip).strip()] = str(z).strip()
    return out


def _load_zones(args, out_dir: Path | None = None, project: str = "") -> dict[str, str]:
    """Ưu tiên: --zones > --assets (vlan/zone) > Master lần trước > Master template."""
    zones: dict[str, str] = {}

    # 3. Master của lần chạy trước (nguồn thực tế nhất)
    if out_dir:
        prev = Path(out_dir) / f"{project}_Master.xlsx"
        zones.update(_zone_from_master(prev))

    # 2. --assets (vlan / zone theo IP)
    for ip, z in _zone_from_assets(_load_assets_override(args.assets)).items():
        zones.setdefault(ip, z)

    # 4. Master template (nếu có điền sẵn)
    for ip, z in _zone_from_master(Path(args.master)).items():
        zones.setdefault(ip, z)

    # 1. --zones ghi đè tất cả
    if args.zones and Path(args.zones).exists():
        try:
            data = json.loads(Path(args.zones).read_text(encoding="utf-8"))
            if isinstance(data, dict):
                zones.update({str(k).strip(): str(v).strip() for k, v in data.items()})
        except Exception as exc:
            print(f"[WARN] zones.json lỗi: {exc}")
    return zones


def _load_assets_override(path: str | None) -> dict:
    if not path:
        return {}
    p = Path(path)
    if not p.exists():
        return {}
    if p.suffix.lower() == ".json":
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            return {}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(p), data_only=True)
        ws = wb.active
        hdr = [str(ws.cell(1, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
        if "ip" not in hdr:
            return {}
        ip_col = hdr.index("ip") + 1
        out = {}
        for r in range(2, ws.max_row + 1):
            ip = ws.cell(r, ip_col).value
            if not ip:
                continue
            rec = {}
            for c, name in enumerate(hdr, 1):
                if name and name != "ip":
                    rec[name] = ws.cell(r, c).value
            out[str(ip).strip()] = rec
        return out
    except Exception:
        return {}


def _qa(counters: dict, groups: list[dict], hosts, checklist, rows=None) -> dict:
    fails, warns = [], []
    if counters.get("sum_crit") != counters.get("total_crit"):
        fails.append(f"Zero-Miss Crit: {counters.get('sum_crit')} != {counters.get('total_crit')}")
    if counters.get("sum_high") != counters.get("total_high"):
        fails.append(f"Zero-Miss High: {counters.get('sum_high')} != {counters.get('total_high')}")
    if not groups:
        fails.append("Không có nhóm lỗ hổng nào được tạo")
    for h in hosts:
        if not h.os_family:
            warns.append(f"{h.ip}: không nhận diện được hệ điều hành")
        if not h.credentialed:
            warns.append(f"{h.ip}: quét KHÔNG xác thực (kết quả audit có thể thiếu)")
        idx = checklist.index(h.os_family)
        if h.os_family and not idx:
            warns.append(f"{h.ip}: không có checklist cho {h.os_family}")
            continue
        if idx:
            missing = [a.code for a in h.audits if a.code not in idx]
            if missing:
                warns.append(f"{h.ip}: {len(missing)} mã Nessus không có trong checklist")
            absent = [c.code for c in checklist.criteria(h.os_family)
                      if not any(a.code == c.code for a in h.audits)]
            if absent:
                warns.append(f"{h.ip}: {len(absent)} mã checklist không có trong .nessus "
                             f"({', '.join(absent[:4])}{'…' if len(absent) > 4 else ''})")
    no_zone = [h.ip for h in hosts if not (h.zone or "").strip()]
    if no_zone:
        n_blank = sum(1 for r in (rows or []) if not r.get("exposure"))
        warns.append(f"{len(no_zone)} host chưa khai báo vùng mạng → {n_blank} dòng Exposure/Rủi ro "
                     f"để trống ({', '.join(no_zone[:4])}{'…' if len(no_zone) > 4 else ''})")
    return {"pass": 2 - len(fails) + 1 if fails else 3, "fail": fails, "warn": warns}


def _print_recon(counters, groups, hosts, checklist):
    print("\n=== ĐỐI SOÁT ===")
    print(f"  ReportItem đọc được        : {counters.get('items', 0)}")
    print(f"  → item compliance (Audit)  : {counters.get('compliance', 0)}")
    print(f"  → item lỗ hổng severity≥1  : {counters.get('vuln_ge1', 0)}")
    print(f"  → cặp (host, plugin)       : {counters.get('pairs', 0)}")
    print(f"  → nhóm nguyên nhân         : {len(groups)}")
    print(f"  Zero-Miss Crit             : {counters.get('sum_crit')}/{counters.get('total_crit')}")
    print(f"  Zero-Miss High             : {counters.get('sum_high')}/{counters.get('total_high')}")
    print("\n  Mã kiểm tra:")
    for h in hosts:
        idx = checklist.index(h.os_family)
        n_codes = len({a.code for a in h.audits})
        print(f"    {h.ip:<18} {h.os_family or '?':<4} "
              f"{n_codes}/{len(idx)} mã  credentialed={h.credentialed}")


# ---------------------------------------------------------------- main
def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if not args.nessus:
        print("[ERR] cần --nessus <file|dir>")
        return 2

    project = _pick_project(args)
    date = args.date or datetime.now().strftime("%d/%m/%Y")
    out_dir = Path(args.out) / project
    out_dir.mkdir(parents=True, exist_ok=True)

    print(f"[1/5] Đọc .nessus …")
    scan = nessus.parse_paths(args.nessus)
    if not scan.files:
        print("[ERR] không tìm thấy file .nessus nào trong đường dẫn đã cho")
        return 1
    if not scan.hosts:
        print(f"[ERR] đã đọc {len(scan.files)} file nhưng không có ReportHost nào")
        return 1
    print(f"      {len(scan.files)} file · {len(scan.hosts)} host · "
          f"{scan.counters.get('items', 0)} ReportItem")

    zones = _load_zones(args, out_dir, project)
    for h in scan.hosts:
        h.zone = zones.get(h.ip, "")

    print(f"[2/5] Gộp (host, plugin) + gom nhóm …")
    rows, dedup_c = nessus.dedup_vulns(scan.hosts)
    for r in rows:
        risk.annotate(r, zones.get(r["host"].ip, ""))
    groups, zm = grouping.build_groups(rows)
    counters = {**scan.counters, **zm}
    counters["pairs"] = dedup_c.get("pairs", 0)
    counters["multi_output"] = dedup_c.get("multi_output", 0)
    print(f"      {len(rows)} dòng · {len(groups)} nhóm · "
          f"Crit {zm['sum_crit']}/{zm['total_crit']} · High {zm['sum_high']}/{zm['total_high']}")

    print(f"[3/5] Đọc checklist …")
    ck = ck_mod.load(args.checklist)
    print(f"      WIN {len(ck.criteria('WIN'))} · LNX {len(ck.criteria('LNX'))} tiêu chí")

    _print_recon(counters, groups, scan.hosts, ck)

    if args.qa_only:
        qa = _qa(counters, groups, scan.hosts, ck, rows)
        print(f"\nQA: {qa['pass']} PASS · {len(qa['fail'])} FAIL · {len(qa['warn'])} WARN")
        for w in qa["warn"][:20]:
            print(f"  WARN {w}")
        for f in qa["fail"]:
            print(f"  FAIL {f}")
        return 1 if qa["fail"] else 0

    note = (f"Dự án: {project}  •  Đối soát VA: {counters.get('items', 0)} ReportItem → "
            f"{counters.get('pairs', 0)} cặp (host, plugin) → {len(groups)} dòng gộp.  "
            f"Đối soát Audit: {counters.get('compliance', 0)} item → "
            f"{len({(h.ip, a.code) for h in scan.hosts for a in h.audits})} cặp (host, mã).")

    base_ctx = {
        "project": project, "date": date, "hosts": scan.hosts, "groups": groups,
        "rows": rows, "counters": counters, "checklist": ck, "note": note,
        "assets": _load_assets_override(args.assets),
        "meta": {
            "customer": args.customer or "", "system": args.system or project,
            "period": args.period or date, "staff": args.staff or "NCS",
        },
    }

    outputs = {}
    stage = args.stage
    if stage in ("all", "va"):
        print(f"[4/5] Xuất VA …")
        outputs["va"] = build_va.build(base_ctx, out_dir / f"{project}_VA.xlsx")
        print(f"      {outputs['va']['path']}")

    if stage in ("all", "audit"):
        print(f"[4/5] Xuất Audit …")
        outputs["audit"] = build_audit.build(base_ctx, out_dir / f"{project}_Audit.xlsx")
        print(f"      {outputs['audit']['path']}")

    if stage in ("all", "master"):
        print(f"[4/5] Xuất Master …")
        outputs["master"] = build_master.build(base_ctx, out_dir / f"{project}_Master.xlsx",
                                              template=Path(args.master))
        rec = outputs["master"]["matched"]
        print(f"      {outputs['master']['path']}")
        print(f"      Matched {len(rec['matched'])} · Missing {len(rec['missing'])} · "
              f"Unmatched {len(rec['unmatched'])}")
        if outputs["master"]["backup"]:
            print(f"      Backup: {outputs['master']['backup']}")

    if stage in ("all", "report") and not args.skip_report:
        print(f"[5/5] Sinh báo cáo …")
        docx_path = out_dir / f"{project}_BaoCao.docx"
        outputs["report"] = report.build(base_ctx, docx_path, Path(args.template))
        print(f"      {outputs['report']['path']}")
        if not args.no_pdf:
            pdf = report.export_pdf(docx_path)
            if pdf:
                outputs["pdf"] = pdf
                print(f"      {pdf}")
            else:
                print("      [WARN] không xuất được PDF (thiếu Word COM?)")

    qa = _qa(counters, groups, scan.hosts, ck, rows)
    print(f"\nQA: {qa['pass']} PASS · {len(qa['fail'])} FAIL · {len(qa['warn'])} WARN")
    for f in qa["fail"]:
        print(f"  FAIL {f}")
    for w in qa["warn"][:10]:
        print(f"  WARN {w}")
    if len(qa["warn"]) > 10:
        print(f"  … (+{len(qa['warn']) - 10} cảnh báo khác)")
    print(f"\nXong. Thư mục: {out_dir}")
    return 1 if qa["fail"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
