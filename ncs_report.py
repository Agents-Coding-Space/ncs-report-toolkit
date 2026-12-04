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

from ncs import (build_audit, build_master, build_va, checklist as ck_mod, config,
                 grouping, master_input, nessus, recalc, report, risk)  # noqa: E402

DEFAULT_CHECKLIST = ROOT / "Assets" / "Checklists" / "Checklist_Danh_gia_Goc.xlsx"
DEFAULT_MASTER = ROOT / "Assets" / "Master.xlsx"
DEFAULT_TEMPLATE = ROOT / "Assets" / "SAMPLE.docx"
DEFAULT_OUT = ROOT / "Outputs"
DEFAULT_CONFIG = ROOT / "Assets" / "config" / "ncs_config.json"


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
    p.add_argument("--zone-default", default="", metavar="ZONE",
                   help="Vùng mạng dùng khi Master/--zones chưa khai báo "
                        "(DMZ | LAN | MGMT). Bỏ trống = không tự đoán.")
    p.add_argument("--template", default=str(DEFAULT_TEMPLATE), metavar="DOCX",
                   help="SAMPLE.docx dùng để sinh báo cáo.")
    p.add_argument("--config", default=str(DEFAULT_CONFIG), metavar="JSON",
                   help="Cấu hình ma trận rủi ro / nhãn / màu "
                        "(mặc định Assets/config/ncs_config.json).")
    p.add_argument("--out", default=str(DEFAULT_OUT), metavar="DIR", help="Thư mục xuất.")
    p.add_argument("--project", metavar="NAME", help="Tên dự án (mặc định = tên thư mục .nessus).")
    p.add_argument("--date", metavar="DD/MM/YYYY", help="Ngày báo cáo (mặc định hôm nay).")
    p.add_argument("--customer", metavar="TEXT",
                   help="Tên khách hàng (mặc định đọc từ sheet '1. Thông tin khách hàng').")
    p.add_argument("--system", metavar="TEXT",
                   help="Tên hệ thống (mặc định đọc từ Master).")
    p.add_argument("--period", metavar="TEXT",
                   help="Thời gian đánh giá (mặc định = Ngày bắt đầu – Ngày kết thúc trong Master).")
    p.add_argument("--staff", metavar="TEXT",
                   help="Nhân sự thực hiện (mặc định đọc từ Master).")
    p.add_argument("--stage", default="all",
                   choices=["all", "va", "audit", "master", "report"],
                   help="Dừng sau bước chỉ định (mặc định all).")
    p.add_argument("--no-pdf", action="store_true", help="Không xuất PDF.")
    p.add_argument("--skip-report", action="store_true", help="Bỏ bước DOCX/PDF.")
    p.add_argument("--qa-only", action="store_true", help="Chỉ in đối soát, không ghi file.")
    p.add_argument("--force", action="store_true", help="Ghi đè kể cả khi file đang mở.")
    p.add_argument("--recalc-va", metavar="XLSX",
                   help="Tính lại điểm/mức trong file _VA.xlsx sau khi sửa dropdown vector "
                        "(không cần chạy lại toàn bộ).")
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
    return {rec["ip"]: rec["vlan"] for rec in master_input.read_assets(path)
            if rec.get("vlan")}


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
    """Ưu tiên (thấp → cao): Master template < Master lần trước < --assets < --zones."""
    layers: list[dict[str, str]] = [_zone_from_master(Path(args.master))]
    if out_dir:
        layers.append(_zone_from_master(Path(out_dir) / f"{project}_Master.xlsx"))
    layers.append(_zone_from_assets(_load_assets_override(args.assets)))
    if args.zones and Path(args.zones).exists():
        try:
            data = json.loads(Path(args.zones).read_text(encoding="utf-8"))
            if isinstance(data, dict):
                layers.append({str(k).strip(): str(v).strip() for k, v in data.items()})
        except Exception as exc:
            print(f"[WARN] zones.json lỗi: {exc}")

    zones: dict[str, str] = {}
    for layer in layers:
        zones.update({k: v for k, v in (layer or {}).items() if v})
    if getattr(args, "zone_default", ""):
        zones["*"] = args.zone_default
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
        try:
            ws = wb.active
            hdr = [str(ws.cell(1, c).value or "").strip().lower()
                   for c in range(1, ws.max_column + 1)]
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
        finally:
            wb.close()
    except Exception:
        return {}


def _period(info: dict) -> str:
    """Nối 'Ngày bắt đầu' – 'Ngày kết thúc' trong Master."""
    start, end = info.get("start", ""), info.get("end", "")
    if start and end:
        return f"{start} – {end}"
    return start or end or ""


def _meta_from(args, info: dict) -> dict:
    """CLI ghi đè Master; Master ghi đè mặc định."""
    return {
        "customer": args.customer or info.get("customer", ""),
        "system": args.system or info.get("system", ""),
        "staff": args.staff or info.get("staff", ""),
        "period": args.period or _period(info),
        "contract_no": info.get("contract_no", ""),
        "contract_date": info.get("contract_date", ""),
        "contract": info.get("contract", "") or info.get("basis", ""),
        "approval_doc": info.get("agreement", "") or info.get("basis", ""),
        "approval_date": info.get("contract_date", ""),
        "author": info.get("author", ""),
        "reviewer": info.get("reviewer", ""),
        "approver": info.get("approver", ""),
        "classification": info.get("classification", ""),
        "benchmark": info.get("benchmark", "") or info.get("standard", ""),
        "va_tool": info.get("va_tool", ""),
        "doc_name": info.get("doc_name", ""),
        "version": info.get("version", ""),
        "issued": info.get("issued", ""),
    }


def _warn_inputs(info: dict, hosts, rows) -> list[str]:
    """Input tay còn thiếu → WARNING nhưng KHÔNG dừng chạy."""
    out: list[str] = []
    need = {"customer": "Tên khách hàng", "system": "Hệ thống thông tin",
            "staff": "Nhân sự thực hiện", "start": "Ngày bắt đầu đánh giá"}
    miss = [lab for key, lab in need.items() if not info.get(key)]
    if miss:
        out.append("Thiếu input bắt buộc trong Master «1. Thông tin khách hàng»: "
                   + ", ".join(miss) + " — vẫn chạy, các ô này để trống.")
    soft = [lab for key, lab in (("contract_no", "Số hợp đồng"),
                                 ("contract_date", "Ngày ký hợp đồng"),
                                 ("end", "Ngày kết thúc đánh giá"),
                                 ("author", "Người lập"),
                                 ("approver", "Người phê duyệt")) if not info.get(key)]
    if soft:
        out.append("Thiếu input tuỳ chọn trong Master: " + ", ".join(soft) + ".")

    no_role = [h.ip for h in hosts if not h.role]
    no_owner = [h.ip for h in hosts if not h.owner]
    no_asset = [h.ip for h in hosts if not h.asset_id]
    if no_role or no_owner:
        out.append(f"{len(no_role)} host chưa có Vai trò, {len(no_owner)} host chưa có Owner "
                   f"trong «2. Danh mục tài sản» — báo cáo dùng giá trị suy diễn.")
    if no_asset:
        sample = ", ".join(no_asset[:3]) + ("…" if len(no_asset) > 3 else "")
        out.append(f"{len(no_asset)} host chưa có dòng trong «2. Danh mục tài sản» ({sample}) — "
                   f"cần bổ sung để có Asset_ID / Vai trò / Vùng mạng.")
    n_manual = sum(1 for r in rows if r.get("manual"))
    if n_manual:
        out.append(f"{n_manual} dòng VA thiếu CVSS → phải nhập tay 'Mức độ (báo cáo)'.")
    return out


def _qa(counters: dict, groups: list[dict], hosts, checklist, rows=None,
        input_warns: list[str] | None = None) -> dict:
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
    return {"pass": 2 - len(fails) + 1 if fails else 3, "fail": fails,
            "warn": list(input_warns or []) + warns}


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

    if args.recalc_va:
        config.load(args.config)
        config.apply()
        out = recalc.recalc(Path(args.recalc_va))
        print(f"Đã tính lại {out['rows']} dòng → {out['path']}")
        return 0

    if not args.nessus:
        print("[ERR] cần --nessus <file|dir>")
        return 2

    config.load(args.config)
    config.apply()
    for w in config.WARNED:
        print(f"[WARN] config: {w}")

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

    # ---- Master = nguồn chuẩn: metadata + danh mục tài sản (chỉ đọc)
    master_path = Path(args.master)
    info = master_input.read_info(master_path)
    declared = master_input.read_assets(master_path)
    match_res = master_input.apply_assets(scan.hosts, declared)
    if declared:
        print(f"      Master: {len(declared)} tài sản khai báo · Matched "
              f"{len(match_res['matched'])} · Unmatched {len(match_res['unmatched'])} · "
              f"Missing {len(match_res['missing'])}")
    else:
        print(f"      [WARN] {master_path.name}: chưa có dòng tài sản nào (IP) — "
              f"bỏ qua ghép Danh mục tài sản.")

    zones = _load_zones(args, out_dir, project)
    fallback_zone = config.get("risk", "fallback_zone", "LAN")
    default_zone = zones.pop("*", "") or fallback_zone
    for h in scan.hosts:
        h.zone = zones.get(h.ip, h.zone or default_zone)
    if not zones and not any(getattr(h, "zone", "") for h in scan.hosts):
        print(f"      [WARN] Chưa khai báo «Vùng mạng / VLAN» (Master cột K) — "
              f"Exposure tạm tính theo LAN (Trung bình). Nhập cột K để chính xác.")

    print(f"[2/5] Gộp (host, plugin) + gom nhóm …")
    rows, dedup_c = nessus.dedup_vulns(scan.hosts)
    for r in rows:
        risk.annotate(r, r["host"].zone or default_zone, default_zone)
    groups, zm = grouping.build_groups(rows)
    counters = {**scan.counters, **zm}
    counters["pairs"] = dedup_c.get("pairs", 0)
    counters["multi_output"] = dedup_c.get("multi_output", 0)
    print(f"      {len(rows)} dòng · {len(groups)} nhóm · "
          f"Crit {zm['sum_crit']}/{zm['total_crit']} · High {zm['sum_high']}/{zm['total_high']}")

    input_warns = _warn_inputs(info, scan.hosts, rows)
    for w in input_warns:
        print(f"      [WARN] {w}")

    print(f"[3/5] Đọc checklist …")
    ck = ck_mod.load(args.checklist)
    print(f"      WIN {len(ck.criteria('WIN'))} · LNX {len(ck.criteria('LNX'))} tiêu chí")

    _print_recon(counters, groups, scan.hosts, ck)

    if args.qa_only:
        qa = _qa(counters, groups, scan.hosts, ck, rows, input_warns)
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
        "declared": declared,
        "meta": _meta_from(args, info),
        "fallback_zone": fallback_zone,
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

    qa = _qa(counters, groups, scan.hosts, ck, rows, input_warns)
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
