#!/usr/bin/env python3
"""BƯỚC 2 — Đọc Excel đã review → đồng bộ Master → xuất báo cáo DOCX/PDF.

Chạy không tham số để chọn hệ thống bằng menu:

    python generate_report.py

Hoặc chỉ định trực tiếp:

    python generate_report.py --all
    python generate_report.py --system DEMO_SYSTEM [--pdf]
    python generate_report.py --va "outputs/X/<Host>-<IP>/<Host>-<IP>_VA.xlsx"

Trước khi chạy: mở `<Hostname>-<IP>_VA.xlsx` của từng máy, chỉnh dropdown
CVSS/Exposure, nhập cột "Ảnh hưởng" rồi Ctrl+S (để Excel lưu giá trị công thức).
Có thể sửa cả `_Audit.xlsx` (thêm dòng/nhóm tiêu chí) — bước 2 đọc lại.
"""
from __future__ import annotations

import argparse
import re
import sys
import warnings
from dataclasses import replace
from pathlib import Path

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from src import audit_read, config, pipeline, sanitizer  # noqa: E402
from src.menu import select  # noqa: E402


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="generate_report.py",
        description="Đọc _VA.xlsx/_Audit.xlsx đã review → Master + DOCX/PDF (bước 2/2).",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    p.add_argument("--out", default=str(pipeline.OUTPUTS), metavar="DIR",
                   help="Thư mục chứa kết quả parse (mặc định outputs/).")
    p.add_argument("--va", action="append", metavar="XLSX",
                   help="File _VA.xlsx cụ thể (bỏ qua menu).")
    p.add_argument("--nessus", action="append", metavar="PATH",
                   help="Nguồn .nessus (file/thư mục) cho hệ thống đang xuất — "
                        "dùng khi nguồn không nằm trong inputs/ hay Evidence/.nessus/.")
    p.add_argument("--system", metavar="NAME", help="Tên hệ thống cần xuất báo cáo.")
    p.add_argument("--all", action="store_true", help="Xuất mọi hệ thống, không hỏi.")
    p.add_argument("--checklist", metavar="XLSX",
                   help="Checklist cụ thể (mặc định: manifest.json → inputs/<DuAn>/Checklist*.xlsx).")
    p.add_argument("--master", metavar="XLSX",
                   help="Master cụ thể (mặc định: manifest.json → inputs/<DuAn>/Master*.xlsx).")
    p.add_argument("--template", default=str(pipeline.DEFAULT_TEMPLATE), metavar="DOCX")
    p.add_argument("--config", default=str(pipeline.DEFAULT_CONFIG), metavar="JSON")
    p.add_argument("--assets", metavar="XLSX")
    p.add_argument("--zones", metavar="JSON")
    p.add_argument("--zone-default", default="", metavar="ZONE")
    p.add_argument("--date", metavar="DD/MM/YYYY")
    p.add_argument("--customer", metavar="TEXT")
    p.add_argument("--system-name", metavar="TEXT")
    p.add_argument("--period", metavar="TEXT")
    p.add_argument("--staff", metavar="TEXT")
    p.add_argument("--pdf", action="store_true",
                   help="Xuất thêm file .pdf (mặc định chỉ sinh .docx và cập nhật Mục lục).")
    p.add_argument("--no-pdf", action="store_true",
                   help=argparse.SUPPRESS)
    master_mode = p.add_mutually_exclusive_group()
    master_mode.add_argument("--no-master", action="store_true", help="Không đồng bộ lại Master.")
    master_mode.add_argument("--master-only", action="store_true",
                             help="Chỉ đồng bộ Master từ VA/Audit; không xuất DOCX/PDF.")
    p.add_argument("--no-audit-read", action="store_true",
                   help="Không đọc lại _Audit.xlsx (giữ kết quả từ .nessus).")
    p.add_argument("--show-warning", action="store_true",
                   help="Hiển thị thêm cột Cảnh báo trong các bảng tổng kết Audit (2.1, 2.2, 5.2.x).")
    p.add_argument("--no-unmask", action="store_true",
                   help="Tắt tự động giải mã token ẩn danh trong outputs/ trước khi đọc VA/Audit.")
    p.add_argument("--map", metavar="JSON",
                   help="File secret_map.json dùng giải mã tại chỗ (mặc định tự dò Masked/.maps/).")
    return p


def _find_va_files(root: Path) -> list[Path]:
    return sorted(f for f in root.rglob("*_VA.xlsx")
                  if not f.name.startswith("~$") and f.is_file())


def find_systems(base: Path) -> dict[str, Path]:
    """{tên hệ thống: thư mục} — hệ thống có ít nhất 1 `*_VA.xlsx` trong cây con."""
    out = {}
    if not base.exists():
        return out
    for d in sorted(p for p in base.iterdir() if p.is_dir()):
        if _find_va_files(d):
            out[d.name] = d
    return out


def find_source(name: str) -> list[Path]:
    """Tìm .nessus nguồn theo tên hệ thống (bỏ hậu tố _v2, _v3)."""
    base = re.sub(r"_v\d+$", "", name)
    for root in (pipeline.INPUTS, pipeline.INPUTS_LEGACY):
        for cand in (root / name, root / base):
            if cand.is_dir():
                files = sorted(cand.rglob("*.nessus"))
                if files:
                    return files
        f = root / f"{base}.nessus"
        if f.exists():
            return [f]
    return []


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    config.load(args.config)
    config.apply()
    for w in config.WARNED:
        print(f"[WARN] config: {w}")

    opts = pipeline.Options(
        template=Path(args.template), config_path=Path(args.config),
        zones=args.zones, assets=args.assets, zone_default=args.zone_default,
        customer=args.customer or "", system=args.system_name or "",
        period=args.period or "", staff=args.staff or "", date=args.date or "",
        show_warning=bool(args.show_warning or config.get("report", "show_warning", False)))

    base = Path(args.out)
    # 1) nhóm file _VA theo hệ thống
    if args.va:
        groups: dict[str, tuple[Path, list[Path]]] = {}
        for v in args.va:
            p = Path(v)
            if p.name.startswith("~$"):
                continue
            name = p.parent.parent.name if p.parent.name == "xlsx" else p.parent.name
            sys_dir = p.parent.parent.parent if p.parent.name == "xlsx" else p.parent.parent
            groups.setdefault(name, (sys_dir, []))[1].append(p)
    else:
        pipeline.ensure_dirs(pipeline.INPUTS, base)
        found = find_systems(base)
        if not found:
            print(f"[ERR] không thấy file *_VA.xlsx trong {base}/*/ — "
                  f"chạy parse_nessus.py trước.")
            return 2
        if not (args.all or args.system):
            names = select(list(found), "HỆ THỐNG CẦN XUẤT BÁO CÁO")
            if not names:
                print("Không chọn gì — thoát.")
                return 0
            found = {k: v for k, v in found.items() if k in names}
        elif args.system:
            if args.system not in found:
                print(f"[ERR] không có hệ thống '{args.system}' trong {base}")
                return 2
            found = {args.system: found[args.system]}
        groups = {name: (d, _find_va_files(d)) for name, d in found.items()}
    rc = 0
    for name, (sys_dir, vas) in groups.items():
        print(f"\n{'=' * 70}\n### {name}  ({len(vas)} máy)\n{'=' * 70}")
        sanitizer.auto_unmask_xlsx(
            sys_dir, map_arg=args.map, no_unmask=args.no_unmask, root=ROOT,
        )

        # Nguồn .nessus: manifest.json (Bước 1) → CLI → inputs/ → Evidence/
        manifest = pipeline.read_manifest(sys_dir)
        paths = [pipeline.abs_path(p) for p in (manifest.get("nessus_paths") or [])]
        paths = [p for p in paths if p.exists()]
        if paths:
            print(f"  [INFO] .nessus từ manifest.json: {len(paths)} file")
        if not paths:
            paths = find_source(name)
        if not paths and args.nessus:
            paths = [p for raw in args.nessus for p in
                     (sorted(Path(raw).rglob("*.nessus")) if Path(raw).is_dir()
                      else [Path(raw)] if Path(raw).exists() else [])]
        if not paths:
            print(f"[ERR] không tìm thấy .nessus nguồn cho '{name}' trong "
                  f"{pipeline.INPUTS} / {pipeline.INPUTS_LEGACY}")
            rc = 1
            continue

        # Checklist/Master: CLI > manifest.json > inputs/<DuAn>/ > inputs/ dùng chung > mặc định
        ck_path, ck_src = pipeline.resolve_checklist(args.checklist, pipeline.INPUTS,
                                                     name, manifest, paths)
        ms_path, ms_src = pipeline.resolve_master(args.master, pipeline.INPUTS,
                                                  name, manifest, paths)
        print(f"  [INFO] checklist: {ck_path}  ({ck_src})")
        print(f"  [INFO] master   : {ms_path}  ({ms_src})")
        sys_opts = replace(opts, checklist=ck_path, master=ms_path,
                           explicit_master=bool(args.master))

        try:
            ctx = pipeline.load_system(pipeline.System(name, paths), sys_opts, sys_dir)
        except Exception as exc:
            print(f"[ERR] {name}: {exc}")
            rc = 1
            continue

        for w in pipeline.apply_va_edits(ctx, vas, warn_missing_impact=False):
            print(f"  [WARN] {w}")

        n_vi = pipeline.apply_va_groups_vi(ctx, sys_dir)
        if n_vi:
            print(f"  [OK] nạp {n_vi} nhóm tiếng Việt từ va_groups_vi.json")

        mg = pipeline.apply_master_va_grouped(ctx, sys_dir, name, master_path=ms_path)
        mg_parts = [
            f"{mg[k]} {lbl}"
            for k, lbl in (
                ("impact", "Ảnh hưởng"),
                ("description", "Mô tả"),
                ("solutions", "Khuyến nghị"),
                ("title", "Nguyên nhân gốc"),
            )
            if mg.get(k)
        ]
        if mg_parts:
            print(f"  [OK] đọc lại từ sheet VA_Grouped: {' · '.join(mg_parts)}")

        missing_imp = [g["code"] for g in ctx["groups"] if not (g.get("impact") or "").strip()]
        if missing_imp:
            print(f"  [WARN] {len(missing_imp)} nhóm chưa nhập 'Ảnh hưởng' — để trống + highlight vàng.")

        if not args.no_audit_read:
            n = _apply_audit_edits(ctx, sys_dir)
            if n:
                print(f"  [OK] đọc lại Checklist từ {n} file _Audit.xlsx")

        if not args.no_master:
            print("[1/3] Đồng bộ Master …")
            from src import build_master
            res = build_master.build(ctx, sys_dir / f"{name}_Master.xlsx",
                                     template=ms_path,
                                     preserve_existing=not bool(args.master))
            print(f"      {res['path']}")

        if args.master_only:
            print(f"\nXong: {sys_dir} (chỉ đồng bộ Master)")
            continue

        do_pdf = bool(args.pdf and not args.no_pdf)
        pipeline.write_report(ctx, sys_dir, sys_opts, export_pdf=do_pdf)
        manifest = pipeline.update_manifest(
            sys_dir, stages=["report"],
            report=pipeline.rel_path(sys_dir / f"{name}_Report.docx", sys_dir))
        print(f"  [INFO] manifest: {manifest}")
        print(f"\nXong: {sys_dir}")
    return rc


def _apply_audit_edits(ctx: dict, sys_dir: Path) -> int:
    """Đọc lại sheet Checklist từ các file Audit trong cây thư mục hệ thống."""
    by_ip = {h.ip: h for h in ctx["hosts"]}
    n = 0
    for f in sorted(sys_dir.rglob("*_Audit.xlsx")):
        if f.name.startswith("~$") or not f.is_file():
            continue
        data = audit_read.read(f)
        for w in data.get("warn") or []:
            print(f"  [WARN] {f.name}: {w}")
        rows = data.get("rows") or []
        if not rows:
            continue
        ip = _ip_from_name(f)
        host = by_ip.get(ip) or next((h for h in ctx["hosts"]
                                      if h.ip in f.name), None)
        if host is None:
            print(f"  [WARN] {f.name}: không khớp được host nào")
            continue
        audit_read.apply_to_audits(host, rows)
        n += 1
    return n


def _ip_from_name(path: Path) -> str:
    """`WEB-01-192.0.2.10_Audit.xlsx` → `192.0.2.10`."""
    m = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", path.stem)
    return m.group(1) if m else ""


if __name__ == "__main__":
    raise SystemExit(main())
