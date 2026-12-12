"""Cổng CLI thống nhất cho ncs-report-toolkit (v2.0.3).

Các lệnh con (kèm assets):
 init, parse, parse-docx, recalc-docx, review, merge-audit, mask, unmask, report, assets, status, cis
"""
from __future__ import annotations

import argparse
import re
import sys
import warnings
from dataclasses import replace
from pathlib import Path

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from . import audit_metrics, audit_read, audit_review, build_audit, build_master, checklist as ck_mod, config, docx_tools, nessus, pipeline, report, sanitizer, workspace  # noqa: E402
from .menu import select  # noqa: E402


# ---------------------------------------------------------------- helpers chung
def _add_advanced_meta_args(p: argparse.ArgumentParser, *, include_template: bool = False) -> None:
    adv = p.add_argument_group("Tuỳ chọn nâng cao (ghi đè project.json)")
    if include_template:
        adv.add_argument("--template", default=str(pipeline.DEFAULT_TEMPLATE), metavar="DOCX",
                         help="File mẫu Word dùng làm khung báo cáo.")
    adv.add_argument("--config", default=str(pipeline.DEFAULT_CONFIG), metavar="JSON",
                     help="File cấu hình nhóm VA, overrides.")
    adv.add_argument("--checklist", metavar="XLSX", help="Checklist cụ thể.")
    adv.add_argument("--master", metavar="XLSX", help="Master cụ thể.")
    adv.add_argument("--assets", metavar="PATH", help="Excel/JSON phụ trợ thông tin tài sản.")
    adv.add_argument("--zones", metavar="JSON", help='Map IP -> vùng mạng (JSON string hoặc file).')
    adv.add_argument("--zone-default", default="", metavar="ZONE", help="Vùng mạng mặc định.")
    adv.add_argument("--date", metavar="DD/MM/YYYY", help="Ngày báo cáo.")
    adv.add_argument("--customer", metavar="TEXT", help="Tên khách hàng.")
    adv.add_argument("--system-name", metavar="TEXT", help="Tên hệ thống thông tin trong báo cáo.")
    adv.add_argument("--period", metavar="TEXT", help="Đợt đánh giá.")
    adv.add_argument("--staff", metavar="TEXT", help="Nhân sự thực hiện.")
    adv.add_argument("--workers", type=int, default=None, metavar="N",
                     help="Số tiến trình song song (mặc định tự động, 1 = tuần tự).")
    adv.add_argument("--audit-cols", metavar="KEYS", default=None,
                     help='Cột trạng thái Audit hiển thị trong bảng tổng kết, vd "PASSED,FAILED,CAUTION" hoặc "Đạt,Không đạt,Cảnh báo" (mặc định theo ncs_config.json).')


def _add_workers_arg(p: argparse.ArgumentParser) -> None:
    adv = p.add_argument_group("Tuỳ chọn hiệu năng")
    adv.add_argument("--workers", type=int, default=None, metavar="N",
                     help="Số tiến trình song song (mặc định tự động, 1 = tuần tự).")


def _load_config(config_path: str | Path) -> None:
    config.load(config_path)
    config.apply()
    for w in config.WARNED:
        print(f"[WARN] config: {w}")


def _apply_audit_cols(args) -> list[str]:
    """Resolve cột Audit từ --audit-cols/--show-warning/config và ghi đè vào config runtime."""
    cols = audit_metrics.resolve_summary_columns(
        getattr(args, "audit_cols", None),
        show_warning=bool(getattr(args, "show_warning", False)))
    try:
        config.CFG.setdefault("audit", {})["summary_columns"] = cols
    except Exception:
        pass
    return cols


def _build_opts(args, pp: workspace.ProjectPaths, cfg: dict) -> pipeline.Options:
    assets_val = getattr(args, "assets", None) or str(cfg.get("assets") or "").strip() or None
    if assets_val and not Path(assets_val).is_absolute():
        resolved_a = workspace.resolve_path_in_project(assets_val, pp)
        if resolved_a.exists():
            assets_val = str(resolved_a)

    zones_val = getattr(args, "zones", None)
    if not zones_val and cfg.get("zones"):
        zones_val = cfg.get("zones")

    template_raw = getattr(args, "template", None)
    template_p = Path(template_raw) if template_raw else pipeline.DEFAULT_TEMPLATE

    return pipeline.Options(
        template=template_p,
        config_path=Path(getattr(args, "config", None) or pipeline.DEFAULT_CONFIG),
        zones=zones_val,
        assets=assets_val,
        zone_default=getattr(args, "zone_default", "") or str(cfg.get("zone_default") or ""),
        customer=getattr(args, "customer", None) or "",
        system=getattr(args, "system_name", None) or "",
        period=getattr(args, "period", None) or "",
        staff=getattr(args, "staff", None) or "",
        date=getattr(args, "date", None) or str(cfg.get("date") or ""),
        show_warning=bool(getattr(args, "show_warning", False)
                          or config.get("report", "show_warning", False)),
        fallback_meta={
            "customer": str(cfg.get("customer") or ""),
            "system": str(cfg.get("system_name") or ""),
            "period": str(cfg.get("period") or ""),
            "staff": str(cfg.get("staff") or ""),
        },
    )


def _pick_projects(available: list[str], project_arg: str | None,
                   run_all: bool, title: str, *, empty_msg: str) -> list[str]:
    if project_arg:
        if project_arg not in available:
            print(f"[ERR] Không tìm thấy dự án '{project_arg}'. Hiện có: "
                  + (", ".join(available) if available else "(trống)"))
            return []
        return [project_arg]
    if not available:
        print(empty_msg)
        return []
    if run_all:
        return list(available)
    picked = select(available, title)
    if not picked:
        print("Không chọn gì — thoát.")
        return []
    return list(picked)


def _project_keywords(cfg: dict, extra_csv: str = "") -> list[str]:
    out: list[str] = []
    for k in cfg.get("keywords") or ():
        s = str(k or "").strip()
        if s:
            out.append(s)
    for field_name in ("customer", "system_name"):
        val = str(cfg.get(field_name) or "").strip()
        if val:
            out.append(val)
    staff = str(cfg.get("staff") or "").strip()
    if staff:
        for part in re.split(r"[,;\n]+", staff):
            part = part.strip()
            if part:
                out.append(part)
    for part in re.split(r"[,;\n]+", extra_csv or ""):
        part = part.strip()
        if part:
            out.append(part)
    return out


def _normalize_projects(root: Path) -> dict:
    renames = workspace.normalize_project_numbering(root)
    for old, new in renames.items():
        print(f"[INFO] Đánh số thư mục hệ thống: {old} -> {new}")
    return renames


def _prepare_mask_map(pp: workspace.ProjectPaths) -> Path:
    """Chuẩn bị File SecretMap dùng cho mask: merge map cục bộ cũ, seed từ
    Master tổng `projects/_shared/Master.xlsx` (nếu có), đăng ký thư mục hệ
    thống vào map tổng rồi lưu lại — đảm bảo `pp.ai_dir` dịch sang `N.SYS-xx`."""
    mp = pp.secret_map_path
    if pp.local_map:
        sm = sanitizer.SecretMap.load(mp)
    else:
        sm = sanitizer.load_and_merge_map(mp, pp.local_secret_map_path)
        shared_dir = pp.shared_dir
        shared_master = None
        if shared_dir.is_dir():
            for pat in ("Master.xlsx", "Master*.xlsx", "*_Master.xlsx"):
                hits = sorted(p for p in shared_dir.glob(pat)
                              if p.is_file() and not p.name.startswith("~$"))
                if hits:
                    shared_master = hits[0]
                    break
        if shared_master is not None:
            known = {k for k, c in sm.categories.items() if c == "ip"}
            sanitizer._seed_from_master(sm, shared_master, known)
            print(f"[INFO] {pp.name}: seed map tổng từ Master dùng chung {shared_master}")
    sm.register_project(pp.name)
    sm.save(mp)
    return mp


def _merge_legacy_map(pp: workspace.ProjectPaths) -> None:
    if not pp.local_map:
        sanitizer.load_and_merge_map(pp.secret_map_path, pp.local_secret_map_path)


def _mask_shared_master(pp: workspace.ProjectPaths, *, workers: int | None = None) -> None:
    """Mask `projects/_shared/Master.xlsx` → `ai_workspace/_shared/Master.xlsx`.

    Các lệnh `--masked` dùng chung file Master tổng đã ẩn danh này.
    """
    if pp.local_map:
        return
    shared_dir = pp.shared_dir
    shared_master = None
    if shared_dir.is_dir():
        for pat in ("Master.xlsx", "Master*.xlsx", "*_Master.xlsx"):
            hits = sorted(p for p in shared_dir.glob(pat)
                          if p.is_file() and not p.name.startswith("~$"))
            if hits:
                shared_master = hits[0]
                break
    if shared_master is None:
        return
    out_dir = pp.root_base / workspace.AI_DIRNAME / workspace.SHARED_DIRNAME
    sanitizer.mask_path(shared_master, out_dir=out_dir, map_path=pp.secret_map_path,
                        master_path=shared_master, workers=workers)
    print(f"[OK] Mask Master dùng chung -> {out_dir / shared_master.name}")


def _find_master_for_mask(pp: workspace.ProjectPaths) -> Path | None:
    for folder in (pp.xlsx_dir, pp.work_dir, pp.report_dir, pp.input_dir, pp.shared_dir):
        if not folder.is_dir():
            continue
        for pat in ("*_Master.xlsx", "Master*.xlsx"):
            hits = sorted(
                p for p in folder.glob(pat)
                if p.is_file() and not p.name.startswith("~$") and "_backup_" not in p.name
            )
            if hits:
                return hits[0]
    if pp.base_name and pp.base_name != pp.name:
        base_pp = workspace.ProjectPaths(pp.base_name, pp.root_base)
        for folder in (base_pp.input_dir, base_pp.shared_dir):
            if not folder.is_dir():
                continue
            for pat in ("Master*.xlsx", "*_Master.xlsx"):
                hits = sorted(p for p in folder.glob(pat) if p.is_file() and not p.name.startswith("~$"))
                if hits:
                    return hits[0]
    return None


def _has_untracked_ai_files(pp: workspace.ProjectPaths) -> bool:
    if not pp.ai_dir.is_dir():
        return False
    sm = sanitizer.SecretMap.load(pp.secret_map_path) if pp.secret_map_path.is_file() else sanitizer.SecretMap()
    tracked = {
        str(st.get("ai_rel"))
        for st in sm.files.values()
        if isinstance(st, dict) and st.get("ai_rel")
    }
    ai_files = sanitizer._iter_target_files(pp.ai_dir, include_nessus=True)
    for f in ai_files:
        rel = f.relative_to(pp.ai_dir).as_posix()
        if rel.startswith(("input/", "report/")):
            continue
        if rel not in tracked:
            return True
    return False


def _find_nessus_input_dir(pp: workspace.ProjectPaths) -> Path | None:
    cand_dirs = [pp.input_dir]
    if pp.base_name and pp.base_name != pp.name:
        cand_dirs.append(workspace.ProjectPaths(pp.base_name, pp.root_base).input_dir)
    for d in cand_dirs:
        if d.is_dir() and any(
            p.is_file() and not p.name.startswith("~$") for p in d.rglob("*.nessus")
        ):
            return d
    return None


def _run_mask_project(pp: workspace.ProjectPaths, *, keywords_csv: str = "",
                      force: bool = False, include_nessus: bool = False,
                      workers: int | None = None, mask_only: str | None = None,
                      local_map: bool = False) -> int:
    if local_map and not pp.local_map:
        pp = replace(pp, local_map=True)
    renames = _normalize_projects(pp.root_base)
    if pp.name in renames:
        pp = replace(pp, name=renames[pp.name])
    _prepare_mask_map(pp)
    _mask_shared_master(pp, workers=workers)
    if mask_only == "nessus":
        nessus_input_dir = _find_nessus_input_dir(pp)
        if nessus_input_dir is None:
            print(f"[ERR] {pp.name}: không thấy file *.nessus nào trong projects/{pp.name}/input/")
            return 2
        cfg = workspace.read_project_config(pp)
        kws = _project_keywords(cfg, keywords_csv)
        master = _find_master_for_mask(pp)
        if master:
            print(f"[INFO] {pp.name}: seed từ Master {master}")
        res_nes = sanitizer.mask_path(
            nessus_input_dir,
            out_dir=pp.ai_dir / "input",
            map_path=pp.secret_map_path,
            master_path=master,
            keywords=kws,
            include_nessus=True,
            only_exts={".nessus"},
            incremental=False,
            force=False,
            track_state=False,
            workers=workers,
            check_leaks=True,
            project_name=pp.name,
        )
        print(f"[OK] Mask input .nessus {pp.name}: {len(res_nes['files'])} file -> {res_nes['out']}")
        print(f"     ai_workspace: {pp.ai_dir}")
        print(f"     SecretMap   : {res_nes['map']}")
        leaks = list(res_nes.get("leaks") or [])
        checked_files = int(res_nes.get("checked_files", len(res_nes["files"])))
        if leaks:
            print(f"[FAIL] Phát hiện {len(leaks)} nguy cơ rò rỉ trong ai_workspace/{pp.masked_name}/:")
            for lk in leaks[:15]:
                print(f"  - {lk['file']} ({lk['location']}): [{lk['kind']}] {lk['value']}")
            return 1
        print(f"[OK] Kiểm tra chống rò rỉ ({checked_files} file): 0 rò rỉ.")
        return 0

    has_work = pp.work_dir.is_dir() and any(
        p.is_file() and not p.name.startswith((".", "~$")) for p in pp.work_dir.rglob("*")
    )
    nessus_input_dir = _find_nessus_input_dir(pp) if (include_nessus and mask_only is None) else None
    if not has_work and nessus_input_dir is None:
        print(f"[ERR] {pp.name}: chưa có dữ liệu trong {pp.work_dir} — chạy `ncs.py parse {pp.name}` trước.")
        return 2

    file_pred = None
    _bare_name = workspace.split_project_number(pp.name)[1]
    _name_variants = {pp.name, _bare_name, pp.effective_name}
    if mask_only == "review":
        file_pred = lambda f, _ns=_name_variants: any(f.name == f"{_n}_Audit_Review.xlsx" for _n in _ns)
    elif mask_only == "master":
        file_pred = lambda f, _d=pp.xlsx_dir, _ns=_name_variants: f.parent == _d and any(f.name == f"{_n}_Master.xlsx" for _n in _ns)
    elif mask_only == "va":
        file_pred = lambda f: f.name.endswith("_VA.xlsx")
    elif mask_only == "audit":
        file_pred = lambda f: f.name.endswith("_Audit.xlsx") and not f.name.endswith("_Audit_Review.xlsx")

    if file_pred is not None:
        matched_work = [
            p for p in pp.work_dir.rglob("*")
            if p.is_file() and not p.name.startswith((".", "~$")) and file_pred(p)
        ]
        if not matched_work:
            print(f"[ERR] {pp.name}: không thấy file khớp chế độ --{mask_only}-only trong {pp.work_dir}")
            return 2

    cfg = workspace.read_project_config(pp)
    kws = _project_keywords(cfg, keywords_csv)
    master = _find_master_for_mask(pp)
    if master:
        print(f"[INFO] {pp.name}: seed từ Master {master}")
    prev_map_entries = len(sanitizer.SecretMap.load(pp.secret_map_path).forward) if pp.secret_map_path.is_file() else 0

    res_nes: dict | None = None
    if nessus_input_dir is not None:
        res_nes = sanitizer.mask_path(
            nessus_input_dir,
            out_dir=pp.ai_dir / "input",
            map_path=pp.secret_map_path,
            master_path=master,
            keywords=kws,
            include_nessus=True,
            only_exts={".nessus"},
            incremental=False,
            force=False,
            track_state=False,
            workers=workers,
            check_leaks=True,
            project_name=pp.name,
        )
        print(f"[OK] Mask input .nessus {pp.name}: {len(res_nes['files'])} file -> {res_nes['out']}")

    res_work: dict | None = None
    if has_work:
        work_force = bool(force or (res_nes is not None and res_nes["entries"] > prev_map_entries))
        res_work = sanitizer.mask_path(
            pp.work_dir,
            out_dir=pp.ai_dir,
            map_path=pp.secret_map_path,
            master_path=master,
            keywords=kws,
            include_nessus=include_nessus,
            file_filter=file_pred,
            incremental=not work_force,
            force=work_force,
            track_state=True,
            workers=workers,
            check_leaks=True,
            project_name=pp.name,
        )
        if res_work.get("skipped_nessus"):
            print(f"[INFO] Đã loại trừ {res_work['skipped_nessus']} file .nessus (mặc định; dùng --include-nessus nếu cần).")
        print(f"[OK] Mask {pp.name}: cập nhật {len(res_work['files'])} file, "
              f"giữ nguyên {res_work.get('skipped_unchanged', 0)} file không đổi ({res_work['entries']} mục ánh xạ)")
        print(f"     ai_workspace: {res_work['out']}")
        print(f"     SecretMap   : {res_work['map']}")
    elif res_nes is not None:
        print(f"     ai_workspace: {pp.ai_dir}")
        print(f"     SecretMap   : {res_nes['map']}")

    if pp.ai_dir.exists():
        need_full_check = bool((mask_only is None) and (force or _has_untracked_ai_files(pp)))
        if need_full_check:
            all_ai_files = sanitizer._iter_target_files(pp.ai_dir, include_nessus=True)
            leaks = sanitizer.check_path(pp.ai_dir, pp.secret_map_path, workers=workers)
            checked_files = len(all_ai_files)
        else:
            leaks = []
            checked_files = 0
            if res_work is not None:
                leaks.extend(res_work.get("leaks") or [])
                checked_files += int(res_work.get("checked_files", len(res_work["files"])))
            if res_nes is not None:
                leaks.extend(res_nes.get("leaks") or [])
                checked_files += int(res_nes.get("checked_files", len(res_nes["files"])))
        if leaks:
            print(f"[FAIL] Phát hiện {len(leaks)} nguy cơ rò rỉ trong ai_workspace/{pp.masked_name}/:")
            for lk in leaks[:15]:
                print(f"  - {lk['file']} ({lk['location']}): [{lk['kind']}] {lk['value']}")
            return 1
        print(f"[OK] Kiểm tra chống rò rỉ ({checked_files} file): 0 rò rỉ.")
    return 0


def _unapplied_review_info(pp: workspace.ProjectPaths) -> tuple[bool, Path | None]:
    rev = pp.review_xlsx_path
    if not rev.is_file():
        return False, None
    try:
        rev_m = rev.stat().st_mtime_ns
    except OSError:
        return False, rev
    audits = [
        f for f in pp.work_dir.rglob("*_Audit.xlsx")
        if f.is_file() and not f.name.startswith("~$") and not f.name.endswith("_Audit_Review.xlsx")
    ]
    if not audits:
        return False, rev
    newest_audit = max((f.stat().st_mtime_ns for f in audits), default=0)
    return (rev_m > newest_audit), rev


# ---------------------------------------------------------------- subcommands
def cmd_init(args, root: Path) -> int:
    if not args.project:
        proj_root, shared, ai_root = workspace.ensure_workspace(root)
        print(f"[OK] projects/    : {proj_root}")
        print(f"[OK] _shared/     : {shared}")
        print(f"[OK] ai_workspace/: {ai_root}")
        print("     Tạo dự án mới: python ncs.py init <TenDuAn>")
        return 0
    pp = workspace.init_project(args.project, root=root, force=args.force)
    print(f"[OK] Khởi tạo dự án '{pp.name}':")
    print(f"     input/      : {pp.input_dir}")
    print(f"     work/       : {pp.work_dir}")
    print(f"     report/     : {pp.report_dir}")
    print(f"     project.json: {pp.project_json_path}")
    print(f"     Bước tiếp   : bỏ *.nessus vào {pp.input_dir} rồi chạy `python ncs.py parse {pp.name}`")
    return 0


def cmd_parse(args, root: Path) -> int:
    _load_config(args.config)
    _apply_audit_cols(args)
    workspace.ensure_workspace(root)
    masked = bool(getattr(args, "masked", False))

    if args.nessus:
        if args.project:
            targets = [workspace.resolve_project_arg(args.project, root, masked=masked)]
        else:
            targets = [Path(args.nessus[0]).stem]
    else:
        found = (
            workspace.discover_ai_projects(root, kind="nessus")
            if masked
            else [name for name, _ in workspace.discover_nessus_projects(root)]
        )
        if args.project:
            args.project = workspace.resolve_project_arg(args.project, root, masked=masked)
            pp_check = workspace.ProjectPaths(args.project, root, masked=masked)
            if masked:
                if not pp_check.input_dir.is_dir() or not workspace.resolve_nessus_files(pp_check):
                    print(f"[ERR] {args.project}: chưa có file *.nessus nào trong {pp_check.input_dir} "
                          f"— chạy `python ncs.py mask {args.project} --nessus-only` trước.")
                    return 2
            elif not pp_check.input_dir.is_dir():
                print(f"[ERR] Không thấy dự án '{args.project}' trong {root / 'projects'}. "
                      f"Chạy `python ncs.py init {args.project}` trước.")
                return 2
            targets = [args.project]
        else:
            empty_msg = (
                f"[ERR] Không thấy *.nessus nào trong {(root / 'ai_workspace')}/<DuAn>/input/ "
                f"— chạy `python ncs.py mask <DuAn> --nessus-only` trước."
                if masked
                else f"[ERR] Không thấy *.nessus nào trong {(root / 'projects')}/<DuAn>/input/"
            )
            targets = _pick_projects(
                found, None, args.all,
                "DỰ ÁN CẦN PARSE TRONG ai_workspace/ (.nessus)" if masked else "DỰ ÁN CẦN PARSE (.nessus)",
                empty_msg=empty_msg,
            )
            if not targets:
                return 0 if not args.all and not found else (2 if not found else 0)

    out_root = Path(args.out) if getattr(args, "out", None) else None

    rc = 0
    for proj_name in targets:
        pp_orig = workspace.ProjectPaths(proj_name, root, masked=masked)
        cfg = workspace.read_project_config(pp_orig)
        nessus_paths = workspace.resolve_nessus_files(pp_orig, args.nessus)
        if not nessus_paths:
            if masked:
                print(f"[ERR] {proj_name}: chưa có file *.nessus nào trong {pp_orig.input_dir} "
                      f"— chạy `python ncs.py mask {proj_name} --nessus-only` trước.")
            else:
                print(f"[ERR] {proj_name}: không thấy file .nessus nào trong {pp_orig.input_dir}")
            rc = 2
            continue

        parse_only = (
            "va" if getattr(args, "va_only", False)
            else "audit" if getattr(args, "audit_only", False)
            else "master" if getattr(args, "master_only", False)
            else None
        )
        pp = (
            pp_orig
            if (masked or args.force or args.dry_run or parse_only is not None or out_root is not None)
            else workspace.next_project_version(proj_name, root)
        )
        if out_root is not None:
            out_work = out_root / pp.name / "work"
            out_work.mkdir(parents=True, exist_ok=True)
            out_report = out_root / pp.name / "report"
            out_report.mkdir(parents=True, exist_ok=True)
        else:
            out_work = pp.work_dir
            out_report = pp.report_dir
        out_work.mkdir(parents=True, exist_ok=True)
        out_report.mkdir(parents=True, exist_ok=True)
        mode_tag = " [MASKED]" if masked else (" [OUT]" if out_root is not None else "")
        print(f"\n{'=' * 70}\n### {pp.name}{mode_tag}\n{'=' * 70}")
        if out_root is not None:
            print(f"[INFO] xuất ngoài projects/: {out_work}")

        prev = pipeline.read_manifest(out_work) or pipeline.read_manifest(pp.work_dir)
        ck_path, ck_src = workspace.resolve_checklist(pp, args.checklist, cfg, prev)
        ms_path, ms_src = workspace.resolve_master(pp, args.master, cfg, prev)
        print(f"[INFO] dùng checklist: {ck_path}  ({ck_src})")
        print(f"[INFO] dùng master   : {ms_path}  ({ms_src})")

        opts = replace(_build_opts(args, pp, cfg), checklist=ck_path, master=ms_path,
                       explicit_master=bool(args.master))
        try:
            ctx = pipeline.load_system(pipeline.System(pp.name, nessus_paths), opts, out_work)
        except Exception as exc:
            print(f"[ERR] {pp.name}: {exc}")
            rc = 1
            continue
        pipeline.print_recon(ctx, opts)

        if args.dry_run:
            rc |= pipeline.print_qa(ctx, opts)
            continue

        out_xlsx = out_work / "xlsx"
        out_xlsx.mkdir(parents=True, exist_ok=True)
        outputs = pipeline.write_workbooks(
            ctx, out_xlsx, opts, only=parse_only, unified_audit=True,
        )
        manifest = pipeline.write_manifest(
            ctx, out_work, nessus_paths, outputs, opts,
            preserve_va_vi=(parse_only in ("audit", "master")),
        )
        print(f"[INFO] manifest: {manifest}")
        print(f"\nXong: {out_work}")
        rc |= pipeline.print_qa(ctx, opts)

        if getattr(args, "mask", False) and not masked and out_root is None:
            rc |= _run_mask_project(pp, workers=getattr(args, "workers", None))
    return rc


def _resolve_review_apply_args(args) -> tuple[str | None, str | None]:
    """Chuẩn hoá `ncs.py review DEMO --apply [XLSX]` và `ncs.py review --apply [DEMO|XLSX]`."""
    apply_val = args.apply
    proj = args.project
    if apply_val is None:
        return proj, None
    if apply_val == "__DEFAULT__":
        return proj, None
    cand = Path(apply_val)
    if proj is None and not cand.exists() and cand.suffix.lower() != ".xlsx":
        return apply_val, None
    return proj, apply_val


def cmd_review(args, root: Path) -> int:
    proj_arg, apply_xlsx = _resolve_review_apply_args(args)
    workers = getattr(args, "workers", None)
    masked = bool(getattr(args, "masked", False))
    if proj_arg:
        proj_arg = workspace.resolve_project_arg(proj_arg, root, masked=masked)
    if args.apply is not None:
        if apply_xlsx and not proj_arg:
            rpath = Path(apply_xlsx)
            sdir = rpath.parent
            if sdir.name == "work" and sdir.parent.parent.name == "projects":
                proj_arg = sdir.parent.name
            elif sdir.parent.name == "ai_workspace":
                proj_arg = sdir.name
        if proj_arg:
            pp = workspace.ProjectPaths(proj_arg, root, masked=masked)
            rpath = Path(apply_xlsx) if apply_xlsx else pp.review_xlsx_path
            sdir = pp.work_dir if pp.work_dir.is_dir() else rpath.parent
            map_arg = None if masked else (pp.secret_map_path if pp.secret_map_path.is_file() else None)
        elif apply_xlsx:
            rpath = Path(apply_xlsx)
            sdir = rpath.parent
            map_arg = None
        else:
            avail = (
                workspace.discover_ai_projects(root, kind="audit")
                if masked
                else workspace.discover_work_projects(root, kind="audit")
            )
            picked = _pick_projects(
                avail, None, args.all, "DỰ ÁN CẦN ÁP DỤNG AUDIT REVIEW",
                empty_msg=f"[ERR] Không thấy dự án có *_Audit.xlsx trong {root / ('ai_workspace' if masked else 'projects')}",
            )
            if not picked:
                return 0 if avail else 2
            rc = 0
            for name in picked:
                pp = workspace.ProjectPaths(name, root, masked=masked)
                if not masked:
                    map_arg = pp.secret_map_path if pp.secret_map_path.is_file() else None
                    sanitizer.auto_unmask_xlsx(pp.review_xlsx_path, map_arg=map_arg,
                                               no_unmask=args.no_unmask, root=root, workers=workers)
                res = audit_review.apply_review(pp.review_xlsx_path, sys_dir=pp.work_dir,
                                                project_name=name, workers=workers)
                print(f"[OK] {name}: cập nhật {res['rows']} dòng trên {res['files']} file *_Audit.xlsx "
                      f"(Gộp: {res['grouped_applied']}, Chi tiết ưu tiên: {res['detail_overrides']})")
            return rc

        if not rpath.is_file():
            print(f"[ERR] Không thấy file review: {rpath}")
            return 2
        if not masked:
            sanitizer.auto_unmask_xlsx(rpath, map_arg=map_arg, no_unmask=args.no_unmask, root=root, workers=workers)
        res = audit_review.apply_review(rpath, sys_dir=sdir, project_name=proj_arg, workers=workers)
        print(f"[OK] Đã cập nhật {res['rows']} dòng trên {res['files']} file *_Audit.xlsx "
              f"(Gộp: {res['grouped_applied']}, Chi tiết ưu tiên: {res['detail_overrides']})")
        step_next = f"python ncs.py report {res['system']}" + (" --masked" if masked else "")
        print(f"Bước tiếp theo: {step_next}")
        return 0

    avail = (
        workspace.discover_ai_projects(root, kind="audit")
        if masked
        else workspace.discover_work_projects(root, kind="audit")
    )
    targets = _pick_projects(
        avail, proj_arg, args.all, "DỰ ÁN CẦN XUẤT FILE REVIEW AUDIT",
        empty_msg=f"[ERR] Không thấy file *_Audit.xlsx nào trong {root / ('ai_workspace' if masked else 'projects')}",
    )
    if not targets:
        return 2 if (proj_arg or not avail) else 0

    rc = 0
    for name in targets:
        pp = workspace.ProjectPaths(name, root, masked=masked)
        res = audit_review.export_review(
            pp.work_dir, out_path=pp.review_xlsx_path,
            include_failed=args.include_failed, project_name=name, workers=workers,
        )
        print(f"[OK] {name}: {res['detail_rows']} dòng cần review ({res['grouped_rows']} tiêu chí gộp, "
              f"{res['hosts']} máy) → {res['path']}")
        if args.mask and not masked:
            rc |= _run_mask_project(pp, workers=workers)
    return rc


def _run_mask_docx(pp: workspace.ProjectPaths, docx_path: Path, *, local_map: bool = False) -> int:
    """Mask riêng 1 file DOCX bằng map sẵn có của dự án -> Markdown + DOCX đã mask."""
    if local_map and not pp.local_map:
        pp = replace(pp, local_map=True)
    renames = _normalize_projects(pp.root_base)
    if pp.name in renames:
        pp = replace(pp, name=renames[pp.name])
    _prepare_mask_map(pp)
    try:
        res = docx_tools.mask_docx_file(docx_path, pp.secret_map_path, pp.ai_dir,
                                        project_name=pp.name)
    except FileNotFoundError as exc:
        print(f"[ERR] {exc}")
        return 2
    print(f"[OK] Mask DOCX {pp.name}: -> {res['md']}")
    if res.get("docx"):
        print(f"     DOCX đã mask: {res['docx']}")
    print(f"     SecretMap   : {res['map']} ({res['entries']} mục)")
    new_entries = res.get("new_entries") or {}
    if new_entries:
        print(f"[WARN] Phát hiện {len(new_entries)} thực thể mới chưa có trong map — đã bổ sung vào SecretMap:")
        for real_v, fake_v in list(new_entries.items())[:20]:
            print(f"  - {real_v} -> {fake_v}")
    leaks = res.get("leaks") or []
    if leaks:
        print(f"[FAIL] Còn {len(leaks)} nguy cơ rò rỉ sau mask DOCX:")
        for lk in leaks[:15]:
            print(f"  - {lk['file']} ({lk['location']}): [{lk['kind']}] {lk['value']}")
        return 1
    print("[OK] Kiểm tra chống rò rỉ bản DOCX đã mask: 0 rò rỉ.")
    return 0


def cmd_recalc_docx(args, root: Path) -> int:
    """v2.0.3: Detect Phụ lục Audit trong DOCX đã sửa tay -> XLSX chuẩn + (tuỳ chọn) cập nhật ngược DOCX."""
    docx_path = Path(getattr(args, "docx", "") or "")
    if not docx_path.is_file():
        print(f"[ERR] Không thấy file DOCX: {docx_path} — truyền --docx <path_to_edited.docx>.")
        return 2
    _load_config(getattr(args, "config", str(pipeline.DEFAULT_CONFIG)))
    cols = _apply_audit_cols(args)
    if not getattr(args, "project", None):
        print("[ERR] recalc-docx cần tên dự án: python ncs.py recalc-docx <DuAn> --docx <path_to_edited.docx> [--update-docx]")
        return 2
    proj_name = workspace.resolve_project_arg(args.project, root)
    pp = workspace.ProjectPaths(proj_name, root)
    if not pp.root.is_dir():
        print(f"[ERR] Không thấy dự án '{proj_name}' trong {root / 'projects'}.")
        return 2
    parsed = docx_tools.parse_docx_appendix(docx_path)
    tot = parsed.get("summary", {}).get("total") or {}
    if not parsed.get("rows"):
        print(f"[ERR] {proj_name}: không detect được bảng chi tiết Phụ lục Audit nào trong {docx_path.name} "
              f"(cần bảng có cột Kết quả + Cấu hình an toàn/Tiêu chí).");
        return 2
    out_path = Path(args.out) if getattr(args, "out", None) else pp.work_dir / f"{pp.name}_Audit_Recalc.xlsx"
    docx_tools.write_recalc_xlsx(parsed, out_path, cols)
    counts = tot.get("counts") or {}
    print(f"[OK] {proj_name}: recalc {tot.get('total', 0)} dòng Phụ lục "
          f"({len(parsed.get('hosts') or [])} máy, {len(parsed.get('groups') or [])} nhóm; "
          f"Đạt {counts.get('Đạt', 0)}, Không đạt {counts.get('Không đạt', 0)}, "
          f"Cảnh báo {counts.get('Cảnh báo', 0)}, N/A {counts.get('N/A', 0)}; "
          f"% tuân thủ toàn hệ thống {tot.get('pass_rate_str', '—')}).")
    print(f"[OK] Đã ghi {out_path}")
    if getattr(args, "update_docx", False):
        backup = docx_tools.update_docx_summary_tables(docx_path, parsed, cols)
        print(f"[OK] Đã cập nhật bảng tổng hợp trong {docx_path.name} (backup: {backup})")
    return 0


def cmd_parse_docx(args, root: Path) -> int:
    """v2.0.2: Parse bảng phụ lục Audit từ DOCX, đối chiếu/tính lại số liệu Audit."""
    masked = bool(getattr(args, "masked", False))
    docx_path = Path(getattr(args, "docx", "") or "")
    if not docx_path.is_file():
        print(f"[ERR] Không thấy file DOCX: {docx_path} — truyền --docx <path_to_docx>.")
        return 2
    _load_config(getattr(args, "config", str(pipeline.DEFAULT_CONFIG)))
    _apply_audit_cols(args)
    if not getattr(args, "project", None):
        print("[ERR] parse-docx cần tên dự án: python ncs.py parse-docx <DuAn> --docx <path_to_docx> --audit-only")
        return 2
    proj_name = workspace.resolve_project_arg(args.project, root, masked=masked)
    pp = workspace.ProjectPaths(proj_name, root, masked=masked)
    rows, summary, info = docx_tools.parse_audit_tables(docx_path)
    if not info.get("tables_audit"):
        print(f"[ERR] {proj_name}: không nhận diện được bảng Audit/Kiểm tra tuân thủ nào trong {docx_path.name} "
              f"(quét {info.get('tables_total', 0)} bảng, bỏ qua {info.get('tables_va_skipped', 0)} bảng VA, "
              f"{info.get('tables_other_skipped', 0)} bảng khác).")
        return 2
    tot = summary.get("total") or {}
    counts = tot.get("counts") or {}
    print(f"[OK] {proj_name}: parse {info['tables_audit']} bảng Audit, {tot.get('total', 0)} tiêu chí "
          f"(Đạt {counts.get('Đạt', 0)}, Không đạt {counts.get('Không đạt', 0)}, "
          f"N/A {counts.get('N/A', 0)}, Khác {counts.get('Khác', 0)}); "
          f"bỏ qua {info.get('tables_va_skipped', 0)} bảng VA, {info.get('tables_other_skipped', 0)} bảng khác.")
    if masked:
        mp = pp.secret_map_path
        sm = sanitizer.SecretMap.load(mp) if mp.is_file() else sanitizer.SecretMap()
        if not mp.is_file():
            print(f"[WARN] Chưa có SecretMap tại {mp} — ghi JSON/MD như bản gốc trích xuất, hãy chạy mask trước.")
        ci_keys = {k for k, cat in sm.categories.items() if cat in sanitizer._CI_CATS}
        fn = sanitizer._build_replacer(sm.forward, ci_keys) if sm.forward else (lambda s: s)
        json_path, md_path = docx_tools.write_audit_masked_outputs(
            rows, summary, info, pp.ai_dir, pp.effective_name, fn)
        print(f"[OK] Đã ghi {json_path}")
        print(f"[OK] Đã ghi {md_path}")
        return 0
    if not pp.root.is_dir():
        print(f"[ERR] Không thấy dự án '{proj_name}' trong {root / 'projects'}.")
        return 2
    out_path = pp.work_dir / f"{pp.name}_Audit_From_Docx.xlsx"
    docx_tools.write_audit_from_docx_xlsx(rows, summary, out_path)
    print(f"[OK] Đã ghi {out_path}")
    return 0


def cmd_mask(args, root: Path) -> int:
    renames = _normalize_projects(root)
    if args.project:
        args.project = workspace.resolve_project_arg(args.project, root)
    docx_arg = getattr(args, "docx", None)
    if docx_arg:
        docx_path = Path(docx_arg)
        if not docx_path.is_file() and renames:
            # Đường dẫn truyền vào theo tên cũ trước khi thư mục được đánh số -> ánh xạ lại
            parts = list(docx_path.parts)
            for idx, part in enumerate(parts[:-1]):
                if part == "projects" and parts[idx + 1] in renames:
                    parts[idx + 1] = renames[parts[idx + 1]]
                    break
            cand = Path(*parts)
            if cand.is_file():
                docx_path = cand
        if not docx_path.is_file():
            print(f"[ERR] Không thấy file DOCX: {docx_path}")
            return 2
        if args.project:
            targets = [args.project]
        else:
            targets = _pick_projects(
                workspace.discover_projects(root), None, bool(getattr(args, "all", False)),
                "DỰ ÁN ĐỂ MASK FILE DOCX", empty_msg=f"[ERR] Chưa có dự án nào trong {root / 'projects'}")
            if not targets:
                return 2
        rc = 0
        for name in targets:
            pp = workspace.ProjectPaths(name, root, local_map=bool(getattr(args, "local_map", False)))
            rc |= _run_mask_docx(pp, docx_path, local_map=bool(getattr(args, "local_map", False)))
        return rc
    nessus_only = bool(getattr(args, "nessus_only", False))
    if nessus_only:
        avail = sorted({name for name, _ in workspace.discover_nessus_projects(root)})
        if args.project and (root / "projects" / args.project).is_dir() and args.project not in avail:
            targets = [args.project]
        else:
            targets = _pick_projects(
                avail, args.project, args.all, "DỰ ÁN CẦN MASK .NESSUS SANG ai_workspace/",
                empty_msg=f"[ERR] Không có dự án nào có *.nessus trong {root / 'projects'}/<DuAn>/input/",
            )
            if not targets:
                return 2 if (args.project or not avail) else 0
        mask_only = "nessus"
    else:
        avail = workspace.discover_work_projects(root, kind="work")
        if args.include_nessus:
            nessus_projs = {name for name, _ in workspace.discover_nessus_projects(root)}
            avail = sorted(set(avail) | nessus_projs)
        targets = _pick_projects(
            avail, args.project, args.all, "DỰ ÁN CẦN MASK SANG ai_workspace/",
            empty_msg=f"[ERR] Không có dự án nào có dữ liệu work/ trong {root / 'projects'}",
        )
        if not targets:
            return 2 if (args.project or not avail) else 0
        mask_only = (
            "review" if getattr(args, "review_only", False)
            else "master" if getattr(args, "master_only", False)
            else "va" if getattr(args, "va_only", False)
            else "audit" if getattr(args, "audit_only", False)
            else None
        )
    rc = 0
    for name in targets:
        pp = workspace.ProjectPaths(name, root, local_map=bool(getattr(args, "local_map", False)))
        rc |= _run_mask_project(
            pp, keywords_csv=args.keywords or "",
            force=args.force, include_nessus=args.include_nessus,
            workers=getattr(args, "workers", None),
            mask_only=mask_only,
            local_map=bool(getattr(args, "local_map", False)),
        )
    return rc


def _merge_audit_project(pp: workspace.ProjectPaths, *, archive_legacy: bool = False,
                         out_path: Path | None = None) -> dict:
    """Gộp các `<Host>-<IP>_Audit.xlsx` lẻ trong `pp.xlsx_dir` → `<DuAn>_Audit.xlsx`."""
    import shutil as _shutil
    from datetime import datetime as _dt

    xlsx_dir = pp.xlsx_dir
    unified_path = out_path or pp.work_audit_path
    unified_name = f"{pp.name}_Audit.xlsx"
    legacy_files = sorted(
        p for p in xlsx_dir.rglob("*_Audit.xlsx")
        if audit_read.is_audit_file(p)
        and p.name != unified_name
        and not audit_read.is_unified_audit(p)
    )
    if not legacy_files:
        raise FileNotFoundError(
            f"{pp.name}: không thấy file <Host>-<IP>_Audit.xlsx lẻ nào trong {xlsx_dir} "
            f"(đã bỏ qua {unified_name} nếu có)")

    manifest = pipeline.read_manifest(pp.work_dir)
    man_by_ip: dict[str, dict] = {}
    man_by_name: dict[str, dict] = {}
    for rec in manifest.get("hosts") or []:
        if not isinstance(rec, dict):
            continue
        ip = str(rec.get("ip") or "").strip()
        label = str(rec.get("label") or "").strip()
        if ip:
            man_by_ip[ip] = rec
        if label:
            man_by_name[_norm_host_name(label)] = rec

    hosts_meta: list[dict] = []
    all_rows: list[dict] = []
    seen_ips: set[str] = set()
    for lf in legacy_files:
        meta = audit_read.read_summary_host(lf)
        data = audit_read.read(lf)
        for w in data.get("warn") or []:
            print(f"  [WARN] {lf.name}: {w}")
        rows = data.get("rows") or []
        if not meta.get("ip"):
            m = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", lf.stem)
            if m:
                meta["ip"] = m.group(1)
        if not meta.get("hostname") and rows:
            hn = (rows[0].get("hostname") or "").strip()
            if hn:
                meta["hostname"] = hn
        if not meta.get("hostname"):
            stem = lf.stem[:-len("_Audit")] if lf.stem.endswith("_Audit") else lf.stem
            meta["hostname"] = re.sub(r"-\d{1,3}(?:\.\d{1,3}){3}$", "", stem)
        mrec = man_by_ip.get(meta.get("ip") or "") or man_by_name.get(_norm_host_name(meta.get("hostname") or ""))
        if mrec:
            if not meta.get("os"):
                meta["os"] = str(mrec.get("os") or mrec.get("os_family") or "")
            meta.setdefault("os_family", str(mrec.get("os_family") or ""))
        else:
            meta.setdefault("os_family", "")
        if not meta.get("os_family"):
            meta["os_family"] = ck_mod.detect_family(meta.get("os") or "", lf.parent.name)
        host_ip = meta.get("ip") or ""
        if host_ip and host_ip in seen_ips:
            print(f"  [WARN] {lf.name}: IP {host_ip} trùng với file lẻ đã đọc — vẫn gộp theo thứ tự file.")
        if host_ip:
            seen_ips.add(host_ip)
        hosts_meta.append({**meta, "file": lf.name})
        for r in rows:
            rec = dict(r)
            if not rec.get("hostname"):
                rec["hostname"] = meta.get("hostname") or ""
            if not rec.get("ip"):
                rec["ip"] = host_ip
            rec["os_family"] = meta.get("os_family") or ""
            all_rows.append(rec)

    if not all_rows:
        raise RuntimeError(f"{pp.name}: các file Audit lẻ không có dòng Checklist nào để gộp.")

    date_str = _dt.now().strftime("%d/%m/%Y")
    res = build_audit.build_merged(pp.name, date_str, hosts_meta, all_rows, unified_path)
    archived: list[str] = []
    if archive_legacy and out_path is None:
        legacy_dir = xlsx_dir / "_legacy_audit"
        legacy_dir.mkdir(parents=True, exist_ok=True)
        stamp = _dt.now().strftime("%Y%m%d_%H%M%S")
        for lf in legacy_files:
            dst = legacy_dir / lf.name
            if dst.exists():
                dst = legacy_dir / f"{lf.stem}_{stamp}{lf.suffix}"
            _shutil.move(str(lf), str(dst))
            archived.append(str(dst))
        for sub in sorted({lf.parent for lf in legacy_files}, reverse=True):
            try:
                if sub.is_dir() and not any(sub.iterdir()):
                    sub.rmdir()
            except OSError:
                pass

    manifest_out = None
    if out_path is None and not getattr(pp, "masked", False):
        rel_au = pipeline.rel_path(unified_path, pp.root)
        manifest_out = pipeline.update_manifest(
            pp.work_dir, stages=["merge_audit"], project=pp.name, audit_workbook=rel_au,
        )
    elif out_path is None and getattr(pp, "masked", False):
        rel_au = pipeline.rel_path(unified_path, pp.root)
        manifest_out = pipeline.update_manifest(
            pp.work_dir, stages=["merge_audit"], project=pp.name, audit_workbook=rel_au,
        )
    return {"project": pp.name, "path": str(unified_path), "hosts": res["hosts"],
            "rows": res["rows"], "legacy_files": [str(p) for p in legacy_files],
            "archived": archived, "manifest": str(manifest_out) if manifest_out else ""}


def _norm_host_name(s: str) -> str:
    return re.sub(r"\s+", "", (s or "").strip().lower())


def cmd_merge_audit(args, root: Path) -> int:
    masked = bool(getattr(args, "masked", False))
    if getattr(args, "project", None):
        args.project = workspace.resolve_project_arg(args.project, root, masked=masked)
    if masked:
        avail = workspace.discover_ai_projects(root, kind="audit")
    else:
        avail = workspace.discover_work_projects(root, kind="audit")
    targets = _pick_projects(
        avail, args.project, bool(getattr(args, "all", False)), "DỰ ÁN CẦN GỘP AUDIT LẺ",
        empty_msg=f"[ERR] Không thấy *_Audit.xlsx nào trong {root / ('ai_workspace' if masked else 'projects')}",
    )
    if not targets:
        return 2 if (args.project or not avail) else 0

    out_path = Path(args.out) if getattr(args, "out", None) else None
    if out_path is not None and len(targets) > 1:
        print("[ERR] --out chỉ dùng được cho 1 dự án (dùng --all thì bỏ --out).")
        return 2
    if out_path is not None and out_path.suffix.lower() != ".xlsx":
        print("[ERR] --out phải là đường dẫn file .xlsx.")
        return 2

    rc = 0
    for name in targets:
        pp = workspace.ProjectPaths(name, root, masked=masked)
        try:
            res = _merge_audit_project(
                pp, archive_legacy=bool(getattr(args, "archive_legacy", False)),
                out_path=out_path,
            )
        except (FileNotFoundError, RuntimeError) as exc:
            print(f"[ERR] {exc}")
            rc = 2
            continue
        mode_tag = " [MASKED]" if masked else ""
        print(f"[OK]{mode_tag} {name}: gộp {len(res['legacy_files'])} file lẻ "
              f"({res['hosts']} máy, {res['rows']} dòng) -> {res['path']}")
        if res["archived"]:
            print(f"     Đã lưu {len(res['archived'])} file lẻ cũ vào _legacy_audit/")
        if res.get("manifest"):
            print(f"     manifest: {res['manifest']}")
    return rc


def cmd_unmask(args, root: Path) -> int:
    local_map = bool(getattr(args, "local_map", False))
    if args.project:
        args.project = workspace.resolve_project_arg(
            args.project, root,
            map_path=(workspace.local_secret_map_path(root, args.project) if local_map else None))
    if local_map:
        avail = [
            name for name in workspace.discover_projects(root)
            if workspace.ProjectPaths(name, root, local_map=True).secret_map_path.is_file()
        ]
    else:
        _gsm_path = workspace.global_secret_map_path(root)
        _gsm = sanitizer.SecretMap.load(_gsm_path) if _gsm_path.is_file() else sanitizer.SecretMap()
        avail = []
        for name in workspace.discover_projects(root):
            _pp0 = workspace.ProjectPaths(name, root)
            if (name in _gsm.forward or _pp0.local_secret_map_path.is_file()
                    or _pp0.ai_dir.is_dir()):
                avail.append(name)
    targets = _pick_projects(
        avail, args.project, args.all, "DỰ ÁN CẦN UNMASK",
        empty_msg=f"[ERR] Không có dự án nào có .secret_map.json trong {root / 'projects'}",
    )
    if not targets:
        return 2 if (args.project or not avail) else 0

    from_ai = True if args.from_ai or not args.in_place else False
    in_place = True if args.in_place or not args.from_ai else False

    rc = 0
    for name in targets:
        pp = workspace.ProjectPaths(name, root, local_map=local_map)
        _merge_legacy_map(pp)
        try:
            res = sanitizer.sync_unmask_project(
                pp, dry_run=args.dry_run, from_ai=from_ai,
                in_place=in_place, include_nessus=args.include_nessus,
                workers=getattr(args, "workers", None),
                force=bool(getattr(args, "force", False)),
            )
        except FileNotFoundError as exc:
            print(f"[ERR] {exc}")
            rc = 2
            continue
        if res.get("skipped_nessus"):
            print(f"[INFO] Đã loại trừ {res['skipped_nessus']} file .nessus (mặc định; dùng --include-nessus nếu cần).")
        prefix = "[DRY-RUN] " if args.dry_run else "[OK] "
        sync_w = len(res.get("synced_work_files") if "synced_work_files" in res else res["synced_files"])
        sync_r = len(res.get("synced_report_files") or [])
        print(
            f"{prefix}{name}: đồng bộ work/ {sync_w} file, report/ {sync_r} file, "
            f"giải mã tại chỗ {res['in_place_replacements']} token trên "
            f"{len(res['in_place_files'])}/{res['files_scanned']} file"
        )
        if args.dry_run:
            for wf in res.get("synced_work_files") or []:
                print(f"  + [work/] {wf}")
            for rf in res.get("synced_report_files") or []:
                print(f"  + [report/] {rf}")
            for h in res["sync_hits"] + res["in_place_hits"]:
                print(f"  - {h['file']} ({h['location']}): {h['fake']} -> {h['real']}")
        for tf in res.get("toc_updated") or []:
            print(f"  [OK] Đã cập nhật Mục lục: {tf}")
        for tw in res.get("toc_warnings") or []:
            print(f"  [WARN] Bỏ qua cập nhật Mục lục ({tw})")
        if res["locked"]:
            print(f"[WARN] File đang mở Excel/Word (không ghi được): {', '.join(res['locked'])}")
            rc = 1
        if res["unresolved"]:
            print(f"[WARN] Còn {len(res['unresolved'])} token dạng giả chưa có trong .secret_map.json:")
            for u in res["unresolved"][:10]:
                print(f"  - {u['file']} ({u['location']}): {u['fake']}")
    return rc


def cmd_report(args, root: Path, *, interactive: bool = False) -> int:
    _load_config(args.config)
    _audit_cols_resolved = _apply_audit_cols(args)
    masked = bool(getattr(args, "masked", False))
    if getattr(args, "project", None):
        args.project = workspace.resolve_project_arg(args.project, root, masked=masked)
    if getattr(args, "pdf_only", False):
        docx_projs = (
            workspace.discover_ai_projects(root, kind="docx")
            if masked
            else [
                name for name in workspace.discover_projects(root)
                if (workspace.ProjectPaths(name, root).report_dir / f"{name}_Report.docx").is_file()
            ]
        )
        if args.project:
            targets = [args.project]
        else:
            zone_lbl = "ai_workspace" if masked else "projects"
            targets = _pick_projects(
                docx_projs, None, args.all, "DỰ ÁN CẦN XUẤT PDF (--pdf-only)",
                empty_msg=f"[ERR] Không thấy *_Report.docx nào trong {root / zone_lbl}/<DuAn>/report/ — chạy `ncs.py report` trước.",
            )
            if not targets:
                return 0 if docx_projs else 2
        rc = 0
        for name in targets:
            pp = workspace.ProjectPaths(name, root, masked=masked)
            docx_path = pp.report_dir / f"{name}_Report.docx"
            if not docx_path.is_file():
                hint_m = " --masked" if masked else ""
                print(f"[ERR] {name}: chưa có file {docx_path} — chạy `python ncs.py report {name}{hint_m}` trước.")
                rc |= 2
                continue
            print(f"[PDF] Đang xuất {docx_path} -> PDF …")
            pdf_out, reason = report.export_pdf_with_reason(docx_path)
            if pdf_out:
                print(f"[OK] {pdf_out}")
            else:
                reason = reason or getattr(report, "LAST_PDF_ERROR", "") or "không rõ nguyên nhân"
                print(f"[ERR] {name}: không xuất được PDF ({reason})")
                rc |= 1
        return rc

    avail = (
        workspace.discover_ai_projects(root, kind="va")
        if masked
        else workspace.discover_work_projects(root, kind="va")
    )
    empty_zone = "ai_workspace" if masked else "projects"
    targets = _pick_projects(
        avail, args.project, args.all, "DỰ ÁN CẦN XUẤT BÁO CÁO",
        empty_msg=f"[ERR] Không thấy *_VA.xlsx nào trong {root / empty_zone}/<DuAn>/ — chạy `ncs.py parse` trước.",
    )
    if not targets:
        return 2 if (args.project or not avail) else 0

    rc = 0
    for name in targets:
        pp = workspace.ProjectPaths(name, root, masked=masked)
        cfg = workspace.read_project_config(pp)
        vas = sorted(f for f in pp.xlsx_dir.rglob("*_VA.xlsx") if f.is_file() and not f.name.startswith("~$"))
        mode_tag = " [MASKED]" if masked else ""
        print(f"\n{'=' * 70}\n### {name}  ({len(vas)} máy){mode_tag}\n{'=' * 70}")

        # Cảnh báo thông minh trước khi report (tắt hoàn toàn unmask khi chạy --masked)
        unapplied, rev_path = _unapplied_review_info(pp)
        if unapplied and rev_path is not None:
            print(f"  [WARN] Phát hiện {rev_path.name} mới sửa nhưng chưa --apply")
            if interactive and sys.stdin.isatty():
                try:
                    ans = input("  Áp dụng ngay trước khi xuất báo cáo? [y/N]: ").strip().lower()
                except EOFError:
                    ans = ""
                if ans in ("y", "yes"):
                    w = getattr(args, "workers", None)
                    if not masked:
                        map_arg = pp.secret_map_path if pp.secret_map_path.is_file() else None
                        sanitizer.auto_unmask_xlsx(rev_path, map_arg=map_arg, no_unmask=args.no_unmask, root=root, workers=w)
                    ares = audit_review.apply_review(rev_path, sys_dir=pp.work_dir, project_name=name, workers=w)
                    print(f"  [OK] Đã áp dụng {ares['rows']} dòng từ {rev_path.name}")

        if not masked:
            ai_changed = sanitizer.find_modified_ai_files(pp)
            if ai_changed:
                print(f"  [INFO] Có {len(ai_changed)} file trong ai_workspace/{name}/ mới hơn work/ "
                      f"— chạy `python ncs.py unmask {name}` nếu muốn lấy kết quả AI chỉnh sửa.")

            map_arg = pp.secret_map_path if pp.secret_map_path.is_file() else None
            sanitizer.auto_unmask_xlsx(pp.work_dir, map_arg=map_arg, no_unmask=args.no_unmask,
                                       root=root, workers=getattr(args, "workers", None))

        manifest = pipeline.read_manifest(pp.work_dir)
        paths = workspace.resolve_nessus_files(pp, args.nessus, manifest, prefer_manifest=True)
        if not paths:
            print(f"[ERR] {name}: không tìm thấy file .nessus nguồn.")
            rc = 1
            continue

        ck_path, ck_src = workspace.resolve_checklist(pp, args.checklist, cfg, manifest)
        if args.master:
            ms_path, ms_src = Path(args.master), "CLI"
            explicit_master = True
        elif pp.work_master_path.is_file():
            ms_path, ms_src = pp.work_master_path, f"xlsx ({pp.work_master_path.name})"
            explicit_master = False
        else:
            ms_path, ms_src = workspace.resolve_master(pp, None, cfg, manifest)
            explicit_master = False
        print(f"  [INFO] checklist: {ck_path}  ({ck_src})")
        print(f"  [INFO] master   : {ms_path}  ({ms_src})")

        sys_opts = replace(
            _build_opts(args, pp, cfg),
            checklist=ck_path,
            master=ms_path,
            explicit_master=explicit_master,
        )
        try:
            ctx = pipeline.load_system(pipeline.System(name, paths), sys_opts, pp.work_dir)
            ctx["audit_cols"] = _audit_cols_resolved
        except Exception as exc:
            print(f"[ERR] {name}: {exc}")
            rc = 1
            continue

        for w in pipeline.apply_va_edits(ctx, vas, warn_missing_impact=False):
            print(f"  [WARN] {w}")

        n_vi = pipeline.apply_va_groups_vi(ctx, pp.work_dir)
        if n_vi:
            print(f"  [OK] nạp {n_vi} nhóm tiếng Việt từ va_groups_vi.json")

        mg = pipeline.apply_master_va_grouped(
            ctx, pp.work_dir, name, master_path=ms_path, prefer_explicit=True,
        )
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
            n = pipeline.apply_audit_edits(ctx, pp.work_dir)
            if n:
                print(f"  [OK] đọc lại Checklist từ {n} file _Audit.xlsx")

        do_update_master = (
            (bool(getattr(args, "update_master", False)) or bool(getattr(args, "master_only", False)))
            and not bool(getattr(args, "docx_only", False))
            and not bool(getattr(args, "no_master", False))
        )
        if do_update_master:
            print("[1/3] Cập nhật số liệu Master (Numbers-Only) …")
            try:
                if pp.work_master_path.is_file():
                    res = build_master.update_metrics_only(ctx, pp.work_master_path)
                else:
                    res = build_master.build(ctx, pp.work_master_path, template=ms_path)
            except PermissionError as exc:
                print(f"[ERR] {exc}")
                rc = 1
                continue
            print(f"      {res['path']}")
            if res.get("backup"):
                print(f"      Backup: {res['backup']}")

        if getattr(args, "master_only", False):
            print(f"\nXong: {pp.work_master_path} (chỉ cập nhật Master)")
            continue

        pp.report_dir.mkdir(parents=True, exist_ok=True)
        do_pdf = bool(getattr(args, "pdf", False)) and not bool(getattr(args, "docx_only", False))
        pipeline.write_report(ctx, pp.report_dir, sys_opts, export_pdf=do_pdf)
        docx_path = pp.report_dir / f"{name}_Report.docx"
        if masked and docx_path.is_file() and pp.secret_map_path.is_file():
            rep_leaks = sanitizer.check_path(
                docx_path, pp.secret_map_path, workers=getattr(args, "workers", None),
            )
            if rep_leaks:
                print(f"[FAIL] Phát hiện {len(rep_leaks)} nguy cơ rò rỉ trong {docx_path}:")
                for lk in rep_leaks[:15]:
                    print(f"  - {lk['file']} ({lk['location']}): [{lk['kind']}] {lk['value']}")
                rc |= 1
            else:
                print(f"  [OK] Kiểm tra chống rò rỉ ({docx_path.name}): 0 rò rỉ.")

        rel_rep = pipeline.rel_path(docx_path, pp.root)
        manifest_out = pipeline.update_manifest(
            pp.work_dir, stages=["report"], report=rel_rep, project=name,
        )
        print(f"  [INFO] manifest: {manifest_out}")
        print(f"\nXong: {pp.report_dir}")
    return rc


def _count_audit_error_results(work_dir: Path) -> int:
    """Đếm dòng Kết quả = 'Lỗi thực thi' trong file Audit gộp nguồn chuẩn của dự án."""
    if not work_dir.is_dir():
        return 0
    total = 0
    for f in audit_read.find_audit_workbooks(work_dir):
        try:
            data = audit_read.read(f)
        except Exception:
            continue
        total += sum(1 for r in data.get("rows") or []
                     if (r.get("result") or "").strip() == "Lỗi thực thi")
    return total


def _project_status_row(pp: workspace.ProjectPaths) -> dict:
    n_nessus = len(workspace.resolve_nessus_files(pp))
    man = pipeline.read_manifest(pp.work_dir)
    stages = list(man.get("stages_done") or [])
    has_map = pp.secret_map_path.is_file()
    sm_entries = len(sanitizer.SecretMap.load(pp.secret_map_path).forward) if has_map else 0
    ai_changed = sanitizer.find_modified_ai_files(pp) if pp.ai_dir.is_dir() else []
    unapplied, _ = _unapplied_review_info(pp)
    fake_hits = []
    if pp.work_dir.is_dir():
        map_arg = pp.secret_map_path if has_map else None
        fake_hits = sanitizer.detect_masked_tokens(pp.work_dir, map_path=map_arg, extensions={".xlsx"})
    has_docx = (pp.report_dir / f"{pp.name}_Report.docx").is_file()
    return {
        "name": pp.name,
        "nessus": n_nessus,
        "stages": stages,
        "va_vi": bool(man.get("va_groups_vi")),
        "masked": has_map and pp.ai_dir.is_dir(),
        "sm_entries": sm_entries,
        "ai_changed": ai_changed,
        "unapplied_review": unapplied,
        "fake_hits": len(fake_hits),
        "error_results": _count_audit_error_results(pp.work_dir),
        "has_docx": has_docx,
    }


def cmd_status(args, root: Path) -> int:
    scan_dir_raw = getattr(args, "dir", None)
    if scan_dir_raw:
        scan_dir = Path(scan_dir_raw)
        if not scan_dir.is_dir():
            print(f"[ERR] Không thấy thư mục --dir: {scan_dir}")
            return 2
        counts = audit_read.count_error_results_in_dir(scan_dir)
        total = sum(counts.values())
        print(f"{'Thư mục':<22} {'Lỗi thực thi':>6} {'File Audit lỗi'}")
        print("-" * 88)
        print(f"{scan_dir.name:<22} {total:>6} {len(counts)} file")
        for rel, n_err in sorted(counts.items()):
            print(f"  - {rel}: {n_err} mục Audit 'Lỗi thực thi'")
        if not counts:
            print("  (không phát hiện mục 'Lỗi thực thi' nào)")
        return 0

    avail = workspace.discover_projects(root)
    if args.project:
        args.project = workspace.resolve_project_arg(args.project, root)
        if args.project not in avail:
            print(f"[ERR] Không tìm thấy dự án '{args.project}' trong {root / 'projects'}")
            return 2
        names = [args.project]
    elif args.all or len(avail) <= 1:
        names = avail
    else:
        names = avail

    if not names:
        print(f"[INFO] Chưa có dự án nào trong {root / 'projects'} — chạy `python ncs.py init <TenDuAn>`.")
        return 0

    print(f"{'Dự án':<22} {'Nessus':>6} {'Stages':<22} {'Mask':<10} {'Cảnh báo / Ghi chú'}")
    print("-" * 88)
    for name in names:
        st = _project_status_row(workspace.ProjectPaths(name, root))
        stage_s = ",".join(st["stages"]) if st["stages"] else ("chưa parse" if st["nessus"] else "rỗng")
        if st["va_vi"] and "va_enrich" not in st["stages"]:
            stage_s += "+vi"
        mask_s = f"OK({st['sm_entries']})" if st["masked"] else ("map" if st["sm_entries"] else "chưa")
        notes: list[str] = []
        if st["ai_changed"]:
            notes.append(f"ai_workspace có {len(st['ai_changed'])} file mới (chạy unmask)")
        if st["unapplied_review"]:
            notes.append("Audit_Review.xlsx mới hơn *_Audit.xlsx (chưa --apply)")
        if st["fake_hits"]:
            notes.append(f"còn {st['fake_hits']} token giả trong work/")
        if st.get("error_results"):
            notes.append(f"{st['error_results']} mục Audit 'Lỗi thực thi'")
        if st["has_docx"]:
            notes.append("có _Report.docx")
        note_s = "; ".join(notes) if notes else "sạch"
        print(f"{name:<22} {st['nessus']:>6} {stage_s:<22} {mask_s:<10} {note_s}")
    return 0


def _format_os_counts(counts: dict[str, int]) -> str:
    parts = [f"{k} {counts[k]}" for k in ("WIN", "LNX", "NET", "ESXi", "OTHER") if counts.get(k)]
    return ", ".join(parts) if parts else "0 host"


def cmd_assets(args, root: Path) -> int:
    base_master = Path(args.base) if getattr(args, "base", None) else None
    if base_master is not None and not base_master.is_file():
        print(f"[ERR] Không thấy file --base: {base_master}")
        return 2

    if args.nessus:
        nessus_files: list[Path] = []
        for raw in args.nessus:
            p = Path(raw)
            if not p.exists():
                print(f"[ERR] Không tìm thấy nguồn .nessus: {raw}")
                return 2
            if p.is_dir():
                nessus_files.extend(
                    sorted(f for f in p.rglob("*.nessus") if f.is_file() and not f.name.startswith("~$"))
                )
            elif p.is_file() and p.suffix.lower() == ".nessus":
                nessus_files.append(p)
        if not nessus_files:
            print("[ERR] Không tìm thấy file *.nessus nào trong đường dẫn đã truyền.")
            return 2
        if args.out:
            out_path = Path(args.out)
        else:
            first = Path(args.nessus[0])
            stem = first.name if first.is_dir() else first.stem
            out_path = Path.cwd() / f"{stem}_Assets.xlsx"
        try:
            scan = nessus.parse_paths([str(p) for p in nessus_files])
        except Exception as exc:
            print(f"[ERR] Lỗi đọc .nessus: {exc}")
            return 1
        if not scan.hosts:
            print("[ERR] Không tìm thấy ReportHost nào trong các file .nessus đã đọc.")
            return 1
        res = build_master.export_assets_sheet(scan.hosts, out_path, base_master=base_master)
        print(f"[OK] Đọc {len(scan.files)} file .nessus -> {res['hosts']} host "
              f"({_format_os_counts(res['os_counts'])}) -> {res['path']}")
        return 0

    if args.project:
        args.project = workspace.resolve_project_arg(args.project, root)
    avail = [name for name, _ in workspace.discover_nessus_projects(root)]
    targets = _pick_projects(
        avail, args.project, args.all, "DỰ ÁN CẦN XUẤT DANH SÁCH MÁY CHỦ (.nessus)",
        empty_msg=f"[ERR] Không thấy *.nessus nào trong {(root / 'projects')}/<DuAn>/input/",
    )
    if not targets:
        return 2 if (args.project or not avail) else 0

    rc = 0
    for name in targets:
        pp = workspace.ProjectPaths(name, root)
        nessus_files = workspace.resolve_nessus_files(pp)
        if not nessus_files:
            print(f"[ERR] {name}: không thấy file *.nessus nào trong {pp.input_dir}")
            rc = 2
            continue
        out_path = (
            Path(args.out)
            if (getattr(args, "out", None) and len(targets) == 1)
            else (pp.work_dir / f"{name}_Assets.xlsx")
        )
        try:
            scan = nessus.parse_paths([str(p) for p in nessus_files])
        except Exception as exc:
            print(f"[ERR] {name}: {exc}")
            rc = 1
            continue
        if not scan.hosts:
            print(f"[ERR] {name}: không có ReportHost nào.")
            rc = 1
            continue
        res = build_master.export_assets_sheet(scan.hosts, out_path, base_master=base_master)
        print(f"[OK] {name}: đọc {len(scan.files)} file .nessus -> {res['hosts']} host "
              f"({_format_os_counts(res['os_counts'])}) -> {res['path']}")
    return rc


def cmd_cis(args, _root: Path) -> int:
    import map_cis_checklist as mcc
    if args.cis_cmd == "seed":
        return mcc.cmd_seed(args)
    if args.cis_cmd == "map":
        return mcc.cmd_map(args)
    if args.cis_cmd == "learn":
        ns = argparse.Namespace(learn=args.mapped_xlsx, cache=args.cache)
        return mcc.cmd_learn(ns)
    return 2


# ---------------------------------------------------------------- menu tổng
def _interactive_menu(root: Path) -> int:
    workspace.ensure_workspace(root)
    while True:
        projects = workspace.discover_projects(root)
        print("\n=== NCS REPORT TOOLKIT (v2.0.3) ===")
        for idx, name in enumerate(projects, 1):
            st = _project_status_row(workspace.ProjectPaths(name, root))
            stage_s = ",".join(st["stages"]) if st["stages"] else f"{st['nessus']} .nessus"
            print(f"  {idx:>2}. {name:<22} [{stage_s}]")
        print("   N. Tạo dự án mới (init)")
        print("   S. Xem trạng thái tất cả (status --all)")
        raw = input("\nChọn dự án (số / N / S, Enter để thoát): ").strip()
        if not raw:
            return 0
        low = raw.lower()
        if low == "n":
            new_name = input("Tên dự án mới: ").strip()
            if new_name:
                cmd_init(argparse.Namespace(project=new_name, force=False), root)
            continue
        if low == "s":
            cmd_status(argparse.Namespace(project=None, all=True, dir=None), root)
            continue
        if not raw.isdigit() or not (1 <= int(raw) <= len(projects)):
            print("[!] Lựa chọn không hợp lệ.")
            continue
        proj = projects[int(raw) - 1]
        while True:
            print(f"\n--- Thao tác cho '{proj}' ---")
            print("  1. parse   — Đọc .nessus -> Excel VA/Audit/Master")
            print("  2. review  — Xuất Audit_Review.xlsx")
            print("  3. apply   — Áp ngược Audit_Review.xlsx -> *_Audit.xlsx")
            print("  4. mask    — Ẩn danh work/ -> ai_workspace/")
            print("  5. unmask  — Đồng bộ ai_workspace/ + giải mã tại chỗ work/")
            print("  6. report  — Xuất báo cáo Word (.docx)")
            print("  7. status  — Xem trạng thái chi tiết")
            act = input("Chọn thao tác (1..7, Enter để quay lại): ").strip()
            if not act:
                break
            if act == "1":
                ask_mask = input("Mask luôn sang ai_workspace/ sau khi parse? [y/N]: ").strip().lower()
                cmd_parse(argparse.Namespace(
                    project=proj, all=False, dry_run=False, force=False,
                    mask=ask_mask in ("y", "yes"), masked=False,
                    va_only=False, audit_only=False, master_only=False, out=None,
                    nessus=None, checklist=None, master=None, config=str(pipeline.DEFAULT_CONFIG),
                    assets=None, zones=None, zone_default="", date=None, customer=None,
                    system_name=None, period=None, staff=None,
                ), root)
            elif act == "2":
                cmd_review(argparse.Namespace(
                    project=proj, all=False, include_failed=False, apply=None, mask=False, no_unmask=False, masked=False,
                ), root)
            elif act == "3":
                cmd_review(argparse.Namespace(
                    project=proj, all=False, include_failed=False, apply="__DEFAULT__", mask=False, no_unmask=False, masked=False,
                ), root)
            elif act == "4":
                cmd_mask(argparse.Namespace(
                    project=proj, all=False, keywords="", force=False, include_nessus=False,
                    review_only=False, master_only=False, va_only=False, audit_only=False,
                    nessus_only=False, local_map=False,
                ), root)
            elif act == "5":
                cmd_unmask(argparse.Namespace(
                    project=proj, all=False, dry_run=False, from_ai=False, in_place=False, include_nessus=False,
                    force=False, local_map=False,
                ), root)
            elif act == "6":
                cmd_report(argparse.Namespace(
                    project=proj, all=False, pdf=False, masked=False,
                    update_master=False, master_only=False, docx_only=False, pdf_only=False,
                    no_master=False, no_audit_read=False, show_warning=False, no_unmask=False,
                    nessus=None, checklist=None, master=None, template=str(pipeline.DEFAULT_TEMPLATE),
                    config=str(pipeline.DEFAULT_CONFIG), assets=None, zones=None, zone_default="",
                    date=None, customer=None, system_name=None, period=None, staff=None,
                ), root, interactive=True)
            elif act == "7":
                cmd_status(argparse.Namespace(project=proj, all=False, dir=None), root)
            else:
                print("[!] Lựa chọn không hợp lệ.")


# ---------------------------------------------------------------- parser
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="ncs.py",
        description="Cổng CLI thống nhất cho ncs-report-toolkit v2.0.3 (projects/ + ai_workspace/).",
    )
    sub = p.add_subparsers(dest="cmd")

    p_init = sub.add_parser("init", help="Khởi tạo workspace chung hoặc khung 1 dự án mới.")
    p_init.add_argument("project", nargs="?", help="Tên dự án mới (bỏ trống -> tạo projects/_shared & ai_workspace/).")
    p_init.add_argument("--force", action="store_true", help="Ghi đè lại project.json mẫu.")

    p_parse = sub.add_parser("parse", help="Đọc .nessus -> sinh Excel VA/Audit/Master vào work/xlsx/.")
    p_parse.add_argument("project", nargs="?", help="Tên dự án trong projects/.")
    p_parse.add_argument("--all", action="store_true", help="Parse toàn bộ dự án có .nessus.")
    p_parse.add_argument("--dry-run", action="store_true", help="Chỉ chạy QA đối soát, không ghi file.")
    p_parse.add_argument("--force", action="store_true", help="Ghi đè thẳng vào work/ hiện có (không tạo _v2).")
    p_parse.add_argument("--mask", action="store_true", help="Tự động mask sang ai_workspace/ ngay sau khi parse.")
    p_parse.add_argument("--masked", action="store_true",
                         help="Chạy khép kín trong ai_workspace/<DuAn>/ từ input/*.nessus đã mask.")
    p_parse.add_argument("--nessus", action="append", metavar="PATH", help="Nguồn .nessus lẻ ngoài projects/.")
    p_parse.add_argument("--out", metavar="DIR",
                         help="Xuất toàn bộ kết quả parse sang DIR/<DuAn>/work/ thay vì projects/<DuAn>/work/.")
    parse_only_grp = p_parse.add_mutually_exclusive_group()
    parse_only_grp.add_argument("--va-only", action="store_true", help="Chỉ sinh lại *_VA.xlsx vào work/ hiện tại.")
    parse_only_grp.add_argument("--audit-only", action="store_true", help="Chỉ sinh lại *_Audit.xlsx vào work/ hiện tại.")
    parse_only_grp.add_argument("--master-only", action="store_true", help="Chỉ sinh lại <DuAn>_Master.xlsx vào work/ hiện tại.")
    _add_advanced_meta_args(p_parse)

    p_rev = sub.add_parser("review", help="Xuất hoặc áp ngược *_Audit_Review.xlsx.")
    p_rev.add_argument("project", nargs="?", help="Tên dự án.")
    p_rev.add_argument("--all", action="store_true", help="Xuất/áp dụng cho toàn bộ dự án có Audit.")
    p_rev.add_argument("--include-failed", action="store_true", help="Bao gồm thêm mục Không đạt khi xuất.")
    p_rev.add_argument("--apply", nargs="?", const="__DEFAULT__", metavar="XLSX",
                       help="Nhập ngược kết quả từ file review về *_Audit.xlsx (mặc định work/<DuAn>_Audit_Review.xlsx).")
    p_rev.add_argument("--mask", action="store_true", help="Tự mask sau khi xuất Audit_Review.xlsx.")
    p_rev.add_argument("--masked", action="store_true",
                       help="Chạy trực tiếp trên bản ẩn danh trong ai_workspace/<DuAn>/ (không unmask).")
    p_rev.add_argument("--no-unmask", action="store_true", help="Tắt tự động giải mã token giả khi --apply.")
    _add_workers_arg(p_rev)

    p_mask = sub.add_parser("mask", help="Ẩn danh work/ -> ai_workspace/<DuAn>/ + tự check chống rò rỉ.")
    p_mask.add_argument("project", nargs="?", help="Tên dự án.")
    p_mask.add_argument("--all", action="store_true", help="Mask toàn bộ dự án có dữ liệu work/.")
    p_mask.add_argument("--keywords", default="", help="Từ khoá nhạy cảm bổ sung, cách nhau bởi dấu phẩy.")
    p_mask.add_argument("--local-map", action="store_true",
                        help="Dùng map riêng projects/<DuAn>/.secret_map.json thay vì map tổng _shared/.")
    p_mask.add_argument("--force", action="store_true", help="Mask lại toàn bộ thay vì incremental.")
    p_mask.add_argument("--include-nessus", action="store_true", help="Bao gồm cả file .nessus (mặc định loại trừ).")
    mask_only_grp = p_mask.add_mutually_exclusive_group()
    mask_only_grp.add_argument("--review-only", action="store_true", help="Chỉ mask work/<DuAn>_Audit_Review.xlsx.")
    mask_only_grp.add_argument("--master-only", action="store_true", help="Chỉ mask work/xlsx/<DuAn>_Master.xlsx.")
    mask_only_grp.add_argument("--va-only", action="store_true", help="Chỉ mask các file *_VA.xlsx.")
    mask_only_grp.add_argument("--audit-only", action="store_true", help="Chỉ mask các file *_Audit.xlsx (trừ Audit_Review).")
    mask_only_grp.add_argument(
        "--nessus-only", action="store_true",
        help="Chỉ mask các file *.nessus trong input/ sang ai_workspace/<DuAn>/input/ (không cần parse trước, không mask work/).",
    )
    mask_only_grp.add_argument(
        "--docx", metavar="PATH", default=None,
        help="v2.0.2: Mask riêng 1 file DOCX bằng .secret_map.json sẵn có -> <TenFile>_masked.md (+ .docx) trong ai_workspace/<DuAn>/.",
    )
    _add_workers_arg(p_mask)

    p_pd = sub.add_parser(
        "parse-docx",
        help="v2.0.2: Parse bảng phụ lục Audit từ DOCX (bỏ qua VA) -> <DuAn>_Audit_From_Docx.xlsx.",
    )
    p_pd.add_argument("project", nargs="?", help="Tên dự án trong projects/.")
    p_pd.add_argument("--docx", required=True, metavar="PATH", help="File .docx chứa bảng phụ lục Audit.")
    p_pd.add_argument("--audit-only", action="store_true",
                      help="Chỉ parse bảng Audit/Kiểm tra tuân thủ (bỏ qua bảng VA có cột CVE/CVSS/Port/Plugin) — hành vi mặc định.")
    p_pd.add_argument("--masked", action="store_true",
                      help="Ghi JSON/MD đã mask vào ai_workspace/<DuAn>/ thay vì XLSX vào projects/<DuAn>/work/.")
    p_pd.add_argument("--config", default=str(pipeline.DEFAULT_CONFIG), metavar="JSON",
                      help="File cấu hình (mặc định Assets/config/ncs_config.json).")
    p_pd.add_argument("--audit-cols", metavar="KEYS", default=None,
                      help='Cột trạng thái Audit hiển thị, vd "PASSED,FAILED,CAUTION" hoặc "Đạt,Không đạt,Cảnh báo" (mặc định theo ncs_config.json).')
    p_pd.add_argument("--show-warning", action="store_true",
                      help="Tương thích ngược: tự thêm cột Cảnh báo (CAUTION) vào tổng kết nếu chưa có.")

    p_rc = sub.add_parser(
        "recalc-docx",
        help="v2.0.3: Detect Phụ lục Audit trong DOCX đã sửa tay -> <DuAn>_Audit_Recalc.xlsx (COUNTIFS động) [--update-docx].",
    )
    p_rc.add_argument("project", nargs="?", help="Tên dự án trong projects/.")
    p_rc.add_argument("--docx", required=True, metavar="PATH", help="File .docx đã sửa tay chứa Phụ lục Audit.")
    p_rc.add_argument("--audit-cols", metavar="KEYS", default=None,
                      help='Cột trạng thái Audit hiển thị, vd "PASSED,FAILED,CAUTION" hoặc "Đạt,Không đạt,Cảnh báo".')
    p_rc.add_argument("--show-warning", action="store_true",
                      help="Tương thích ngược: tự thêm cột Cảnh báo (CAUTION) nếu chưa có.")
    p_rc.add_argument("--update-docx", action="store_true",
                      help="Sau khi tính lại, tự cập nhật số liệu các bảng tổng hợp ngay trong file DOCX (có backup).")
    p_rc.add_argument("--out", metavar="XLSX", default=None,
                      help="Đường dẫn file .xlsx đầu ra (mặc định projects/<DuAn>/work/<DuAn>_Audit_Recalc.xlsx).")
    p_rc.add_argument("--config", default=str(pipeline.DEFAULT_CONFIG), metavar="JSON",
                      help="File cấu hình (mặc định Assets/config/ncs_config.json).")

    p_um = sub.add_parser("unmask", help="Đồng bộ từ ai_workspace/ về work/ và giải mã tại chỗ token giả.")
    p_um.add_argument("project", nargs="?", help="Tên dự án.")
    p_um.add_argument("--all", action="store_true", help="Unmask toàn bộ dự án có .secret_map.json.")
    p_um.add_argument("--dry-run", action="store_true", help="Chỉ liệt kê thay đổi và token phát hiện, không ghi file.")
    p_um.add_argument("--from-ai", action="store_true", help="Chỉ đồng bộ & giải mã từ ai_workspace/ về work/.")
    p_um.add_argument("--in-place", action="store_true", help="Chỉ giải mã tại chỗ trên work/.")
    p_um.add_argument("--include-nessus", action="store_true", help="Bao gồm cả file .nessus (mặc định loại trừ).")
    p_um.add_argument("--force", action="store_true",
                      help="Bỏ qua kiểm tra hash ai_sha256 — ép đồng bộ & giải mã lại toàn bộ file từ ai_workspace/.")
    p_um.add_argument("--local-map", action="store_true",
                      help="Đọc/ghi map riêng projects/<DuAn>/.secret_map.json thay vì map tổng _shared/.")
    _add_workers_arg(p_um)

    p_rep = sub.add_parser("report", help="Xuất báo cáo Word (.docx) (mặc định không sửa Master, tạm tắt PDF).")
    p_rep.add_argument("project", nargs="?", help="Tên dự án.")
    p_rep.add_argument("--all", action="store_true", help="Xuất báo cáo cho toàn bộ dự án.")
    p_rep.add_argument("--pdf", action="store_true", help="Xuất thêm file .pdf (mặc định tắt).")
    p_rep.add_argument("--masked", action="store_true",
                       help="Chạy khép kín trong ai_workspace/<DuAn>/ và xuất _Report.docx bản ẩn danh.")
    p_rep.add_argument("--update-master", action="store_true",
                       help="Cập nhật chỉ số liệu + CVE + tô vàng thiết bị vào work/xlsx/<DuAn>_Master.xlsx.")
    p_rep.add_argument("--no-master", action="store_true", help="Không đụng Master.")
    rep_mode_grp = p_rep.add_mutually_exclusive_group()
    rep_mode_grp.add_argument("--master-only", action="store_true",
                              help="Chỉ cập nhật số liệu (Numbers-Only) vào work/xlsx/<DuAn>_Master.xlsx, không xuất DOCX/PDF.")
    rep_mode_grp.add_argument("--docx-only", action="store_true",
                              help="Chỉ xuất _Report.docx (bỏ qua update Master và PDF).")
    rep_mode_grp.add_argument("--pdf-only", action="store_true",
                              help="Chỉ chuyển _Report.docx hiện có sang .pdf.")
    p_rep.add_argument("--no-audit-read", action="store_true", help="Không đọc lại chỉnh sửa từ *_Audit.xlsx.")
    p_rep.add_argument("--show-warning", action="store_true", help="Hiện cột Cảnh báo trong các bảng tổng kết Audit.")
    p_rep.add_argument("--no-unmask", action="store_true", help="Tắt tự giải mã token giả trong work/.")
    p_rep.add_argument("--nessus", action="append", metavar="PATH", help="Nguồn .nessus bổ sung nếu thiếu.")
    _add_advanced_meta_args(p_rep, include_template=True)

    p_assets = sub.add_parser(
        "assets",
        help="Chỉ đọc .nessus và xuất sheet '3. Danh mục tài sản' chuẩn Master.xlsx.",
    )
    p_assets.add_argument("project", nargs="?", help="Tên dự án trong projects/.")
    p_assets.add_argument("--all", action="store_true", help="Xuất cho toàn bộ dự án có *.nessus.")
    p_assets.add_argument("--nessus", action="append", metavar="PATH",
                          help="File hoặc thư mục .nessus bất kỳ (có thể truyền nhiều lần).")
    p_assets.add_argument("--base", metavar="XLSX",
                          help="File Master/Assets mẫu có sẵn để ghép bổ sung thông tin đã điền.")
    p_assets.add_argument("--out", metavar="XLSX", help="Đường dẫn file .xlsx đầu ra.")

    p_st = sub.add_parser("status", help="Xem trạng thái hiện tại của 1 hoặc tất cả dự án.")
    p_st.add_argument("project", nargs="?", help="Tên dự án.")
    p_st.add_argument("--all", action="store_true", help="Hiển thị toàn bộ dự án.")
    p_st.add_argument("--dir", metavar="PATH",
                      help="Quét nhanh số mục 'Lỗi thực thi' trong mọi *_Audit.xlsx dưới thư mục xuất ngoài PATH.")

    p_ma = sub.add_parser("merge-audit", help="Gộp các file <Host>-<IP>_Audit.xlsx lẻ đã sửa tay thành 1 file <DuAn>_Audit.xlsx.")
    p_ma.add_argument("project", nargs="?", help="Tên dự án.")
    p_ma.add_argument("--all", action="store_true", help="Gộp cho toàn bộ dự án có Audit lẻ.")
    p_ma.add_argument("--masked", action="store_true",
                      help="Đọc/ghi trong ai_workspace/<DuAn>/ thay vì projects/<DuAn>/work/.")
    p_ma.add_argument("--archive-legacy", action="store_true",
                      help="Sau khi ghi file gộp thành công, chuyển file lẻ cũ sang work/xlsx/_legacy_audit/.")
    p_ma.add_argument("--out", metavar="PATH", help="Đường dẫn file <DuAn>_Audit.xlsx đầu ra (mặc định work/xlsx/).")

    p_cis = sub.add_parser("cis", help="Mapping Checklist <-> CIS Benchmark (seed | map | learn).")
    cis_sub = p_cis.add_subparsers(dest="cis_cmd", required=True)

    c_seed = cis_sub.add_parser("seed", help="Gắn 2 cột ẩn Policy_Key / Tech_Key vào Checklist gốc.")
    c_seed.add_argument("--checklist", default=str(pipeline.default_checklist()[0]))
    c_seed.add_argument("--out")

    c_map = cis_sub.add_parser("map", help="Map Checklist -> CIS ID của benchmark nguồn.")
    c_map.add_argument("--checklist", default=str(pipeline.default_checklist()[0]))
    c_map.add_argument("--source", required=True)
    c_map.add_argument("--out")
    c_map.add_argument("--cache")

    c_learn = cis_sub.add_parser("learn", help="Học các dòng đã duyệt từ file Mapped -> ghi cache.")
    c_learn.add_argument("mapped_xlsx")
    c_learn.add_argument("--cache")

    return p


def main(argv: list[str] | None = None) -> int:
    root = workspace.workspace_root()
    if argv is None and len(sys.argv) == 1:
        return _interactive_menu(root)
    args = build_parser().parse_args(argv)
    if not args.cmd:
        return _interactive_menu(root)

    if args.cmd == "init":
        return cmd_init(args, root)
    if args.cmd == "parse":
        return cmd_parse(args, root)
    if args.cmd == "review":
        return cmd_review(args, root)
    if args.cmd == "merge-audit":
        return cmd_merge_audit(args, root)
    if args.cmd == "mask":
        return cmd_mask(args, root)
    if args.cmd == "unmask":
        return cmd_unmask(args, root)
    if args.cmd == "report":
        return cmd_report(args, root, interactive=(argv is None))
    if args.cmd == "assets":
        return cmd_assets(args, root)
    if args.cmd == "status":
        return cmd_status(args, root)
    if args.cmd == "parse-docx":
        return cmd_parse_docx(args, root)
    if args.cmd == "recalc-docx":
        return cmd_recalc_docx(args, root)
    if args.cmd == "cis":
        return cmd_cis(args, root)
    return 2
