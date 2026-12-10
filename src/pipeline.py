"""Lõi dùng chung cho 2 CLI: parse_nessus.py và generate_report.py.

    .nessus ──parse──► ctx (hosts, rows, groups, checklist)
                        ├─► <name>_VA.xlsx / _Audit.xlsx / _Master.xlsx
                        └─► (sau khi review Excel) ──► _Report.docx / .pdf
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from . import (audit_read, build_audit, build_master, build_va, checklist as ck_mod,
               config, cvss, grouping, master_input, nessus, naming, report,
               risk, theme, va_read)

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CHECKLIST = ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx"
LEGACY_CHECKLIST = ROOT / "Assets" / "Checklists" / DEFAULT_CHECKLIST.name
DEFAULT_MASTER = ROOT / "Assets" / "Master.xlsx"
DEFAULT_TEMPLATE = ROOT / "Assets" / "SAMPLE.docx"
DEFAULT_CONFIG = ROOT / "Assets" / "config" / "ncs_config.json"
INPUTS = ROOT / "inputs"
DEFAULT_INPUTS = INPUTS
INPUTS_LEGACY = ROOT / "Evidence" / ".nessus"
OUTPUTS = ROOT / "outputs"
OUTPUTS_LEGACY = ROOT / "Outputs"


@dataclass
class Options:
    checklist: Path = DEFAULT_CHECKLIST
    master: Path = DEFAULT_MASTER
    template: Path = DEFAULT_TEMPLATE
    config_path: Path = DEFAULT_CONFIG
    zones: str | None = None
    assets: str | None = None
    zone_default: str = ""
    customer: str = ""
    system: str = ""
    period: str = ""
    staff: str = ""
    date: str = ""
    verbose: bool = True
    show_warning: bool = False
    explicit_master: bool = False
    fallback_meta: dict = field(default_factory=dict)


@dataclass
class System:
    name: str
    paths: list[Path] = field(default_factory=list)


def say(opts: Options, msg: str = "") -> None:
    if opts.verbose:
        print(msg)


# ---------------------------------------------------------------- khám phá input
INPUTS_GUIDE = """# inputs/ — dữ liệu vào của từng dự án

Mỗi dự án là **một thư mục con**, tên thư mục = tên dự án (cũng là tên hệ thống
xuất hiện trong báo cáo).

```text
inputs/
└── <DuAn>/
    ├── *.nessus                  # BẮT BUỘC — file quét Nessus
    ├── Checklist_<DuAn>.xlsx     # tuỳ chọn — không có thì dùng checklist mặc định
    └── Master.xlsx               # tuỳ chọn — không có thì dùng Assets/Master.xlsx
```

Chạy: `python parse_nessus.py` → tự dò thư mục con, tự nhận checklist/master
của đúng dự án đó.

Ghi đè khi cần: `python parse_nessus.py --checklist <file> --master <file>`.

> Thư mục này bị `.gitignore` — không commit dữ liệu khách hàng.
"""


OUTPUTS_GUIDE = """# outputs/ — sản phẩm sinh ra (tự động)

Không cần tạo tay. `parse_nessus.py` sinh ra ở đây, mỗi dự án một thư mục:

```text
outputs/<DuAn>/
├── manifest.json               # dấu vết dự án: .nessus, checklist, master, hosts
├── xlsx/
│   ├── <Host>-<IP>/
│   │   ├── <Host>-<IP>_VA.xlsx     # review: dropdown CVSS/Exposure + cột Ảnh hưởng
│   │   └── <Host>-<IP>_Audit.xlsx  # review: cột J kết quả từng tiêu chí
│   └── <DuAn>_Master.xlsx
├── <DuAn>_Master.xlsx          # Master đã đồng bộ (sau bước 2)
└── <DuAn>_Report.docx / .pdf   # báo cáo cuối
```

Chạy lại cùng tên → tự tạo `_v2`, `_v3`… (`--overwrite` để ghi đè).

> Thư mục này bị `.gitignore` — không commit sản phẩm/dữ liệu khách hàng.
"""


def ensure_dirs(inputs_root: Path | str | None = None,
                outputs_root: Path | str | None = None) -> tuple[Path, Path]:
    """Tạo `inputs/` + `outputs/` nếu chưa có; thả README hướng dẫn vào mỗi thư mục."""
    ins = Path(inputs_root or INPUTS)
    outs = Path(outputs_root or OUTPUTS)
    ins.mkdir(parents=True, exist_ok=True)
    outs.mkdir(parents=True, exist_ok=True)
    for folder, text in ((ins, INPUTS_GUIDE), (outs, OUTPUTS_GUIDE)):
        if folder.resolve() not in (INPUTS.resolve(), OUTPUTS.resolve()):
            continue
        guide = folder / "README.md"
        if not guide.exists():
            guide.write_text(text, encoding="utf-8")
    return ins, outs


def discover(root: Path | None = None, legacy: Path | None = None) -> list[System]:
    """Tìm hệ thống trong `inputs/` (fallback `Evidence/.nessus/`).

    Mỗi thư mục con chứa *.nessus = 1 hệ thống; file .nessus lẻ = 1 hệ thống riêng.
    """
    out: list[System] = []
    seen: set[str] = set()
    for base in (root or INPUTS, legacy or INPUTS_LEGACY):
        if not base.exists():
            continue
        for d in sorted(p for p in base.iterdir() if p.is_dir()):
            files = sorted(d.rglob("*.nessus"))
            if files and d.name not in seen:
                seen.add(d.name)
                out.append(System(d.name, files))
        for f in sorted(base.glob("*.nessus")):
            if f.stem not in seen:
                seen.add(f.stem)
                out.append(System(f.stem, [f]))
    return out


# ------------------------------------------------ inputs/<DuAn>/ + manifest.json
MANIFEST_NAME = "manifest.json"


def project_inputs(inputs_root: Path | str, name: str) -> Path:
    """Thư mục dữ liệu vào của 1 dự án: `inputs/<DuAn>/` (fallback chính `inputs/`)."""
    root = Path(inputs_root)
    d = root / name
    return d if d.is_dir() else root


def _pick(folder: Path, patterns: tuple[str, ...], prefer: tuple[str, ...] = ()) -> Path | None:
    """File .xlsx đầu tiên khớp `prefer` rồi tới `patterns` (bỏ file khoá ~$)."""
    if not folder.is_dir():
        return None
    for pat in (*prefer, *patterns):
        hits = sorted(p for p in folder.glob(pat)
                      if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() == ".xlsx")
        if hits:
            return hits[0]
    return None


def abs_path(value) -> Path:
    """Đường dẫn trong manifest: tuyệt đối giữ nguyên, tương đối tính từ gốc repo."""
    p = Path(str(value or ""))
    return p if p.is_absolute() else (ROOT / p)


def rel_path(path, base: Path = ROOT) -> str:
    """Chuẩn hoá về posix, tương đối so với `base` khi nằm trong cây đó."""
    p = Path(str(path))
    try:
        return p.resolve().relative_to(Path(base).resolve()).as_posix()
    except Exception:
        return p.as_posix()


_rel = rel_path                      # alias nội bộ


def default_checklist() -> tuple[Path, str]:
    if not DEFAULT_CHECKLIST.is_file() and LEGACY_CHECKLIST.is_file():
        return LEGACY_CHECKLIST, f"tương thích ngược Assets/Checklists/{LEGACY_CHECKLIST.name}"
    return DEFAULT_CHECKLIST, f"mặc định Assets/{DEFAULT_CHECKLIST.name}"


def _is_inputs_child(d: Path, root: Path) -> bool:
    """Chỉ nhận `d` là thư mục dự án khi nằm trực tiếp dưới `root` hoặc thư mục `inputs/`."""
    parent = d.parent
    if not parent.is_dir():
        return False
    return (parent.name.lower() == "inputs"
            or (root.exists() and parent.resolve() == root.resolve())
            or parent == root)


def _resolve_dirs(inputs_root: Path | str | None, name: str,
                  nessus_paths: list[Path] | None = None) -> tuple[Path | None, Path | None]:
    """Xác định `(thư mục dự án, thư mục inputs/ dùng chung)` — không quét đệ quy dự án khác."""
    root = Path(inputs_root) if inputs_root else DEFAULT_INPUTS
    cand = root / name if name else None
    proj_dir = cand if (cand and cand.is_dir()) else None
    if proj_dir is None and nessus_paths:
        for raw in nessus_paths:
            p = Path(raw)
            d = p if p.is_dir() else p.parent
            if d.is_dir():
                if root.exists() and d.resolve() == root.resolve():
                    break
                if _is_inputs_child(d, root):
                    proj_dir = d
                    break

    shared_dir: Path | None = None
    if proj_dir is not None and _is_inputs_child(proj_dir, root):
        shared_dir = proj_dir.parent
    elif root.is_dir():
        shared_dir = root

    if proj_dir is not None and shared_dir is not None and proj_dir.resolve() == shared_dir.resolve():
        proj_dir = None
    return proj_dir, shared_dir


def resolve_checklist(cli_value, inputs_root: Path | str, name: str,
                      manifest: dict | None = None,
                      nessus_paths: list[Path] | None = None) -> tuple[Path, str]:
    """4 tầng: CLI → manifest → dự án (`inputs/<DuAn>/`) → dùng chung (`inputs/`) → Assets."""
    if cli_value:
        return Path(cli_value), "CLI"
    if manifest and manifest.get("checklist"):
        p = abs_path(manifest["checklist"])
        if p.exists():
            return p, "manifest.json"
    proj_dir, shared_dir = _resolve_dirs(inputs_root, name, nessus_paths)
    pats = ("Checklist*.xlsx", "*Checklist*.xlsx")
    pref = ("Checklist*_Mapped.xlsx", "*Checklist*_Mapped.xlsx")
    if proj_dir is not None:
        hit = _pick(proj_dir, pats, prefer=pref)
        if hit:
            return hit, f"dự án ({hit.parent.name}/)"
    if shared_dir is not None:
        hit = _pick(shared_dir, pats, prefer=pref)
        if hit:
            return hit, f"dùng chung ({hit.parent.name}/)"
    return default_checklist()


def resolve_master(cli_value, inputs_root: Path | str, name: str,
                   manifest: dict | None = None,
                   nessus_paths: list[Path] | None = None) -> tuple[Path, str]:
    """4 tầng: CLI → manifest → dự án (`inputs/<DuAn>/`) → dùng chung (`inputs/`) → Assets."""
    if cli_value:
        return Path(cli_value), "CLI"
    if manifest and manifest.get("master"):
        p = abs_path(manifest["master"])
        if p.exists():
            return p, "manifest.json"
    proj_dir, shared_dir = _resolve_dirs(inputs_root, name, nessus_paths)
    pats = ("Master*.xlsx", "*Master*.xlsx")
    if proj_dir is not None:
        hit = _pick(proj_dir, pats)
        if hit:
            return hit, f"dự án ({hit.parent.name}/)"
    if shared_dir is not None:
        hit = _pick(shared_dir, pats)
        if hit:
            return hit, f"dùng chung ({hit.parent.name}/)"
    return DEFAULT_MASTER, "mặc định Assets/Master.xlsx"


def read_manifest(system_dir: Path | str) -> dict:
    """Đọc `outputs/<DuAn>/manifest.json` (không có → {})."""
    import json
    p = Path(system_dir) / MANIFEST_NAME
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8-sig"))
        return data if isinstance(data, dict) else {}
    except Exception as exc:
        print(f"  [WARN] {p.name} lỗi: {exc}")
        return {}


def update_manifest(system_dir: Path | str, stages: list[str] | None = None,
                    **fields) -> Path:
    """Ghi/merge `manifest.json`: giữ khoá cũ, chỉ thêm stage mới (idempotent)."""
    import json
    d = Path(system_dir)
    data = read_manifest(d)
    done = list(data.get("stages_done") or [])
    for s in stages or []:
        if s and s not in done:
            done.append(s)
    data.update({k: v for k, v in fields.items() if v is not None})
    data["stages_done"] = done
    default_proj = d.parent.name if d.name == "work" and d.parent.name else d.name
    data.setdefault("project", default_proj)
    data.setdefault("created_at", datetime.now().isoformat(timespec="seconds"))
    data["updated_at"] = datetime.now().isoformat(timespec="seconds")
    p = d / MANIFEST_NAME
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return p


def write_manifest(ctx: dict, out_dir: Path, nessus_paths: list[Path],
                   outputs: dict, opts: Options,
                   *, preserve_va_vi: bool = False) -> Path:
    """Manifest sau Bước 1 — đủ để Bước 2 chạy lại mà không cần nhập tham số."""
    by_ip = {h.ip: h for h in ctx.get("hosts") or []}
    hosts = []
    for rec in outputs.get("hosts") or []:
        h = by_ip.get(rec.get("host"))
        hosts.append({
            "label": getattr(h, "label", "") or rec.get("host", ""),
            "ip": rec.get("host", ""),
            "os_family": getattr(h, "os_family", "") or "",
            "va": rel_path(rec.get("va", "")),
            "audit": rel_path(rec.get("audit", "")),
            "source_files": sorted(set(getattr(h, "source_files", []) or []),
                                   key=str.casefold) if h is not None else [],
        })
    va_vi = bool(read_manifest(out_dir).get("va_groups_vi", False)) if preserve_va_vi else False
    extra: dict = {}
    if outputs.get("audit_workbook"):
        extra["audit_workbook"] = rel_path(outputs["audit_workbook"])
    return update_manifest(
        out_dir, stages=["parse"], project=ctx.get("project") or out_dir.name,
        nessus_paths=[rel_path(p) for p in nessus_paths],
        checklist=rel_path(opts.checklist), master=rel_path(opts.master),
        config=rel_path(opts.config_path), hosts=hosts, va_groups_vi=va_vi, **extra)


def next_output_dir(base: Path, name: str) -> Path:
    """outputs/<name>; nếu đã tồn tại → _v2, _v3, …"""
    p = base / name
    if not p.exists():
        return p
    i = 2
    while (base / f"{name}_v{i}").exists():
        i += 1
    return base / f"{name}_v{i}"


# ---------------------------------------------------------------- nạp dữ liệu
def _zone_from_master(path: Path) -> dict[str, str]:
    return {rec["ip"]: rec["vlan"] for rec in master_input.read_assets(path)
            if rec.get("vlan")}


def _zone_from_assets(assets: dict) -> dict[str, str]:
    out: dict[str, str] = {}
    for ip, rec in (assets or {}).items():
        if not isinstance(rec, dict):
            continue
        z = rec.get("vlan") or rec.get("zone") or rec.get("vùng mạng")
        if z:
            out[str(ip).strip()] = str(z).strip()
    return out


def _load_assets_override(path: str | None) -> dict:
    if not path:
        return {}
    p = Path(path)
    if not p.exists():
        return {}
    if p.suffix.lower() == ".json":
        try:
            import json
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


def load_zones(opts: Options, out_dir: Path | None = None,
               project: str = "") -> dict[str, str]:
    """Ưu tiên (thấp → cao): Master template < Master lần trước (mới nhất) < --assets < --zones."""
    import json
    layers: list[dict[str, str]] = [_zone_from_master(Path(opts.master))]
    if out_dir:
        prevs = []
        cands = [Path(out_dir) / "xlsx" / f"{project}_Master.xlsx",
                 Path(out_dir) / f"{project}_Master.xlsx"]
        if Path(out_dir).name == "work":
            cands.append(Path(out_dir).parent / "report" / f"{project}_Master.xlsx")
        for p in cands:
            if p.exists():
                try:
                    prevs.append((p.stat().st_mtime, p))
                except OSError:
                    prevs.append((0.0, p))
        for _, p in sorted(prevs, key=lambda x: x[0]):
            layers.append(_zone_from_master(p))
    layers.append(_zone_from_assets(_load_assets_override(opts.assets)))
    if isinstance(opts.zones, dict):
        layers.append({str(k).strip(): str(v).strip() for k, v in opts.zones.items()})
    elif opts.zones:
        raw_z = str(opts.zones).strip()
        if raw_z.startswith("{"):
            try:
                data = json.loads(raw_z)
                if isinstance(data, dict):
                    layers.append({str(k).strip(): str(v).strip() for k, v in data.items()})
            except Exception as exc:
                print(f"[WARN] zones JSON lỗi: {exc}")
        elif Path(raw_z).exists():
            try:
                data = json.loads(Path(raw_z).read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    layers.append({str(k).strip(): str(v).strip() for k, v in data.items()})
            except Exception as exc:
                print(f"[WARN] zones.json lỗi: {exc}")

    zones: dict[str, str] = {}
    for layer in layers:
        zones.update({k: v for k, v in (layer or {}).items() if v})
    if opts.zone_default:
        zones["*"] = opts.zone_default
    return zones


def period_of(info: dict) -> str:
    start, end = info.get("start", ""), info.get("end", "")
    if start and end:
        return f"{start} – {end}"
    return start or end or ""


def meta_from(opts: Options, info: dict, has_nessus: bool = False) -> dict:
    """CLI ghi đè Master; Master ghi đè project.json / mặc định."""
    fb = getattr(opts, "fallback_meta", None) or {}
    return {
        "customer": opts.customer or info.get("customer", "") or fb.get("customer", ""),
        "system": opts.system or info.get("system", "") or fb.get("system", ""),
        "staff": opts.staff or info.get("staff", "") or fb.get("staff", ""),
        "period": opts.period or period_of(info) or fb.get("period", ""),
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
        "va_tool": info.get("va_tool", "") or ("Nessus" if has_nessus else ""),
        "doc_name": info.get("doc_name", ""),
        "scope": info.get("scope", ""),
        "method": info.get("method", ""),
        "version": info.get("version", ""),
        "issued": info.get("issued", ""),
        "conclusion": info.get("conclusion", ""),
    }


def warn_inputs(info: dict, hosts, rows) -> list[str]:
    out: list[str] = []
    need = {"customer": "Tên khách hàng", "system": "Hệ thống thông tin",
            "staff": "Nhân sự thực hiện", "start": "Ngày bắt đầu đánh giá"}
    miss = [lab for key, lab in need.items() if not info.get(key)]
    if miss:
        out.append("Thiếu input bắt buộc trong Master «2. Thông tin chung»: "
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
                   f"trong «3. Danh mục tài sản» — báo cáo dùng giá trị suy diễn.")
    if no_asset:
        sample = ", ".join(no_asset[:3]) + ("…" if len(no_asset) > 3 else "")
        out.append(f"{len(no_asset)} host chưa có dòng trong «3. Danh mục tài sản» ({sample}) — "
                   f"cần bổ sung để có Asset_ID / Vai trò / Vùng mạng.")
    n_manual = sum(1 for r in rows if r.get("manual"))
    if n_manual:
        out.append(f"{n_manual} dòng VA thiếu CVSS → phải nhập tay 'Mức độ (báo cáo)'.")
    return out


def load_system(sysobj: System, opts: Options, out_dir: Path | None = None) -> dict:
    """Đọc .nessus + Master + checklist → ctx dùng cho build_va / build_audit / report."""
    project = sysobj.name
    date = opts.date or datetime.now().strftime("%d/%m/%Y")

    say(opts, "[1/3] Đọc .nessus …")
    scan = nessus.parse_paths([str(p) for p in sysobj.paths])
    if not scan.hosts:
        raise RuntimeError(f"không có ReportHost nào trong {len(scan.files)} file .nessus")
    say(opts, f"      {len(scan.files)} file · {len(scan.hosts)} host · "
              f"{scan.counters.get('items', 0)} ReportItem")

    master_path = Path(opts.master)
    info = master_input.read_info(master_path)
    declared = master_input.read_assets(master_path)
    if out_dir:
        out_masters = _find_output_masters(Path(out_dir), project)
        if out_masters:
            cand = out_masters[0]
            try:
                same_file = cand.resolve() == master_path.resolve()
            except OSError:
                same_file = False
            if not same_file:
                prev_info = master_input.read_info(cand)
                if opts.explicit_master:
                    info = {**prev_info, **{k: v for k, v in info.items() if v}}
                else:
                    info = {**info, **{k: v for k, v in prev_info.items() if v}}
                    prev_assets = master_input.read_assets(cand)
                    if prev_assets:
                        by_ip_d = {r.get("ip", "").strip(): r for r in declared if r.get("ip")}
                        by_nm_d = {master_input.norm_name(r.get("hostname", "")): r
                                   for r in declared if r.get("hostname")}
                        for pa in prev_assets:
                            rec = by_ip_d.get((pa.get("ip") or "").strip()) or by_nm_d.get(
                                master_input.norm_name(pa.get("hostname", "")))
                            if rec is None:
                                declared.append(dict(pa))
                            else:
                                for k, v in pa.items():
                                    if k != "row" and v not in (None, ""):
                                        rec[k] = v
    match_res = master_input.apply_assets(scan.hosts, declared)
    if declared:
        say(opts, f"      Master: {len(declared)} tài sản khai báo · Matched "
                  f"{len(match_res['matched'])} · Unmatched {len(match_res['unmatched'])} · "
                  f"Missing {len(match_res['missing'])}")
    else:
        say(opts, f"      [WARN] {master_path.name}: chưa có dòng tài sản nào (IP) — "
                  f"bỏ qua ghép Danh mục tài sản.")

    zones = load_zones(opts, out_dir, project)
    fallback_zone = config.get("risk", "fallback_zone", "") or ""
    default_zone = zones.pop("*", "") or fallback_zone
    for h in scan.hosts:
        h.zone = zones.get(h.ip, h.zone or default_zone)
    if not any((getattr(h, "zone", "") or "").strip() for h in scan.hosts):
        say(opts, "      [WARN] Chưa khai báo «Vùng mạng / VLAN» (Master cột K) — "
                  "Exposure/Rủi ro để trống, cần nhập tay trong _VA.xlsx.")

    say(opts, "[2/3] Gộp (host, plugin) + gom nhóm …")
    rows, dedup_c = nessus.dedup_vulns(scan.hosts)
    for r in rows:
        risk.annotate(r, r["host"].zone or default_zone, default_zone)
    groups, zm = grouping.build_groups(rows)
    for g in groups:
        g["_raw_title"] = g.get("title") or ""
        g["_raw_description"] = g.get("description") or ""
        g["_raw_synopsis"] = g.get("synopsis") or ""
        g["_raw_solutions"] = g.get("solutions") or ""
    counters = {**scan.counters, **zm}
    counters["pairs"] = dedup_c.get("pairs", 0)
    counters["multi_output"] = dedup_c.get("multi_output", 0)
    say(opts, f"      {len(rows)} dòng · {len(groups)} nhóm · "
              f"Crit {zm['sum_crit']}/{zm['total_crit']} · High {zm['sum_high']}/{zm['total_high']}")

    input_warns = warn_inputs(info, scan.hosts, rows)
    for w in input_warns:
        say(opts, f"      [WARN] {w}")

    say(opts, "[3/3] Đọc checklist …")
    ck = ck_mod.load(str(opts.checklist))
    say(opts, f"      WIN {len(ck.criteria('WIN'))} · LNX {len(ck.criteria('LNX'))} tiêu chí")

    note = (f"Dự án: {project}  •  Đối soát VA: {counters.get('items', 0)} ReportItem → "
            f"{counters.get('pairs', 0)} cặp (host, plugin) → {len(groups)} dòng gộp.  "
            f"Đối soát Audit: {counters.get('compliance', 0)} item → "
            f"{len({(h.ip, a.code) for h in scan.hosts for a in h.audits})} cặp (host, mã).")

    return {
        "project": project, "date": date, "hosts": scan.hosts, "groups": groups,
        "rows": rows, "counters": counters, "checklist": ck, "note": note,
        "assets": _load_assets_override(opts.assets),
        "declared": declared,
        "meta": meta_from(opts, info, has_nessus=bool(scan.files)),
        "fallback_zone": fallback_zone,
        "info": info, "input_warns": input_warns,
    }


def print_recon(ctx: dict, opts: Options) -> None:
    if not opts.verbose:
        return
    counters, groups, hosts = ctx["counters"], ctx["groups"], ctx["hosts"]
    checklist = ctx["checklist"]
    print("\n=== ĐỐI SOÁT ===")
    print(f"  ReportItem đọc được        : {counters.get('items', 0)}")
    print(f"  → item compliance (Audit)  : {counters.get('audit_rows', 0)}"
          + (f"  (bỏ {counters['preamble']} preamble/UUID)" if counters.get("preamble") else ""))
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


def qa(ctx: dict) -> dict:
    counters, groups, hosts = ctx["counters"], ctx["groups"], ctx["hosts"]
    checklist, rows = ctx["checklist"], ctx["rows"]
    fails, warns = [], []
    if counters.get("sum_crit") != counters.get("total_crit"):
        fails.append(f"Zero-Miss Crit: {counters.get('sum_crit')} != {counters.get('total_crit')}")
    if counters.get("sum_high") != counters.get("total_high"):
        fails.append(f"Zero-Miss High: {counters.get('sum_high')} != {counters.get('total_high')}")
    if not groups:
        # Scan chỉ có audit cấu hình (không có lỗ hổng) là hợp lệ → chỉ cảnh báo.
        has_audit = any(h.audits for h in hosts)
        msg = "Không có nhóm lỗ hổng nào được tạo"
        (warns if has_audit else fails).append(
            msg + (" (scan chỉ có audit cấu hình)" if has_audit else ""))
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
            wanted = set(idx) | {cid for c in checklist.criteria(h.os_family) for cid in c.cis_ids}
            missing = [a.code for a in h.audits if a.code not in wanted]
            if missing:
                warns.append(f"{h.ip}: {len(missing)} mã Nessus không có trong checklist")
            absent = [c.code for c in checklist.criteria(h.os_family)
                      if not c.is_manual
                      and not any(a.code == c.code or a.code in c.cis_ids for a in h.audits)]
            if absent:
                warns.append(f"{h.ip}: {len(absent)} mã checklist không có trong .nessus "
                             f"({', '.join(absent[:4])}{'…' if len(absent) > 4 else ''})")
    no_zone = [h.ip for h in hosts if not (h.zone or "").strip()]
    if no_zone:
        n_blank = sum(1 for r in (rows or []) if not r.get("exposure"))
        warns.append(f"{len(no_zone)} host chưa khai báo vùng mạng → {n_blank} dòng Exposure/Rủi ro "
                     f"để trống ({', '.join(no_zone[:4])}{'…' if len(no_zone) > 4 else ''})")
    # Plugin rơi vào 'Khác' / 'Specific' → bổ sung mục `overrides` trong ncs_config.json
    unres = grouping.unresolved(rows or [])
    if unres:
        by_pid: dict[str, dict] = {}
        for u in unres:
            pid = str(u.get("plugin_id") or "")
            if pid not in by_pid:
                by_pid[pid] = {**u, "count": 1}
            else:
                by_pid[pid]["count"] += 1
        items = list(by_pid.values())
        parts = []
        for u in items[:4]:
            mul = f" ×{u['count']}" if u["count"] > 1 else ""
            parts.append(f"{u['plugin_id']}({u['product']}/{u['action']}{mul})")
        sample = ", ".join(parts)
        warns.append(f"{len(items)} plugin chưa phân loại được (Khác/Specific): {sample}"
                     f"{'…' if len(items) > 4 else ''} — thêm vào overrides trong ncs_config.json")
    return {"fail": fails, "warn": list(ctx.get("input_warns") or []) + warns}


def print_qa(ctx: dict, opts: Options) -> int:
    q = qa(ctx)
    print(f"\nQA: {3 - len(q['fail'])} PASS · {len(q['fail'])} FAIL · {len(q['warn'])} WARN")
    for f in q["fail"]:
        print(f"  FAIL {f}")
    for w in q["warn"][:10]:
        print(f"  WARN {w}")
    if len(q["warn"]) > 10:
        print(f"  … (+{len(q['warn']) - 10} cảnh báo khác)")
    return 1 if q["fail"] else 0


# ---------------------------------------------------------------- xuất file
def write_workbooks(ctx: dict, out_dir: Path, opts: Options, *,
                    only: str | None = None, unified_audit: bool = False) -> dict:
    """Ghi VA theo từng máy + Audit (1 file gộp nếu `unified_audit=True`, hoặc lẻ từng máy) + Master.

    `only` hỗ trợ: `None` (full), `"va"`, `"audit"`, `"master"`.
    """
    if only not in (None, "va", "audit", "master"):
        raise ValueError(f"Chế độ only không hợp lệ: {only!r}")
    project = ctx["project"]
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    outputs: dict = {"hosts": []}

    do_va = only in (None, "va")
    do_audit = only in (None, "audit")
    do_master = only in (None, "master")

    unified_au_target = out_dir / f"{project}_Audit.xlsx"
    unified_au_path = ""
    if unified_audit:
        if do_audit:
            print(f"[1/3] Xuất Audit gộp 1 file ({len(hosts)} máy) …")
            au_res = build_audit.build(ctx, unified_au_target, unified=True)
            unified_au_path = str(au_res["path"])
            outputs["audit_workbook"] = unified_au_path
            print(f"      {unified_au_target.name}: {au_res['rows']} dòng ({len(hosts)} máy)")
            stale_audits = [
                p for p in sorted(out_dir.rglob("*_Audit.xlsx"))
                if audit_read.is_audit_file(p) and p.resolve() != unified_au_target.resolve()
            ]
            if stale_audits:
                print(f"  [WARN] Còn {len(stale_audits)} file *_Audit.xlsx lẻ cũ (vd {stale_audits[0].name}); "
                      f"hệ thống ưu tiên dùng file gộp {unified_au_target.name}.")
        elif unified_au_target.is_file():
            unified_au_path = str(unified_au_target)
            outputs["audit_workbook"] = unified_au_path

    if do_va or (do_audit and not unified_audit):
        tag = "VA" if (do_va or unified_audit) and not (do_audit and not unified_audit) else (
            "Audit" if (do_audit and not do_va and not unified_audit) else "VA + Audit"
        )
        print(f"[1/3] Xuất {tag} theo từng máy ({len(hosts)}) …")
    for h in hosts:
        h_rows = [r for r in rows if r.get("host") is h]
        h_groups = grouping.project_groups(groups, h_rows)
        sub = ctx.copy()
        sub.update({"hosts": [h], "rows": h_rows, "groups": h_groups})
        folder = out_dir / naming.host_dir(h)
        if do_va or (do_audit and not unified_audit):
            folder.mkdir(parents=True, exist_ok=True)
        va_target = folder / naming.host_file(h, "VA.xlsx")
        au_target = folder / naming.host_file(h, "Audit.xlsx")
        va_path = str(build_va.build(sub, va_target)["path"]) if do_va else (str(va_target) if va_target.is_file() else "")
        if unified_audit:
            au_path = unified_au_path
        else:
            au_path = str(build_audit.build(sub, au_target)["path"]) if do_audit else (str(au_target) if au_target.is_file() else "")
        outputs["hosts"].append({"host": h.ip, "dir": str(folder),
                                 "va": va_path, "audit": au_path,
                                 "groups": len(h_groups), "rows": len(h_rows)})
        if do_va or (do_audit and not unified_audit):
            print(f"      {folder.name}: {len(h_groups)} nhóm · {len(h_rows)} dòng")

    if do_master:
        print("[2/3] Xuất Master …")
        outputs["master"] = build_master.build(ctx, out_dir / f"{project}_Master.xlsx",
                                               template=Path(opts.master))
        rec = outputs["master"]["matched"]
        print(f"      {outputs['master']['path']}")
        print(f"      Matched {len(rec['matched'])} · Missing {len(rec['missing'])} · "
              f"Unmatched {len(rec['unmatched'])}")
        if outputs["master"].get("backup"):
            print(f"      Backup: {outputs['master']['backup']}")
    return outputs


def find_host_files(system_dir: Path) -> list[Path]:
    """Mọi `<Hostname>-<IP>_VA.xlsx` trong các thư mục con của 1 hệ thống."""
    return sorted(system_dir.glob("*/*_VA.xlsx"))


def _worst_level(a: str, b: str) -> str:
    """Mức xấu hơn trong 2 mức độ (theo SEV_ORDER)."""
    from .theme import SEV_ORDER
    if not a:
        return b
    if not b:
        return a
    return a if SEV_ORDER.get(a, 9) <= SEV_ORDER.get(b, 9) else b


def _worst_exposure(a: str, b: str) -> str:
    order = {"Cao": 0, "Trung bình": 1, "Thấp": 2, "": 9}
    if not a:
        return b
    if not b:
        return a
    return a if order.get(a, 9) <= order.get(b, 9) else b


def apply_va_edits(ctx: dict, va_paths: list[Path] | Path,
                   warn_missing_impact: bool = True) -> list[str]:
    """Áp giá trị đã review trong (các) _VA.xlsx vào ctx — gộp theo mức XẤU NHẤT.

    Nhận 1 file hoặc danh sách file (output theo từng máy). Cùng 1 mã MC-xx ở
    nhiều máy → lấy MAX điểm, Exposure xấu nhất, mức/ưu tiên xấu nhất; Ảnh hưởng
    khác nhau thì ghép kèm tiền tố `[Hostname]`.
    """
    paths = [Path(va_paths)] if isinstance(va_paths, (str, Path)) else list(va_paths)
    warn: list[str] = []
    merged: dict[str, dict] = {}
    for p in paths:
        data = va_read.read(p)
        warn.extend(data.get("warn") or [])
        host_tag = _host_tag_from_path(p)
        for code, e in (data.get("groups") or {}).items():
            cur = merged.get(code)
            if cur is None:
                merged[code] = dict(e, _tags=[host_tag] if host_tag else [])
                continue
            if e.get("score") is not None:
                prev_score = cur.get("score")
                if prev_score is None or e["score"] > prev_score:
                    cur["score"] = e["score"]
                    if e.get("cvss_vector"):
                        cur["cvss_vector"] = e["cvss_vector"]
            if e.get("cvss_vector") and not cur.get("cvss_vector"):
                cur["cvss_vector"] = e["cvss_vector"]
            cur["exposure"] = _worst_exposure(cur.get("exposure", ""), e.get("exposure", ""))
            cur["report"] = _worst_level(cur.get("report", ""), e.get("report", ""))
            cur["risk"] = _worst_level(cur.get("risk", ""), e.get("risk", ""))
            cur["priority"] = _worst_level(cur.get("priority", ""), e.get("priority", ""))
            if e.get("impact"):
                if not cur.get("impact"):
                    cur["impact"] = e["impact"]
                elif e["impact"] not in cur["impact"]:
                    cur["impact"] += f" [{host_tag}] {e['impact']}" if host_tag else f"; {e['impact']}"
            for key in ("title", "solutions"):
                if e.get(key) and not cur.get(key):
                    cur[key] = e[key]
            if host_tag:
                cur.setdefault("_tags", []).append(host_tag)

    for g in ctx["groups"]:
        e = merged.get(g["code"])
        if not e:
            continue
        g.setdefault("_raw_description", g.get("description") or "")
        g.setdefault("_raw_solutions", g.get("solutions") or "")
        g.setdefault("_raw_title", g.get("title") or "")
        if e.get("impact"):
            g["impact"] = e["impact"]
        if e.get("title"):
            g["title"] = e["title"]
        if e.get("solutions"):
            g["solutions"] = e["solutions"]
        if e.get("score") is not None:
            g["cvss_max"] = e["score"]
        if e.get("cvss_vector"):
            g["cvss_vector"] = e["cvss_vector"]
            ver = cvss.version_of(e["cvss_vector"])
            if ver:
                g["cvss_version"] = ver
        if e.get("exposure"):
            g["exposure"] = e["exposure"]
        if e.get("risk"):
            g["risk_actual"] = e["risk"]
        if e.get("report"):
            g["report_level"] = e["report"]
        if e.get("priority"):
            g["priority"] = e["priority"]
        # KHÔNG ghi đè g["severity"] — cột C sheet nhóm giữ mức gốc Nessus để đối soát;
        # DOCX đọc mức review qua report._level(g) = report_level or severity.
    if warn_missing_impact:
        missing = [g["code"] for g in ctx["groups"] if not (g.get("impact") or "").strip()]
        if missing:
            warn.append(f"{len(missing)} nhóm chưa nhập 'Ảnh hưởng' — để trống + highlight vàng.")
    return warn


def _norm_cell_text(s: str) -> str:
    return "\n".join(ln.strip() for ln in str(s or "").replace("\r\n", "\n").replace("\r", "\n").splitlines()).strip()


def _find_output_masters(sys_dir: Path, project: str = "",
                         explicit_master: Path | None = None,
                         *, prefer_explicit: bool = False) -> list[Path]:
    """Liệt kê các file `*_Master.xlsx` hợp lệ theo độ mới giảm dần (`mtime` mới nhất trước)."""
    base = Path(sys_dir)
    proj = (project or base.name).strip()
    ranked: list[tuple[float, int, Path]] = []
    seen: set[Path] = set()

    def _add(p: Path | None, prio: int) -> None:
        if p is None or not p.is_file():
            return
        if p.name.startswith("~$") or "_backup_" in p.name:
            return
        try:
            key = p.resolve()
        except OSError:
            key = p
        if key in seen:
            return
        seen.add(key)
        try:
            mtime = p.stat().st_mtime
        except OSError:
            mtime = 0.0
        ranked.append((mtime, prio, p))

    exp_path: Path | None = None
    if prefer_explicit and explicit_master is not None:
        cand_exp = Path(explicit_master)
        if cand_exp.is_file() and not cand_exp.name.startswith("~$") and "_backup_" not in cand_exp.name:
            exp_path = cand_exp
            try:
                seen.add(cand_exp.resolve())
            except OSError:
                seen.add(cand_exp)

    if proj:
        if base.name == "work":
            _add(base.parent / "report" / f"{proj}_Master.xlsx", 4)
        _add(base / f"{proj}_Master.xlsx", 3)
        _add(base / "xlsx" / f"{proj}_Master.xlsx", 2)
    search_dirs: list[tuple[int, Path]] = [(1, base), (0, base / "xlsx")]
    if base.name == "work":
        search_dirs.insert(0, (3, base.parent / "report"))
    for prio, folder in search_dirs:
        if folder.is_dir():
            for p in sorted(folder.glob("*_Master.xlsx")):
                _add(p, prio)
    if explicit_master is not None and not prefer_explicit:
        _add(Path(explicit_master), -1)

    ranked.sort(key=lambda it: (it[0], it[1]), reverse=True)
    out = [it[2] for it in ranked]
    if exp_path is not None:
        out.insert(0, exp_path)
    return out


def _is_raw_nessus_text(val: str, g: dict, field_key: str,
                        raw_key: str, extra_raw: str = "") -> bool:
    """True nếu chuỗi trong Master khớp đúng bản thô gốc từ `.nessus` (hoặc bản đã clip)."""
    raw_orig = (g.get(raw_key) if raw_key in g else g.get(field_key) or "").strip()
    raw_norms: set[str] = set()
    for raw_s in (raw_orig, extra_raw.strip()):
        if raw_s:
            raw_norms.add(_norm_cell_text(raw_s))
            raw_norms.add(_norm_cell_text(str(theme.clip(raw_s) or "")))
    return _norm_cell_text(val) in raw_norms


def _is_edited_master_text(val: str, g: dict, field_key: str,
                           raw_key: str, extra_raw: str = "") -> bool:
    """True nếu ô Master đã được chỉnh tay (khác bản thô `.nessus` và khác giá trị hiện hành)."""
    if _is_raw_nessus_text(val, g, field_key, raw_key, extra_raw=extra_raw):
        return False
    return _norm_cell_text(val) != _norm_cell_text(g.get(field_key) or "")


def apply_master_va_grouped(ctx: dict, sys_dir: Path, name: str = "",
                            master_path: Path | None = None,
                            *, prefer_explicit: bool = False) -> dict[str, int]:
    """Đọc lại `Ảnh hưởng`, `Mô tả`, `Khuyến nghị khắc phục`, `Nguyên nhân gốc` từ `VA_Grouped`.

    Ưu tiên bảo toàn tuyệt đối các giá trị đã được người dùng chỉnh tay trong Master
    (so với dữ liệu thô `.nessus`), ngay cả khi chạy lại `generate_report.py`.
    """
    from openpyxl import load_workbook

    base = Path(sys_dir)
    proj = (name or ctx.get("project") or base.name).strip()
    cands = _find_output_masters(
        base, proj, explicit_master=master_path, prefer_explicit=prefer_explicit,
    )

    empty = {"impact": 0, "description": 0, "solutions": 0, "title": 0}
    groups = list(ctx.get("groups") or [])
    by_code = {g.get("code"): g for g in groups if g.get("code")}
    if not by_code:
        return empty

    def _cell_val(row, idx: int | None) -> str:
        if idx is None or idx >= len(row):
            return ""
        v = str(row[idx] or "").strip()
        if not v or v in ("—", "-") or theme.MISSING_MARK in v:
            return ""
        return v

    for cand in cands:
        if not cand.is_file():
            continue
        wb = None
        try:
            wb = load_workbook(str(cand), data_only=True, read_only=True)
            if "VA_Grouped" not in wb.sheetnames:
                continue
            ctx["_master_va_grouped_path"] = cand
            ws = wb["VA_Grouped"]
            rows_iter = ws.iter_rows(values_only=True)
            hdr = next(rows_iter, None)
            if not hdr:
                return empty
            cols = {" ".join(str(c or "").strip().lower().split()): i for i, c in enumerate(hdr)}
            code_idx = cols.get("mã nhóm")
            imp_idx = cols.get("ảnh hưởng")
            desc_idx = cols.get("mô tả")
            sol_idx = cols.get("khuyến nghị khắc phục")
            title_idx = cols.get("nguyên nhân gốc")
            plug_idx = cols.get("plugin tiêu biểu")
            cve_idx = cols.get("cve")
            if code_idx is None or all(i is None for i in (imp_idx, desc_idx, sol_idx, title_idx)):
                return empty

            updated_imp: set[str] = set()
            updated_desc: set[str] = set()
            updated_sol: set[str] = set()
            updated_title: set[str] = set()
            matched_codes: set[str] = set()
            for row in rows_iter:
                if code_idx >= len(row):
                    continue
                code = str(row[code_idx] or "").strip()
                if not code:
                    continue
                g = by_code.get(code)
                plug_val = _cell_val(row, plug_idx)
                cve_val = _cell_val(row, cve_idx)
                if g is not None and plug_val:
                    g_plug = str(g.get("plugin_names") or "").strip()
                    if g_plug and _norm_cell_text(plug_val) != _norm_cell_text(g_plug):
                        alt = next(
                            (cand_g for cand_g in groups
                             if cand_g.get("code") not in matched_codes
                             and _norm_cell_text(cand_g.get("plugin_names") or "") == _norm_cell_text(plug_val)),
                            None,
                        )
                        if alt is None and cve_val:
                            alt = next(
                                (cand_g for cand_g in groups
                                 if cand_g.get("code") not in matched_codes
                                 and _norm_cell_text(cand_g.get("cves") or "") == _norm_cell_text(cve_val)),
                                None,
                            )
                        if alt is not None:
                            g = alt
                if g is None:
                    continue
                gcode = g["code"]
                matched_codes.add(gcode)
                locked = g.setdefault("_master_locked", set())
                vi_upg = g.setdefault("_vi_upgraded", set())
                vi_fields = g.get("_vi_fields") or set()

                imp = _cell_val(row, imp_idx)
                if imp:
                    g["impact"] = imp
                    locked.add("impact")
                    updated_imp.add(gcode)

                desc = _cell_val(row, desc_idx)
                if desc:
                    is_raw = _is_raw_nessus_text(
                        desc, g, "description", "_raw_description",
                        extra_raw=g.get("_raw_synopsis") or g.get("synopsis") or "",
                    )
                    if not is_raw:
                        g["description"] = desc
                        locked.add("description")
                        updated_desc.add(gcode)
                    elif "description" in vi_fields:
                        vi_upg.add("description")

                sol = _cell_val(row, sol_idx)
                if sol:
                    is_raw = _is_raw_nessus_text(sol, g, "solutions", "_raw_solutions")
                    if not is_raw:
                        g["solutions"] = sol
                        g["n_solution"] = 0
                        locked.add("solutions")
                        updated_sol.add(gcode)
                    elif "solutions" in vi_fields:
                        vi_upg.add("solutions")

                title = _cell_val(row, title_idx)
                if title:
                    is_raw = _is_raw_nessus_text(title, g, "title", "_raw_title")
                    if not is_raw:
                        g["title"] = title
                        locked.add("title")
                        updated_title.add(gcode)
                    elif "title" in vi_fields:
                        vi_upg.add("title")

            return {
                "impact": len(updated_imp),
                "description": len(updated_desc),
                "solutions": len(updated_sol),
                "title": len(updated_title),
            }
        except Exception as exc:
            print(f"  [WARN] {cand.name} (VA_Grouped): {exc}")
            return empty
        finally:
            if wb is not None:
                wb.close()
    return empty


def apply_va_groups_vi(ctx: dict, system_dir: Path) -> int:
    """Nạp `va_groups_vi.json` (do skill ncs-va-grouper sinh) vào ctx["groups"].

    File này chứa title/description/impact/solutions tiếng Việt đã chuẩn hoá — ưu
    tiên hơn giá trị đọc từ Excel vì đã qua bước gộp nhóm & kiểm định.
    """
    import json

    def _candidates(root: Path) -> list[Path]:
        """va_groups_vi.json có thể nằm ngay system_dir hoặc trong <system_dir>/xlsx."""
        found = [root / "va_groups_vi.json"]
        found += sorted(root.glob("*/va_groups_vi.json"))
        found += sorted(root.glob("*/*/va_groups_vi.json"))
        return [p for p in found if p.exists()]

    paths = _candidates(Path(system_dir))
    if not paths:
        return 0
    path = max(paths, key=lambda p: p.stat().st_mtime)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"  [WARN] {path.name} lỗi: {exc}")
        return 0
    groups = data.get("groups") or {}
    n = 0
    for g in ctx.get("groups") or []:
        rec = groups.get(g.get("code"))
        if not rec:
            continue
        g.setdefault("_raw_description", g.get("description") or "")
        g.setdefault("_raw_solutions", g.get("solutions") or "")
        g.setdefault("_raw_title", g.get("title") or "")
        vi_fields = g.setdefault("_vi_fields", set())
        for key in ("title", "description", "impact", "solutions"):
            value = (rec.get(key) or "").strip()
            if value:
                g[key] = value
                vi_fields.add(key)
        n += 1
    return n


def _host_tag_from_path(path: Path) -> str:
    """`WEB-01-192.0.2.10_VA.xlsx` → `WEB-01-192.0.2.10`."""
    stem = path.stem
    return stem[:-3] if stem.endswith("_VA") else stem


def _ip_from_name(path: Path) -> str:
    """`WEB-01-192.0.2.10_Audit.xlsx` → `192.0.2.10`."""
    import re
    m = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", path.stem)
    return m.group(1) if m else ""


def apply_audit_edits(ctx: dict, sys_dir: Path) -> int:
    """Đọc lại sheet Checklist từ `<DuAn>_Audit.xlsx` (file gộp) hoặc các `*_Audit.xlsx` lẻ."""
    from . import audit_read
    hosts = list(ctx["hosts"])
    by_ip = {h.ip: h for h in hosts if h.ip}
    by_name = {master_input.norm_name(h.label): h for h in hosts if h.label}
    n = 0
    for f in audit_read.find_audit_workbooks(sys_dir):
        data = audit_read.read(f)
        for w in data.get("warn") or []:
            print(f"  [WARN] {f.name}: {w}")
        rows = data.get("rows") or []
        if not rows:
            continue
        has_host_cols = any((r.get("ip") or r.get("hostname")) for r in rows)
        if has_host_cols:
            grouped_rows: dict[tuple[str, str], list[dict]] = {}
            for r in rows:
                rip = (r.get("ip") or "").strip()
                rhn = (r.get("hostname") or "").strip()
                key = (rip, master_input.norm_name(rhn) if not rip else "")
                grouped_rows.setdefault(key, []).append(r)
            for (rip, norm_hn), hrows in grouped_rows.items():
                host = by_ip.get(rip) if rip else by_name.get(norm_hn)
                if host is None and hrows:
                    hn_raw = (hrows[0].get("hostname") or "").strip()
                    if hn_raw:
                        host = by_name.get(master_input.norm_name(hn_raw))
                if host is None:
                    label = rip or (hrows[0].get("hostname") if hrows else "") or "?"
                    print(f"  [WARN] {f.name}: không khớp được host '{label}'")
                    continue
                audit_read.apply_to_audits(host, hrows)
            n += 1
        else:
            ip = _ip_from_name(f)
            host = by_ip.get(ip) or next((h for h in hosts if h.ip in f.name), None)
            if host is None:
                print(f"  [WARN] {f.name}: không khớp được host nào")
                continue
            audit_read.apply_to_audits(host, rows)
            n += 1
    return n


def write_report(ctx: dict, out_dir: Path, opts: Options,
                 no_pdf: bool | None = None, export_pdf: bool | None = None) -> dict:
    project = ctx["project"]
    do_pdf = bool(export_pdf) if export_pdf is not None else (
        False if no_pdf is None else not bool(no_pdf)
    )
    print("[1/2] Sinh DOCX …")
    docx_path = out_dir / f"{project}_Report.docx"
    show_warn = bool(getattr(opts, "show_warning", False)
                     or config.get("report", "show_warning", False))
    outputs = {"report": report.build(
        ctx, docx_path, Path(opts.template), show_warning=show_warn,
    )}
    print(f"      {outputs['report']['path']}")
    if do_pdf:
        print("[2/2] Cập nhật Mục lục & Xuất PDF …")
        pdf, reason = report.export_pdf_with_reason(docx_path)
        if pdf:
            outputs["pdf"] = pdf
            print(f"      {pdf}")
        else:
            reason = reason or getattr(report, "LAST_PDF_ERROR", "") or "không rõ nguyên nhân"
            print(f"      [WARN] không xuất được PDF: {reason}")
    else:
        print("[2/2] Cập nhật Mục lục DOCX …")
        ok, err = report.update_toc(docx_path)
        if ok:
            print("      [OK] Đã cập nhật số trang Mục lục")
        elif err:
            print(f"      [INFO] Bỏ qua cập nhật Mục lục ({err})")
    return outputs
