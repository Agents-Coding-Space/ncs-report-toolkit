"""Quản lý bố cục dự án v2: projects/, projects/_shared/, ai_workspace/, project.json."""
from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from . import pipeline

TOOLKIT_ROOT = Path(__file__).resolve().parent.parent
ROOT = TOOLKIT_ROOT
PROJECTS_DIRNAME = "projects"
SHARED_DIRNAME = "_shared"
AI_DIRNAME = "ai_workspace"
PROJECTS = TOOLKIT_ROOT / PROJECTS_DIRNAME
SHARED = PROJECTS / SHARED_DIRNAME
AI_WORKSPACE = TOOLKIT_ROOT / AI_DIRNAME

DEFAULT_PROJECT_CONFIG: dict = {
    "customer": "",
    "system_name": "",
    "period": "",
    "staff": "",
    "date": "",
    "zone_default": "",
    "zones": {},
    "checklist": "",
    "master": "",
    "assets": "",
    "keywords": [],
}

PROJECTS_GUIDE = """# projects/ — VÙNG DỮ LIỆU THẬT (CHẶN TUYỆT ĐỐI VỚI AI & GIT)

```text
projects/
├── _shared/                      # Master.xlsx / Checklist*.xlsx dùng chung nhiều dự án
└── <DuAn>/
    ├── input/                    # *.nessus, Master*.xlsx, Checklist*.xlsx, project.json
    ├── work/                     # manifest.json, <DuAn>_Audit_Review.xlsx, va_groups_vi.json
    │   └── xlsx/                 # <DuAn>_Audit.xlsx, <DuAn>_Master.xlsx, <Hostname>-<IP>/*_VA.xlsx
    ├── report/                   # Thành phẩm cuối: <DuAn>_Master.xlsx, _Report.docx, _Report.pdf
    └── _shared/.secret_map.json  # Bảng ánh xạ TỔNG dùng chung mọi hệ thống (chặn git/AI)
```

Chạy: `python ncs.py init <DuAn>` → chép `.nessus` vào `projects/<DuAn>/input/` → `python ncs.py parse <DuAn>`.
"""

AI_WORKSPACE_GUIDE = """# ai_workspace/ — VÙNG SẠCH DUY NHẤT AI ĐƯỢC PHÉP ĐỌC

Thư mục chứa các file đã ẩn danh sạch do `python ncs.py mask <DuAn>` sinh ra.
Sau khi AI chỉnh sửa tại đây, chạy `python ncs.py unmask <DuAn>` để giải mã & đồng bộ về `projects/<DuAn>/work/`.
"""


def workspace_root(root: Path | str | None = None) -> Path:
    """Trả về thư mục gốc workspace (hỗ trợ env NCS_ROOT để test cô lập)."""
    if root is not None:
        return Path(root)
    env = (os.environ.get("NCS_ROOT") or "").strip()
    return Path(env) if env else TOOLKIT_ROOT


# ---------------------------------------------------------------- map tổng & tên dự án
PROJECT_NUM_RE = re.compile(r"^\s*(\d+)\.\s*(.+)$")
_SYS_FULL_RE = re.compile(r"^\d+\.SYS-\d+$")
_SYS_BARE_RE = re.compile(r"^SYS-\d+$")
_SECRET_MAP_NAME = ".secret_map.json"
_MAP_CACHE: dict = {}


def split_project_number(name: str) -> tuple[int | None, str]:
    """`1.QuanLy...` → `(1, 'QuanLy...')`; chưa đánh số → `(None, tên nguyên)`."""
    raw = str(name or "").strip()
    m = PROJECT_NUM_RE.match(raw)
    if m:
        return int(m.group(1)), m.group(2).strip()
    return None, raw


def global_secret_map_path(root: Path | str | None = None) -> Path:
    """Đường dẫn File SecretMap tổng `projects/_shared/.secret_map.json`."""
    return workspace_root(root) / PROJECTS_DIRNAME / SHARED_DIRNAME / _SECRET_MAP_NAME


def local_secret_map_path(root: Path | str | None, name: str) -> Path:
    """Đường dẫn map cục bộ cũ `projects/<DuAn>/.secret_map.json` (tương thích ngược)."""
    return workspace_root(root) / PROJECTS_DIRNAME / str(name) / _SECRET_MAP_NAME


def _load_secret_map_data(path: Path | str | None) -> dict:
    if path is None:
        return {}
    p = Path(path)
    if not p.is_file():
        return {}
    try:
        st = p.stat()
        key = (str(p), st.st_mtime_ns, st.st_size)
    except OSError:
        return {}
    cached = _MAP_CACHE.get(key)
    if cached is not None:
        return cached
    try:
        data = json.loads(p.read_text(encoding="utf-8-sig"))
    except Exception:
        return {}
    if not isinstance(data, dict):
        data = {}
    _MAP_CACHE[key] = data
    return data


def masked_name_for(name: str, root: Path | str | None = None,
                    map_path: Path | str | None = None) -> str:
    """Tên thư mục trong `ai_workspace/` tương ứng tên thật (hoặc chính nó nếu chưa đăng ký)."""
    raw = str(name or "").strip()
    if not raw:
        return raw
    if _SYS_FULL_RE.match(raw):
        return raw
    base = workspace_root(root)
    mp = Path(map_path) if map_path is not None else global_secret_map_path(base)
    data = _load_secret_map_data(mp)
    forward = data.get("forward") or {}
    categories = data.get("categories") or {}
    if raw == "SYS-" or _SYS_BARE_RE.match(raw):
        ai_root = base / AI_DIRNAME
        if ai_root.is_dir():
            for d in sorted(ai_root.iterdir(), key=lambda x: x.name.casefold()):
                if d.is_dir() and (d.name == raw or d.name.endswith(f".{raw}")):
                    return d.name
        for real, fake in forward.items():
            if fake == raw and categories.get(real) == "project":
                full = forward.get(real)
                if full:
                    return str(full)
        return raw
    fake = forward.get(raw)
    if fake and categories.get(raw) == "project":
        return str(fake)
    num, bare = split_project_number(raw)
    if bare != raw and categories.get(bare) == "project":
        tok = str(forward.get(bare) or "")
        if tok and _SYS_BARE_RE.match(tok):
            return f"{num}.{tok}" if num is not None else tok
    return raw


def real_name_for_masked(masked: str, root: Path | str | None = None,
                         map_path: Path | str | None = None) -> str | None:
    """Tên thật trong `projects/` tương ứng tên đã mask (`1.SYS-01`/`SYS-01`)."""
    raw = str(masked or "").strip()
    if not raw:
        return None
    base = workspace_root(root)
    mp = Path(map_path) if map_path is not None else global_secret_map_path(base)
    data = _load_secret_map_data(mp)
    forward = data.get("forward") or {}
    reverse = data.get("reverse") or {}
    categories = data.get("categories") or {}
    for cand in (raw, raw.split(".", 1)[-1] if "." in raw else ""):
        real = reverse.get(cand)
        if real and categories.get(str(real)) == "project":
            return str(real)
    # Quét thư mục thật: thư mục nào có token mask khớp thì đó là tên thật
    proj_root = base / PROJECTS_DIRNAME
    if proj_root.is_dir():
        for d in sorted(proj_root.iterdir(), key=lambda x: x.name.casefold()):
            if not d.is_dir() or d.name == SHARED_DIRNAME or d.name.startswith((".", "~$")):
                continue
            if str(forward.get(d.name) or "") == raw:
                return d.name
    return None


def resolve_project_arg(arg: str | Path | None, root: Path | str | None = None,
                        *, masked: bool = False,
                        map_path: Path | str | None = None) -> str:
    """Chuẩn hoá đối số dự án của CLI: chấp nhận tên thật HOẶC tên đã mask.

    Trả về tên thư mục đúng vùng đích: tên thật (vùng `projects/`) khi
    `masked=False`, tên `N.SYS-xx` (vùng `ai_workspace/`) khi `masked=True`.
    Không nhận diện được → trả nguyên văn để tầng gọi báo lỗi như cũ.
    """
    raw = str(arg or "").strip()
    if not raw:
        return raw
    base = workspace_root(root)
    proj_root = base / PROJECTS_DIRNAME
    ai_root = base / AI_DIRNAME
    real: str | None = None
    if (proj_root / raw).is_dir() and raw != SHARED_DIRNAME:
        real = raw
    elif _SYS_FULL_RE.match(raw) or _SYS_BARE_RE.match(raw):
        real = real_name_for_masked(raw, base, map_path)
    else:
        _, bare = split_project_number(raw)
        if proj_root.is_dir():
            for d in sorted(proj_root.iterdir(), key=lambda x: x.name.casefold()):
                if not d.is_dir() or d.name == SHARED_DIRNAME or d.name.startswith((".", "~$")):
                    continue
                _, d_bare = split_project_number(d.name)
                if d_bare.casefold() == bare.casefold():
                    real = d.name
                    break
        if real is None and (ai_root / raw).is_dir():
            # Thư mục ai_workspace cũ (chưa có SYS) hoặc tên mask chưa có trong map
            if masked:
                return raw
            real = raw if (proj_root / raw).is_dir() else real_name_for_masked(raw, base, map_path)
    if real is None:
        if (ai_root / raw).is_dir():
            return raw
        return raw
    if masked:
        return masked_name_for(real, base, map_path)
    return real


def _update_manifest_refs(project_root: Path, old: str, new: str) -> None:
    """Cập nhật đường dẫn chứa tên thư mục cũ trong manifest.json sau khi đổi tên."""
    for man in (project_root / "work" / "manifest.json", project_root / "manifest.json"):
        if not man.is_file():
            continue
        try:
            data = json.loads(man.read_text(encoding="utf-8-sig"))
        except Exception:
            continue
        def repl(v):
            if isinstance(v, str):
                s = v
                if s == old:
                    return new
                s = s.replace(f"projects/{old}/", f"projects/{new}/")
                s = s.replace(f"projects\\{old}\\", f"projects\\{new}\\")
                s = s.replace(f"/{old}/", f"/{new}/")
                s = s.replace(f"\\{old}\\", f"\\{new}\\")
                if s.endswith(f"/{old}"):
                    s = s[:-len(old)] + new
                elif s.endswith(f"\\{old}"):
                    s = s[:-len(old)] + new
                return s
            if isinstance(v, list):
                return [repl(x) for x in v]
            if isinstance(v, dict):
                return {k: repl(x) for k, x in v.items()}
            return v
        new_data = repl(data)
        if new_data != data:
            man.write_text(json.dumps(new_data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def normalize_project_numbering(root: Path | str | None = None) -> dict[str, str]:
    """Tự động gắn tiền tố số `N.` cho thư mục hệ thống chưa đánh số trong `projects/`.

    Thư mục đã có `N.` giữ nguyên số. Thư mục chưa số (bỏ `_shared`, thư mục ẩn)
    sắp xếp A–Z, 0–9 không phân biệt hoa/thường rồi gắn số tiếp nối sau số lớn
    nhất đã có (hoặc từ `1.`). Cập nhật tham chiếu trong `manifest.json`.
    Trả về `{tên_cũ: tên_mới}` cho các thư mục vừa đổi.
    """
    base = workspace_root(root)
    proj_root = base / PROJECTS_DIRNAME
    if not proj_root.is_dir():
        return {}
    dirs = [p for p in proj_root.iterdir()
            if p.is_dir() and p.name != SHARED_DIRNAME and not p.name.startswith((".", "~$"))]
    max_n = 0
    for p in dirs:
        n, _ = split_project_number(p.name)
        if n is not None:
            max_n = max(max_n, n)
    unnumbered = sorted((p for p in dirs if split_project_number(p.name)[0] is None),
                        key=lambda p: p.name.casefold())
    renames: dict[str, str] = {}
    next_n = max_n + 1
    for p in unnumbered:
        while True:
            new_name = f"{next_n}.{p.name}"
            next_n += 1
            if not (proj_root / new_name).exists():
                break
        try:
            p.rename(proj_root / new_name)
        except OSError as exc:
            print(f"[WARN] Không đổi tên được thư mục {p.name}: {exc}")
            continue
        renames[p.name] = new_name
        _update_manifest_refs(proj_root / new_name, p.name, new_name)
    return renames


@dataclass(frozen=True)
class ProjectPaths:
    name: str
    root_base: Path = field(default_factory=workspace_root)
    masked: bool = False
    local_map: bool = False

    @property
    def masked_name(self) -> str:
        """Tên trong `ai_workspace/` (dịch qua SecretMap tổng nếu đã đăng ký)."""
        return masked_name_for(self.name, self.root_base,
                               map_path=self.secret_map_path)

    @property
    def effective_name(self) -> str:
        """Tên dùng để đặt tên file trong đúng vùng: masked → `N.SYS-xx`, thường → tên thật."""
        return self.masked_name if self.masked else self.name

    @property
    def projects_root(self) -> Path:
        return self.root_base / PROJECTS_DIRNAME

    @property
    def shared_dir(self) -> Path:
        return self.projects_root / SHARED_DIRNAME

    @property
    def root(self) -> Path:
        return (self.root_base / AI_DIRNAME / self.masked_name) if self.masked else (self.projects_root / self.name)

    @property
    def input_dir(self) -> Path:
        return self.root / "input"

    @property
    def work_dir(self) -> Path:
        return self.root if self.masked else (self.root / "work")

    @property
    def xlsx_dir(self) -> Path:
        return self.work_dir / "xlsx"

    @property
    def work_master_path(self) -> Path:
        return self.xlsx_dir / f"{self.effective_name}_Master.xlsx"

    @property
    def work_audit_path(self) -> Path:
        return self.xlsx_dir / f"{self.effective_name}_Audit.xlsx"

    @property
    def report_dir(self) -> Path:
        return self.root / "report"

    @property
    def manifest_path(self) -> Path:
        return self.work_dir / "manifest.json"

    @property
    def secret_map_path(self) -> Path:
        """Mặc định: map TỔNG `projects/_shared/.secret_map.json`; `local_map=True` → map riêng."""
        if self.local_map:
            return self.projects_root / self.name / _SECRET_MAP_NAME
        return self.shared_dir / _SECRET_MAP_NAME

    @property
    def local_secret_map_path(self) -> Path:
        return self.projects_root / self.name / _SECRET_MAP_NAME

    @property
    def project_json_path(self) -> Path:
        return self.input_dir / "project.json"

    @property
    def ai_dir(self) -> Path:
        return self.root_base / AI_DIRNAME / self.masked_name

    @property
    def review_xlsx_path(self) -> Path:
        return self.work_dir / f"{self.effective_name}_Audit_Review.xlsx"

    @property
    def base_name(self) -> str:
        return re.sub(r"_v\d+$", "", self.name)

    def has_work_outputs(self) -> bool:
        """True khi work/ đã có manifest.json hoặc ít nhất 1 file *_VA.xlsx / *_Audit.xlsx."""
        if not self.work_dir.is_dir():
            return False
        if self.manifest_path.is_file():
            return True
        for pat in ("*_VA.xlsx", "*_Audit.xlsx"):
            for f in self.work_dir.rglob(pat):
                if f.is_file() and not f.name.startswith("~$") and not f.name.endswith("_Audit_Review.xlsx"):
                    return True
        return False


def ensure_workspace(root: Path | str | None = None) -> tuple[Path, Path, Path]:
    """Tạo `projects/`, `projects/_shared/` và `ai_workspace/` nếu chưa có."""
    base = workspace_root(root)
    proj_root = base / PROJECTS_DIRNAME
    shared = proj_root / SHARED_DIRNAME
    ai_root = base / AI_DIRNAME
    proj_root.mkdir(parents=True, exist_ok=True)
    shared.mkdir(parents=True, exist_ok=True)
    ai_root.mkdir(parents=True, exist_ok=True)
    for folder, text in ((proj_root, PROJECTS_GUIDE), (ai_root, AI_WORKSPACE_GUIDE)):
        guide = folder / "README.md"
        if not guide.exists():
            guide.write_text(text, encoding="utf-8")
    return proj_root, shared, ai_root


def init_project(name: str, *, root: Path | str | None = None, force: bool = False) -> ProjectPaths:
    """Tạo khung thư mục chuẩn cho 1 dự án: input/, work/, report/ + input/project.json."""
    clean_name = (name or "").strip()
    if not clean_name or clean_name in (".", "..", SHARED_DIRNAME) or "/" in clean_name or "\\" in clean_name:
        raise ValueError(f"Tên dự án không hợp lệ: {name!r}")
    base = workspace_root(root)
    ensure_workspace(base)
    pp = ProjectPaths(clean_name, base)
    pp.input_dir.mkdir(parents=True, exist_ok=True)
    pp.work_dir.mkdir(parents=True, exist_ok=True)
    pp.report_dir.mkdir(parents=True, exist_ok=True)
    if force or not pp.project_json_path.exists():
        pp.project_json_path.write_text(
            json.dumps(DEFAULT_PROJECT_CONFIG, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    return pp


def next_project_version(name: str, root: Path | str | None = None) -> ProjectPaths:
    """Trả `projects/<name>` nếu chưa có kết quả parse; ngược lại tạo `<base>_v2`, `_v3`, ..."""
    base = workspace_root(root)
    pp = ProjectPaths(name, base)
    if not pp.has_work_outputs():
        return pp
    bname = pp.base_name or name
    i = 2
    while (pp.projects_root / f"{bname}_v{i}").exists():
        i += 1
    return ProjectPaths(f"{bname}_v{i}", base)


def read_project_config(pp: ProjectPaths) -> dict:
    """Đọc `projects/<DuAn>/input/project.json` (fallback về bản gốc nếu là _vN)."""
    cfg = json.loads(json.dumps(DEFAULT_PROJECT_CONFIG))
    cands = [pp.project_json_path]
    if pp.base_name and pp.base_name != pp.name:
        cands.append(ProjectPaths(pp.base_name, pp.root_base, masked=pp.masked).project_json_path)
    for p in cands:
        if not p.is_file():
            continue
        try:
            raw = json.loads(p.read_text(encoding="utf-8-sig"))
        except Exception as exc:
            print(f"[WARN] {p.name} lỗi: {exc}")
            return cfg
        if isinstance(raw, dict):
            for k, v in raw.items():
                if v is not None:
                    cfg[k] = v
        return cfg
    return cfg


def discover_projects(root: Path | str | None = None) -> list[str]:
    """Liệt kê tên mọi dự án trong `projects/` (bỏ `_shared` và file/thư mục ẩn)."""
    base = workspace_root(root)
    proj_root = base / PROJECTS_DIRNAME
    if not proj_root.is_dir():
        return []
    return sorted(
        p.name for p in proj_root.iterdir()
        if p.is_dir() and p.name != SHARED_DIRNAME and not p.name.startswith((".", "~$"))
    )


def discover_nessus_projects(root: Path | str | None = None) -> list[tuple[str, list[Path]]]:
    """Danh sách `(tên_dự_án, [file .nessus])` có `.nessus` trong `projects/<DuAn>/input/`."""
    base = workspace_root(root)
    out: list[tuple[str, list[Path]]] = []
    for name in discover_projects(base):
        pp = ProjectPaths(name, base)
        if not pp.input_dir.is_dir():
            continue
        files = sorted(f for f in pp.input_dir.rglob("*.nessus") if f.is_file() and not f.name.startswith("~$"))
        if files:
            out.append((name, files))
    return out


def _is_non_hidden_file(p: Path) -> bool:
    return p.is_file() and not p.name.startswith((".", "~$"))


def discover_work_projects(root: Path | str | None = None, kind: str = "any") -> list[str]:
    """Liệt kê các dự án có dữ liệu trong `work/` theo `kind`: va | audit | work | any."""
    base = workspace_root(root)
    out: list[str] = []
    for name in discover_projects(base):
        pp = ProjectPaths(name, base)
        if not pp.work_dir.is_dir():
            continue
        if kind == "va":
            hit = any(_is_non_hidden_file(f) for f in pp.work_dir.rglob("*_VA.xlsx"))
        elif kind == "audit":
            hit = any(
                _is_non_hidden_file(f) and not f.name.endswith("_Audit_Review.xlsx")
                for f in pp.work_dir.rglob("*_Audit.xlsx")
            )
        elif kind == "work":
            hit = any(_is_non_hidden_file(f) for f in pp.work_dir.rglob("*"))
        else:
            hit = any(_is_non_hidden_file(f) for f in pp.work_dir.rglob("*"))
        if hit:
            out.append(name)
    return out


def discover_ai_projects(root: Path | str | None = None, kind: str = "any") -> list[str]:
    """Liệt kê dự án trong `ai_workspace/` theo `kind`: nessus | va | audit | docx | any."""
    base = workspace_root(root)
    ai_root = base / AI_DIRNAME
    if not ai_root.is_dir():
        return []
    out: list[str] = []
    for p in sorted(d for d in ai_root.iterdir()
                    if d.is_dir() and not d.name.startswith((".", "~$"))):
        if kind == "nessus":
            in_d = p / "input"
            hit = in_d.is_dir() and any(_is_non_hidden_file(f) for f in in_d.rglob("*.nessus"))
        elif kind == "va":
            search = (p / "xlsx") if (p / "xlsx").is_dir() else p
            hit = any(_is_non_hidden_file(f) and "input" not in f.relative_to(p).parts
                      for f in search.rglob("*_VA.xlsx"))
        elif kind == "audit":
            search = (p / "xlsx") if (p / "xlsx").is_dir() else p
            hit = any(
                _is_non_hidden_file(f)
                and not f.name.endswith("_Audit_Review.xlsx")
                and "input" not in f.relative_to(p).parts
                for f in search.rglob("*_Audit.xlsx")
            )
        elif kind == "docx":
            hit = (p / "report" / f"{p.name}_Report.docx").is_file()
        else:
            hit = True
        if hit:
            out.append(p.name)
    return out


def _is_under_dir(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except Exception:
        return False


def resolve_path_in_project(raw: str | Path, pp: ProjectPaths) -> Path:
    """Chuyển chuỗi đường dẫn trong project.json / CLI thành Path tồn tại ưu tiên theo vùng dự án."""
    p = Path(str(raw or ""))
    if p.is_absolute():
        return p
    cands = (pp.input_dir / p, pp.root / p, TOOLKIT_ROOT / p) if pp.masked else (
        pp.input_dir / p, pp.root / p, pp.root_base / p, TOOLKIT_ROOT / p
    )
    for cand in cands:
        if cand.exists() and not (pp.masked and _is_under_dir(cand, pp.projects_root)):
            return cand
    return (pp.root / p) if pp.masked else (pp.root_base / p)


def _pick_xlsx(folder: Path, patterns: tuple[str, ...], prefer: tuple[str, ...] = ()) -> Path | None:
    if not folder.is_dir():
        return None
    for pat in (*prefer, *patterns):
        hits = sorted(
            p for p in folder.glob(pat)
            if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() == ".xlsx"
        )
        if hits:
            return hits[0]
    return None


def _input_search_dirs(pp: ProjectPaths) -> list[Path]:
    dirs = [pp.input_dir]
    if pp.base_name and pp.base_name != pp.name:
        dirs.append(ProjectPaths(pp.base_name, pp.root_base, masked=pp.masked).input_dir)
    return dirs


def resolve_checklist(pp: ProjectPaths, cli_value: str | Path | None = None,
                      project_cfg: dict | None = None,
                      manifest: dict | None = None) -> tuple[Path, str]:
    """5 tầng: CLI → project.json → (manifest) → input/ (ưu tiên *_Mapped.xlsx) → _shared/ → Assets/."""
    if cli_value:
        return Path(cli_value), "CLI"
    cfg = project_cfg if project_cfg is not None else read_project_config(pp)
    cfg_ck = str(cfg.get("checklist") or "").strip()
    if cfg_ck:
        p = resolve_path_in_project(cfg_ck, pp)
        if p.exists():
            return p, "project.json"
    if manifest and manifest.get("checklist"):
        raw = str(manifest["checklist"])
        p = Path(raw) if Path(raw).is_absolute() else (pp.root_base / raw)
        if not p.exists():
            p = pipeline.abs_path(raw)
        if p.exists() and not (pp.masked and _is_under_dir(p, pp.projects_root)):
            return p, "manifest.json"
    pats = ("Checklist*.xlsx", "*Checklist*.xlsx")
    pref = ("Checklist*_Mapped.xlsx", "*Checklist*_Mapped.xlsx")
    for folder in _input_search_dirs(pp):
        hit = _pick_xlsx(folder, pats, prefer=pref)
        if hit:
            return hit, f"dự án ({hit.parent.parent.name}/{hit.parent.name}/)"
    if not pp.masked:
        hit = _pick_xlsx(pp.shared_dir, pats, prefer=pref)
        if hit:
            return hit, "dùng chung (projects/_shared/)"
    return pipeline.default_checklist()


def resolve_master(pp: ProjectPaths, cli_value: str | Path | None = None,
                   project_cfg: dict | None = None,
                   manifest: dict | None = None) -> tuple[Path, str]:
    """5 tầng: CLI → project.json → (manifest) → input/ → _shared/ → Assets/Master.xlsx."""
    if cli_value:
        return Path(cli_value), "CLI"
    cfg = project_cfg if project_cfg is not None else read_project_config(pp)
    cfg_ms = str(cfg.get("master") or "").strip()
    if cfg_ms:
        p = resolve_path_in_project(cfg_ms, pp)
        if p.exists():
            return p, "project.json"
    if manifest and manifest.get("master"):
        raw = str(manifest["master"])
        p = Path(raw) if Path(raw).is_absolute() else (pp.root_base / raw)
        if not p.exists():
            p = pipeline.abs_path(raw)
        if p.exists() and not (pp.masked and _is_under_dir(p, pp.projects_root)):
            return p, "manifest.json"
    pats = ("Master*.xlsx", "*Master*.xlsx")
    for folder in _input_search_dirs(pp):
        hit = _pick_xlsx(folder, pats)
        if hit:
            return hit, f"dự án ({hit.parent.parent.name}/{hit.parent.name}/)"
    if not pp.masked:
        hit = _pick_xlsx(pp.shared_dir, pats)
        if hit:
            return hit, "dùng chung (projects/_shared/)"
    else:
        hit = _pick_xlsx(pp.root_base / AI_DIRNAME / SHARED_DIRNAME, pats)
        if hit:
            return hit, "dùng chung đã mask (ai_workspace/_shared/)"
    return pipeline.DEFAULT_MASTER, "mặc định Assets/Master.xlsx"


def resolve_nessus_files(pp: ProjectPaths, cli_nessus: list[str] | None = None,
                         manifest: dict | None = None,
                         *, prefer_manifest: bool = False) -> list[Path]:
    """Tìm danh sách file `.nessus` cho 1 dự án."""
    if cli_nessus:
        out: list[Path] = []
        for raw in cli_nessus:
            p = Path(raw)
            if not p.exists():
                p = resolve_path_in_project(raw, pp)
            if p.is_dir():
                out.extend(sorted(x for x in p.rglob("*.nessus") if x.is_file()))
            elif p.is_file():
                out.append(p)
        return out

    if prefer_manifest and manifest:
        m_paths: list[Path] = []
        for raw in manifest.get("nessus_paths") or ():
            p = Path(str(raw))
            if not p.is_absolute():
                p = pp.root_base / p if (pp.root_base / p).exists() else pipeline.abs_path(raw)
            if p.exists() and not (pp.masked and _is_under_dir(p, pp.projects_root)):
                m_paths.append(p)
        if m_paths:
            return m_paths

    for folder in _input_search_dirs(pp):
        if folder.is_dir():
            files = sorted(f for f in folder.rglob("*.nessus") if f.is_file() and not f.name.startswith("~$"))
            if files:
                return files
    return []


def find_legacy_project(name: str, root: Path | str | None = None) -> tuple[Path | None, Path | None]:
    """Fallback đọc dự án cũ từ `inputs/<name>` và `outputs/<name>` khi cần tương thích ngược."""
    base = workspace_root(root)
    in_d = base / "inputs" / name
    out_d = base / "outputs" / name
    return (in_d if in_d.is_dir() else None), (out_d if out_d.is_dir() else None)
