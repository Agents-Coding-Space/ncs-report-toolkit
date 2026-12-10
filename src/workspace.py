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
    └── .secret_map.json          # Bảng ánh xạ 2 chiều nằm ngay trong vùng thật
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


PROJECT_PREFIX_RE = re.compile(r"^\s*(\d+)\.\s*(.+)$")


def parse_project_prefix(name: str) -> tuple[int | None, str]:
    """Tách tiền tố số `N.` khỏi tên thư mục hệ thống.

    Trả `(N, TenSauDauCham)` nếu khớp `^\\s*(\\d+)\\.\\s*(.+)$`, ngược lại
    `(None, name)`.
    """
    m = PROJECT_PREFIX_RE.match(str(name or "").strip())
    if not m:
        return None, str(name or "").strip()
    return int(m.group(1)), m.group(2).strip()


def _sort_key_project(name: str) -> tuple:
    num, bare = parse_project_prefix(name)
    return (0, num, bare.casefold()) if num is not None else (1, 0, bare.casefold())


def _rewrite_manifest_paths(manifest_path: Path, old_name: str, new_name: str) -> None:
    """Cập nhật đường dẫn chứa tên dự án cũ trong manifest sau khi rename thư mục."""
    if not manifest_path.is_file():
        return
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    except Exception:
        return
    if not isinstance(data, dict):
        return
    changed = False

    def _sub(v):
        nonlocal changed
        if isinstance(v, str) and old_name and old_name in v:
            nv = v.replace(old_name, new_name)
            if nv != v:
                changed = True
            return nv
        if isinstance(v, list):
            return [_sub(x) for x in v]
        if isinstance(v, dict):
            return {k: _sub(x) for k, x in v.items()}
        return v

    new_data = _sub(data)
    if changed:
        manifest_path.write_text(
            json.dumps(new_data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )


def ensure_numbered_project_dirs(root: Path | str | None = None) -> dict[str, str]:
    """Tự động gắn tiền tố `N.` cho thư mục hệ thống trong `projects/` chưa có số.

    - Thư mục đã có `N.<Ten>` giữ nguyên đúng số `N`.
    - Thư mục chưa có số (bỏ `_shared`, ẩn `.`/`~$`) sắp xếp A-Z/0-9
      (case-insensitive) rồi gắn số tiếp nối sau số lớn nhất đã có.
    - Cập nhật đường dẫn trong `manifest.json` nếu có.

    Trả `{ten_cu: ten_moi}` cho các thư mục đã đổi tên.
    """
    base = workspace_root(root)
    proj_root = base / PROJECTS_DIRNAME
    if not proj_root.is_dir():
        return {}
    dirs = [
        p for p in proj_root.iterdir()
        if p.is_dir() and p.name != SHARED_DIRNAME and not p.name.startswith((".", "~$"))
    ]
    numbered = [p for p in dirs if parse_project_prefix(p.name)[0] is not None]
    unnumbered = [p for p in dirs if parse_project_prefix(p.name)[0] is None]
    if not unnumbered:
        return {}
    next_num = max([parse_project_prefix(p.name)[0] or 0 for p in numbered], default=0) + 1
    unnumbered.sort(key=lambda p: (p.name.casefold(), p.name))
    renamed: dict[str, str] = {}
    for p in unnumbered:
        new_name = f"{next_num}.{p.name}"
        next_num += 1
        dst = proj_root / new_name
        if dst.exists():
            continue
        p.rename(dst)
        renamed[p.name] = new_name
        _rewrite_manifest_paths(dst / "work" / "manifest.json", p.name, new_name)
    return renamed


def get_masked_project_dirname(name: str, root: Path | str | None = None) -> str:
    """Tên thư mục trong `ai_workspace/` tương ứng dự án thật `name`.

    Tra map tổng (`projects/_shared/.secret_map.json`): token `SYS-NN` cho
    tên đầy đủ hoặc phần sau dấu chấm, rồi ghép lại tiền tố số `N.`.
    Chưa có map/thư mục mask → fallback thư mục cùng tiền tố số trong
    `ai_workspace/`, cuối cùng là chính `name` (hành vi legacy).
    """
    raw = str(name or "").strip()
    if not raw or raw == SHARED_DIRNAME:
        return raw
    if re.fullmatch(r"\d+\.SYS-\d+", raw, flags=re.I):
        return raw
    base = workspace_root(root)
    num, bare = parse_project_prefix(raw)
    shared_map = base / PROJECTS_DIRNAME / SHARED_DIRNAME / ".secret_map.json"
    if shared_map.is_file():
        try:
            data = json.loads(shared_map.read_text(encoding="utf-8-sig"))
            fwd = data.get("forward") or {}
            token = str(fwd.get(raw) or fwd.get(bare) or "").strip()
            if token:
                return f"{num}.{token}" if num is not None else token
        except Exception:
            pass
    ai_root = base / AI_DIRNAME
    if num is not None and ai_root.is_dir():
        for p in sorted(ai_root.iterdir(), key=lambda x: x.name.casefold()):
            if not p.is_dir():
                continue
            n0, _b0 = parse_project_prefix(p.name)
            if n0 == num and re.search(r"\.SYS-\d+$", p.name, flags=re.I):
                return p.name
    return raw


def resolve_project_name(name: str, root: Path | str | None = None,
                         *, masked: bool = False) -> str:
    """Nhận diện dự án theo tên thật hoặc tên đã mask, trả tên thư mục thật trên đĩa.

    - Nếu `name` khớp thư mục thật trong `projects/` → trả đúng tên đó.
    - Nếu là tên mask dạng `N.SYS-NN` → tra Global SecretMap tổng
      (`projects/_shared/.secret_map.json`) để về tên thật; fallback ghép
      theo cùng tiền tố số khi chưa có map.
    - Nếu là phần tên sau dấu chấm (`CoreApp`) → ghép với thư mục thật có
      cùng phần sau dấu chấm.
    Không tìm thấy → trả nguyên `name` đã strip.
    """
    raw = str(name or "").strip()
    if not raw:
        return raw
    base = workspace_root(root)
    proj_root = base / PROJECTS_DIRNAME
    if raw != SHARED_DIRNAME and (proj_root / raw).is_dir():
        return raw

    # Tên mask N.SYS-NN: tra map tổng trước, fallback cùng prefix.
    m = re.fullmatch(r"(\d+)\.SYS-(\d+)", raw, flags=re.I)
    if m and proj_root.is_dir():
        shared_map = proj_root / SHARED_DIRNAME / ".secret_map.json"
        if shared_map.is_file():
            try:
                sm_data = json.loads(shared_map.read_text(encoding="utf-8-sig"))
                rev = sm_data.get("reverse") or {}
                token = f"SYS-{int(m.group(2)):02d}"
                real = str(rev.get(token) or rev.get(token.upper()) or "").strip()
                if real and (proj_root / real).is_dir():
                    return real
                # Map lưu full name `N.Ten` ở reverse; thử mọi key SYS tương ứng.
                for fake, real_v in rev.items():
                    if str(fake).upper() == token and str(real_v).strip():
                        if (proj_root / str(real_v).strip()).is_dir():
                            return str(real_v).strip()
            except Exception:
                pass
        # Fallback: cùng tiền tố số trong projects/
        for p in sorted(proj_root.iterdir(), key=lambda x: x.name.casefold()):
            if not p.is_dir() or p.name == SHARED_DIRNAME or p.name.startswith((".", "~$")):
                continue
            num, _bare = parse_project_prefix(p.name)
            if num == int(m.group(1)):
                return p.name
        ai_root = base / AI_DIRNAME
        if (ai_root / raw).is_dir():
            return raw

    # Phần tên sau dấu chấm (không kèm số) hoặc tên chưa prefix.
    if proj_root.is_dir():
        num_raw, bare_raw = parse_project_prefix(raw)
        target_bare = (bare_raw if num_raw is not None else raw).casefold()
        for p in sorted(proj_root.iterdir(), key=lambda x: x.name.casefold()):
            if not p.is_dir() or p.name == SHARED_DIRNAME or p.name.startswith((".", "~$")):
                continue
            _n, bare = parse_project_prefix(p.name)
            if bare.casefold() == target_bare:
                return p.name
    return raw


@dataclass(frozen=True)
class ProjectPaths:
    name: str
    root_base: Path = field(default_factory=workspace_root)
    masked: bool = False
    local_map: bool = False

    @property
    def projects_root(self) -> Path:
        return self.root_base / PROJECTS_DIRNAME

    @property
    def shared_dir(self) -> Path:
        return self.projects_root / SHARED_DIRNAME

    @property
    def root(self) -> Path:
        if self.masked:
            return self.root_base / AI_DIRNAME / get_masked_project_dirname(self.name, self.root_base)
        return self.projects_root / self.name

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
        return self.xlsx_dir / f"{self.name}_Master.xlsx"

    @property
    def work_audit_path(self) -> Path:
        return self.xlsx_dir / f"{self.name}_Audit.xlsx"

    @property
    def report_dir(self) -> Path:
        return self.root / "report"

    @property
    def manifest_path(self) -> Path:
        return self.work_dir / "manifest.json"

    @property
    def shared_secret_map_path(self) -> Path:
        return self.projects_root / SHARED_DIRNAME / ".secret_map.json"

    @property
    def local_secret_map_path(self) -> Path:
        return self.projects_root / self.name / ".secret_map.json"

    @property
    def secret_map_path(self) -> Path:
        """Map mặc định dùng chung toàn hệ thống (`projects/_shared/.secret_map.json`).

        Truyền `local_map=True` khi tạo `ProjectPaths` để tách map riêng
        trong `projects/<DuAn>/.secret_map.json` (cờ `--local-map` ở CLI).
        """
        return self.local_secret_map_path if self.local_map else self.shared_secret_map_path

    @property
    def project_json_path(self) -> Path:
        return self.input_dir / "project.json"

    @property
    def ai_dir(self) -> Path:
        return self.root_base / AI_DIRNAME / get_masked_project_dirname(self.name, self.root_base)

    @property
    def review_xlsx_path(self) -> Path:
        return self.work_dir / f"{self.name}_Audit_Review.xlsx"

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
    # Tự động gắn tiền tố N. tiếp nối sau số lớn nhất đã có (giữ nguyên N cũ).
    ensure_numbered_project_dirs(base)
    existing = resolve_project_name(clean_name, base)
    if existing != clean_name and (base / PROJECTS_DIRNAME / existing).is_dir():
        clean_name = existing
    else:
        num, bare = parse_project_prefix(clean_name)
        if num is None:
            proj_root = base / PROJECTS_DIRNAME
            nums = []
            if proj_root.is_dir():
                for p in proj_root.iterdir():
                    if p.is_dir() and p.name != SHARED_DIRNAME and not p.name.startswith((".", "~$")):
                        n0, _b0 = parse_project_prefix(p.name)
                        if n0 is not None:
                            nums.append(n0)
            clean_name = f"{(max(nums, default=0) + 1)}.{bare}"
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
        (p.name for p in proj_root.iterdir()
         if p.is_dir() and p.name != SHARED_DIRNAME and not p.name.startswith((".", "~$"))),
        key=_sort_key_project,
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
