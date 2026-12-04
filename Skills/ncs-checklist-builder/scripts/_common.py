"""Hằng số & tiện ích dùng chung cho bộ script `ncs-checklist-builder`.

Mọi script trong `scripts/` đều import module này ⇒ schema, màu sắc, regex và
bảng từ khoá họ HĐH chỉ tồn tại ở **một chỗ duy nhất**.

Không import `ncs-report-toolkit` ở đây: bộ script phải chạy được cả khi toolkit
không nằm cùng cây thư mục. Việc đối chiếu với toolkit do `validate_checklist.py`
thực hiện qua `--toolkit` (tuỳ chọn).
"""
from __future__ import annotations

import json
import re
import sys
import unicodedata
from pathlib import Path

# ---------------------------------------------------------------- phiên bản schema
SCHEMA_VERSION = "ncs-checklist-catalog/1"
INFO_SHEET = "Thông tin chung"
CATALOG_SHEET = "_CIS_Catalog"
SHEET_PREFIX = "Checklist_"

# ---------------------------------------------------------------- hình học sheet
HDR_ROW = 5            # dòng header 15 cột
FIRST_DATA_ROW = 6     # dòng dữ liệu đầu tiên
TITLE_ROWS = 3         # dòng 1..3 = khối tiêu đề

# ---------------------------------------------------------------- màu
NAVY = "FF1F3864"
NAVY_2 = "FF2E5496"
GRAY_HDR = "FF7F7F7F"
YELLOW = "FFFFEB9C"        # ô KHÔNG có nguồn → auditor phải điền
YELLOW_SOFT = "FFFFF2CC"   # kế thừa từ checklist cũ, cần rà
GREEN = "FFC6EFCE"         # khớp tuyệt đối
WHITE = "FFFFFFFF"
BLACK = "FF000000"
BAND = "FFF7F9FC"
BORDER_COLOR = "FF808080"
FONT_NAME = "Times New Roman"

# ---------------------------------------------------------------- từ vựng chuẩn
FORMS = ("Automated", "Manual")
RISKS = ("Nghiêm trọng", "Cao", "Trung bình", "Thấp")
RISK_RANK = {r: i for i, r in enumerate(RISKS)}

# Giá trị bị CẤM điền vào ô trống của `CIS ID` và `Mức độ rủi ro` (quy tắc C5)
FORBIDDEN_PLACEHOLDERS = {
    "n/a", "na", "none", "null", "unknown", "-", "--", "—", "–", "...", "…",
    "không có", "khong co", "chưa có", "chua co", "tbd", "?", "??",
}

# ---------------------------------------------------------------- regex
# Khớp CHÍNH XÁC `CODE_RE` của src/checklist.py — lệch là toolkit bỏ qua dòng.
CODE_RE = re.compile(r"^([A-Z]{2,6}-[A-Z0-9]+-\d+)$")
CIS_ID_RE = re.compile(r"\b(\d+(?:\.\d+)+)\b")
CIS_ID_FULL = re.compile(r"^\d+(?:\.\d+)+$")
LEVEL_RE = re.compile(r"\b(L1|L2|BL|NG|CAT\s*I{1,3})\b", re.I)
UUID_RE = re.compile(r"^[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}$", re.I)
SHEET_BAD_CHARS = re.compile(r"[\\/?*\[\]:]")

# Dòng nhiễu/preamble trong `.audit` — không phải tiêu chí
PREAMBLE_RE = re.compile(
    r"(\.audit\s+from\s+CIS|\.audit\s*[-–]\s*Checklist|"
    r"^Check if server is\b|^Server is Domain Controller|"
    r"^Check distribution release|^Check if\b|^Windows Server \d{4} is installed)",
    re.I,
)

# Mã tiêu chí hợp lệ ở đầu `description` của 1 `<custom_item>`
AUDIT_ID_PREFIX = re.compile(
    r"^(\d+(?:\.\d+)+|[A-Z]{2,6}-[A-Z0-9]+-\d+|(?:V|SV)-\d+)", re.I)

# ---------------------------------------------------------------- họ HĐH
# PHẢI đồng bộ với src/checklist.py::FAMILY_WORDS của ncs-report-toolkit.
FAMILY_WORDS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("WIN", ("windows", "windowsserver", "win server", "win-")),
    ("ESXI", ("esxi", "vsphere", "vmware esx")),
    ("LNX", ("linux", "ubuntu", "centos", "red hat", "redhat", "debian", "rocky",
             "alma", "suse", "sles", "opensuse", "oracle linux", "fedora", "kylin")),
    ("NET", ("cisco", "ios", "nx-os", "nexus", "asa", "firepower", "fortigate", "fortinet",
             "fortios", "palo alto", "paloalto", "pan-os", "juniper", "junos", "mikrotik",
             "routeros", "f5", "big-ip", "sonicwall", "checkpoint", "check point", "aruba",
             "huawei", "zte", "brocade", "arista", "extreme", "procurve", "alcatel",
             "adtran", "watchguard", "bluecoat", "netapp", "switch", "router", "firewall")),
    ("UNIX", ("aix", "solaris", "sunos", "hp-ux", "hpux", "freebsd", "openbsd", "netbsd",
              "mac os", "macos")),
)

# Tiền tố `Mã kiểm tra` theo họ HĐH (phần trước dấu `-` đầu tiên)
FAMILY_PREFIX = {"WIN": "WIN", "LNX": "LNX", "NET": "NET",
                 "ESXI": "ESXI", "UNIX": "UNIX", "OTHER": "GEN"}

# ---------------------------------------------------------------- 15 cột chuẩn
# (key, header, width, hidden, align)
COLUMNS: tuple[tuple[str, str, int, bool, str], ...] = (
    ("stt", "STT", 5, False, "center"),
    ("code", "Mã kiểm tra", 15, False, "center"),
    ("cis_id", "CIS ID", 12, False, "center"),
    ("cis_level", "Cấp độ CIS", 11, False, "center"),
    ("form", "Hình thức", 11, False, "center"),
    ("group", "Nhóm", 26, False, "left"),
    ("title", "Hạng mục kiểm tra", 44, False, "left"),
    ("risk", "Mức độ rủi ro", 11, False, "center"),
    ("criteria", "Tiêu chí đạt (khuyến nghị)", 46, False, "left"),
    ("customer_value", "Giá trị theo CS KH", 26, False, "left"),
    ("method", "Lệnh / phương pháp kiểm tra", 46, False, "left"),
    ("recommend", "Khuyến nghị khắc phục", 44, False, "left"),
    ("reference", "Tham chiếu", 24, False, "left"),
    ("policy_key", "Policy_Key", 30, True, "left"),
    ("tech_key", "Tech_Key", 34, True, "left"),
)
COL_KEYS = tuple(c[0] for c in COLUMNS)
COL_HEADERS = tuple(c[1] for c in COLUMNS)
COL_INDEX = {c[0]: i for i, c in enumerate(COLUMNS, 1)}
REQUIRED_HEADERS = ("STT", "Mã kiểm tra", "Nhóm", "Hạng mục kiểm tra",
                    "Tiêu chí đạt (khuyến nghị)", "Lệnh / phương pháp kiểm tra",
                    "Khuyến nghị khắc phục", "Hình thức")

# ---------------------------------------------------------------- trường metadata
INFO_FIELDS = (
    ("project", "Dự án / Khách hàng"),
    ("system", "Hệ thống thông tin"),
    ("standard", "Tiêu chuẩn áp dụng"),
    ("benchmark_version", "Phiên bản chuẩn"),
    ("os", "Hệ điều hành / Thiết bị"),
    ("profile", "Cấp độ áp dụng"),
    ("scope", "Phạm vi đánh giá"),
    ("created", "Ngày lập"),
    ("author", "Người lập"),
    ("reviewer", "Người soát xét"),
    ("source", "Nguồn dữ liệu"),
    ("note", "Ghi chú"),
)


# ================================================================ tiện ích chuỗi
def norm_space(text) -> str:
    """Gộp mọi khoảng trắng (kể cả NBSP, xuống dòng) thành 1 dấu cách."""
    if text is None:
        return ""
    s = str(text).replace("\u00a0", " ").replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", s).strip()


def norm_key(text) -> str:
    """Chuỗi so khớp: bỏ dấu tiếng Việt, lower, chỉ giữ [a-z0-9]."""
    s = unicodedata.normalize("NFD", norm_space(text).lower())
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def ascii_slug(text, limit: int = 40) -> str:
    s = norm_key(text).replace(" ", "-")
    return s[:limit].strip("-") or "item"


def to_roman(num: int) -> str:
    """1..3999 → I, II, III, IV …"""
    if num <= 0:
        return str(num)
    table = ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
             (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"))
    out = []
    for value, sym in table:
        while num >= value:
            out.append(sym)
            num -= value
    return "".join(out)


def is_blank(value) -> bool:
    if value is None:
        return True
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return False
    return not str(value).strip()


def is_forbidden(value) -> bool:
    """True nếu ô chứa placeholder bị cấm (N/A, ..., —, unknown…)."""
    return norm_space(value).lower() in FORBIDDEN_PLACEHOLDERS


# ================================================================ họ HĐH
def detect_family(*texts) -> str:
    """Suy ra họ HĐH từ tên sheet / tiêu đề / tên benchmark. Không khớp → OTHER."""
    blob = " ".join(norm_space(t).lower() for t in texts if t)
    if not blob:
        return "OTHER"
    for fam, words in FAMILY_WORDS:
        if any(w in blob for w in words):
            return fam
    return "OTHER"


def family_prefix(family: str) -> str:
    return FAMILY_PREFIX.get((family or "").upper(), "GEN")


def make_code(family: str, section: str, seq: int) -> str:
    """Sinh `Mã kiểm tra` khớp CODE_RE: `<FAM>-S<section>-<seq>`.

    section: số thứ tự phần (1..n) hoặc token chữ (AUTH/LOG…).
    """
    fam = family_prefix(family)
    tok = re.sub(r"[^A-Za-z0-9]+", "", str(section or "")).upper() or "GEN"
    return f"{fam}-S{tok}-{int(seq):03d}"


def valid_code(code) -> bool:
    return bool(CODE_RE.match(norm_space(code)))


def split_cis_ids(value) -> list[str]:
    """Bóc mọi CIS ID trong 1 ô (1-nhiều), giữ thứ tự, bỏ trùng."""
    out: list[str] = []
    for tok in re.split(r"[\n;,\s]+", norm_space(value)):
        tok = tok.strip().strip("()")
        if tok and CIS_ID_FULL.match(tok) and tok not in out:
            out.append(tok)
    return out


TECH_TOKEN_RE = re.compile(r"[A-Za-z][A-Za-z0-9_.]{3,}")
TECH_PATH_RE = re.compile(r"/[A-Za-z0-9_.\-/]{4,}")
TECH_WINPATH_RE = re.compile(r"[A-Za-z]:\\[A-Za-z0-9_.\-\\]{4,}")
TECH_STOP = {
    "ensure", "configure", "verify", "check", "setting", "settings", "should",
    "required", "require", "requires", "recommended", "system", "default",
    "following", "command", "value", "values", "being", "where", "which",
    "there", "their", "these", "those", "would", "could", "must", "shall",
    "about", "after", "before", "using", "used", "user", "users", "file",
    "files", "access", "configured", "enabled", "disabled", "available",
    "array", "arrays", "checks", "clear", "print", "output", "outputs",
    "string", "strings", "text", "line", "lines", "chars", "character",
    "characters", "number", "numbers", "result", "results", "return",
    "please", "note", "notes", "example", "examples", "below", "above",
    "installed", "status", "exists", "found", "found2", "true", "false",
}


def _tech_candidate(tok: str) -> bool:
    """Lọc token kỹ thuật: đủ dài hoặc có dấu hiệu khoá cấu hình."""
    if tok in TECH_STOP or len(tok) < 4:
        return False
    # biến shell kiểu `a_output` (1 ký tự + `_`) → nhiễu
    if re.match(r"^[a-z]_", tok) and "_" not in tok[2:]:
        return False
    if len(tok) >= 6:
        return True
    return "_" in tok or "." in tok or any(c.isdigit() for c in tok)


def tech_key(text: str, limit: int = 12) -> str:
    """Sinh `Tech_Key` từ token kỹ thuật có thật trong văn bản (không suy diễn)."""
    out: set[str] = set()
    for m in TECH_TOKEN_RE.finditer(text or ""):
        tok = m.group(0).lower().strip(".")
        if _tech_candidate(tok):
            out.add(tok)
    for rx in (TECH_PATH_RE, TECH_WINPATH_RE):
        for m in rx.finditer(text or ""):
            tok = re.sub(r"[^A-Za-z0-9._-]+", "_", m.group(0)).strip("_").lower()
            if len(tok) >= 5 and tok not in TECH_STOP:
                out.add(tok)
    return "|".join(sorted(out)[:limit])


def clean_sheet_name(name: str, used: set[str] | None = None) -> str:
    """Cắt về 31 ký tự, bỏ ký tự cấm, bảo đảm không trùng."""
    base = SHEET_BAD_CHARS.sub("_", norm_space(name))[:31] or "Sheet"
    used = used if used is not None else set()
    if base not in used:
        used.add(base)
        return base
    for i in range(2, 100):
        suffix = f"_{i}"
        cand = base[: 31 - len(suffix)] + suffix
        if cand not in used:
            used.add(cand)
            return cand
    raise ValueError(f"không sinh được tên sheet duy nhất cho {name!r}")


# ================================================================ JSON I/O
def read_json(path: str | Path) -> dict:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"không thấy file JSON: {p}")
    data = json.loads(p.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError(f"{p.name}: JSON gốc phải là object")
    return data


def write_json(path: str | Path, data: dict) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return p


def load_catalog(path: str | Path) -> dict:
    """Đọc catalog và kiểm tra tối thiểu."""
    data = read_json(path)
    if data.get("schema") not in (None, SCHEMA_VERSION):
        raise ValueError(f"{Path(path).name}: schema {data.get('schema')!r} "
                         f"không khớp {SCHEMA_VERSION!r}")
    targets = data.get("targets")
    if not isinstance(targets, list) or not targets:
        raise ValueError(f"{Path(path).name}: thiếu mảng 'targets' hoặc rỗng")
    for i, tgt in enumerate(targets, 1):
        if not isinstance(tgt, dict) or not tgt.get("items"):
            raise ValueError(f"{Path(path).name}: targets[{i}] không có 'items'")
    return data


# ================================================================ console
def ensure_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def say(msg: str = "") -> None:
    print(msg)


def warn(msg: str) -> None:
    print(f"[WARN] {msg}")


def err(msg: str) -> None:
    print(f"[ERR] {msg}")


def ok(msg: str) -> None:
    print(f"[OK] {msg}")


def hr(title: str = "", width: int = 72) -> None:
    if title:
        print(f"\n{title}\n{'-' * width}")
    else:
        print("-" * width)
