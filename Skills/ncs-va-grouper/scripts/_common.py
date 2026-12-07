"""Helper dùng chung cho skill ncs-va-grouper.

Skill này chạy ĐỘC LẬP với `src/` của ncs-report-toolkit: chỉ đọc/ghi đúng
schema Excel do `src/build_va.py` sinh ra. Nhờ vậy có thể copy sang máy khác
mà không cần cài toolkit.

Nguyên tắc: mọi hàm ở đây chỉ ĐỌC dữ liệu hoặc chuẩn hoá chuỗi — không quyết
định nội dung tiếng Việt (phần đó thuộc cache + LLM).
"""
from __future__ import annotations

import json
import re
import sys
import unicodedata
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- schema Excel
GROUPS_SHEET = "Tổng hợp theo nhóm"
GROUPS_SHEET_OLD = "Tổng hợp theo nguyên nhân"
DETAIL_SHEET = "Chi tiết lỗ hổng"
INFO_SHEET = "Thông tin chung"
RAW_SHEET = "Dữ liệu gốc Nessus"
CVSS_SHEET = "_CVSS"
HDR_ROW = 6
MAX_CELL = 32000

GROUP_COLS = {
    "code": "Mã nhóm",
    "severity": "Mức độ (Nessus)",
    "report_level": "Mức độ (báo cáo)",
    "title": "Nguyên nhân gốc",
    "n_hosts": "Số host ảnh hưởng",
    "hosts": "Host ảnh hưởng (IP)",
    "n_vulns": "Số lỗ hổng",
    "n_instances": "Số điểm phát hiện",
    "cvss": "CVSS cao nhất",
    "cves": "CVE",
    "kb": "KB / Advisory",
    "os": "Hệ điều hành / Thiết bị",
    "plugins": "Plugin tiêu biểu",
    "plugin_names": "Tên lỗ hổng tiêu biểu",
    "ports": "Cổng / Dịch vụ ảnh hưởng",
    "solutions": "Khuyến nghị khắc phục",
    "impact": "Ảnh hưởng",
    "exposure": "Khả năng khai thác thực tế",
}
GROUP_COL_ALIASES = {
    "severity": ("Mức độ (Nessus)", "Mức độ"),
    "report_level": ("Mức độ sau review", "Mức độ (báo cáo)"),
    "exposure": ("Khả năng khai thác thực tế", "Exposure (tổng hợp)"),
}

DETAIL_COLS = {
    "code": "Mã nhóm",
    "title": "Nguyên nhân gốc",
    "action": "Loại xử lý",
    "plugin": "Tên plugin",
    "cves": "CVE",
    "kb": "KB",
    "solution": "Khuyến nghị",
}

SEV_ORDER = {"Nghiêm trọng": 0, "Cao": 1, "Trung bình": 2, "Thấp": 3, "Thông tin": 4}

ACTION_LABEL_TO_CODE = {
    "nâng cấp / vá phiên bản": "Patch",
    "thiếu bản vá / phiên bản lỗi thời": "Patch",
    "chỉnh cấu hình": "Config",
    "lỗ hổng đặc thù": "Specific",
}
ACTION_RAW_LABEL = {
    "Patch": "Thiếu bản vá / phiên bản lỗi thời",
    "Config": "Chỉnh cấu hình",
    "Specific": "Lỗ hổng đặc thù",
}

_TITLE_SEP = re.compile(r"\s+[—–]\s+|\s+-\s+")
_EOL = re.compile(r"end\s*of\s*life|\bseol\b|\beol\b|no longer supported|"
                  r"unsupported version|obsolete version|hết vòng đời", re.I)
_ESM = re.compile(r"\+esm\d*", re.I)
_IPV4 = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
_CVE = re.compile(r"CVE-\d{4}-\d{4,}", re.I)
_KB = re.compile(r"\bKB\d{6,}\b", re.I)
_USN = re.compile(r"\bUSN-\d{1,5}-\d{1,3}\b", re.I)
_TODO_LEAK = re.compile(r"\[(?:Ảnh hưởng tới máy chủ|cần điền|TODO)[^\]]*\]", re.I)

VI_CHARS = set("ăâđêôơưàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ")


# ---------------------------------------------------------------- io
def setup_stdout() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def skill_root() -> Path:
    """Thư mục gốc skill (cha của scripts/)."""
    return Path(__file__).resolve().parent.parent


def resolve_path(path: str | Path) -> Path:
    """Đường dẫn tương đối: ưu tiên CWD, fallback về thư mục skill."""
    p = Path(path)
    if not str(path).strip():
        return Path("")
    if p.is_absolute() or p.exists():
        return p
    alt = skill_root() / p
    return alt if alt.exists() else p


def load_json(path: str | Path, default=None):
    if not str(path or "").strip():
        return default
    p = resolve_path(path)
    if not p.exists():
        return default
    return json.loads(p.read_text(encoding="utf-8-sig"))


def dump_json(path: str | Path, data) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return p


def clean(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def truncate(text: str, limit: int = 350) -> str:
    text = clean(text)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    if " " in cut[-40:]:
        cut = cut[:cut.rfind(" ")]
    return cut.rstrip(" ,;.") + " …"


def one_line(text: str) -> str:
    return re.sub(r"\s+", " ", clean(text)).strip()


# ---------------------------------------------------------------- Excel readers
def header_map(ws, row: int = HDR_ROW) -> dict[str, int]:
    out: dict[str, int] = {}
    for col in range(1, (ws.max_column or 0) + 1):
        name = ws.cell(row, col).value
        if isinstance(name, str) and name.strip():
            out.setdefault(name.strip(), col)
    return out


def col_of(hdr: dict[str, int], *names: str) -> int | None:
    """Tìm chỉ số cột (1-based) đầu tiên khớp danh sách tên."""
    for name in names:
        if name in hdr:
            return hdr[name]
    return None


def formula_cols_groups(ws) -> tuple[str, ...]:
    """Chữ cái các cột công thức trên sheet 'Tổng hợp theo nhóm' (tương thích v12/v13.3)."""
    hdr = header_map(ws)
    candidates = (
        ("Điểm CVSS sau review", "Điểm CVSS TB (tính lại)", "Điểm CVSS TB"),
        ("Khả năng khai thác thực tế", "Exposure (tổng hợp)", "Exposure (tính lại)"),
        ("Rủi ro thực tế sau review", "Rủi ro thực tế (tính lại)"),
        ("Mức độ sau review", "Mức độ (tính lại)"),
        ("Ưu tiên khắc phục", "Ưu tiên (tính lại)"),
    )
    cols = [get_column_letter(c) for group in candidates for c in (col_of(hdr, *group),) if c]
    return tuple(cols) if cols else ("R", "S", "T", "U")


def formula_cols_detail(ws) -> tuple[str, ...]:
    """Chữ cái các cột công thức hiển thị trên sheet 'Chi tiết lỗ hổng' (tương thích v12/v13.3)."""
    hdr = header_map(ws)
    candidates = (
        ("Điểm CVSS sau review", "Điểm CVSS (tính lại)"),
        ("Mức CVSS sau review", "Mức CVSS (tính lại)"),
        ("Rủi ro thực tế sau review", "Rủi ro thực tế (tính lại)"),
        ("Mức độ sau review", "Mức độ (báo cáo) tính lại"),
        ("Ưu tiên khắc phục", "Ưu tiên (tính lại)"),
    )
    cols = [get_column_letter(c) for group in candidates for c in (col_of(hdr, *group),) if c]
    return tuple(cols) if cols else ("Z", "AA", "AC", "AD")


def find_va_files(system_dir: str | Path) -> list[Path]:
    """Mọi `<Host>-<IP>_VA.xlsx` trong cây thư mục hệ thống (bỏ file khoá ~$)."""
    base = Path(system_dir)
    if not base.exists():
        return []
    return sorted(p for p in base.rglob("*_VA.xlsx") if not p.name.startswith("~$"))


def _sheet_name(wb, primary: str, legacy: str | None = None) -> str:
    if primary in wb.sheetnames:
        return primary
    if legacy and legacy in wb.sheetnames:
        return legacy
    return ""


def iter_sheet(ws, hdr_row: int = HDR_ROW):
    """Yield (row_index, {tên_cột: giá_trị}) — dùng iter_rows để KHÔNG O(n^2)."""
    headers = [""] * (ws.max_column or 0)
    for row in ws.iter_rows(min_row=hdr_row, max_row=hdr_row, values_only=True):
        for idx, value in enumerate(row):
            if isinstance(value, str) and value.strip():
                headers[idx] = value.strip()
    for row_idx, row in enumerate(
            ws.iter_rows(min_row=hdr_row + 1, values_only=True), start=hdr_row + 1):
        rec = {}
        for idx, value in enumerate(row):
            name = headers[idx] if idx < len(headers) else ""
            if name:
                rec[name] = value
        yield row_idx, rec


def read_groups(path: str | Path) -> tuple[list[dict], str]:
    """Đọc sheet 'Tổng hợp theo nhóm' → list dict (giữ đúng tên cột gốc)."""
    wb = load_workbook(str(path), data_only=True, read_only=True)
    try:
        return _groups_of(wb, path)
    finally:
        wb.close()


def _groups_of(wb, path: str | Path) -> tuple[list[dict], str]:
    name = _sheet_name(wb, GROUPS_SHEET, GROUPS_SHEET_OLD)
    if not name:
        return [], f"{Path(path).name}: thiếu sheet '{GROUPS_SHEET}'"
    ws = wb[name]
    rows: list[dict] = []
    for row_idx, rec in iter_sheet(ws):
        code = clean(rec.get(GROUP_COLS["code"]))
        if not code:
            continue
        out = {"code": code, "row": row_idx}
        for key, label in GROUP_COLS.items():
            if key in ("code", "row"):
                continue
            val = ""
            for cand in GROUP_COL_ALIASES.get(key, (label,)):
                val = clean(rec.get(cand))
                if val:
                    break
            out[key] = val
        rows.append(out)
    return rows, ""


def read_workbook(path: str | Path) -> tuple[list[dict], list[dict], dict[str, dict]]:
    """Đọc 1 lần: (nhóm, chi tiết, mô tả gốc) — tránh mở lại file 3 lượt."""
    wb = load_workbook(str(path), data_only=True, read_only=True)
    try:
        groups, warn = _groups_of(wb, path)
        details = _details_of(wb)
        raw = _raw_of(wb)
        return groups, details, raw if not warn else {}
    finally:
        wb.close()


def read_details(path: str | Path) -> list[dict]:
    """Đọc sheet 'Chi tiết lỗ hổng' (chỉ các cột cần cho việc chuẩn hoá)."""
    wb = load_workbook(str(path), data_only=True, read_only=True)
    try:
        return _details_of(wb)
    finally:
        wb.close()


def _details_of(wb) -> list[dict]:
    if DETAIL_SHEET not in wb.sheetnames:
        return []
    rows: list[dict] = []
    for _, rec in iter_sheet(wb[DETAIL_SHEET]):
        code = clean(rec.get(DETAIL_COLS["code"]))
        if not code:
            continue
        out = {"code": code}
        for key, label in DETAIL_COLS.items():
            if key != "code":
                out[key] = clean(rec.get(label))
        rows.append(out)
    return rows


def read_raw_descriptions(path: str | Path) -> dict[str, dict]:
    """{plugin_name: {description, solution}} từ sheet 'Dữ liệu gốc Nessus' (nếu bật)."""
    wb = load_workbook(str(path), data_only=True, read_only=True)
    try:
        return _raw_of(wb)
    finally:
        wb.close()


def _raw_of(wb) -> dict[str, dict]:
    out: dict[str, dict] = {}
    if RAW_SHEET not in wb.sheetnames:
        return out
    for _, rec in iter_sheet(wb[RAW_SHEET]):
        name = clean(rec.get("Plugin Name"))
        if not name:
            continue
        out.setdefault(name.lower(), {
            "description": clean(rec.get("Description")),
            "solution": clean(rec.get("Solution")),
        })
    return out


# ---------------------------------------------------------------- title / action
def split_title(title: str) -> tuple[str, str]:
    """'OpenSSH — Thiếu bản vá / phiên bản lỗi thời' → ('OpenSSH', 'Patch')."""
    text = clean(title)
    parts = _TITLE_SEP.split(text, maxsplit=1)
    if len(parts) == 2:
        product, label = parts[0].strip(), parts[1].strip()
    else:
        product, label = text, ""
    return product, ACTION_LABEL_TO_CODE.get(label.lower(), "")


def is_eol(*texts: str) -> bool:
    return any(_EOL.search(t or "") for t in texts)


def has_esm(*texts: str) -> bool:
    return any(_ESM.search(t or "") for t in texts)


def list_items(text: str, limit: int = 0) -> list[str]:
    """Tách chuỗi 'a, b; c' → list, bỏ hậu tố '+N ... khác' và ký tự rỗng '—'."""
    raw = clean(text)
    raw = re.sub(r";\s*\+\d+\s+[^,;]*$", "", raw)
    items = [x.strip(" .;") for x in re.split(r"[,;\n]", raw) if x and x.strip(" .;") != "—"]
    seen, out = set(), []
    for it in items:
        low = it.lower()
        if low in seen:
            continue
        seen.add(low)
        out.append(it)
    return out[:limit] if limit else out


def find_tokens(pattern: re.Pattern, text: str) -> list[str]:
    return sorted({m.group(0).upper() for m in pattern.finditer(text or "")})


def cvss_value(text: str) -> float | None:
    m = re.search(r"\d+(?:[.,]\d+)?", text or "")
    if not m:
        return None
    try:
        return float(m.group(0).replace(",", "."))
    except ValueError:
        return None


# ---------------------------------------------------------------- product alias
def norm(text: str) -> str:
    """Chuẩn hoá để so khớp: bỏ dấu, bỏ version, gộp khoảng trắng, lower."""
    s = unicodedata.normalize("NFKD", str(text or ""))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.lower().replace("&", " and ")
    s = re.sub(r"\b\d+(?:\.\d+)*[a-z]?\b", " ", s)
    s = re.sub(r"[^a-z0-9+/._ -]+", " ", s)
    return re.sub(r"\s+", " ", s).strip(" .-_")


def alias_hit(alias: str, product_norm: str) -> bool:
    """Khớp alias theo ranh giới token (tránh 'ssl' nuốt 'openssl')."""
    a = norm(alias)
    if not a:
        return False
    pattern = r"(?<![a-z0-9])" + re.escape(a) + r"(?![a-z0-9])"
    return re.search(pattern, product_norm) is not None


def _leftover_ok(leftover: str) -> bool:
    """Phần dư sau khi khớp alias chỉ được là phiên bản / hậu tố vô hại."""
    tokens = [t for t in leftover.split() if t]
    if not tokens:
        return True
    return all(re.fullmatch(r"[\d.]+[a-z]?|x|esr|sp\d*", tok) for tok in tokens)


def resolve_product(product: str, aliases: dict[str, list[str]]) -> str:
    """Trả canonical product trong cache nếu khớp, ngược lại trả nguyên bản.

    Chỉ chấp nhận alias khi phần dư chỉ là phiên bản — nhờ vậy
    'Microsoft SQL Server Management Studio' KHÔNG bị nuốt vào 'Microsoft SQL Server'.
    Bỏ tiền tố tiếng Việt chung ('Dịch vụ', 'Giao thức', …) để chạy lại trên Excel
    đã Việt hoá vẫn khớp cache (idempotent).
    """
    for candidate in _product_candidates(product):
        hit = _resolve_one(candidate, aliases)
        if hit:
            return hit
    return product


_GENERIC_PREFIX = re.compile(
    r"^(?:dich vu|giao thuc|he dieu hanh|chung chi|phan mem|may chu|ung dung|"
    r"dich vu web|nen tang|bo cong cu|cong cu|thu vien)\s+", re.I)


def _product_candidates(product: str) -> list[str]:
    """Bản gốc + bản đã bỏ tiền tố tiếng Việt chung."""
    out = [product]
    stripped = _GENERIC_PREFIX.sub("", norm(product))
    if stripped and stripped != norm(product):
        out.append(stripped)
    return out


def _resolve_one(product: str, aliases: dict[str, list[str]]) -> str:
    pn = norm(product)
    if not pn:
        return ""
    best, best_score = "", 0
    for canonical, alist in aliases.items():
        cn = norm(canonical)
        if not cn:
            continue
        score = 0
        if pn == cn:
            score = 1000
        else:
            for alias in [canonical, *alist]:
                an = norm(alias)
                if not an:
                    continue
                if pn.startswith(an + " ") and _leftover_ok(pn[len(an):]):
                    score = max(score, 600 + len(an))
                elif alias_hit(an, pn):
                    leftover = re.sub(r"(?<![a-z0-9])" + re.escape(an) + r"(?![a-z0-9])", " ", pn)
                    if _leftover_ok(leftover):
                        score = max(score, 400 + len(an))
        if score > best_score:
            best, best_score = canonical, score
    return best


# ---------------------------------------------------------------- cache template
_OPT_BLOCK = re.compile(r"\[\[(.*?)\]\]", re.S)
_PLACEHOLDER = re.compile(r"\{(\w+)\}")


def render_template(template: str, values: dict) -> str:
    """Thay {placeholder}; khối [[...]] chỉ giữ khi MỌI placeholder bên trong có giá trị."""
    text = template or ""

    def _block(match: re.Match) -> str:
        body = match.group(1)
        names = _PLACEHOLDER.findall(body)
        if any(not str(values.get(name, "")).strip() for name in names):
            return ""
        return _PLACEHOLDER.sub(lambda m: str(values.get(m.group(1), "")).strip(), body)

    for _ in range(3):                       # hỗ trợ tối đa 3 tầng lồng
        new = _OPT_BLOCK.sub(_block, text)
        if new == text:
            break
        text = new
    text = _PLACEHOLDER.sub(lambda m: str(values.get(m.group(1), "")).strip(), text)
    text = re.sub(r"[ \t]{2,}", " ", text)
    text = re.sub(r"\(\s*\)", "", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip(" ;,")


# ---------------------------------------------------------------- autofit (bản rút gọn của src/xlsx_util)
_LINE_H = 12.6


def _cpl(width: float, size: float, bold: bool = False) -> int:
    k = 0.95 * (11.0 / max(6.0, size)) * (0.95 if bold else 1.0)
    return max(6, int((width or 20) * k))


def _wrap_count(text: str, cpl: int) -> int:
    lines = 0
    for seg in str(text).split("\n"):
        n = len(seg)
        if n == 0:
            lines += 1
            continue
        i = 0
        while i < n:
            end = i + cpl
            if end >= n:
                lines += 1
                break
            sp = seg.rfind(" ", i, end + 1)
            end = sp if sp > i else end
            i = end
            while i < n and seg[i] == " ":
                i += 1
            lines += 1
    return max(1, lines)


def autofit_row(ws, row: int, size: float = 10, cap: float = 50,
                ncols: int | None = None) -> None:
    """Tính lại chiều cao theo nội dung thật + độ rộng cột (cap 50pt ≈ 3 dòng)."""
    ncols = ncols or ws.max_column or 0
    lines = 1
    for col in range(1, ncols + 1):
        value = ws.cell(row, col).value
        if value is None or (isinstance(value, str) and value.startswith("=")):
            continue
        letter = ws.cell(row, col).column_letter
        dim = ws.column_dimensions.get(letter)
        width = (dim.width if dim is not None and dim.width else 20) or 20
        lines = max(lines, _wrap_count(str(value), _cpl(width, size)))
    ws.row_dimensions[row].height = min(cap, max(18, lines * _LINE_H + 6))


# ---------------------------------------------------------------- misc
def private_ips(text: str) -> list[str]:
    out = []
    for ip in _IPV4.findall(text or ""):
        octets = ip.split(".")
        if len(octets) != 4:
            continue
        a, b = int(octets[0]), int(octets[1])
        if a == 10 or (a == 172 and 16 <= b <= 31) or (a == 192 and b == 168) \
                or a == 127 or (a == 169 and b == 254):
            out.append(ip)
    return out


def cves_in(text: str) -> list[str]:
    return find_tokens(_CVE, text)


def kbs_in(text: str) -> list[str]:
    return find_tokens(_KB, text)


def usns_in(text: str) -> list[str]:
    return find_tokens(_USN, text)


def has_vietnamese(text: str) -> bool:
    return any(ch in VI_CHARS for ch in (text or "").lower())


def looks_placeholder(text: str) -> bool:
    t = clean(text)
    if not t:
        return True
    if _TODO_LEAK.search(t):
        return True
    if re.search(r"\{\w+\}|\[\[|\]\]|lorem ipsum|TODO|TBD", t, re.I):
        return True
    return False


def jaccard(a: str, b: str) -> float:
    ta = {t for t in re.split(r"[^a-z0-9]+", norm(a)) if len(t) > 2}
    tb = {t for t in re.split(r"[^a-z0-9]+", norm(b)) if len(t) > 2}
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)


def product_root(product: str) -> str:
    """'Windows Server 2022' → 'windows server'; 'Mysql' → 'mysql'."""
    tokens = [t for t in norm(product).split() if t]
    stop = {"server", "linux", "windows", "microsoft", "apache", "the"}
    if not tokens:
        return ""
    if tokens[0] in {"microsoft", "oracle", "red", "ibm"} and len(tokens) > 1:
        return " ".join(tokens[:2])
    keep = [tokens[0]]
    for tok in tokens[1:]:
        if tok in stop and len(keep) < 2:
            keep.append(tok)
        else:
            break
    return " ".join(keep)


def system_of(paths: list[Path]) -> Path:
    """Thư mục hệ thống = cha chung gần nhất của các file _VA.xlsx."""
    parents = [p.resolve().parent for p in paths]
    if not parents:
        return Path(".")
    common = parents[0]
    for p in parents[1:]:
        while common not in p.parents and common != p:
            common = common.parent
    return common


def find_vi_json(paths: list[Path], system_dir: str | Path | None = None) -> Path | None:
    """Tìm va_groups_vi.json ở thư mục hệ thống hoặc 1–2 cấp cha."""
    bases = [Path(system_dir)] if system_dir else []
    if paths:
        bases.append(system_of(paths))
    for base in bases:
        for cand in (base, base.parent, base.parent.parent):
            f = cand / "va_groups_vi.json"
            if f.exists():
                return f
    return None
