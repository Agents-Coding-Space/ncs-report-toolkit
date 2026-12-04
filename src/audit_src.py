"""Đọc nguồn CIS: file `.audit` (Nessus audit), `.nessus` (compliance item) và Excel CIS.

Mục đích: dựng **Catalog** các CIS ID của đúng đời OS dự án, kèm 2 khoá bất biến
để so khớp chéo phiên bản:

  · `policy_key` — cụm chính sách trong dấu nháy đơn đầu tiên của tiêu đề
    (`'Enforce password history'`) hoặc phần sau `Ensure ...`, đã chuẩn hoá.
  · `tech_key`   — tập token kỹ thuật bất biến (`reg_item`, `audit_policy_subcategory`,
    `right_type`, `password_policy`, tham số sshd/sysctl/pam, Registry key…).

Không phụ thuộc tên file: mọi thứ đọc từ nội dung. Không hardcode danh sách OS.
"""
from __future__ import annotations

import re
import unicodedata
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

CM = "{http://www.nessus.org/cm}"

# ---------------------------------------------------------------- regex
CIS_ID_RE = re.compile(r"^(\d+(?:\.\d+)+)\s*(?:\(([^)]*)\))?\s*(.*)$")
TCVN_ID_RE = re.compile(r"^([A-Z]{2,6}-[A-Z0-9]+-\d+)\s*(?:\(([^)]*)\))?\s*(.*)$")
STIG_ID_RE = re.compile(r"^((?:V|SV)-\d+)\s*(?:\(([^)]*)\))?\s*(.*)$")
LEVEL_RE = re.compile(r"\b(L1|L2|BL|NG|CAT\s*I{1,3})\b", re.I)
UUID_RE = re.compile(r"^[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}$", re.I)

# Dòng nhiễu / preamble / condition — không phải tiêu chí
PREAMBLE_RE = re.compile(
    r"(\.audit\s+from\s+CIS|\.audit\s*[-–]\s*Checklist|"
    r"\bis installed\s*$|^Check if server is\b|^Server is Domain Controller|"
    r"^Check distribution release|^Check if\b)",
    re.I,
)

# Token kỹ thuật: định danh >= 4 ký tự (CamelCase / snake_case / sysctl path)
TOKEN_RE = re.compile(r"[A-Za-z][A-Za-z0-9_]*(?:\.[A-Za-z0-9_]+)*")
QUOTED_RE = re.compile(r"'([^']{3,120})'")

# Token quá phổ biến → không dùng để so khớp
TOKEN_STOP = {
    "ensure", "this", "that", "with", "from", "have", "been", "will", "must",
    "should", "which", "there", "their", "when", "what", "were", "into", "than",
    "then", "them", "also", "only", "more", "less", "least", "most", "such",
    "each", "other", "some", "than", "these", "those", "user", "users", "group",
    "groups", "value", "values", "setting", "settings", "policy", "policies",
    "config", "configuration", "configure", "configured", "system", "systems",
    "server", "servers", "service", "services", "default", "defaults", "local",
    "domain", "computer", "computers", "windows", "linux", "ubuntu", "server",
    "account", "accounts", "password", "passwords", "security", "secure",
    "enabled", "disabled", "enable", "disable", "allow", "deny", "denied",
    "allowed", "required", "require", "requires", "recommended", "recommend",
    "following", "follow", "using", "used", "uses", "make", "made", "make sure",
    "check", "checks", "checking", "verify", "verifies", "result", "results",
    "output", "outputs", "command", "commands", "file", "files", "path", "paths",
    "true", "false", "none", "null", "yes", "not", "and", "the", "for", "are",
    "set", "sets", "setting", "level", "levels", "audit", "audits", "item",
    "items", "type", "types", "value", "data", "name", "names", "list", "lists",
    "root", "sudo", "grep", "awk", "echo", "print", "printf", "exit", "return",
    "then", "else", "elif", "fi", "done", "for", "while", "case", "esac",
    "bin", "bash", "sh", "usr", "etc", "var", "tmp", "opt", "home", "proc",
    "sys", "dev", "lib", "sbin", "null", "devnull", "stderr", "stdout",
    "get", "new", "item", "object", "where", "select", "format", "table",
    "write", "host", "hosts", "port", "ports", "protocol", "address", "addresses",
    "network", "interface", "interfaces", "version", "versions", "update",
    "updates", "install", "installed", "package", "packages", "module", "modules",
    "kernel", "memory", "process", "processes", "session", "sessions", "log",
    "logs", "logging", "event", "events", "time", "times", "date", "dates",
    "days", "hours", "minutes", "seconds", "number", "count", "size", "limit",
    "limits", "maximum", "minimum", "length", "history", "change", "changes",
    "access", "permission", "permissions", "right", "rights", "privilege",
    "privileges", "token", "tokens", "member", "members", "role", "roles",
    "share", "shares", "folder", "folders", "directory", "directories",
    "registry", "key", "keys", "entry", "entries", "string", "strings",
    "dword", "qword", "binary", "multi", "regex", "expect", "cmd", "exec",
    "description", "info", "solution", "reference", "see", "also", "custom",
    "condition", "report", "check_type", "unix", "windows", "powershell",
    "shell", "script", "scripts", "run", "runs", "running", "start", "starts",
    "stop", "stops", "status", "state", "states", "active", "inactive",
    "current", "currently", "existing", "exist", "exists", "missing", "found",
    "find", "search", "match", "matches", "matching", "pattern", "patterns",
    "line", "lines", "word", "words", "char", "chars", "character", "characters",
    "digit", "digits", "letter", "letters", "upper", "lower", "case", "cases",
    "special", "complex", "complexity", "reversible", "encryption", "encrypted",
    "hash", "hashes", "salt", "salted", "store", "stored", "storage", "cache",
    "cached", "clear", "clears", "reset", "resets", "restore", "restores",
    "backup", "backups", "restore", "copy", "copies", "move", "moves",
    "delete", "deletes", "remove", "removes", "create", "creates", "created",
    "modify", "modifies", "modified", "change", "changes", "changed",
}


def _norm_token(tok: str) -> str:
    return tok.strip().lower()


def tech_tokens(text: str) -> set[str]:
    """Tập token kỹ thuật thô (chưa lọc theo độ hiếm) từ 1 đoạn văn bản.

    Token >= 4 ký tự có `_`/số (khóa cấu hình: `pass_max_days`, `pam_time`,
    `time.conf`) được giữ; từ thuần >= 5 ký tự như cũ để tránh nhiễu.
    """
    out: set[str] = set()
    for m in TOKEN_RE.finditer(text or ""):
        tok = _norm_token(m.group(0))
        if tok in TOKEN_STOP:
            continue
        short_ok = len(tok) >= 4 and ("_" in tok or "." in tok or any(ch.isdigit() for ch in tok))
        if len(tok) < 5 and not short_ok:
            continue
        out.add(tok)
    return out


def ascii_fold(text: str) -> str:
    """Bỏ dấu tiếng Việt để Policy_Key đọc được thay vì 't d i m t kh u'."""
    s = unicodedata.normalize("NFD", text or "")
    s = s.replace("đ", "d").replace("Đ", "D")
    return "".join(ch for ch in s if not unicodedata.combining(ch))


def norm_policy(text: str) -> str:
    """Chuẩn hoá cụm chính sách: bỏ (DC only)/(MS only), dấu câu, từ nhiễu."""
    s = ascii_fold(text).strip()
    m = QUOTED_RE.search(s)
    if m:
        s = m.group(1)
    else:
        s = re.sub(r"^(ensure|configure|verify|check)\s+", "", s, flags=re.I)
        s = re.sub(r"\s+is\s+set\s+to\b.*$", "", s, flags=re.I)
        s = re.sub(r"\s*\((?:dc|ms)\s*only\)", "", s, flags=re.I)
    s = s.lower()
    s = re.sub(r"\((?:dc|ms)\s*only\)", " ", s)
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def parse_id(title: str, standard: str = "") -> tuple[str, str, str]:
    """`'1.1.1 (L1) Ensure ...'` → (id, level, title_en). Hỗ trợ CIS/TCVN/STIG."""
    t = (title or "").strip()
    for rx, std in ((CIS_ID_RE, "CIS"), (TCVN_ID_RE, "TCVN"), (STIG_ID_RE, "STIG")):
        m = rx.match(t)
        if not m:
            continue
        if standard and std != standard and std == "CIS":
            continue
        cid = m.group(1)
        lvl = (m.group(2) or "").strip()
        rest = (m.group(3) or "").strip()
        if not lvl:
            lm = LEVEL_RE.search(rest)
            lvl = lm.group(1).upper() if lm else ""
        return cid, lvl, rest
    return "", "", t


# ---------------------------------------------------------------- model
@dataclass
class CisItem:
    cis_id: str = ""
    level: str = ""
    title_en: str = ""
    policy_key: str = ""
    tech_key: str = ""
    tokens: set[str] = field(default_factory=set)
    info: str = ""
    solution: str = ""
    reference: str = ""
    see_also: str = ""
    standard: str = ""
    benchmark_name: str = ""
    benchmark_version: str = ""
    source: str = ""

    @property
    def display(self) -> str:
        return f"{self.cis_id} ({self.level}) {self.title_en}".strip()


@dataclass
class Catalog:
    items: list[CisItem] = field(default_factory=list)
    by_id: dict[str, CisItem] = field(default_factory=dict)
    benchmark_name: str = ""
    benchmark_version: str = ""
    standard: str = ""
    sources: list[str] = field(default_factory=list)
    df: Counter = field(default_factory=Counter)
    strong: set[str] = field(default_factory=set)

    def add(self, item: CisItem) -> None:
        if not item.cis_id:
            return
        old = self.by_id.get(item.cis_id)
        if old is not None:
            # gộp L1 + L2 của cùng ID: giữ level thấp nhất, bổ sung token
            old.tokens |= item.tokens
            old.tech_key = "|".join(sorted(old.tokens))
            if item.level and item.level not in old.level:
                old.level = f"{old.level},{item.level}" if old.level else item.level
            old.solution = old.solution or item.solution
            old.info = old.info or item.info
            old.reference = old.reference or item.reference
            return
        item.tech_key = "|".join(sorted(item.tokens))
        if not item.policy_key:
            item.policy_key = norm_policy(item.title_en)
        self.items.append(item)
        self.by_id[item.cis_id] = item

    def finalize(self) -> "Catalog":
        """Tính document-frequency để lọc token đặc trưng (IDF)."""
        self.df = Counter()
        for it in self.items:
            for tok in it.tokens:
                self.df[tok] += 1
        n = max(1, len(self.items))
        limit = max(3, int(n * 0.03))
        self.strong = {t for t, c in self.df.items() if c <= limit}
        return self

    def strong_tokens(self, text: str) -> set[str]:
        return {t for t in tech_tokens(text) if t in self.strong}


# ---------------------------------------------------------------- .audit parser
_KEY_RE = re.compile(r"^\s*([A-Za-z_][A-Za-z0-9_]*)\s*:\s*(.*)$")
_UI_RE = {
    "display_name": re.compile(r"<display_name>(.*?)</display_name>", re.S),
    "type": re.compile(r"<type>(.*?)</type>", re.S),
    "name": re.compile(r"<name>(.*?)</name>", re.S),
    "version": re.compile(r"<version>(.*?)</version>", re.S),
}


def _unescape(v: str) -> str:
    v = v.replace('\\"', '"').replace("\\n", "\n").replace("\\t", "\t")
    return v.replace("\\\\", "\\")


def _strip_quotes(v: str) -> str:
    v = (v or "").strip()
    if len(v) >= 2 and v.startswith('"') and v.endswith('"'):
        v = v[1:-1]
    return _unescape(v)


def _closes_quote(buf: list[str]) -> bool:
    text = "".join(buf).lstrip()
    if not text.startswith('"'):
        return True
    n, i = 0, 0
    while i < len(text):
        if text[i] == "\\":
            i += 2
            continue
        if text[i] == '"':
            n += 1
        i += 1
    return n >= 2


def parse_audit_blocks(path: str | Path) -> list[dict]:
    """Đọc mọi khối field trong `.audit` → list dict thô.

    CIS 1.x/2.x đặt tiêu chí ở 3 dạng: `<custom_item>` (check trực tiếp),
    `<report>` trong `<then>` (mô tả PASSED/FAILED) và `<custom_item>` trong
    `<if><condition>` (sub-check).  Cả 3 đều có `description : "5.4.1.1 …"` nên
    phải đọc hết, nếu không catalog thiếu đúng những mục dạng điều kiện.
    """
    items: list[dict] = []
    cur: dict | None = None
    key: str | None = None
    buf: list[str] = []
    in_quote = False
    kind = ""
    in_if = False
    cond: list[dict] = []          # custom_item trong <if> gần nhất (sub-check)
    open_re = re.compile(r"^<(custom_item|report)\b[^>]*>$")
    close_re = re.compile(r"^</(custom_item|report)\s*>$")

    def flush() -> None:
        nonlocal key, buf
        if cur is not None and key:
            cur[key] = _strip_quotes("".join(buf))
        key, buf = None, []

    with open(path, encoding="utf-8", errors="replace") as fh:
        for raw in fh:
            line = raw.rstrip("\n")
            s = line.strip()
            if cur is None:
                if s.startswith("<if>"):
                    in_if, cond = True, []
                elif s.startswith("</if>"):
                    in_if = False
                elif s.startswith("</then>"):
                    cond = []
                m = open_re.match(s)
                if m:
                    cur, kind = {}, m.group(1)
                continue
            if close_re.match(s):
                flush()
                if cur:
                    if kind == "report" and cond:
                        cur["_cond"] = "\n".join(_tech_text(c) for c in cond)
                    items.append(cur)
                    if kind == "custom_item" and in_if:
                        cond.append(cur)
                cur = None
                continue
            if key is not None:
                buf.append("\n" + line)
                if in_quote:
                    if _closes_quote(buf):
                        in_quote = False
                        flush()
                else:
                    flush()
                continue
            m = _KEY_RE.match(line)
            if not m:
                continue
            key = m.group(1).lower()
            buf = [m.group(2)]
            in_quote = buf[0].lstrip().startswith('"') and not _closes_quote(buf)
            if not in_quote:
                flush()
    return items


def _read_ui_metadata(path: Path) -> dict[str, str]:
    """`ui_metadata` nằm trong comment `#<display_name>…` → đọc bằng regex."""
    try:
        head = path.read_text(encoding="utf-8", errors="replace")[:20000]
    except OSError:
        return {}
    out: dict[str, str] = {}
    for k, rx in _UI_RE.items():
        m = rx.search(head)
        if m:
            out[k] = m.group(1).strip()
    return out


def _tech_text(fields: dict) -> str:
    """Ghép các trường kỹ thuật bất biến để bóc token."""
    keys = ("reg_key", "reg_item", "audit_policy_subcategory", "right_type",
            "password_policy", "cmd", "regex", "file", "expect", "value_data",
            "description", "_cond")
    return "\n".join(fields.get(k, "") for k in keys)


def _level_from(fields: dict, filename: str) -> str:
    lvl = fields.get("level") or ""
    if lvl:
        return lvl.upper()
    ref = fields.get("reference") or ""
    m = re.search(r"LEVEL\|([A-Za-z0-9]+)", ref)
    if m:
        return m.group(1).upper()
    m = re.search(r"(?:^|[_\-])(L1|L2|NG|BL)(?:[_\-.]|$)", filename, re.I)
    return m.group(1).upper() if m else ""


def load_audit(path: str | Path, standard: str = "") -> Catalog:
    """1 file `.audit` → Catalog."""
    p = Path(path)
    ui = _read_ui_metadata(p)
    std = (standard or ui.get("type") or "").upper()
    if std not in ("CIS", "TCVN", "STIG", "MSCT", "CUSTOM"):
        std = "CIS" if "cis" in p.name.lower() else ""
    cat = Catalog(benchmark_name=ui.get("name") or ui.get("display_name", ""),
                  benchmark_version=ui.get("version", ""),
                  standard=std, sources=[str(p)])
    for fields in parse_audit_blocks(p):
        desc = (fields.get("description") or "").strip()
        if not desc or UUID_RE.match(desc) or PREAMBLE_RE.search(desc):
            continue
        cid, lvl, title = parse_id(desc, std)
        if not cid:
            continue
        item = CisItem(
            cis_id=cid, level=lvl or _level_from(fields, p.name), title_en=title,
            tokens=tech_tokens(_tech_text(fields)), info=fields.get("info", ""),
            solution=fields.get("solution", ""), reference=fields.get("reference", ""),
            see_also=fields.get("see_also", ""), standard=std,
            benchmark_name=cat.benchmark_name, benchmark_version=cat.benchmark_version,
            source=p.name,
        )
        item.policy_key = norm_policy(title) or norm_policy(desc)
        cat.add(item)
    return cat.finalize()


def load_nessus(path: str | Path) -> Catalog:
    """File `.nessus` → Catalog từ các `<cm:compliance-*>`."""
    p = Path(path)
    cat = Catalog(sources=[str(p)])
    seen: set[str] = set()
    try:
        ctx = ET.iterparse(str(p), events=("end",))
        for _, el in ctx:
            if el.tag == "ReportItem":
                name = el.find(CM + "compliance-check-name")
                if name is not None and (name.text or "").strip():
                    nm = name.text.strip()
                    bench = el.find(CM + "compliance-benchmark-name")
                    ver = el.find(CM + "compliance-benchmark-version")
                    ref = el.find(CM + "compliance-reference")
                    sol = el.find(CM + "compliance-solution")
                    inf = el.find(CM + "compliance-info")
                    if not cat.benchmark_name and bench is not None:
                        cat.benchmark_name = (bench.text or "").strip()
                    if not cat.benchmark_version and ver is not None:
                        cat.benchmark_version = (ver.text or "").strip()
                    cid, lvl, title = parse_id(nm, cat.standard)
                    if cid and cid not in seen:
                        seen.add(cid)
                        txt = "\n".join(x.text or "" for x in (ref, sol, inf) if x is not None)
                        item = CisItem(
                            cis_id=cid, level=lvl, title_en=title,
                            tokens=tech_tokens(txt + "\n" + title),
                            info=(inf.text or "") if inf is not None else "",
                            solution=(sol.text or "") if sol is not None else "",
                            reference=(ref.text or "") if ref is not None else "",
                            benchmark_name=cat.benchmark_name,
                            benchmark_version=cat.benchmark_version, source=p.name,
                        )
                        item.policy_key = norm_policy(title)
                        cat.add(item)
            el.clear()
    except ET.ParseError:
        pass
    return cat.finalize()


def load_cis_xlsx(path: str | Path) -> Catalog:
    """Excel CIS Benchmark chính chủ: cột `Recommendation #`, `Title`, `Assessment Status`."""
    from openpyxl import load_workbook

    p = Path(path)
    cat = Catalog(sources=[str(p)], standard="CIS")
    wb = load_workbook(str(p), data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            hdr_row, cols = 0, {}
            for r in range(1, min(ws.max_row or 1, 30) + 1):
                vals = [str(ws.cell(r, c).value or "").strip().lower()
                        for c in range(1, min(ws.max_column or 1, 30) + 1)]
                if any(v.startswith("recommendation") for v in vals):
                    for i, v in enumerate(vals, 1):
                        if v.startswith("recommendation"):
                            cols["id"] = i
                        elif v in ("title", "recommendation title"):
                            cols["title"] = i
                        elif "assessment status" in v or v == "status":
                            cols["status"] = i
                    hdr_row = r
                    break
            if not hdr_row or "id" not in cols:
                continue
            for r in range(hdr_row + 1, (ws.max_row or 0) + 1):
                raw = ws.cell(r, cols["id"]).value
                title = ws.cell(r, cols.get("title", cols["id"])).value
                if raw is None or title is None:
                    continue
                cid, lvl, rest = parse_id(f"{raw} {title}".strip(), "CIS")
                if not cid:
                    continue
                status = str(ws.cell(r, cols["status"]).value or "").strip()
                item = CisItem(
                    cis_id=cid, level=lvl, title_en=rest,
                    tokens=tech_tokens(f"{raw} {title}"), standard="CIS",
                    source=p.name,
                )
                item.policy_key = norm_policy(rest)
                item.info = status
                cat.add(item)
    finally:
        wb.close()
    return cat.finalize()


def load_source(path: str | Path) -> Catalog:
    """Nhận file hoặc thư mục; gộp nhiều nguồn cùng chuẩn thành 1 Catalog."""
    p = Path(path)
    files: list[Path] = []
    if p.is_dir():
        for ext in ("*.audit", "*.nessus", "*.xlsx", "*.xlsm"):
            files.extend(sorted(p.rglob(ext)))
    elif p.exists():
        files = [p]
    out = Catalog()
    for f in files:
        try:
            ext = f.suffix.lower()
            if ext == ".audit":
                sub = load_audit(f)
            elif ext == ".nessus":
                sub = load_nessus(f)
            elif ext in (".xlsx", ".xlsm"):
                sub = load_cis_xlsx(f)
            else:
                continue
        except Exception:                     # 1 file hỏng không chặn cả thư mục
            continue
        if not sub.items:
            continue
        out.benchmark_name = out.benchmark_name or sub.benchmark_name
        out.benchmark_version = out.benchmark_version or sub.benchmark_version
        out.standard = out.standard or sub.standard
        out.sources.extend(sub.sources)
        for it in sub.items:
            out.add(it)
    return out.finalize()
