#!/usr/bin/env python3
"""Bóc tiêu chí từ file `.audit` (Nessus/Tenable) → JSON catalog chuẩn.

Lọc sạch preamble, UUID, block điều kiện (`<if>`/`<then>`) và các item không có
mã tiêu chí. Giữ nguyên văn `title_en`, `info`, `solution`, `reference` — KHÔNG
dịch, KHÔNG suy diễn.

Ví dụ
-----
    # 1 nhóm tiêu chí (1 target)
    python scripts/extract_audit.py \
        --audit assets/audits/CIS_Windows/CIS_..._L1_MS.audit \
        --sheet Checklist_Win2022_MS --os "Windows Server 2022" --role MS \
        --out catalog.json

    # gộp nhiều file L1+L2 vào cùng 1 target
    python scripts/extract_audit.py --audit L1_MS.audit --audit L2_MS.audit \
        --sheet Checklist_Win2022_MS --os "Windows Server 2022" --role MS \
        --out catalog.json

    # thêm target thứ 2 vào catalog đã có
    python scripts/extract_audit.py --audit ubuntu_L1.audit \
        --sheet Checklist_Ubuntu24 --os "Ubuntu 24.04" --role Server \
        --out catalog.json --merge

    # đặt tên nhóm theo mục lục PDF đã bóc
    python scripts/extract_audit.py ... --sections sections_ubuntu24.json

    # học tên nhóm từ checklist cũ (mã → Nhóm)
    python scripts/extract_audit.py ... --from-checklist Assets/Checklists/Checklist_Danh_gia_Goc.xlsx
"""
from __future__ import annotations

import argparse
import re
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

import _common as C

# ---------------------------------------------------------------- hằng số parser
KEY_RE = re.compile(r"^\s*([A-Za-z_][A-Za-z0-9_]*)\s*:\s*(.*)$")
UI_RE = {
    "display_name": re.compile(r"<display_name>(.*?)</display_name>", re.S),
    "type": re.compile(r"<type>(.*?)</type>", re.S),
    "name": re.compile(r"<name>(.*?)</name>", re.S),
    "version": re.compile(r"<version>(.*?)</version>", re.S),
    "profile": re.compile(r"<profile>(.*?)</profile>", re.S),
    "link": re.compile(r"<link>(.*?)</link>", re.S),
}
COND_KEYS = {"_cond", "system", "type", "description", "cmd", "expect", "regex",
             "file", "value_type", "value_data", "reg_key", "reg_item", "check_type",
             "wmi_namespace", "wmi_request", "wmi_attribute", "wmi_key",
             "audit_policy_subcategory", "right_type", "password_policy",
             "dont_echo_cmd", "show_output", "see_also", "solution", "info",
             "reference", "level", "group_policy"}
NOISE_DESC = re.compile(
    r"(^Check if server is\b|^Server is Domain Controller|"
    r"^Check distribution release|^Check if\b|^This document implements\b|"
    r"^Windows Server \d{4} is installed|^Ubuntu \d)",
    re.I,
)

# Trường dùng để dựng "Lệnh / phương pháp kiểm tra"
METHOD_FIELDS = (
    ("cmd", "CMD"),
    ("reg_key", "REG"),
    ("file", "FILE"),
    ("audit_policy_subcategory", "AUDIT"),
    ("right_type", "RIGHT"),
    ("password_policy", "PWD"),
    ("wmi_request", "WMI"),
    ("banner", "BANNER"),
)

RECOMMENDED_RE = re.compile(
    r"recommended state for this setting is\s*[:\-]?\s*(.+?)(?:\n\s*\n|$)", re.I | re.S)
LEVEL_MAP = (
    (re.compile(r"^1", re.I), "L1"),
    (re.compile(r"^2", re.I), "L2"),
    (re.compile(r"^NG", re.I), "NG"),
    (re.compile(r"^BL", re.I), "BL"),
    (re.compile(r"^CAT\s*I{1,3}$", re.I), None),   # giữ nguyên
)


# ================================================================ .audit parser
def _unescape(v: str) -> str:
    return (v.replace('\\"', '"').replace("\\n", "\n").replace("\\t", "\t")
             .replace("\\\\", "\\"))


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


def parse_blocks(path: Path) -> list[dict]:
    """Đọc mọi `<custom_item>` → list dict field thô (giữ nguyên văn)."""
    items: list[dict] = []
    cur: dict | None = None
    key: str | None = None
    buf: list[str] = []
    in_quote = False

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
                if s.startswith("<custom_item>"):
                    cur = {}
                continue
            if s.startswith("</custom_item>"):
                flush()
                items.append(cur)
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
            m = KEY_RE.match(line)
            if not m:
                continue
            key = m.group(1).lower()
            buf = [m.group(2)]
            in_quote = buf[0].lstrip().startswith('"') and not _closes_quote(buf)
            if not in_quote:
                flush()
    return items


def read_variables(path: Path) -> dict[str, str]:
    """Đọc `<variables>` → {NAME: default} để thay `@NAME@` trong `value_data`."""
    try:
        head = path.read_text(encoding="utf-8", errors="replace")[:60000]
    except OSError:
        return {}
    out: dict[str, str] = {}
    for m in re.finditer(r"<variable>(.*?)</variable>", head, re.S):
        block = m.group(1)
        name = re.search(r"<name>(.*?)</name>", block, re.S)
        default = re.search(r"<default>(.*?)</default>", block, re.S)
        if name and default:
            out[C.norm_space(name.group(1))] = C.norm_space(default.group(1))
    return out


def read_ui(path: Path) -> dict[str, str]:
    try:
        head = path.read_text(encoding="utf-8", errors="replace")[:30000]
    except OSError:
        return {}
    out: dict[str, str] = {}
    for k, rx in UI_RE.items():
        m = rx.search(head)
        if m:
            out[k] = C.norm_space(m.group(1))
    return out


# ================================================================ chuẩn hoá
def norm_level(raw: str, fields: dict, filename: str) -> str:
    """Chuẩn hoá cấp độ về L1/L2/NG/BL/CAT I..III. Không đoán khi không có nguồn."""
    for src in (raw, fields.get("level", ""), fields.get("reference", ""), filename):
        if not src:
            continue
        m = re.search(r"LEVEL\|([A-Za-z0-9]+)", src)
        if m:
            src = m.group(1)
        s = C.norm_space(src)
        if not s:
            continue
        for rx, mapped in LEVEL_MAP:
            if rx.search(s):
                return mapped or s.upper()
        m = re.search(r"(?:^|[_\-.])(L1|L2|NG|BL)(?:[_\-.]|$)", s, re.I)
        if m:
            return m.group(1).upper()
        m = re.search(r"CAT\s*(I{1,3})\b", s, re.I)
        if m:
            return f"CAT {m.group(1).upper()}"
    return ""


def parse_id(desc: str, standard: str) -> tuple[str, str, str]:
    """`'1.1.1 (L1) Ensure …'` → (id, level_raw, title)."""
    t = C.norm_space(desc)
    if not t:
        return "", "", ""
    m = re.match(r"^(\d+(?:\.\d+)+)\s*(?:\(([^)]*)\))?\s*(.*)$", t)
    if m and standard in ("CIS", ""):
        return m.group(1), (m.group(2) or "").strip(), m.group(3).strip()
    m = re.match(r"^([A-Z]{2,6}-[A-Z0-9]+-\d+)\s*(?:\(([^)]*)\))?\s*(.*)$", t)
    if m:
        return m.group(1), (m.group(2) or "").strip(), m.group(3).strip()
    m = re.match(r"^((?:V|SV)-\d+)\s*(?:\(([^)]*)\))?\s*(.*)$", t)
    if m:
        return m.group(1), (m.group(2) or "").strip(), m.group(3).strip()
    return "", "", t


def build_method(fields: dict) -> str:
    """Dựng cột 'Lệnh / phương pháp kiểm tra' từ các trường kỹ thuật có thật."""
    parts: list[str] = []
    cmd = (fields.get("cmd") or "").strip()
    if cmd:
        parts.append(cmd)
    if fields.get("reg_key") or fields.get("reg_item"):
        reg = "\\".join(x for x in (fields.get("reg_key", "").rstrip("\\"),
                                    fields.get("reg_item", "")) if x)
        val = fields.get("value_data", "")
        parts.append(f"Registry: {reg}" + (f" = {val}" if val else ""))
    if fields.get("file"):
        f = fields["file"]
        if fields.get("regex"):
            f += f"  (regex: {fields['regex']})"
        parts.append(f"File: {f}")
    if fields.get("audit_policy_subcategory"):
        parts.append(f"Audit Policy: {fields['audit_policy_subcategory']}")
    if fields.get("right_type"):
        parts.append(f"User Right: {fields['right_type']}")
    if fields.get("password_policy"):
        parts.append(f"Password Policy: {fields['password_policy']}")
    if fields.get("wmi_request"):
        parts.append(f"WMI: {fields['wmi_request']}")
    if fields.get("banner"):
        parts.append(f"Banner: {fields['banner']}")
    seen: list[str] = []
    for p in parts:
        p = p.strip()
        if p and p not in seen:
            seen.append(p)
    return "\n".join(seen)


def build_criteria(fields: dict) -> str:
    """Giá trị mong đợi — chỉ lấy từ nguồn có thật trong file."""
    info = fields.get("info") or ""
    m = RECOMMENDED_RE.search(info)
    if m:
        return C.norm_space(m.group(1))[:600]
    val = C.norm_space(fields.get("value_data") or "")
    if val:
        return val[:600]
    exp = C.norm_space(fields.get("expect") or "")
    if exp and not exp.startswith("(?i)"):
        return exp[:600]
    return ""


def build_expected(fields: dict, variables: dict | None = None) -> str:
    """`Kết quả mong đợi` — giá trị/điều kiện kỹ thuật máy phải trả về.

    Ưu tiên `value_data` (đã thay biến `@VAR@` bằng default khai báo trong file),
    sau đó `expect` đã bỏ neo regex. Không suy diễn từ tiêu đề.
    """
    val = C.norm_space(fields.get("value_data") or "")
    if val:
        val = resolve_vars(val, variables)
        if val and not val.startswith("@"):
            return C.truncate(val, 300)
    exp = str(fields.get("expect") or "").strip()
    if exp:
        exp = re.sub(r"^\(\?[a-z]+\)", "", exp.strip())
        exp = exp.replace("\\s*", " ").replace("\\s+", " ")
        exp = re.sub(r"[\\^$]", "", exp)
        exp = C.norm_space(exp)
        if exp and len(exp) <= 300:
            return exp
    return ""


def resolve_vars(value: str, variables: dict | None) -> str:
    """`@PASSWORD_HISTORY@` → default khai báo trong `<variables>` của file `.audit`."""
    if not value or not variables:
        return value
    out = value
    for name, default in variables.items():
        out = out.replace(f"@{name}@", default)
    return C.norm_space(out)


def build_risk(fields: dict, standard: str) -> str:
    """TCVN: `RUI-RO|Cao` trong reference. CIS/STIG: không có → None (ô vàng)."""
    ref = fields.get("reference") or ""
    m = re.search(r"RUI-RO\|([^,\n]+)", ref)
    if m:
        val = C.norm_space(m.group(1))
        for r in C.RISKS:
            if C.norm_key(val) == C.norm_key(r):
                return r
    return ""


def build_cap_do(fields: dict, standard: str) -> str:
    """TCVN: `CAP-DO|1` → 'Cấp độ 1'."""
    ref = fields.get("reference") or ""
    m = re.search(r"CAP-DO\|([^,\n]+)", ref)
    if m:
        return f"Cấp độ {C.norm_space(m.group(1))}"
    if standard == "TCVN":
        lv = fields.get("level") or ""
        m2 = re.search(r"(\d)", lv)
        if m2:
            return f"Cấp độ {m2.group(1)}"
    return ""


def format_tcvn_ref(reference: str, cap_do: str = "") -> str:
    """`TCVN-11930|5.2.2.1,CAP-DO|1,RUI-RO|Cao` → `TCVN 11930:2017 – 5.2.2.1 (Cấp độ 1)`."""
    ref = C.norm_space(reference)
    if not ref:
        return ""
    m = re.search(r"TCVN-11930\|([^,\n]+)", ref)
    clause = C.norm_space(m.group(1)) if m else ""
    if not clause:
        return ref
    out = f"TCVN 11930:2017 – {clause}"
    return f"{out} ({cap_do})" if cap_do else out


def tcvn_basis(reference: str) -> str:
    """`TCVN-11930|5.2.2.1,CAP-DO|1` → `5.2.2.1`."""
    m = re.search(r"TCVN-11930\|([^,\n]+)", C.norm_space(reference))
    return C.norm_space(m.group(1)) if m else ""


def section_of(cis_id: str) -> str:
    """`5.4.2.1` → `5`; `LNX-AUTH-01` → `AUTH`."""
    if re.match(r"^\d", cis_id):
        return cis_id.split(".")[0]
    m = re.match(r"^[A-Z]{2,6}-([A-Z0-9]+)-\d+$", cis_id)
    return m.group(1) if m else ""


def is_noise(fields: dict) -> bool:
    desc = C.norm_space(fields.get("description") or "")
    if not desc:
        return True
    if C.UUID_RE.match(desc):
        return True
    if C.PREAMBLE_RE.search(desc) or NOISE_DESC.search(desc):
        return True
    # block điều kiện: không có mã tiêu chí
    if not re.match(r"^(\d+(?:\.\d+)+|[A-Z]{2,6}-[A-Z0-9]+-\d+|(?:V|SV)-\d+)", desc):
        return True
    return False


# ================================================================ nguồn phụ trợ
def load_sections(path: Path | None) -> dict[str, str]:
    """Mục lục PDF: {"1": "Initial Setup", "1.1": "Filesystem", ...}."""
    if not path:
        return {}
    data = C.read_json(path)
    raw = data.get("sections") or data.get("toc") or {}
    out: dict[str, str] = {}
    if isinstance(raw, dict):
        for k, v in raw.items():
            if isinstance(v, dict):
                v = v.get("title", "")
            if str(k).strip() and C.norm_space(v):
                out[str(k).strip()] = C.norm_space(v)
    elif isinstance(raw, list):
        for rec in raw:
            if isinstance(rec, dict) and rec.get("id"):
                out[str(rec["id"]).strip()] = C.norm_space(rec.get("title", ""))
    return out


def load_prefix_groups(checklist: Path | None) -> dict[str, str]:
    """Học `mã → Nhóm` từ checklist cũ: LNX-AUTH-01 → 'Xác thực & tài khoản'."""
    if not checklist or not Path(checklist).exists():
        return {}
    from openpyxl import load_workbook

    wb = load_workbook(str(checklist), data_only=True, read_only=True)
    out: dict[str, str] = {}
    try:
        for ws in wb.worksheets:
            hdr_row, cols = 0, {}
            for r in range(1, min(ws.max_row or 1, 30) + 1):
                vals = {C.norm_space(ws.cell(r, c).value): c
                        for c in range(1, min(ws.max_column or 1, 30) + 1)}
                if "Mã kiểm tra" in vals and "Nhóm" in vals:
                    hdr_row, cols = r, vals
                    break
            if not hdr_row:
                continue
            for r in range(hdr_row + 1, (ws.max_row or 0) + 1):
                code = C.norm_space(ws.cell(r, cols["Mã kiểm tra"]).value)
                grp = C.norm_space(ws.cell(r, cols["Nhóm"]).value)
                if not code or not grp:
                    continue
                m = re.match(r"^([A-Z]{2,6}-[A-Z0-9]+)-\d+$", code)
                if m and m.group(1) not in out:
                    out[m.group(1)] = grp
    finally:
        wb.close()
    return out


# ================================================================ target builder
def build_target(files: list[Path], args, sections: dict[str, str],
                 prefix_groups: dict[str, str]) -> dict:
    items: "OrderedDict[str, dict]" = OrderedDict()
    sources: list[dict] = []
    bench_name = bench_version = standard = ""
    dup = 0
    skipped = 0

    for path in files:
        ui = read_ui(path)
        variables = read_variables(path)
        std = (args.standard or ui.get("type") or "").upper()
        if std not in ("CIS", "TCVN", "STIG", "MSCT", "CUSTOM"):
            std = "CIS" if "cis" in path.name.lower() else (
                "TCVN" if "tcvn" in path.name.lower() else "CUSTOM")
        standard = standard or std
        bench_name = bench_name or ui.get("name") or ui.get("display_name", "")
        bench_version = bench_version or ui.get("version", "")

        n_file = 0
        for fields in parse_blocks(path):
            if is_noise(fields):
                skipped += 1
                continue
            cid, level_raw, title = parse_id(fields.get("description", ""), std)
            if not cid:
                skipped += 1
                continue
            level = norm_level(level_raw, fields, path.name)
            sec = section_of(cid)
            group = (args.group or sections.get(sec)
                     or prefix_groups.get(cid.rsplit("-", 1)[0])
                     or (f"Phần {sec}" if sec else "Khác"))
            info_desc, criteria = C.parse_info(fields.get("info") or "")
            recommend, impact_text = C.parse_solution(fields.get("solution") or "")
            desc_text = info_desc or C.truncate(criteria, 400)
            criteria = criteria or build_criteria(fields)
            rec = {
                # CIS: mã nguồn là CIS ID; TCVN/STIG: mã nguồn là Mã kiểm tra riêng
                "cis_id": cid if std == "CIS" else "",
                "code": cid if std != "CIS" else "",
                "level": level,
                "form": "Manual" if "manual" in C.norm_key(fields.get("type", "")) else "Automated",
                "group": C.norm_space(group),
                "title_en": title or cid,
                "title_vi": "",
                "description": desc_text,
                "impact": impact_text,
                "criteria": criteria,
                "expected": build_expected(fields, variables),
                "customer_value": "",
                "method": build_method(fields),
                "check_type": C.humanize_check_type(fields.get("type", "")),
                "recommend": recommend,
                "reference": C.norm_space(fields.get("reference") or ""),
                "risk": build_risk(fields, std),
                "cap_do": build_cap_do(fields, std),
                "policy_key": C.norm_key(title or cid),
                "tech_key": "",
                "info": C.norm_space(fields.get("info") or "")[:2000],
                "audit_type": fields.get("type", ""),
                "source": path.name,
            }
            if std == "TCVN":
                rec["tcvn_basis"] = tcvn_basis(fields.get("reference") or "")
                rec["reference"] = format_tcvn_ref(rec["reference"], rec["cap_do"])
                rec["cis_ref"] = ""
            else:
                rec["tcvn_basis"] = ""
                rec["cis_ref"] = C.cis_ref_text(cid, level)
            rec["cis_controls"] = C.extract_cis_controls(fields.get("reference", ""))
            rec["cross_ref"] = C.format_cross_ref(fields.get("reference", ""))
            rec["map_status"] = ""
            if cid in items:
                old = items[cid]
                # gộp L1 + L2 của cùng ID: giữ mức thấp nhất, bổ sung level
                lv = {x for x in (old["level"], level) if x}
                if lv:
                    old["level"] = ",".join(sorted(lv))
                old["criteria"] = old["criteria"] or rec["criteria"]
                old["recommend"] = old["recommend"] or rec["recommend"]
                old["method"] = old["method"] or rec["method"]
                old["risk"] = old["risk"] or rec["risk"]
                for extra in ("description", "impact", "expected", "check_type",
                              "tcvn_basis", "cis_ref", "cis_controls", "cross_ref",
                              "cap_do"):
                    if not old.get(extra):
                        old[extra] = rec.get(extra, "")
                dup += 1
                continue
            items[cid] = rec
            n_file += 1
        sources.append({"file": str(path), "standard": std,
                        "benchmark": ui.get("name", ""), "version": ui.get("version", ""),
                        "profile": ui.get("profile", ""), "items": n_file})

    # Tech_Key: token kỹ thuật bất biến (đồng bộ tinh thần src/audit_src.py)
    for rec in items.values():
        rec["tech_key"] = C.tech_key("\n".join((rec["method"], rec["criteria"], rec["title_en"])))

    groups = list(OrderedDict.fromkeys(r["group"] for r in items.values()))
    return {
        "id": args.id or C.ascii_slug(args.sheet, 30),
        "sheet": args.sheet,
        "os_family": C.detect_family(args.sheet, args.os, bench_name),
        "os": args.os or bench_name,
        "role": args.role or "",
        "standard": standard,
        "benchmark": bench_name,
        "benchmark_version": bench_version,
        "profile": args.profile or "",
        "groups": groups,
        "sources": sources,
        "stats": {"items": len(items), "merged_duplicates": dup, "skipped": skipped},
        "items": list(items.values()),
    }


# ================================================================ main
def main(argv: list[str] | None = None) -> int:
    C.ensure_utf8()
    p = argparse.ArgumentParser(
        description="Bóc tiêu chí từ .audit → JSON catalog chuẩn (lọc preamble/UUID).",
        epilog=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--audit", action="append", required=True, metavar="FILE",
                   help="File .audit (lặp lại được để gộp L1+L2)")
    p.add_argument("--sheet", required=True, help="Tên sheet đích, vd Checklist_Win2022_MS")
    p.add_argument("--os", default="", help="Hệ điều hành & phiên bản")
    p.add_argument("--role", default="", help="DC / MS / Server / Workstation …")
    p.add_argument("--profile", default="", help="L1 / L1+L2 / L1+L2+NG …")
    p.add_argument("--standard", default="", help="CIS | TCVN | STIG (mặc định tự dò)")
    p.add_argument("--group", default="", help="Ép 1 tên nhóm cho toàn bộ file")
    p.add_argument("--id", default="", help="ID target trong catalog (mặc định từ --sheet)")
    p.add_argument("--sections", metavar="JSON", help="Mục lục PDF (extract_cis_pdf.py)")
    p.add_argument("--from-checklist", metavar="XLSX",
                   help="Học tên nhóm theo tiền tố mã từ checklist cũ")
    p.add_argument("--out", required=True, metavar="JSON", help="File catalog đầu ra")
    p.add_argument("--merge", action="store_true",
                   help="Gộp vào catalog đã có (thay target cùng tên sheet)")
    args = p.parse_args(argv)

    files = [Path(x) for x in args.audit]
    missing = [str(f) for f in files if not f.exists()]
    if missing:
        C.err("không thấy file: " + ", ".join(missing))
        return 2
    if not C.SHEET_PREFIX in args.sheet:
        C.warn(f"tên sheet {args.sheet!r} không bắt đầu bằng '{C.SHEET_PREFIX}' "
               f"— toolkit vẫn đọc được nhưng khó phân biệt.")

    sections = load_sections(Path(args.sections) if args.sections else None)
    prefix_groups = load_prefix_groups(Path(args.from_checklist) if args.from_checklist else None)

    try:
        target = build_target(files, args, sections, prefix_groups)
    except Exception as exc:
        C.err(f"bóc .audit thất bại: {exc}")
        return 3

    if target["os_family"] == "OTHER":
        C.warn(f"không suy ra được họ HĐH từ sheet/os/benchmark "
               f"({args.sheet!r} / {args.os!r}) — toolkit sẽ bỏ qua sheet này.")
    empty_group = [r["cis_id"] for r in target["items"] if not r["group"]]
    if empty_group:
        C.warn(f"{len(empty_group)} tiêu chí không có Nhóm: {empty_group[:5]}")

    catalog = {"schema": C.SCHEMA_VERSION,
               "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
               "targets": []}
    out = Path(args.out)
    if args.merge and out.exists():
        try:
            catalog = C.load_catalog(out)
        except Exception as exc:
            C.err(f"không đọc được catalog cũ để merge: {exc}")
            return 3
        catalog["targets"] = [t for t in catalog["targets"]
                              if t.get("sheet") != target["sheet"]]
    catalog["targets"].append(target)
    catalog["generated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    C.write_json(out, catalog)

    C.hr(f"TARGET {target['sheet']}")
    C.say(f"  HĐH        : {target['os']}  (họ {target['os_family']}, vai trò {target['role'] or '?'})")
    C.say(f"  Chuẩn      : {target['standard']} · {target['benchmark']} v{target['benchmark_version']}")
    C.say(f"  Tiêu chí   : {target['stats']['items']} "
          f"(gộp trùng {target['stats']['merged_duplicates']}, bỏ nhiễu {target['stats']['skipped']})")
    C.say(f"  Nhóm       : {len(target['groups'])} → {', '.join(target['groups'][:8])}"
          + (" …" if len(target["groups"]) > 8 else ""))
    auto = sum(1 for r in target["items"] if r["form"] == "Automated")
    C.say(f"  Hình thức  : Automated {auto} · Manual {len(target['items']) - auto}")
    no_risk = sum(1 for r in target["items"] if not r["risk"])
    if no_risk:
        C.say(f"  Rủi ro     : {no_risk} tiêu chí chưa có nguồn → sẽ tô vàng (C4)")
    C.ok(f"catalog: {out}  ({len(catalog['targets'])} target)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
