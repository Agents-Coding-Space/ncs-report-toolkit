"""Đọc file Checklist (mọi sheet có 'Mã kiểm tra' hoặc 'CIS ID') → tiêu chí theo họ HĐH.

Không hardcode tên sheet / mã: họ HĐH suy ra từ tên sheet + dòng tiêu đề + header,
mã kiểm tra lấy nguyên văn (TCVN/nội bộ) và CIS ID đọc thành danh sách (1-nhiều).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

# Mã kiểm tra: WIN-AUTH-01 / LNX-AUTH-01 / MC-01 / TBM-02 / NET-FW-01 …
CODE_RE = re.compile(r"^([A-Z]{2,6}-[A-Z0-9]+-\d+)$")
CIS_ID_RE = re.compile(r"\b(\d+(?:\.\d+)+)\b")
GROUP_RE = re.compile(r"^[IVX]+\.\s")

HEADER_MAP = {
    "STT": "stt",
    "Mã kiểm tra": "code",
    "Nhóm": "group",
    "Hạng mục kiểm tra": "title",
    "Tiêu chí đạt (khuyến nghị)": "criteria",
    "Giá trị theo CS KH": "customer_value",
    "Lệnh / phương pháp kiểm tra": "method",
    "Căn cứ TCVN 11930:2017": "tcvn",
    "Tham chiếu CIS": "cis",
    "CIS ID": "cis_id",
    "Cấp độ CIS": "cis_level",
    "Hình thức": "form",
    "Policy_Key": "policy_key",
    "Tech_Key": "tech_key",
    "Trạng thái Mapping": "map_status",
    "Cấp độ từ": "cap_do",
    "Mức độ rủi ro": "risk",
    "Phạm vi": "scope",
    "Kết quả thực tế / hiện trạng": "actual",
    "Đánh giá": "verdict",
    "Bằng chứng": "evidence",
    "Khuyến nghị khắc phục": "recommend",
    "Ghi chú": "note",
}

# Từ khoá suy ra họ HĐH — chỉ tên họ, không phiên bản
FAMILY_WORDS = (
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


@dataclass
class Criterion:
    code: str = ""
    stt: str = ""
    group: str = ""
    title: str = ""
    criteria: str = ""
    customer_value: str = ""
    method: str = ""
    tcvn: str = ""
    cis: str = ""
    cis_id: str = ""
    cis_level: str = ""
    form: str = ""
    policy_key: str = ""
    tech_key: str = ""
    map_status: str = ""
    cap_do: str = ""
    risk: str = ""
    scope: str = ""
    recommend: str = ""
    note: str = ""
    os_family: str = ""
    sheet: str = ""

    @property
    def cis_ids(self) -> list[str]:
        """Danh sách CIS ID (1 tiêu chí ↔ nhiều CIS ID)."""
        out: list[str] = []
        for src in (self.cis_id, self.cis):
            for tok in re.split(r"[\n;,\s]+", str(src or "")):
                tok = tok.strip().strip("()")
                if tok and CIS_ID_RE.fullmatch(tok) and tok not in out:
                    out.append(tok)
        if CIS_ID_RE.fullmatch(self.code) and self.code not in out:
            out.append(self.code)
        return out

    @property
    def is_manual(self) -> bool:
        return str(self.form or "").strip().lower().startswith("manual")


@dataclass
class Checklist:
    by_os: dict[str, list[Criterion]] = field(default_factory=dict)
    groups: dict[str, list[str]] = field(default_factory=dict)
    order: dict[str, list[str]] = field(default_factory=dict)      # thứ tự nhóm ngắn
    labels: dict[str, dict[str, str]] = field(default_factory=dict)  # nhóm ngắn → tiêu đề La Mã
    meta: dict = field(default_factory=dict)
    sheets: dict[str, str] = field(default_factory=dict)            # sheet → họ HĐH

    def criteria(self, os_family: str) -> list[Criterion]:
        return self.by_os.get(os_family, [])

    def families(self) -> list[str]:
        return [f for f in self.by_os if self.by_os[f]]

    def index(self, os_family: str) -> dict[str, Criterion]:
        return {c.code: c for c in self.criteria(os_family) if c.code}

    def cis_index(self, os_family: str) -> dict[str, list[Criterion]]:
        """CIS ID → các tiêu chí (1 CIS ID có thể phục vụ nhiều tiêu chí)."""
        out: dict[str, list[Criterion]] = {}
        for c in self.criteria(os_family):
            for cid in c.cis_ids:
                out.setdefault(cid, []).append(c)
        return out

    def group_order(self, os_family: str) -> list[str]:
        """Thứ tự nhóm theo checklist gốc (không phải alphabet)."""
        return self.order.get(os_family) or []

    def group_label(self, os_family: str, group: str) -> str:
        return (self.labels.get(os_family) or {}).get(group, group)


def _norm(s) -> str:
    return str(s or "").strip()


def detect_family(*texts: str) -> str:
    """Suy ra họ HĐH/thiết bị từ tên sheet + tiêu đề + header (chỉ từ khoá chung)."""
    blob = " ".join(_norm(t).lower() for t in texts if t)
    if not blob:
        return "OTHER"
    for fam, words in FAMILY_WORDS:
        if any(w in blob for w in words):
            return fam
    return "OTHER"


def _find_header(ws) -> tuple[int, dict[str, int], list[str]]:
    """Tìm dòng header đầu tiên có 'Mã kiểm tra' hoặc 'CIS ID'."""
    for r in range(1, min(ws.max_row, 30) + 1):
        vals = [_norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if "Mã kiểm tra" in vals or "CIS ID" in vals:
            colmap = {}
            for i, v in enumerate(vals, 1):
                key = HEADER_MAP.get(v)
                if key and key not in colmap:
                    colmap[key] = i
            return r, colmap, vals
    return 0, {}, []


def _title_text(ws, hdr_row: int) -> str:
    """Tiêu đề sheet (các dòng trên header) — dùng để suy ra họ HĐH."""
    parts = []
    for r in range(1, hdr_row or 1):
        for c in range(1, min(ws.max_column, 8) + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip():
                parts.append(v.strip())
    return " ".join(parts)


def load(path: str | Path) -> Checklist:
    wb = load_workbook(str(path), data_only=True)
    ck = Checklist()

    if "Thông tin chung" in wb.sheetnames:
        ws = wb["Thông tin chung"]
        for r in range(1, ws.max_row + 1):
            k = ws.cell(r, 2).value
            v = ws.cell(r, 3).value
            if isinstance(k, str) and k.strip() and v not in (None, ""):
                ck.meta[k.strip()] = str(v).strip()

    for sheet in wb.sheetnames:
        if sheet.startswith("_"):
            continue                     # sheet phụ (_CIS_Catalog, _CVSS…) không phải checklist
        ws = wb[sheet]
        hdr_row, colmap, headers = _find_header(ws)
        if not colmap or ("code" not in colmap and "cis_id" not in colmap):
            continue
        fam = detect_family(sheet, _title_text(ws, hdr_row), " ".join(headers))
        items: list[Criterion] = []
        groups: list[str] = []
        cur_group = ""
        for r in range(hdr_row + 1, ws.max_row + 1):
            raw_code = ws.cell(r, colmap["code"]).value if "code" in colmap else None
            raw_cis = ws.cell(r, colmap["cis_id"]).value if "cis_id" in colmap else None
            code = _norm(raw_code)
            cis_first = ""
            if raw_cis:
                m = CIS_ID_RE.search(str(raw_cis))
                cis_first = m.group(1) if m else ""
            if not (CODE_RE.match(code) or CIS_ID_RE.fullmatch(code) or cis_first):
                txt = _norm(ws.cell(r, 1).value) or _norm(raw_code)
                if GROUP_RE.match(txt):
                    cur_group = txt
                    if cur_group not in groups:
                        groups.append(cur_group)
                continue
            c = Criterion(code=code, os_family=fam, sheet=sheet)
            for key, col in colmap.items():
                if key == "code":
                    continue
                v = ws.cell(r, col).value
                if v is None:
                    continue
                setattr(c, key, v if isinstance(v, (int, float)) else _norm(v))
            if not c.code:
                c.code = c.cis_ids[0] if c.cis_ids else ""
            if not c.group:
                c.group = cur_group
            items.append(c)
        if not items:
            continue
        ck.by_os.setdefault(fam, []).extend(items)
        ck.groups.setdefault(fam, []).extend(g for g in groups if g not in ck.groups.get(fam, []))
        ck.sheets[sheet] = fam

    for fam, items in ck.by_os.items():
        seen: list[str] = []
        for c in items:
            if c.group and c.group not in seen:
                seen.append(c.group)
        ck.order[fam] = seen
        gl = ck.groups.get(fam) or []
        ck.labels[fam] = {g: (gl[i] if i < len(gl) else g) for i, g in enumerate(seen)}
    return ck
