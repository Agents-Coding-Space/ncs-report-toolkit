"""Đọc Assets/Checklists/Checklist_Danh_gia_Goc.xlsx → danh mục tiêu chí theo HĐH."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

CODE_RE = re.compile(r"^((?:WIN|LNX)-[A-Z]+-\d+)$")

SHEET_OS = {
    "Checklist_WindowsServer": "WIN",
    "Checklist_Ubuntu": "LNX",
    "Checklist_Linux": "LNX",
}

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
    "Cấp độ từ": "cap_do",
    "Mức độ rủi ro": "risk",
    "Phạm vi": "scope",
    "Kết quả thực tế / hiện trạng": "actual",
    "Đánh giá": "verdict",
    "Bằng chứng": "evidence",
    "Khuyến nghị khắc phục": "recommend",
    "Ghi chú": "note",
}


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
    cap_do: str = ""
    risk: str = ""
    scope: str = ""
    recommend: str = ""
    note: str = ""
    os_family: str = ""


@dataclass
class Checklist:
    by_os: dict[str, list[Criterion]] = field(default_factory=dict)
    groups: dict[str, list[str]] = field(default_factory=dict)
    order: dict[str, list[str]] = field(default_factory=dict)      # thứ tự nhóm ngắn
    labels: dict[str, dict[str, str]] = field(default_factory=dict)  # nhóm ngắn → tiêu đề La Mã
    meta: dict = field(default_factory=dict)

    def criteria(self, os_family: str) -> list[Criterion]:
        return self.by_os.get(os_family, [])

    def index(self, os_family: str) -> dict[str, Criterion]:
        return {c.code: c for c in self.criteria(os_family)}

    def group_order(self, os_family: str) -> list[str]:
        """Thứ tự nhóm theo checklist gốc (không phải alphabet)."""
        return self.order.get(os_family) or []

    def group_label(self, os_family: str, group: str) -> str:
        return (self.labels.get(os_family) or {}).get(group, group)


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

    for sheet, fam in SHEET_OS.items():
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hdr_row, colmap = _find_header(ws)
        if not colmap:
            continue
        items: list[Criterion] = []
        groups: list[str] = []
        cur_group = ""
        for r in range(hdr_row + 1, ws.max_row + 1):
            raw_code = ws.cell(r, colmap.get("code", 2)).value
            code = str(raw_code).strip() if raw_code is not None else ""
            if not CODE_RE.match(code):
                txt = ws.cell(r, 1).value or ws.cell(r, 2).value
                if isinstance(txt, str) and re.match(r"^[IVX]+\.\s", txt.strip()):
                    cur_group = txt.strip()
                    if cur_group not in groups:
                        groups.append(cur_group)
                continue
            c = Criterion(code=code, os_family=fam)
            for key, col in colmap.items():
                if key == "code":
                    continue
                v = ws.cell(r, col).value
                if v is None:
                    continue
                setattr(c, key, v if isinstance(v, (int, float)) else str(v).strip())
            if not c.group:
                c.group = cur_group
            items.append(c)
        ck.by_os[fam] = items
        ck.groups[fam] = groups
        # thứ tự nhóm ngắn theo lần xuất hiện
        seen: list[str] = []
        for c in items:
            if c.group and c.group not in seen:
                seen.append(c.group)
        ck.order[fam] = seen
        # ghép nhóm ngắn → tiêu đề La Mã theo vị trí
        ck.labels[fam] = {g: (groups[i] if i < len(groups) else g)
                          for i, g in enumerate(seen)}
    return ck


def _find_header(ws) -> tuple[int, dict[str, int]]:
    for r in range(1, min(ws.max_row, 20) + 1):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        if "Mã kiểm tra" in vals:
            colmap = {}
            for i, v in enumerate(vals, 1):
                key = HEADER_MAP.get(v)
                if key and key not in colmap:
                    colmap[key] = i
            return r, colmap
    return 0, {}
