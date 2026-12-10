"""Đọc dữ liệu khảo sát từ Master (nguồn chuẩn duy nhất).

  · Sheet `2. Thông tin chung`  → metadata báo cáo (khách hàng, hệ thống,
    thời gian, nhân sự, hợp đồng, người lập/soát xét/phê duyệt...).
  · Sheet `3. Danh mục tài sản`      → danh sách tài sản (IP, hostname, vai trò,
    vùng mạng, owner, Asset_ID...) dùng để map sang host trong `.nessus`.

Không bao giờ ghi vào 2 sheet này — chỉ đọc.
"""
from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

INFO_SHEET = "2. Thông tin chung"
ASSET_SHEET = "3. Danh mục tài sản"

INFO_LABEL_COL = 1
INFO_VALUE_COL = 2
INFO_FIRST = 4

ASSET_HDR_ROW = 5
ASSET_FIRST = 7
ASSET_COL = {"stt": 1, "hostname": 2, "ip": 3, "device": 4, "os": 5, "role": 6,
             "mac": 7, "env": 8, "critical": 9, "virt": 10, "vlan": 11,
             "owner": 12, "kind": 13, "std": 14, "note": 15}
ASSET_ID_COL = 16
ASSET_HEADERS = {
    "stt": ("STT",),
    "hostname": ("Tên máy chủ / Hostname",),
    "ip": ("Địa chỉ IP",),
    "device": ("Loại thiết bị",),
    "os": ("Hệ điều hành & phiên bản",),
    "role": ("Vai trò / Ứng dụng chạy trên máy",),
    "mac": ("Địa chỉ MAC",),
    "env": ("Môi trường",),
    "critical": ("Mức độ quan trọng",),
    "virt": ("Vật lý/Ảo hóa",),
    "vlan": ("Vùng mạng/VLAN",),
    "owner": ("Owner", "Đầu mối Quản trị (Owner)"),
    "kind": ("Loại đánh giá",),
    "std": ("Tiêu chuẩn đánh giá",),
    "note": ("Ghi chú",),
    "asset_id": ("Asset_ID",),
    "scan": ("Scan",),
}

# nhãn trong sheet 1 → khóa trong meta
INFO_KEYS = {
    "tên khách hàng": "customer",
    "đơn vị sử dụng hệ thống": "unit",
    "hệ thống thông tin": "system",
    "hạng mục thực hiện": "scope",
    "đối tượng đánh giá": "target",
    "đơn vị thực hiện": "vendor",
    "hình thức đánh giá": "method",
    "số hợp đồng": "contract_no",
    "ngày ký hợp đồng": "contract_date",
    "ngày bắt đầu đánh giá": "start",
    "ngày kết thúc đánh giá": "end",
    "nhân sự thực hiện": "staff",
    "đầu mối phía khách hàng": "contact",
    "căn cứ": "basis",
    "hợp đồng": "contract",
    "tiêu chuẩn chất lượng dịch vụ": "quality",
    "văn bản pháp lý": "legal",
    "kịch bản, thống nhất": "agreement",
    "tài liệu": "doc",
    "tên tài liệu": "doc_name",
    "phiên bản": "version",
    "ngày phát hành": "issued",
    "người lập": "author",
    "người soát xét": "reviewer",
    "người phê duyệt": "approver",
    "độ mật / phạm vi lưu hành": "classification",
    "công cụ": "tools",
    "rà quét lỗ hổng": "va_tool",
    "kiểm tra cấu hình": "audit_tool",
    "tiêu chuẩn": "standard",
    "benchmark áp dụng": "benchmark",
    "thang điểm": "score_scale",
    "kỹ thuật tham chiếu": "technique",
    "kết luận": "conclusion",
}

# khóa nào bắt buộc phải có để báo cáo không bị rỗng
REQUIRED = ["customer", "system", "staff", "start"]

# Tên sheet chuẩn hiện hành (Assets/Master.xlsx mới) và tên cũ — code đọc/ghi
# phải nhận cả hai để Master cũ lẫn Master mới đều chạy được; khi ghi ra file
# mới luôn chuẩn hoá về tên chuẩn hiện hành.
INFO_SHEETS = ("2. Thông tin chung", "1. Thông tin khách hàng")
ASSET_SHEETS = ("3. Danh mục tài sản", "2. Danh mục tài sản")


def find_info_sheet(wb) -> str | None:
    """Tên sheet thông tin khách hàng trong workbook (ưu tiên tên mới), hoặc None."""
    for name in INFO_SHEETS:
        if name in wb.sheetnames:
            return name
    return None


def find_asset_sheet(wb) -> str | None:
    """Tên sheet danh mục tài sản trong workbook (ưu tiên tên mới), hoặc None."""
    for name in ASSET_SHEETS:
        if name in wb.sheetnames:
            return name
    return None


def canonicalize_master_sheets(wb):
    """Đổi tên sheet khảo sát về tên chuẩn hiện hành (`INFO_SHEET`/`ASSET_SHEET`).

    Chỉ đổi khi tên chuẩn chưa tồn tại — không đụng dữ liệu. Trả về workbook.
    """
    info = find_info_sheet(wb)
    if info is not None and info != INFO_SHEET and INFO_SHEET not in wb.sheetnames:
        wb[info].title = INFO_SHEET
    asset = find_asset_sheet(wb)
    if asset is not None and asset != ASSET_SHEET and ASSET_SHEET not in wb.sheetnames:
        wb[asset].title = ASSET_SHEET
    return wb


def _clean(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "strftime"):          # datetime / date trong Excel
        try:
            return v.strftime("%d/%m/%Y")
        except Exception:
            pass
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip().replace("\n", " ")
    return "" if s in ("—", "-", "…", "") else s


def normalize_version(raw) -> str:
    """Chuẩn hoá Phiên bản → dạng `vX.Y`.

    Ô số (`1`/`1.0`/`2.0` trong Excel) → `v1.0`/`v2.0`; chuỗi bare-number
    (`"1"`, `"1.0"`) cũng vậy. Giá trị người dùng đã nhập dạng `v1.1`/`v2.0`
    giữ nguyên; chuỗi phức tạp hơn (vd `1.0.1`) hay ghi chú tự do giữ nguyên.
    """
    if raw is None or isinstance(raw, bool) or isinstance(raw, (datetime, date)):
        return ""
    if isinstance(raw, (int, float)):
        fv = float(raw)
        if fv.is_integer():
            return f"v{int(fv)}.0"
        s = ("%.10f" % fv).rstrip("0").rstrip(".")
        return f"v{s}"
    s = _clean(raw)
    if not s:
        return ""
    m = re.fullmatch(r"[vV]?(\d+)(?:\.(\d+))?", s)
    if m:
        return f"v{m.group(1)}.{m.group(2) or '0'}"
    return s


def normalize_issued(raw) -> str:
    """Chuẩn hoá Ngày phát hành → `MM/YYYY`.

    Ô kiểu date/datetime trong Excel và chuỗi `DD/MM/YYYY`/`YYYY-MM-DD`
    đều format về `MM/YYYY`; chuỗi đã đúng `MM/YYYY` giữ nguyên.
    """
    if raw is None or isinstance(raw, bool) or isinstance(raw, (int, float)):
        return ""
    if isinstance(raw, (datetime, date)):
        return f"{raw.month:02d}/{raw.year}"
    s = _clean(raw)
    if not s:
        return ""
    m = re.fullmatch(r"(\d{1,2})/(\d{4})", s)
    if m and 1 <= int(m.group(1)) <= 12:
        return f"{int(m.group(1)):02d}/{m.group(2)}"
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{int(m.group(2)):02d}/{m.group(3)}"
    m = re.fullmatch(r"(\d{4})-(\d{1,2})(?:-\d{1,2})?(?:[ T].*)?", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{int(m.group(2)):02d}/{m.group(1)}"
    m = re.fullmatch(r"(\d{1,2})-(\d{4})", s)
    if m and 1 <= int(m.group(1)) <= 12:
        return f"{int(m.group(1)):02d}/{m.group(2)}"
    return s


def read_info(master_path: str | Path) -> dict[str, str]:
    """Đọc sheet thông tin khách hàng (`2. Thông tin chung` mới / `1. Thông tin khách hàng` cũ) → dict meta."""
    p = Path(master_path)
    if not p.exists():
        return {}
    out: dict[str, str] = {}
    try:
        wb = load_workbook(str(p), data_only=True, read_only=True)
    except Exception:
        return {}
    info_name = find_info_sheet(wb)
    if info_name is None:
        wb.close()
        return {}
    ws = wb[info_name]
    for row in ws.iter_rows(min_row=INFO_FIRST, max_col=INFO_VALUE_COL, values_only=True):
        label = (str(row[0]).strip().lower() if row and row[0] else "")
        if not label:
            continue
        key = INFO_KEYS.get(label)
        if not key:
            continue
        raw = row[1] if len(row) > 1 else ""
        if key == "conclusion":
            lines = [ln.strip() for ln in str(raw or "").splitlines() if ln.strip()]
            val = "\n".join(lines)
            if val in ("—", "-", "…"):
                val = ""
        elif key == "version":
            val = normalize_version(raw)
        elif key == "issued":
            val = normalize_issued(raw)
        else:
            val = _clean(raw)
        if val:
            out[key] = val
    wb.close()
    return out


def _asset_header(value) -> str:
    text = unicodedata.normalize("NFC", _clean(value)).casefold()
    return re.sub(r"\s*/\s*", "/", " ".join(text.split()))


def read_assets(master_path: str | Path) -> list[dict]:
    """Đọc sheet `3. Danh mục tài sản` → list dòng tài sản (bỏ dòng VD / không có IP)."""
    p = Path(master_path)
    if not p.exists():
        return []
    try:
        wb = load_workbook(str(p), data_only=True, read_only=True)
    except Exception:
        return []
    asset_name = find_asset_sheet(wb)
    if asset_name is None:
        wb.close()
        return []
    try:
        ws = wb[asset_name]
        with_headers = ws.iter_rows(min_row=ASSET_HDR_ROW, max_row=ASSET_HDR_ROW,
                                    values_only=True)
        positions = {}
        try:
            for col, label in enumerate(next(with_headers, ()), start=1):
                positions.setdefault(_asset_header(label), col)
        finally:
            with_headers.close()

        defaults = {**ASSET_COL, "asset_id": ASSET_ID_COL, "scan": ASSET_ID_COL + 1}
        columns: dict[str, int] = {}
        for key, aliases in ASSET_HEADERS.items():
            for label in aliases:
                col = positions.get(_asset_header(label))
                if col is not None:
                    columns[key] = col
                    break

        # Không đọc nhầm dữ liệu của cột đã được nhận diện theo tiêu đề.
        claimed = set(columns.values())
        for key, col in defaults.items():
            if col not in claimed:
                columns.setdefault(key, col)

        out: list[dict] = []
        for idx, row in enumerate(ws.iter_rows(min_row=ASSET_FIRST,
                                              max_col=max(columns.values()),
                                              values_only=True), start=ASSET_FIRST):
            rec = {key: _clean(row[columns[key] - 1]) if key in columns else ""
                   for key in defaults}
            if rec["ip"] and rec["stt"].casefold() not in ("vd", "ví dụ", "vi du"):
                out.append({"row": idx, **rec})
        return out
    finally:
        wb.close()


# ---------------------------------------------------------------- matching
DOMAIN_RE = None


def norm_name(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"\.(local|corp|lan|internal|vn|com)$", "", s)
    return re.sub(r"\s+", "", s)


def match(hosts, assets: list[dict]) -> dict:
    """Ghép host .nessus ↔ dòng trong Danh mục tài sản.

    Chuỗi ưu tiên: Asset_ID (nếu host đã gắn) → IP → Hostname (đã chuẩn hóa).
    Trả về {"by_ip": {ip: rec}, "matched": [...], "missing": [...],
            "unmatched": [...], "by_name": {...}}
    """
    by_ip = {a["ip"]: a for a in assets if a.get("ip")}
    by_name = {norm_name(a.get("hostname", "")): a for a in assets if a.get("hostname")}

    found_ips = [h.ip for h in hosts]
    matched, unmatched = [], []
    used_rows = set()
    for h in hosts:
        rec = by_ip.get(h.ip)
        if rec is None:
            rec = by_name.get(norm_name(h.label))
        if rec is not None:
            matched.append(h.ip)
            used_rows.add(rec["row"])
        else:
            unmatched.append(h.ip)

    missing = [a["ip"] for a in assets if a.get("ip") and a["row"] not in used_rows]
    return {"by_ip": by_ip, "by_name": by_name, "matched": matched,
            "missing": missing, "unmatched": unmatched,
            "declared": len(assets), "found": len(found_ips)}


def apply_assets(hosts, assets: list[dict]) -> dict:
    """Gắn thông tin khảo sát (vai trò, owner, vùng mạng, Asset_ID) vào host."""
    res = match(hosts, assets)
    by_ip, by_name = res["by_ip"], res["by_name"]
    for h in hosts:
        rec = by_ip.get(h.ip) or by_name.get(norm_name(h.label))
        if not rec:
            continue
        h.asset_id = (rec.get("asset_id")
                      or f"M{rec['row'] - ASSET_FIRST + 1:02d}")
        h.role = rec.get("role", "")
        h.owner = rec.get("owner", "")
        h.vlan = rec.get("vlan", "")
        h.device = rec.get("device", "")
        h.critical = rec.get("critical", "")
        h.env = rec.get("env", "")
        h.virt = rec.get("virt", "")
        h.note = rec.get("note", "")
        if h.vlan and not h.zone:
            h.zone = h.vlan
    return res
