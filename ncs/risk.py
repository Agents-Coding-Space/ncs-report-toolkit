"""Exposure + Rủi ro thực tế + Mức độ báo cáo + Ưu tiên (P1–P4).

Công thức (theo yêu cầu khách hàng):
  1. Exposure:
       AV:L / AV:P  → Thấp
       Ngược lại, tra vùng mạng thiết bị:
           DMZ / Public / Internet → Cao
           LAN / Nội bộ / Internal → Trung bình
           MGMT / Cô lập / Isolated → Thấp
       Chưa khai báo vùng → để trống (không tự đoán), ghi lý do ở cột Ghi chú
  2. Rủi ro thực tế = MATRIX[Mức CVSS][Exposure]
  3. Mức độ (báo cáo) = Rủi ro thực tế; thiếu CVSS → nhập tay.
"""
from __future__ import annotations

import re

from .theme import SEV_CRIT, SEV_HIGH, SEV_LOW, SEV_MED

# ma trận 4×3 — khớp settings.defaults.risk_matrix
RISK_MATRIX = {
    SEV_CRIT:    {"Cao": SEV_CRIT, "Trung bình": SEV_HIGH, "Thấp": SEV_HIGH},
    SEV_HIGH:    {"Cao": SEV_HIGH, "Trung bình": SEV_HIGH, "Thấp": SEV_MED},
    SEV_MED:     {"Cao": SEV_MED,  "Trung bình": SEV_MED,  "Thấp": SEV_LOW},
    SEV_LOW:     {"Cao": SEV_LOW,  "Trung bình": SEV_LOW,  "Thấp": SEV_LOW},
    "Thông tin": {"Cao": SEV_LOW,  "Trung bình": SEV_LOW,  "Thấp": SEV_LOW},
}

ZONE_MAP = {
    "dmz": "Cao", "public": "Cao", "internet": "Cao", "external": "Cao",
    "ngoài": "Cao", "công cộng": "Cao",
    "lan": "Trung bình", "nội bộ": "Trung bình", "noi bo": "Trung bình",
    "internal": "Trung bình", "intranet": "Trung bình", "server": "Trung bình",
    "mgmt": "Thấp", "management": "Thấp", "quản trị": "Thấp",
    "cô lập": "Thấp", "co lap": "Thấp", "isolated": "Thấp", "offline": "Thấp",
}

PRIO = {SEV_CRIT: "P1", SEV_HIGH: "P2", SEV_MED: "P3", SEV_LOW: "P3", "Thông tin": "P4"}


def parse_av(vector: str) -> str:
    """CVSS:3.0/AV:A/... → 'A'. Trả '' nếu không có."""
    m = re.search(r"(?:^|/)AV:([NALP])(?:/|$)", vector or "")
    return m.group(1) if m else ""


def zone_level(zone: str) -> str:
    """Vùng mạng → Exposure. Chưa/không rõ vùng → '' (để trống, không đoán)."""
    z = (zone or "").strip().lower()
    if not z:
        return ""
    for k, v in ZONE_MAP.items():
        if k in z:
            return v
    return ""


def cvss_level(score: float | None) -> str:
    if score is None:
        return ""
    if score >= 9.0:
        return SEV_CRIT
    if score >= 7.0:
        return SEV_HIGH
    if score >= 4.0:
        return SEV_MED
    if score > 0:
        return SEV_LOW
    return ""


def exposure_of(vector: str, zone: str, fallback: str = "LAN") -> tuple[str, str]:
    """Trả (exposure, lý do).

    Chưa khai báo vùng mạng → dùng `fallback` (mặc định LAN = Trung bình) và ghi rõ
    trong lý do là giá trị tạm tính, để cột Exposure/Rủi ro không bị rỗng.
    fallback="" → giữ nguyên hành vi cũ (để trống, không đoán).
    """
    av = parse_av(vector)
    if av in ("L", "P"):
        return "Thấp", f"AV:{av} (khai thác cục bộ/vật lý)"
    lvl = zone_level(zone)
    if lvl:
        return lvl, f"AV:{av or '?'} — theo vùng mạng ({zone})"
    if fallback and zone_level(fallback):
        return zone_level(fallback), (f"AV:{av or '?'} — chưa khai báo vùng mạng, "
                                      f"tạm tính theo {fallback} ({zone_level(fallback)})")
    return "", f"AV:{av or '?'} — chưa khai báo vùng mạng, cần nhập Exposure"


def risk_of(score: float | None, exposure: str) -> tuple[str, str]:
    """Trả (rủi ro thực tế, mức độ báo cáo). Rỗng khi thiếu CVSS hoặc thiếu Exposure."""
    if score is None:
        return "", "⚠ nhập tay"
    if not exposure:
        return "", ""
    lvl = cvss_level(score)
    val = RISK_MATRIX.get(lvl, {}).get(exposure, lvl)
    return val, val


def annotate(row: dict, zone: str, fallback: str = "LAN") -> dict:
    """Gắn exposure/risk/report/priority vào 1 dòng vuln (dict của nessus.dedup_vulns)."""
    score = row.get("cvss3") or row.get("cvss2")
    vector = row.get("cvss3_vector") or row.get("cvss2_vector") or ""
    exp, why = exposure_of(vector, zone, fallback)
    risk, report = risk_of(score, exp)
    row["cvss_level"] = cvss_level(score)
    row["exposure"] = exp
    row["exposure_reason"] = why
    row["risk_actual"] = risk
    row["report_level"] = report
    row["manual"] = report.startswith("⚠")
    if row["manual"]:
        row["priority"] = "—"
    elif not report:
        row["priority"] = ""
    else:
        row["priority"] = PRIO.get(report, "P4")
    return row


def zone_by_ip(hosts, zones: dict[str, str] | None = None,
               default: str = "") -> dict[str, str]:
    """Gộp zone: ưu tiên zones.json > Master (đã gắn sẵn host.zone) > default."""
    out = {}
    for h in hosts:
        z = (zones or {}).get(h.ip) or getattr(h, "zone", "") or default
        out[h.ip] = z
    return out
