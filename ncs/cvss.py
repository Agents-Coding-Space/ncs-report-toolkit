"""CVSS v3.1 — tách vector thành từng metric, tính lại Base Score.

`VERSION` được `ncs.config.apply()` gán từ `risk.cvss_version` trong
Assets/config/ncs_config.json:
  · "3.1" (mặc định) — công thức Impact chuẩn v3.1:
        S:C → 7.52*(ISC-0.029) - 3.25*(ISC*0.9731 - 0.02)^13
  · "3.0" — công thức cũ (7.52*(ISC-0.029) - 3.25*(ISC-0.02)^15), khớp tuyệt đối
    với điểm Base Score mà Nessus báo cho vector `CVSS:3.0/...`.
"""
from __future__ import annotations

import math

VERSION = "3.1"

# giá trị hợp lệ cho dropdown trong Excel
VALUES = {
    "AV": ["N", "A", "L", "P"],
    "AC": ["L", "H"],
    "PR": ["N", "L", "H"],
    "UI": ["N", "R"],
    "S": ["U", "C"],
    "C": ["H", "L", "N"],
    "I": ["H", "L", "N"],
    "A": ["H", "L", "N"],
}
ORDER = ["AV", "AC", "PR", "UI", "S", "C", "I", "A"]

_W = {
    "AV": {"N": 0.85, "A": 0.62, "L": 0.55, "P": 0.2},
    "AC": {"L": 0.77, "H": 0.44},
    "UI": {"N": 0.85, "R": 0.62},
    "CIA": {"H": 0.56, "L": 0.22, "N": 0.0},
}


def parse(vector: str) -> dict:
    """'CVSS:3.0/AV:N/AC:L/...' → {'AV':'N', ...}. Thiếu khoá → ''."""
    raw = {}
    for part in (vector or "").split("/"):
        if ":" in part:
            k, v = part.split(":", 1)
            raw[k.strip().upper()] = v.strip()
    return {k: raw.get(k, "") for k in ORDER}


def build(parts: dict, prefix: str = "CVSS:3.0") -> str:
    """dict metric → chuỗi vector (bỏ metric rỗng)."""
    body = "/".join(f"{k}:{parts[k]}" for k in ORDER if parts.get(k))
    return f"{prefix}/{body}" if body else ""


def valid(parts: dict) -> bool:
    return all(parts.get(k) in VALUES[k] for k in ORDER)


def impact_of(iss: float, scope: str, version: str | None = None) -> float:
    """Impact sub-score theo `version` (mặc định `VERSION` đang cấu hình)."""
    if scope != "C":
        return 6.42 * iss
    ver = version or VERSION
    if ver == "3.0":
        return 7.52 * (iss - 0.029) - 3.25 * (iss - 0.02) ** 15
    return 7.52 * (iss - 0.029) - 3.25 * (iss * 0.9731 - 0.02) ** 13


def version_of(vector: str) -> str:
    """Phiên bản CVSS ghi trong vector ('3.1' / '3.0'); không rõ → VERSION."""
    v = (vector or "").upper()
    if "CVSS:3.1" in v:
        return "3.1"
    if "CVSS:3.0" in v:
        return "3.0"
    return VERSION


def base_score(parts: dict, version: str | None = None) -> float | None:
    """CVSS v3.x Base Score; None nếu thiếu/sai metric."""
    if not valid(parts):
        return None
    s = parts["S"]
    pr = parts["PR"]
    if pr == "N":
        prf = 0.85
    elif s == "C":
        prf = 0.68 if pr == "L" else 0.50
    else:
        prf = 0.62 if pr == "L" else 0.27
    cia = _W["CIA"]
    iss = 1 - (1 - cia[parts["C"]]) * (1 - cia[parts["I"]]) * (1 - cia[parts["A"]])
    if iss <= 0:
        return 0.0
    impact = impact_of(iss, s, version)
    if impact <= 0:
        return 0.0
    expl = 8.22 * _W["AV"][parts["AV"]] * _W["AC"][parts["AC"]] * prf * _W["UI"][parts["UI"]]
    raw = min(1.08 * (impact + expl), 10) if s == "C" else min(impact + expl, 10)
    return math.ceil(raw * 10) / 10


def score_of(vector: str) -> float | None:
    """Điểm từ chuỗi vector — tự chọn công thức đúng phiên bản ghi trong vector."""
    return base_score(parse(vector), version_of(vector))
