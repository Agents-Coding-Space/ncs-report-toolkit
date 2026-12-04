"""Đặt tên thư mục / file theo từng máy: `<Hostname>-<IP>`.

Chỉ dùng cho output — không ảnh hưởng dữ liệu. Ký tự cấm của Windows
(`\\ / : * ? " < > |`) bị thay bằng `_`; nếu không có hostname hoặc hostname
trùng IP thì chỉ dùng IP.
"""
from __future__ import annotations

import re

_BAD = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def sanitize(text: str, fallback: str = "") -> str:
    """Bỏ ký tự cấm, gộp khoảng trắng, cắt 80 ký tự."""
    s = _BAD.sub("_", str(text or "").strip())
    s = re.sub(r"\s+", " ", s).strip(" ._")
    return s[:80] or fallback


def host_dir(host) -> str:
    """`<Hostname>-<IP>`; hostname rỗng/trùng IP → `<IP>`."""
    ip = sanitize(getattr(host, "ip", ""), "unknown")
    name = sanitize(getattr(host, "label", "") or "")
    if not name or name == ip:
        return ip
    return f"{name}-{ip}"


def host_file(host, suffix: str) -> str:
    """`<Hostname>-<IP>_VA.xlsx` / `_Audit.xlsx`."""
    return f"{host_dir(host)}_{suffix}"
