"""Công cụ ẩn danh dữ liệu 2 chiều hoàn toàn offline (Mask / Restore / Check).

Bảo vệ thông tin nhạy cảm của khách hàng trước khi đưa tệp hoặc thư mục cho
AI bên ngoài / Agent CLI:
  - Seed từ Master*.xlsx, thẻ .nessus và --keywords.
  - Phát hiện thông minh IPv4, MAC, Email, Domain nội bộ/khách hàng (tránh nhầm
    CVE, KB, CVSS, CPE, mã CIS, số phiên bản phần mềm, domain kỹ thuật chuẩn).
  - Hỗ trợ: .xml, .json, .txt, .log, .md, .csv, .audit, .xlsx, .docx
    cùng tên tệp / thư mục con (mặc định loại trừ .nessus ở mask/unmask/restore;
    bật `include_nessus=True` nếu cần xử lý .nessus).
"""
from __future__ import annotations

import bisect
import functools
import hashlib
import ipaddress
import json
import os
import re
import shutil
import sys
import xml.etree.ElementTree as ET
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from typing import Callable

from docx import Document
from openpyxl import load_workbook

from . import master_input

TEXT_EXTS = {".nessus", ".xml", ".json", ".txt", ".log", ".md", ".csv", ".audit"}
SKIP_PREFIXES = ("~$",)
SKIP_EXTS_DEFAULT = frozenset({".nessus"})

PUBLIC_DOMAINS = frozenset({
    "first.org", "nvd.nist.gov", "nist.gov", "cve.mitre.org", "mitre.org",
    "tenable.com", "nessus.org", "cisecurity.org", "ubuntu.com", "canonical.com",
    "microsoft.com", "oracle.com", "redhat.com", "debian.org", "apache.org",
    "nginx.org", "openssl.org", "github.com", "githubusercontent.com",
    "example.com", "example.local", "example.org", "example.net",
    "w3.org", "schemas.openxmlformats.org", "schemas.microsoft.com",
    "purl.org", "xmlsoap.org", "localhost",
})

_DOMAIN_TLDS = (
    r"(?:gov\.vn|edu\.vn|org\.vn|com\.vn|net\.vn|vn|local|corp|internal|lan|"
    r"intra|intranet|priv|localdomain|ad|office)"
)

_IP_RE = re.compile(r"(?<![\d.])(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})(?![\d.])", re.ASCII)
_IPV6_RE = re.compile(
    r"(?<![0-9A-Fa-f:])((?:[0-9A-Fa-f]{0,4}:){2,7}[0-9A-Fa-f]{0,4})(?![0-9A-Fa-f:])",
    re.ASCII,
)
_IPV6_DOC_NET = ipaddress.IPv6Network("2001:db8::/32")
_MAC_RE = re.compile(
    r"(?<![0-9A-Fa-f:])((?:[0-9A-Fa-f]{2}[:-]){5}[0-9A-Fa-f]{2})(?![0-9A-Fa-f:])",
    re.ASCII,
)
_EMAIL_RE = re.compile(
    r"(?<![A-Za-z0-9._%+\-])([A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})(?![A-Za-z0-9.\-])",
    re.ASCII,
)
_DOMAIN_RE = re.compile(
    rf"(?<![A-Za-z0-9.\-@])([A-Za-z0-9](?:[A-Za-z0-9\-]{{0,62}}\.)+{_DOMAIN_TLDS})(?![A-Za-z0-9\-])",
    re.I | re.ASCII,
)
_UNC_RE = re.compile(r'(?<![\\A-Za-z0-9])\\\\([A-Za-z0-9._\-]{2,63})\\[^\s\\/:*?"<>|]+', re.ASCII)
_UNC_IGNORED_HOSTS = frozenset({
    "localhost", "server", "host", "hostname", "computername",
    "target", "fileserver", "dc", "domain", "example",
})
_X509_O_RE = re.compile(r'(?<![A-Za-z])O=([^,/\r\n;<>"]+)', re.ASCII)
_X509_PLACEHOLDERS = frozenset({
    "none", "n/a", "unknown", "default", "organization", "company", "example", "sample",
})
_PUBLIC_CA_ORGS = (
    "digicert", "let's encrypt", "internet security research group", "sectigo",
    "comodo", "globalsign", "entrust", "godaddy", "geotrust", "thawte",
    "verisign", "symantec", "microsoft", "google trust services", "amazon",
    "cloudflare", "zerossl", "rapidssl", "usertrust", "starfield", "baltimore",
    "quovadis", "identrust", "buypass", "certum", "actalis", "swisssign",
    "accv", "tenable", "nessus", "openssl", "canonical", "ubuntu", "red hat",
    "debian", "oracle",
)

# Ngữ cảnh ngay trước một chuỗi x.y.z.w cho thấy đó là số phiên bản chứ không phải IPv4
_VER_CTX_RE = re.compile(
    r"(?:^|[\s(\[/,:=_-])(?:"
    r"version|ver|v|build|release|rel|rev|patch|sp|"
    r"edge|chrome|chromium|firefox|safari|opera|brave|"
    r"openssl|openssh|apache|httpd|nginx|tomcat|iis|"
    r"python|java|jdk|jre|php|ruby|perl|golang|node|nodejs|dotnet|\.net|"
    r"mysql|mariadb|postgres|postgresql|mssql|oracle|mongodb|redis|"
    r"ubuntu|debian|centos|rhel|rocky|alma|windows|server|kernel|linux|"
    r"vmware|esxi|vsphere|citrix|fortios|junos|ios|ios-xe|asa|pan-os|cis|"
    r"cpe:/[ao]:[^\s/]+:[^\s/:]+|installed\s+version|fixed\s+version|"
    r"should\s+be|prior\s+to|earlier\s+than|before"
    r")[\s:/=_-]*$",
    re.I,
)

_WHITELIST_SPAN_RE = re.compile(
    r"\b(?:"
    r"CVE-\d{4}-\d{4,}\b|"
    r"CWE-\d+\b|"
    r"KB\d{5,}\b|"
    r"USN-\d{1,6}-\d{1,3}\b|"
    r"(?:RHSA|DSA|CESA|ALAS|APSB|VMSA|ELSA|SUSE-SU|GLSA|MSRC)-[A-Za-z0-9:\-]+\b|"
    r"CVSS:3\.[01]/[A-Za-z0-9:/._\-]+\b|"
    r"(?:WIN|LNX|ESXI|NET|UNIX)-[A-Z]{2,}-\d+(?!\.\d)\b|"
    r"MC-\d+\b|"
    r"cpe:/[A-Za-z0-9:._+\-~\\/%]+"
    r")",
    re.I | re.ASCII,
)

_FAKE_MARKERS_RE = re.compile(
    r"^(?:KHACH_HANG_\d+|HE_THONG_\d+|HD_\d+|NHAN_SU_\d+|OWNER_\d+|"
    r"HOST-\d+|SYS-\d+|SCAN-\d+|user\d+@example\.com|domain-\d+\.example\.local|"
    r"00:00:5E:00:[0-9A-F]{2}:[0-9A-F]{2}|"
    r"2001:db8::[0-9a-f:]+|"
    r"(?:192\.0\.2|198\.51\.100|203\.0\.113)\.\d{1,3})$",
    re.I | re.ASCII,
)
_FAKE_TOKEN_INLINE_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:KHACH_HANG_\d+|HE_THONG_\d+|HD_\d+|NHAN_SU_\d+|OWNER_\d+|"
    r"HOST-\d+|SYS-\d+|SCAN-\d+|user\d+@example\.com|domain-\d+\.example\.local)(?![A-Za-z0-9_])|"
    r"(?<![0-9A-Fa-f:])00:00:5E:00:[0-9A-Fa-f]{2}:[0-9A-Fa-f]{2}(?![0-9A-Fa-f:])|"
    r"(?<![0-9A-Fa-f:])2001:db8::[0-9A-Fa-f:]+(?![0-9A-Fa-f:])|"
    r"(?<![\d.])(?:192\.0\.2|198\.51\.100|203\.0\.113)\.(?:25[0-5]|2[0-4]\d|1?\d?\d)(?![\d.])",
    re.I | re.ASCII,
)

_IGNORED_STRINGS = frozenset({"", "—", "-", "…", "n/a", "na", "none", "null", "localhost"})
_CI_CATS = frozenset({"mac", "email", "domain", "host", "ipv6"})

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


@functools.lru_cache(maxsize=4096)
def _is_public_domain(dom: str) -> bool:
    low = dom.strip(".").lower()
    if low in PUBLIC_DOMAINS:
        return True
    return any(low.endswith("." + pub) for pub in PUBLIC_DOMAINS)


@functools.lru_cache(maxsize=4096)
def _valid_ipv4(ip_str: str) -> tuple[int, ...] | None:
    parts = ip_str.split(".")
    if len(parts) != 4:
        return None
    nums: list[int] = []
    for p in parts:
        if not p.isdigit() or (len(p) > 1 and p.startswith("0")):
            return None
        val = int(p)
        if val < 0 or val > 255:
            return None
        nums.append(val)
    return tuple(nums)


def _is_ignored_ip(octets: tuple[int, ...]) -> bool:
    a, b, c, d = octets
    if octets in ((127, 0, 0, 1), (0, 0, 0, 0)):
        return True
    if a == 127 or (a, b, c) == (255, 255, 255):
        return True
    # RFC 5737 TEST-NET-1 / 2 / 3 (dải giả của sanitizer)
    if (a, b, c) in ((192, 0, 2), (198, 51, 100), (203, 0, 113)):
        return True
    return False


def _is_cis_like(octets: tuple[int, ...]) -> bool:
    """4 cụm số nhỏ kiểu mục CIS Benchmark (vd 18.6.4.2, 2.3.4.1)."""
    a, b, c, d = octets
    return 1 <= a <= 24 and a != 10 and b <= 20 and c <= 120 and d <= 30


@functools.lru_cache(maxsize=4096)
def _parse_ipv6(ip_str: str) -> ipaddress.IPv6Address | None:
    if ":" not in ip_str or ip_str.count(":") < 2:
        return None
    if _MAC_RE.fullmatch(ip_str):
        return None
    try:
        return ipaddress.IPv6Address(ip_str)
    except ValueError:
        return None


@functools.lru_cache(maxsize=4096)
def _valid_ipv6(ip_str: str) -> ipaddress.IPv6Address | None:
    ip = _parse_ipv6(ip_str)
    if ip is None or ip.is_loopback or ip.is_unspecified or ip in _IPV6_DOC_NET:
        return None
    return ip


def _whitelist_spans(text: str) -> list[tuple[int, int]]:
    return [(m.start(), m.end()) for m in _WHITELIST_SPAN_RE.finditer(text)]


@functools.lru_cache(maxsize=2048)
def _make_span_index(text: str) -> tuple[tuple[int, ...], tuple[int, ...]]:
    starts: list[int] = []
    ends: list[int] = []
    for m in _WHITELIST_SPAN_RE.finditer(text):
        starts.append(m.start())
        ends.append(m.end())
    return tuple(starts), tuple(ends)


def _in_span_index(starts: tuple[int, ...] | list[int],
                   ends: tuple[int, ...] | list[int],
                   start: int, end: int) -> bool:
    if not starts:
        return False
    idx = bisect.bisect_right(starts, start) - 1
    return idx >= 0 and end <= ends[idx]


def _in_spans(spans: list[tuple[int, int]], start: int, end: int) -> bool:
    if not spans:
        return False
    idx = bisect.bisect_right(spans, (start, 1 << 62)) - 1
    return idx >= 0 and spans[idx][0] <= start and end <= spans[idx][1]


def _is_public_ca_org(org: str) -> bool:
    low = " ".join(org.lower().split())
    if len(low) < 4 or low in _X509_PLACEHOLDERS or low.isdigit():
        return True
    return any(ca in low for ca in _PUBLIC_CA_ORGS)


def _is_likely_ip(text: str, start: int, end: int, ip_str: str,
                  known_ips: set[str] | None = None,
                  spans: list[tuple[int, int]] | None = None,
                  span_idx: tuple[list[int], list[int]] | None = None) -> bool:
    octets = _valid_ipv4(ip_str)
    if octets is None or _is_ignored_ip(octets):
        return False
    if start > 0 and text[start - 1] in (".", "-") and start >= 2 and text[start - 2].isdigit():
        return False
    if end < len(text) and text[end] == "-" and end + 1 < len(text) and text[end + 1].isdigit():
        return False
    if span_idx is not None:
        if _in_span_index(span_idx[0], span_idx[1], start, end):
            return False
    elif spans and _in_spans(spans, start, end):
        return False
    if known_ips and ip_str in known_ips:
        return True
    before = text[max(0, start - 48):start]
    if _VER_CTX_RE.search(before):
        return False
    if _is_cis_like(octets):
        return False
    return True


def _is_private_ip(octets: tuple[int, ...]) -> bool:
    a, b, _, _ = octets
    return a == 10 or (a == 172 and 16 <= b <= 31) or (a == 192 and b == 168)


class SecretMap:
    """Bảng ánh xạ 2 chiều nhất quán 1-to-1 giữa dữ liệu thật và dữ liệu giả."""

    def __init__(self) -> None:
        self.version: int = 1
        self.counters: dict[str, int] = {}
        self.forward: dict[str, str] = {}
        self.reverse: dict[str, str] = {}
        self.categories: dict[str, str] = {}
        self._ci_forward: dict[str, str] = {}
        self._rejected: set[tuple[str, str]] = set()
        self.files: dict[str, dict] = {}

    @classmethod
    def load(cls, path: str | Path) -> "SecretMap":
        sm = cls()
        p = Path(path)
        if not p.is_file():
            return sm
        data = json.loads(p.read_text(encoding="utf-8-sig"))
        sm.version = int(data.get("version") or 1)
        sm.counters = {str(k): int(v) for k, v in (data.get("counters") or {}).items()}
        sm.forward = {str(k): str(v) for k, v in (data.get("forward") or {}).items()}
        sm.reverse = {str(k): str(v) for k, v in (data.get("reverse") or {}).items()}
        sm.categories = {str(k): str(v) for k, v in (data.get("categories") or {}).items()}
        sm.files = {
            str(k): dict(v)
            for k, v in (data.get("files") or {}).items()
            if isinstance(v, dict)
        }
        if not sm.reverse and sm.forward:
            sm.reverse = {v: k for k, v in sm.forward.items()}
        for real, _ in sm.forward.items():
            cat = sm.categories.get(real, "")
            if cat in _CI_CATS:
                sm._ci_forward.setdefault(real.casefold(), real)
        return sm

    def save(self, path: str | Path) -> Path:
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "version": self.version,
            "counters": self.counters,
            "forward": self.forward,
            "reverse": self.reverse,
            "categories": self.categories,
        }
        if self.files:
            payload["files"] = self.files
        p.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return p

    def _next_fake(self, category: str) -> str:
        pools = ("192.0.2", "198.51.100", "203.0.113")
        while True:
            n = self.counters.get(category, 0) + 1
            self.counters[category] = n
            if category == "customer":
                fake = f"KHACH_HANG_{n:02d}"
            elif category == "system":
                fake = f"HE_THONG_{n:02d}"
            elif category == "contract":
                fake = f"HD_{n:02d}"
            elif category == "staff":
                fake = f"NHAN_SU_{n:02d}"
            elif category == "owner":
                fake = f"OWNER_{n:02d}"
            elif category == "host":
                fake = f"HOST-{n:02d}"
            elif category == "project":
                fake = f"SYS-{n:02d}"
            elif category == "scan":
                fake = f"SCAN-{n:02d}"
            elif category == "ip":
                pool_idx = (n - 1) // 254
                host_oct = ((n - 1) % 254) + 1
                if pool_idx < len(pools):
                    fake = f"{pools[pool_idx]}.{host_oct}"
                else:
                    fake = f"198.18.{(pool_idx - len(pools)) % 254}.{host_oct}"
            elif category == "ipv6":
                fake = f"2001:db8::{n:x}"
            elif category == "mac":
                mid = 0x53 + ((n - 1) // 255)
                low = ((n - 1) % 255) + 1
                fake = f"00:00:5E:00:{mid:02X}:{low:02X}"
            elif category == "email":
                fake = f"user{n:02d}@example.com"
            elif category == "domain":
                fake = f"domain-{n:02d}.example.local"
            else:
                fake = f"REDACTED_{n:02d}"
            if fake not in self.reverse:
                return fake

    def _can_register(self, val: str, category: str) -> bool:
        if len(val) < 2:
            return False
        low = val.casefold()
        if low in _IGNORED_STRINGS or val.startswith("[Cần điền"):
            return False
        if _FAKE_MARKERS_RE.match(val):
            return False
        if _WHITELIST_SPAN_RE.fullmatch(val):
            return False
        if category == "domain" and _is_public_domain(val):
            return False
        if category == "email":
            dom = val.rsplit("@", 1)[-1].lower()
            if dom in ("example.com", "example.local", "example.org", "example.net"):
                return False
        if category == "mac":
            norm = val.upper().replace("-", ":")
            if norm.startswith("00:00:5E:00:") or norm in ("00:00:00:00:00:00", "FF:FF:FF:FF:FF:FF"):
                return False
        if category == "ip":
            octets = _valid_ipv4(val)
            if octets is None or _is_ignored_ip(octets):
                return False
        if category == "ipv6" and _valid_ipv6(val) is None:
            return False
        if category == "host" and (val.isdigit() or len(val) < 2):
            return False
        if category == "project" and val.casefold() == "shared":
            return False
        return True

    def get_or_add(self, real: str, category: str) -> str | None:
        val = str(real or "").strip()
        if val in self.forward:
            return self.forward[val]
        rej_key = (category, val)
        if rej_key in self._rejected:
            return None
        if not self._can_register(val, category):
            self._rejected.add(rej_key)
            return None
        if category in _CI_CATS:
            prev_real = self._ci_forward.get(val.casefold())
            if prev_real and prev_real in self.forward:
                fake = self.forward[prev_real]
                self.forward[val] = fake
                self.categories[val] = category
                return fake
        fake = self._next_fake(category)
        self.forward[val] = fake
        self.reverse[fake] = val
        self.categories[val] = category
        if category in _CI_CATS:
            self._ci_forward[val.casefold()] = val
        return fake

    def merge_from(self, other: "SecretMap") -> int:
        """Hợp nhất map cũ vào map hiện tại, giữ nguyên mọi mapping đã có.

        Key/fake đã tồn tại trong map hiện tại luôn thắng; chỉ thêm cặp
        (real → fake) mà real chưa có trong map hiện tại. Trả số cặp đã thêm.
        """
        added = 0
        for real, fake in sorted((other.forward or {}).items()):
            if not real or not fake or real in self.forward or fake in self.reverse:
                continue
            cat = (other.categories or {}).get(real, "") or ""
            self.forward[real] = fake
            self.reverse[fake] = real
            self.categories[real] = cat
            if cat in _CI_CATS:
                self._ci_forward.setdefault(real.casefold(), real)
            added += 1
        for cat, n in (other.counters or {}).items():
            try:
                self.counters[cat] = max(int(self.counters.get(cat, 0)), int(n))
            except (TypeError, ValueError):
                pass
        for rel, st in (other.files or {}).items():
            if isinstance(st, dict) and rel not in self.files:
                self.files[rel] = dict(st)
        return added


def _token_pattern(key: str) -> str:
    esc = re.escape(key)
    if _valid_ipv4(key) is not None:
        return rf"(?<![\d.]){esc}(?![\d.])"
    if _parse_ipv6(key) is not None:
        return rf"(?<![0-9A-Fa-f:]){esc}(?![0-9A-Fa-f:])"
    if key.isascii() and re.fullmatch(r"[A-Za-z0-9._:/@\-]+", key):
        head = r"(?<![A-Za-z0-9])" if key[0].isalnum() else ""
        tail = r"(?![A-Za-z0-9])" if key[-1].isalnum() else ""
        return f"{head}{esc}{tail}"
    return esc


def _build_replacer(mapping: dict[str, str], case_insensitive_keys: set[str] | None = None
                    ) -> Callable[[str], str]:
    items = [(k, v) for k, v in mapping.items() if k and v and k != v]
    if not items:
        return lambda s: s
    items.sort(key=lambda kv: (-len(kv[0]), kv[0]))

    # Gộp exact và case-insensitive vào đúng 1 regex (Python 3.10+ inline (?i:...))
    exact_map: dict[str, str] = {}
    ci_map: dict[str, str] = {}
    ci_set = case_insensitive_keys or set()
    seen_ci: set[str] = set()
    parts: list[str] = []
    for k, v in items:
        exact_map[k] = v
        if k in ci_set:
            cf = k.casefold()
            ci_map.setdefault(cf, v)
            if cf in seen_ci:
                continue
            seen_ci.add(cf)
            parts.append(f"(?i:{_token_pattern(k)})")
        else:
            parts.append(_token_pattern(k))

    regex = re.compile("|".join(parts))

    def _sub_exact(text: str) -> str:
        if not text:
            return text
        span_idx: tuple[tuple[int, ...], tuple[int, ...]] | None = None

        def _cb(m: re.Match) -> str:
            nonlocal span_idx
            if span_idx is None:
                span_idx = _make_span_index(text)
            if span_idx[0] and _in_span_index(span_idx[0], span_idx[1], m.start(), m.end()):
                return m.group(0)
            tok = m.group(0)
            return exact_map.get(tok) or ci_map.get(tok.casefold(), tok)

        return regex.sub(_cb, text)

    return _sub_exact


def _replace_excel_formula(formula: str, fn: Callable[[str], str]) -> str:
    """Chỉ thay literal nằm trong dấu ngoặc kép \"...\" của công thức Excel."""
    def _lit(m: re.Match) -> str:
        inner = m.group(1)
        replaced = fn(inner)
        return f'"{replaced}"'

    return re.sub(r'"((?:[^"]|"")*)"', _lit, formula)


def _iter_docx_text_groups(doc: Document):
    """Duyệt mọi nhóm `<w:t>` liên tiếp theo đúng thứ tự XML trong `<w:p>` của DOCX."""
    roots = [doc.element.body]
    seen_roots = {doc.element.body}
    for rel in doc.part.rels.values():
        if getattr(rel, "is_external", False):
            continue
        if "header" in rel.reltype or "footer" in rel.reltype:
            try:
                part_el = rel.target_part.element
            except Exception:
                continue
            if part_el is not None and part_el not in seen_roots:
                seen_roots.add(part_el)
                roots.append(part_el)

    p_tag = f"{{{_W_NS}}}p"
    ppr_tag = f"{{{_W_NS}}}pPr"
    r_tag = f"{{{_W_NS}}}r"
    t_tag = f"{{{_W_NS}}}t"
    ignore_in_r = {f"{{{_W_NS}}}rPr", f"{{{_W_NS}}}lastRenderedPageBreak"}
    ignore_inline = {
        f"{{{_W_NS}}}proofErr",
        f"{{{_W_NS}}}bookmarkStart",
        f"{{{_W_NS}}}bookmarkEnd",
        f"{{{_W_NS}}}permStart",
        f"{{{_W_NS}}}permEnd",
        f"{{{_W_NS}}}commentRangeStart",
        f"{{{_W_NS}}}commentRangeEnd",
        f"{{{_W_NS}}}sdtPr",
        f"{{{_W_NS}}}sdtEndPr",
    }
    inline_containers = {
        f"{{{_W_NS}}}hyperlink",
        f"{{{_W_NS}}}ins",
        f"{{{_W_NS}}}sdt",
        f"{{{_W_NS}}}sdtContent",
        f"{{{_W_NS}}}smartTag",
        f"{{{_W_NS}}}fldSimple",
    }

    seen_p = set()
    for root in roots:
        for p_el in root.iter(p_tag):
            if p_el in seen_p:
                continue
            seen_p.add(p_el)
            t_group: list = []

            def _walk(container):
                nonlocal t_group
                for child in list(container):
                    ctag = child.tag
                    if ctag == ppr_tag or ctag in ignore_inline:
                        continue
                    if ctag == p_tag:
                        if t_group:
                            yield t_group
                            t_group = []
                        continue
                    if ctag == r_tag:
                        for rc in list(child):
                            rtag = rc.tag
                            if rtag in ignore_in_r:
                                continue
                            if rtag == t_tag:
                                t_group.append(rc)
                            else:
                                if t_group:
                                    yield t_group
                                    t_group = []
                    elif ctag in inline_containers:
                        yield from _walk(child)
                    else:
                        if t_group:
                            yield t_group
                            t_group = []

            yield from _walk(p_el)
            if t_group:
                yield t_group


def _set_docx_t_text(t_el, val: str) -> None:
    t_el.text = val
    if val.startswith(" ") or val.endswith(" "):
        t_el.set(_XML_SPACE, "preserve")
    elif _XML_SPACE in t_el.attrib:
        del t_el.attrib[_XML_SPACE]


def _replace_text_group(t_els: list, fn: Callable[[str], str]) -> str:
    """Thay nội dung trực tiếp trên nhóm `<w:t>`, giữ nguyên `<w:r>`, `<w:br/>`, `<w:tab/>`."""
    texts = [t.text or "" for t in t_els]
    joined = "".join(texts)
    if not joined:
        return ""
    updated = fn(joined)
    if updated == joined:
        return joined

    if len(t_els) == 1:
        _set_docx_t_text(t_els[0], updated)
        return updated

    # Giữ phần prefix/suffix từng `<w:t>` nếu nằm ngoài vùng thay đổi
    pref = 0
    while pref < len(joined) and pref < len(updated) and joined[pref] == updated[pref]:
        pref += 1
    suf = 0
    while suf < (len(joined) - pref) and suf < (len(updated) - pref) \
            and joined[len(joined) - 1 - suf] == updated[len(updated) - 1 - suf]:
        suf += 1

    spans: list[tuple[int, int]] = []
    pos = 0
    for txt in texts:
        spans.append((pos, pos + len(txt)))
        pos += len(txt)

    old_mid_start = pref
    old_mid_end = len(joined) - suf
    new_mid = updated[pref:len(updated) - suf]

    owner_idx = 0
    for idx, (s, e) in enumerate(spans):
        if s <= old_mid_start < e or (s == old_mid_start and idx == len(spans) - 1):
            owner_idx = idx
            break
    else:
        for idx, (s, e) in enumerate(spans):
            if e > old_mid_start:
                owner_idx = idx
                break

    new_texts: list[str] = []
    for idx, ((s, e), orig) in enumerate(zip(spans, texts)):
        if e <= old_mid_start or s >= old_mid_end:
            new_texts.append(orig)
        elif idx == owner_idx:
            keep_left = orig[:max(0, old_mid_start - s)]
            keep_right = orig[max(0, old_mid_end - s):] if e > old_mid_end else ""
            new_texts.append(keep_left + new_mid + keep_right)
        else:
            keep_left = orig[:max(0, old_mid_start - s)] if s < old_mid_start else ""
            keep_right = orig[max(0, old_mid_end - s):] if e > old_mid_end else ""
            new_texts.append(keep_left + keep_right)

    for t_el, val in zip(t_els, new_texts):
        _set_docx_t_text(t_el, val)
    return updated


def _transform_docx(src: Path, dst: Path, fn: Callable[[str], str], *,
                    secret_regex: re.Pattern | None = None,
                    rel_label: str = "",
                    leaks: list[dict] | None = None) -> None:
    doc = Document(str(src))
    for idx, group in enumerate(_iter_docx_text_groups(doc), 1):
        final_txt = _replace_text_group(group, fn)
        if leaks is not None and final_txt.strip():
            _scan_text_leaks(final_txt, rel_label, f"docx:segment#{idx}", secret_regex, leaks)
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst))


def _transform_xlsx(src: Path, dst: Path, fn: Callable[[str], str], *,
                    secret_regex: re.Pattern | None = None,
                    rel_label: str = "",
                    leaks: list[dict] | None = None) -> None:
    wb = load_workbook(str(src), data_only=False)
    try:
        for ws in wb.worksheets:
            sh_title = ws.title
            for r_idx, row in enumerate(ws.iter_rows(), 1):
                for c_idx, cell in enumerate(row, 1):
                    val = cell.value
                    if isinstance(val, str) and val:
                        if val.startswith("="):
                            new_val = _replace_excel_formula(val, fn)
                        else:
                            new_val = fn(val)
                        if new_val != val:
                            cell.value = new_val
                        if leaks is not None and new_val.strip():
                            _scan_text_leaks(new_val, rel_label, f"{sh_title}!R{r_idx}C{c_idx}",
                                             secret_regex, leaks)
        dst.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(dst))
    finally:
        wb.close()


def _transform_text(src: Path, dst: Path, fn: Callable[[str], str], *,
                    secret_regex: re.Pattern | None = None,
                    rel_label: str = "",
                    leaks: list[dict] | None = None) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    with src.open("r", encoding="utf-8-sig", errors="replace", newline="") as fin, \
            dst.open("w", encoding="utf-8", newline="") as fout:
        for ln, line in enumerate(fin, 1):
            out_line = fn(line)
            fout.write(out_line)
            if leaks is not None:
                _scan_text_leaks(out_line.rstrip("\r\n"), rel_label, f"line:{ln}",
                                 secret_regex, leaks)


def _extract_docx_texts(path: Path) -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    doc = Document(str(path))
    for i, group in enumerate(_iter_docx_text_groups(doc), 1):
        txt = "".join(t.text or "" for t in group)
        if txt.strip():
            out.append((f"docx:segment#{i}", txt))
    return out


def _extract_xlsx_texts(path: Path) -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    wb = load_workbook(str(path), data_only=False, read_only=True)
    try:
        for ws in wb.worksheets:
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                for c_idx, val in enumerate(row, 1):
                    if isinstance(val, str) and val.strip():
                        out.append((f"{ws.title}!R{r_idx}C{c_idx}", val))
    finally:
        wb.close()
    return out


def _collect_target_files(target: Path, *, include_nessus: bool = False) -> tuple[list[Path], int]:
    if target.is_file():
        if not include_nessus and target.suffix.lower() in SKIP_EXTS_DEFAULT:
            return [], 1
        return [target], 0
    files: list[Path] = []
    skipped_nessus = 0
    for p in sorted(target.rglob("*")):
        if not p.is_file():
            continue
        rel_parts = p.relative_to(target).parts
        if any(part.startswith(SKIP_PREFIXES) for part in rel_parts):
            continue
        if ".maps" in rel_parts:
            continue
        if not include_nessus and p.suffix.lower() in SKIP_EXTS_DEFAULT:
            skipped_nessus += 1
            continue
        files.append(p)
    return files, skipped_nessus


def _iter_target_files(target: Path, *, include_nessus: bool = False) -> list[Path]:
    files, _ = _collect_target_files(target, include_nessus=include_nessus)
    return files


def _seed_from_master(sm: SecretMap, master_path: Path, known_ips: set[str]) -> None:
    if not master_path.is_file():
        return
    info = master_input.read_info(master_path)
    cat_map = {
        "customer": "customer",
        "unit": "customer",
        "contact": "staff",
        "system": "system",
        "target": "system",
        "contract_no": "contract",
        "contract": "contract",
        "staff": "staff",
        "author": "staff",
        "reviewer": "staff",
        "approver": "staff",
    }
    for key, cat in cat_map.items():
        val = (info.get(key) or "").strip()
        if val:
            if key == "staff":
                for part in re.split(r"[,;\n]+", val):
                    part = part.strip()
                    if part:
                        sm.get_or_add(part, cat)
            else:
                sm.get_or_add(val, cat)

    for asset in master_input.read_assets(master_path):
        ip = (asset.get("ip") or "").strip()
        if ip and _valid_ipv4(ip) is not None:
            known_ips.add(ip)
            sm.get_or_add(ip, "ip")
        host = (asset.get("hostname") or "").strip()
        if host:
            sm.get_or_add(host, "host")
        mac = (asset.get("mac") or "").strip()
        if mac:
            for m in _MAC_RE.findall(mac):
                sm.get_or_add(m, "mac")
        owner = (asset.get("owner") or "").strip()
        if owner:
            sm.get_or_add(owner, "owner")


_HOST_IP_NAME_RE = re.compile(
    r"^([A-Za-z][A-Za-z0-9._-]{1,63})-(\d{1,3}(?:\.\d{1,3}){3})(?:$|[_.-])"
)
_PROJECT_PREFIX_RE = re.compile(r"^\s*\d+\.\s*(.+)$")


def _register_scan_stem(sm: SecretMap, stem: str) -> str | None:
    """Đăng ký stem file `.nessus` vào map tổng với category `scan` (`SCAN-NN`)."""
    val = str(stem or "").strip()
    if not val:
        return None
    return sm.get_or_add(val, "scan")


def _seed_from_project_name(sm: SecretMap, project_name: str) -> None:
    """Đăng ký tên thư mục hệ thống vào map tổng để đổi sang `N.SYS-NN` khi mask.

    Đăng ký cả tên đầy đủ (`1.CoreApp`) lẫn phần sau dấu chấm (`CoreApp`) cùng
    trỏ về một token `SYS-NN` duy nhất. Số thứ tự thật được giữ nguyên ở tầng
    workspace (chỉ `SYS-NN` thay phần tên); hàm này chỉ lo phần tên.
    """
    full = str(project_name or "").strip()
    if not full or full.casefold() == "_shared":
        return
    m = _PROJECT_PREFIX_RE.match(full)
    bare = m.group(1).strip() if m else full
    token = sm.get_or_add(bare, "project") or sm.get_or_add(full, "project")
    if token:
        sm.forward[full] = token
        sm.categories[full] = "project"
        sm.reverse.setdefault(token, full)


def _seed_from_manifest(sm: SecretMap, manifest_path: Path, known_ips: set[str]) -> None:
    if not manifest_path.is_file():
        return
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    except Exception:
        return
    if not isinstance(data, dict):
        return
    for key in ("project", "system"):
        val = str(data.get(key) or "").strip()
        if val:
            sm.get_or_add(val, "system")
    for item in data.get("hosts") or ():
        if not isinstance(item, dict):
            continue
        for hk in ("hostname", "label"):
            hv = str(item.get(hk) or "").strip()
            if hv and _valid_ipv4(hv) is None:
                sm.get_or_add(hv, "host")
        ip = str(item.get("ip") or "").strip()
        if ip and _valid_ipv4(ip) is not None:
            known_ips.add(ip)
            sm.get_or_add(ip, "ip")


def _seed_from_host_ip_names(sm: SecretMap, src: Path, files: list[Path],
                             known_ips: set[str]) -> None:
    parts: list[str] = [src.name]
    if src.is_dir():
        for f in files:
            parts.extend(f.relative_to(src).parts)
    for part in parts:
        m = _HOST_IP_NAME_RE.match(part)
        if not m:
            continue
        host, ip_s = m.group(1).strip("-._ "), m.group(2)
        octets = _valid_ipv4(ip_s)
        if octets is not None and not _is_ignored_ip(octets):
            known_ips.add(ip_s)
            sm.get_or_add(ip_s, "ip")
        if host and _valid_ipv4(host) is None:
            sm.get_or_add(host, "host")


def _seed_from_nessus(sm: SecretMap, nessus_path: Path, known_ips: set[str]) -> None:
    _register_scan_stem(sm, nessus_path.stem)
    try:
        for _, elem in ET.iterparse(str(nessus_path), events=("end",)):
            if elem.tag == "ReportHost":
                rname = (elem.get("name") or "").strip()
                if rname:
                    if _valid_ipv4(rname) is not None:
                        known_ips.add(rname)
                        sm.get_or_add(rname, "ip")
                    elif _valid_ipv6(rname) is not None:
                        sm.get_or_add(rname, "ipv6")
                    else:
                        sm.get_or_add(rname, "host")
                for tag in elem.findall("./HostProperties/tag"):
                    tname = (tag.get("name") or "").strip().lower()
                    tval = (tag.text or "").strip()
                    if not tval:
                        continue
                    if tname == "host-ip":
                        if _valid_ipv4(tval) is not None:
                            known_ips.add(tval)
                            sm.get_or_add(tval, "ip")
                    elif tname == "host-ipv6":
                        if _valid_ipv6(tval) is not None:
                            sm.get_or_add(tval, "ipv6")
                    elif tname in ("host-fqdn", "netbios-name", "hostname", "host-rdns", "system-netbios-name"):
                        if _valid_ipv4(tval) is not None:
                            known_ips.add(tval)
                            sm.get_or_add(tval, "ip")
                        elif _valid_ipv6(tval) is not None:
                            sm.get_or_add(tval, "ipv6")
                        else:
                            sm.get_or_add(tval, "host")
                            for dm in _DOMAIN_RE.findall(tval):
                                sm.get_or_add(dm, "domain")
                    elif tname == "mac-address":
                        for m in _MAC_RE.findall(tval):
                            sm.get_or_add(m, "mac")
                elem.clear()
    except ET.ParseError:
        pass


def _collect_text_candidates(text: str, known_ips: set[str],
                             out: list[tuple[str, str]],
                             skip_formula_check: bool = False) -> None:
    if not text:
        return
    if skip_formula_check and text.startswith("="):
        for m in re.finditer(r'"((?:[^"]|"")*)"', text):
            _collect_text_candidates(m.group(1), known_ips, out, skip_formula_check=False)
        return
    span_idx: tuple[tuple[int, ...], tuple[int, ...]] | None = None

    def _get_span_idx() -> tuple[tuple[int, ...], tuple[int, ...]]:
        nonlocal span_idx
        if span_idx is None:
            span_idx = _make_span_index(text)
        return span_idx

    if "@" in text:
        for m in _EMAIL_RE.finditer(text):
            email_s = m.group(1)
            if email_s.rsplit("@", 1)[-1].lower() in ("example.com", "example.local", "example.org", "example.net"):
                continue
            st, en = _get_span_idx()
            if not _in_span_index(st, en, m.start(), m.end()):
                out.append(("email", email_s))
    if ":" in text or "-" in text:
        if text.count(":") >= 5 or text.count("-") >= 5:
            for m in _MAC_RE.finditer(text):
                mac_s = m.group(1)
                norm = mac_s.upper().replace("-", ":")
                if norm.startswith("00:00:5E:00:") or norm in ("00:00:00:00:00:00", "FF:FF:FF:FF:FF:FF"):
                    continue
                st, en = _get_span_idx()
                if not _in_span_index(st, en, m.start(), m.end()):
                    out.append(("mac", mac_s))
        if text.count(":") >= 2:
            for m in _IPV6_RE.finditer(text):
                v6 = m.group(1)
                if _valid_ipv6(v6) is None:
                    continue
                st, en = _get_span_idx()
                if not _in_span_index(st, en, m.start(1), m.end(1)):
                    out.append(("ipv6", v6))
    if "." in text:
        for m in _DOMAIN_RE.finditer(text):
            dom_s = m.group(1)
            if _is_public_domain(dom_s):
                continue
            st, en = _get_span_idx()
            if not _in_span_index(st, en, m.start(), m.end()):
                out.append(("domain", dom_s))
        for m in _IP_RE.finditer(text):
            ip_s = m.group(1)
            if _is_likely_ip(text, m.start(1), m.end(1), ip_s, known_ips=known_ips, span_idx=_get_span_idx()):
                out.append(("ip", ip_s))
    if "\\\\" in text:
        for m in _UNC_RE.finditer(text):
            uh = m.group(1).strip()
            octets = _valid_ipv4(uh)
            if octets is not None:
                if _is_ignored_ip(octets):
                    continue
                st, en = _get_span_idx()
                if _in_span_index(st, en, m.start(), m.end()):
                    continue
                known_ips.add(uh)
                out.append(("ip", uh))
            elif uh.casefold() not in _UNC_IGNORED_HOSTS:
                st, en = _get_span_idx()
                if _in_span_index(st, en, m.start(), m.end()):
                    continue
                out.append(("host", uh))
    if "O=" in text:
        for m in _X509_O_RE.finditer(text):
            org = m.group(1).strip().strip('"').strip()
            if _is_public_ca_org(org):
                continue
            st, en = _get_span_idx()
            if _in_span_index(st, en, m.start(1), m.end(1)):
                continue
            out.append(("customer", org))


def _discover_text(sm: SecretMap, text: str, known_ips: set[str],
                   skip_formula_check: bool = False) -> None:
    if not text:
        return
    if skip_formula_check and text.startswith("="):
        for m in re.finditer(r'"((?:[^"]|"")*)"', text):
            _discover_text(sm, m.group(1), known_ips, skip_formula_check=False)
        return
    span_idx: tuple[tuple[int, ...], tuple[int, ...]] | None = None

    def _get_span_idx() -> tuple[tuple[int, ...], tuple[int, ...]]:
        nonlocal span_idx
        if span_idx is None:
            span_idx = _make_span_index(text)
        return span_idx

    if "@" in text:
        for m in _EMAIL_RE.finditer(text):
            email_s = m.group(1)
            if email_s.rsplit("@", 1)[-1].lower() in ("example.com", "example.local", "example.org", "example.net"):
                continue
            st, en = _get_span_idx()
            if not _in_span_index(st, en, m.start(), m.end()):
                sm.get_or_add(email_s, "email")
    if ":" in text or "-" in text:
        if text.count(":") >= 5 or text.count("-") >= 5:
            for m in _MAC_RE.finditer(text):
                mac_s = m.group(1)
                norm = mac_s.upper().replace("-", ":")
                if norm.startswith("00:00:5E:00:") or norm in ("00:00:00:00:00:00", "FF:FF:FF:FF:FF:FF"):
                    continue
                st, en = _get_span_idx()
                if not _in_span_index(st, en, m.start(), m.end()):
                    sm.get_or_add(mac_s, "mac")
        if text.count(":") >= 2:
            for m in _IPV6_RE.finditer(text):
                v6 = m.group(1)
                if _valid_ipv6(v6) is None:
                    continue
                st, en = _get_span_idx()
                if not _in_span_index(st, en, m.start(1), m.end(1)):
                    sm.get_or_add(v6, "ipv6")
    if "." in text:
        for m in _DOMAIN_RE.finditer(text):
            dom_s = m.group(1)
            if _is_public_domain(dom_s):
                continue
            st, en = _get_span_idx()
            if not _in_span_index(st, en, m.start(), m.end()):
                sm.get_or_add(dom_s, "domain")
        for m in _IP_RE.finditer(text):
            ip_s = m.group(1)
            if _is_likely_ip(text, m.start(1), m.end(1), ip_s, known_ips=known_ips, span_idx=_get_span_idx()):
                sm.get_or_add(ip_s, "ip")
    if "\\\\" in text:
        for m in _UNC_RE.finditer(text):
            uh = m.group(1).strip()
            octets = _valid_ipv4(uh)
            if octets is not None:
                if _is_ignored_ip(octets):
                    continue
                st, en = _get_span_idx()
                if _in_span_index(st, en, m.start(), m.end()):
                    continue
                known_ips.add(uh)
                sm.get_or_add(uh, "ip")
            elif uh.casefold() not in _UNC_IGNORED_HOSTS:
                st, en = _get_span_idx()
                if _in_span_index(st, en, m.start(), m.end()):
                    continue
                sm.get_or_add(uh, "host")
    if "O=" in text:
        for m in _X509_O_RE.finditer(text):
            org = m.group(1).strip().strip('"').strip()
            if _is_public_ca_org(org):
                continue
            st, en = _get_span_idx()
            if _in_span_index(st, en, m.start(1), m.end(1)):
                continue
            sm.get_or_add(org, "customer")


def _discover_file_candidates(path: Path, known_ips: set[str]) -> list[tuple[str, str]]:
    cands: list[tuple[str, str]] = []
    ext = path.suffix.lower()
    if ext in TEXT_EXTS:
        with path.open("r", encoding="utf-8-sig", errors="replace") as fh:
            for line in fh:
                _collect_text_candidates(line, known_ips, cands)
    elif ext == ".xlsx":
        for _, val in _extract_xlsx_texts(path):
            _collect_text_candidates(val, known_ips, cands, skip_formula_check=True)
    elif ext == ".docx":
        for _, val in _extract_docx_texts(path):
            _collect_text_candidates(val, known_ips, cands)
    return cands


def _discover_file(sm: SecretMap, path: Path, known_ips: set[str]) -> None:
    ext = path.suffix.lower()
    if ext in TEXT_EXTS:
        with path.open("r", encoding="utf-8-sig", errors="replace") as fh:
            for line in fh:
                _discover_text(sm, line, known_ips)
    elif ext == ".xlsx":
        for _, val in _extract_xlsx_texts(path):
            _discover_text(sm, val, known_ips, skip_formula_check=True)
    elif ext == ".docx":
        for _, val in _extract_docx_texts(path):
            _discover_text(sm, val, known_ips)


def _worker_discover_file(task: tuple[str, list[str]]) -> list[tuple[str, str]]:
    """Worker top-level trích xuất ứng viên nhạy cảm từ 1 file (Windows spawn-safe)."""
    path_str, known_ips_list = task
    return _discover_file_candidates(Path(path_str), set(known_ips_list))


def _rewrite_rel_path(rel: Path, fn: Callable[[str], str]) -> Path:
    parts = list(rel.parts)
    out_parts = []
    for i, part in enumerate(parts):
        if i == len(parts) - 1:
            p = Path(part)
            out_parts.append(fn(p.stem) + p.suffix)
        else:
            out_parts.append(fn(part))
    return Path(*out_parts) if out_parts else rel


def _rewrite_rel_path_keep_prefix(rel: Path, fn: Callable[[str], str]) -> Path:
    """Như `_rewrite_rel_path` nhưng giữ nguyên tiền tố số `N.` của từng segment.

    VD `1.CoreApp_Master.xlsx` → `1.SYS-01_Master.xlsx`, thư mục
    `1.CoreApp` → `1.SYS-01`. Segment không có tiền tố số giữ nguyên cách
    thay bằng `fn` như cũ.
    """
    denom = ""
    if rel.is_absolute():
        denom = rel.drive
    parts = list(rel.parts)

    def _masked_part(part: str, *, is_file_leaf: bool) -> str:
        stem = part
        suffix = ""
        if is_file_leaf:
            p = Path(part)
            stem, suffix = p.stem, p.suffix
        m = _PROJECT_PREFIX_RE.match(stem)
        if not m:
            return fn(stem) + suffix
        prefix = stem[: m.start(1)]
        fake = fn(m.group(1).strip())
        return f"{prefix}{fake}{suffix}"

    out_parts: list[str] = []
    for i, part in enumerate(parts):
        if denom and i == 0:
            continue
        is_leaf = i == len(parts) - 1
        out_parts.append(_masked_part(part, is_file_leaf=is_leaf))
    if rel.is_absolute() and denom:
        return Path(denom, *out_parts) if out_parts else Path(denom)
    return Path(*out_parts) if out_parts else rel


def _resolve_out_file(target_file: Path, out_arg: str | Path | None,
                      fn: Callable[[str], str]) -> Path:
    new_name = fn(target_file.stem) + target_file.suffix
    if out_arg is None:
        return Path("Masked") / new_name
    out = Path(out_arg)
    if out.suffix.lower() == target_file.suffix.lower() and not out.is_dir():
        return out
    return out / new_name


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def resolve_workers(workers: int | None = None) -> int:
    """Số worker process mặc định (1..8) cho tác vụ xử lý nhiều file."""
    if workers is None:
        return min(max(os.cpu_count() or 1, 1), 8)
    return max(1, int(workers))


def _progress_step(done: int, total: int, label: str) -> None:
    """In tiến độ gọn khi xử lý >= 4 file (không spam log non-TTY)."""
    if total < 4:
        return
    if sys.stdout.isatty():
        end = "\n" if done >= total else ""
        print(f"\r  [{done}/{total}] {label} ...", end=end, flush=True)
    else:
        step = max(1, total // 4)
        if done == total or done % step == 0:
            print(f"  [{done}/{total}] {label} ...", flush=True)


def _build_secret_pattern(forward: dict[str, str]) -> str | None:
    # Bỏ key thật trùng với token giả hợp lệ (vd key "SCAN" khi fake là
    # "SCAN-01") để leak-check không bắt nhầm tiền tố của chính token giả.
    _fakes = {str(v) for v in (forward or {}).values() if v}
    secrets = sorted(
        (k for k in forward
         if len(k) >= 3 and not _FAKE_MARKERS_RE.match(k) and k not in _fakes
         and not any(f == k or f.startswith(k + "-") or f.startswith(k + "_")
                     for f in _fakes if _FAKE_MARKERS_RE.match(f))),
        key=lambda s: (-len(s), s),
    )
    if not secrets:
        return None
    return "|".join(_token_pattern(k) for k in secrets)


def _build_reverse_pattern(reverse: dict[str, str]) -> str | None:
    keys = sorted((k for k in reverse if k), key=lambda s: (-len(s), s))
    if not keys:
        return None
    return "|".join(_token_pattern(k) for k in keys)


_WORKER_STATE: dict = {}


def _init_mask_worker(forward: dict[str, str], ci_keys: set[str], secret_pattern: str | None) -> None:
    _WORKER_STATE.clear()
    _WORKER_STATE["fn"] = _build_replacer(forward, ci_keys)
    _WORKER_STATE["secret_regex"] = re.compile(secret_pattern) if secret_pattern else None


def _run_transform_and_check(src_p: Path, dst_p: Path, rel_label: str,
                             fn: Callable[[str], str],
                             secret_regex: re.Pattern | None,
                             record_state: bool,
                             check_leaks: bool = True) -> dict:
    leaks: list[dict] | None = [] if check_leaks else None
    if leaks is not None:
        _scan_text_leaks(rel_label, rel_label, "filename", secret_regex, leaks)
    _apply_file_transform(src_p, dst_p, fn,
                          secret_regex=secret_regex, rel_label=rel_label, leaks=leaks)
    ai_sha = _sha256_file(dst_p) if record_state else ""
    ai_mtime = dst_p.stat().st_mtime_ns if record_state else 0
    return {
        "dst": str(dst_p),
        "rel_label": rel_label,
        "leaks": leaks or [],
        "ai_sha256": ai_sha,
        "ai_mtime_ns": ai_mtime,
    }


def _worker_transform_file(task: tuple) -> dict:
    """Worker top-level mask 1 file + kiểm tra chống rò rỉ ngay trong RAM."""
    if len(task) == 4:
        src_str, dst_str, rel_label, record_state = task
        do_check = True
    else:
        src_str, dst_str, rel_label, record_state, do_check, cfg = task
        cfg_id, forward, ci_keys, secret_pattern = cfg
        if _WORKER_STATE.get("cfg_id") != cfg_id:
            _init_mask_worker(forward, ci_keys, secret_pattern)
            _WORKER_STATE["cfg_id"] = cfg_id
    return _run_transform_and_check(
        Path(src_str), Path(dst_str), rel_label,
        _WORKER_STATE["fn"], _WORKER_STATE["secret_regex"], record_state,
        check_leaks=do_check,
    )


def mask_path(target: str | Path, out_dir: str | Path | None = None,
              map_path: str | Path | None = None,
              master_path: str | Path | None = None,
              keywords: list[str] | None = None,
              *, include_nessus: bool = False,
              only_exts: set[str] | None = None,
              file_filter: Callable[[Path], bool] | None = None,
              incremental: bool = False,
              force: bool = False,
              track_state: bool = False,
              workers: int | None = None,
              check_leaks: bool | None = None) -> dict:
    """Ẩn danh tệp hoặc thư mục → bản sạch + secret_map.json (mặc định loại trừ .nessus)."""
    src = Path(target)
    if not src.exists():
        raise FileNotFoundError(f"Không tìm thấy nguồn: {src}")

    base_name = src.stem if src.is_file() else src.name
    mpath = Path(map_path) if map_path else (Path("Masked") / ".maps" / f"{base_name}_secret_map.json")
    files, skipped_nessus = _collect_target_files(src, include_nessus=include_nessus)
    if only_exts is not None:
        allowed = {e.lower() for e in only_exts}
        files = [f for f in files if f.suffix.lower() in allowed]
    if file_filter is not None:
        files = [f for f in files if file_filter(f)]
    if not files and (src.is_file() or skipped_nessus > 0 or only_exts is not None or file_filter is not None):
        out_root = Path(out_dir) if out_dir else (Path("Masked") if src.is_file() else (Path("Masked") / src.name))
        sm_existing = SecretMap.load(mpath)
        return {"out": str(out_root), "map": str(mpath), "files": [],
                "entries": len(sm_existing.forward), "skipped_nessus": skipped_nessus,
                "skipped_unchanged": 0, "leaks": [], "checked_files": 0}

    sm = SecretMap.load(mpath)
    prev_entries = len(sm.forward)
    known_ips: set[str] = {k for k, c in sm.categories.items() if c == "ip"}
    w = resolve_workers(workers)

    out_root_dir = Path(out_dir) if out_dir else (Path("Masked") if src.is_file() else (Path("Masked") / src.name))
    do_incr = bool(src.is_dir() and incremental and not force)
    record_state = bool(track_state or incremental or force)
    src_hashes: dict[Path, str] = {}
    to_process = files
    unchanged: list[Path] = []
    if do_incr or record_state:
        for f in files:
            src_hashes[f] = _sha256_file(f)
    if do_incr:
        changed: list[Path] = []
        for f in files:
            rel = f.relative_to(src).as_posix()
            st = sm.files.get(rel) or {}
            ai_rel = st.get("ai_rel") or ""
            ai_file = (out_root_dir / ai_rel) if ai_rel else None
            if st.get("src_sha256") == src_hashes[f] and ai_file is not None and ai_file.is_file():
                unchanged.append(f)
            else:
                changed.append(f)
        to_process = changed

    # Phase 1: Seed từ --keywords, Master*.xlsx và .nessus
    for kw in keywords or ():
        for tok in re.split(r"[,;\n]+", str(kw or "")):
            tok = tok.strip()
            if tok:
                sm.get_or_add(tok, "customer")

    seen_masters: set[Path] = set()
    master_cands: list[Path] = [Path(master_path)] if master_path else []
    for f in files:
        if f.suffix.lower() == ".xlsx" and "master" in f.name.lower():
            master_cands.append(f)
    for mp in master_cands:
        try:
            key = mp.resolve()
        except OSError:
            key = mp
        if key in seen_masters:
            continue
        seen_masters.add(key)
        _seed_from_master(sm, mp, known_ips)

    if do_incr and unchanged and len(sm.forward) > prev_entries:
        to_process = files
        unchanged = []

    if src.is_dir() and (src / "manifest.json").is_file():
        _seed_from_manifest(sm, src / "manifest.json", known_ips)

    # Đăng ký stem mọi file .nessus theo thứ tự A-Z/0-9 để token SCAN-NN
    # ổn định và triệt để (không sót tên khách/hệ thống trên tên file).
    for f in sorted((p for p in files if p.suffix.lower() == ".nessus"),
                    key=lambda p: (p.name.casefold(), p.name)):
        _register_scan_stem(sm, f.stem)

    for f in to_process:
        if f.name.lower() == "manifest.json":
            _seed_from_manifest(sm, f, known_ips)
        elif f.suffix.lower() == ".nessus":
            _seed_from_nessus(sm, f, known_ips)

    _seed_from_host_ip_names(sm, src, to_process, known_ips)

    if do_incr and unchanged and len(sm.forward) > prev_entries:
        to_process = files
        unchanged = []
        if src.is_dir() and (src / "manifest.json").is_file():
            _seed_from_manifest(sm, src / "manifest.json", known_ips)
        for f in sorted((p for p in files if p.suffix.lower() == ".nessus"),
                        key=lambda p: (p.name.casefold(), p.name)):
            _register_scan_stem(sm, f.stem)
        for f in to_process:
            if f.name.lower() == "manifest.json":
                _seed_from_manifest(sm, f, known_ips)
            elif f.suffix.lower() == ".nessus":
                _seed_from_nessus(sm, f, known_ips)
        _seed_from_host_ip_names(sm, src, to_process, known_ips)

    # Phase 2 & 3: Discover + Transform (dùng chung 1 ProcessPoolExecutor tránh spawn 2 lần trên Windows)
    use_pool = bool(src.is_dir() and len(to_process) >= 2 and w > 1)
    ex_pool: ProcessPoolExecutor | None = (
        ProcessPoolExecutor(max_workers=min(w, len(to_process))) if use_pool else None
    )
    try:
        if ex_pool is not None:
            ip_snapshot = sorted(known_ips)
            futs = [ex_pool.submit(_worker_discover_file, (str(f), ip_snapshot)) for f in to_process]
            file_cands = [fut.result() for fut in futs]
            for f, cands in zip(to_process, file_cands):
                rel = f.relative_to(src)
                for part in rel.parts:
                    _discover_text(sm, part, known_ips)
                for cat, val in cands:
                    sm.get_or_add(val, cat)
                    if cat == "ip":
                        known_ips.add(val)
        else:
            for f in to_process:
                if src.is_dir():
                    rel = f.relative_to(src)
                    for part in rel.parts:
                        _discover_text(sm, part, known_ips)
                else:
                    _discover_text(sm, f.name, known_ips)
                _discover_file(sm, f, known_ips)

        # Phase 3: Replace đồng bộ + kiểm tra rò rỉ ngay trong RAM
        do_check = (not include_nessus) if check_leaks is None else bool(check_leaks)
        ci_keys = {k for k, cat in sm.categories.items() if cat in _CI_CATS}
        fn = _build_replacer(sm.forward, ci_keys)
        secret_pattern = _build_secret_pattern(sm.forward) if do_check else None
        secret_regex = re.compile(secret_pattern) if secret_pattern else None

        written: list[str] = []
        all_leaks: list[dict] = []
        if src.is_file():
            dst = _resolve_out_file(src, out_dir, fn)
            dst.parent.mkdir(parents=True, exist_ok=True)
            res_one = _run_transform_and_check(
                src, dst, dst.name, fn, secret_regex, False, check_leaks=do_check,
            )
            written.append(res_one["dst"])
            all_leaks.extend(res_one["leaks"])
            out_root = dst
        else:
            out_root = out_root_dir
            out_root.mkdir(parents=True, exist_ok=True)
            tasks: list[tuple[Path, Path, str, str]] = []
            for f in to_process:
                rel_path = f.relative_to(src)
                rel_key = rel_path.as_posix()
                dst = out_root / _rewrite_rel_path_keep_prefix(rel_path, fn)
                new_ai_rel = dst.relative_to(out_root).as_posix()
                old_ai_rel = (sm.files.get(rel_key) or {}).get("ai_rel") or ""
                if record_state and old_ai_rel and old_ai_rel != new_ai_rel:
                    stale = out_root / old_ai_rel
                    if stale.is_file():
                        try:
                            stale.unlink()
                        except OSError:
                            pass
                dst.parent.mkdir(parents=True, exist_ok=True)
                tasks.append((f, dst, rel_key, new_ai_rel))

            total = len(tasks)
            if ex_pool is not None and total >= 2:
                cfg_pack = (f"{len(sm.forward)}:{hash(secret_pattern)}", sm.forward, ci_keys, secret_pattern)
                futs = [
                    ex_pool.submit(_worker_transform_file, (str(f), str(dst), new_ai_rel, record_state, do_check, cfg_pack))
                    for f, dst, _, new_ai_rel in tasks
                ]
                results: list[dict] = []
                for idx, fut in enumerate(futs, 1):
                    results.append(fut.result())
                    _progress_step(idx, total, "mask")
            else:
                results = []
                for idx, (f, dst, _, new_ai_rel) in enumerate(tasks, 1):
                    results.append(_run_transform_and_check(
                        f, dst, new_ai_rel, fn, secret_regex, record_state, check_leaks=do_check,
                    ))
                    _progress_step(idx, total, "mask")

            for (f, _dst, rel_key, new_ai_rel), item in zip(tasks, results):
                written.append(item["dst"])
                all_leaks.extend(item["leaks"])
                if record_state:
                    sm.files[rel_key] = {
                        "ai_rel": new_ai_rel,
                        "src_sha256": src_hashes.get(f) or _sha256_file(f),
                        "src_mtime_ns": f.stat().st_mtime_ns,
                        "ai_sha256": item["ai_sha256"],
                        "ai_mtime_ns": item["ai_mtime_ns"],
                    }
    finally:
        if ex_pool is not None:
            ex_pool.shutdown(wait=True)

    sm.save(mpath)
    return {"out": str(out_root), "map": str(mpath), "files": written,
            "entries": len(sm.forward), "skipped_nessus": skipped_nessus,
            "skipped_unchanged": len(unchanged), "leaks": all_leaks,
            "checked_files": len(written) if do_check else 0}


def _apply_file_transform(src: Path, dst: Path, fn: Callable[[str], str], *,
                          secret_regex: re.Pattern | None = None,
                          rel_label: str = "",
                          leaks: list[dict] | None = None) -> None:
    ext = src.suffix.lower()
    if ext in TEXT_EXTS:
        _transform_text(src, dst, fn, secret_regex=secret_regex, rel_label=rel_label, leaks=leaks)
    elif ext == ".xlsx":
        _transform_xlsx(src, dst, fn, secret_regex=secret_regex, rel_label=rel_label, leaks=leaks)
    elif ext == ".docx":
        _transform_docx(src, dst, fn, secret_regex=secret_regex, rel_label=rel_label, leaks=leaks)
    else:
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)


def _find_masked_ancestor(p: Path) -> tuple[Path, Path] | None:
    """Tìm thư mục `Masked` tổ tiên gần nhất của `p` → `(root_cha, rel_từ_Masked)`."""
    try:
        rp = p.resolve()
    except OSError:
        rp = p
    for cand in (rp, *rp.parents):
        if cand.name.lower() == "masked" and cand.parent != cand:
            return cand.parent, rp.relative_to(cand)
    return None


def _default_restore_target(src: Path, fn: Callable[[str], str]) -> Path:
    hit = _find_masked_ancestor(src)
    if hit is not None:
        root, rel = hit
        if src.is_file():
            return root / "Restored" / _rewrite_rel_path_keep_prefix(rel, fn)
        if rel == Path("."):
            return root / "Restored"
        return root / "Restored" / _rewrite_rel_path_keep_prefix(rel, fn)
    if src.is_file():
        return _resolve_out_file(src, Path("Restored"), fn)
    return Path("Restored") / fn(src.name)


def restore_path(target: str | Path, map_path: str | Path,
                 out_dir: str | Path | None = None,
                 *, include_nessus: bool = False) -> dict:
    """Khôi phục bản đã mask về giá trị thật từ secret_map.json (mặc định loại trừ .nessus)."""
    src = Path(target)
    if not src.exists():
        raise FileNotFoundError(f"Không tìm thấy nguồn đã mask: {src}")
    mpath = Path(map_path)
    if not mpath.is_file():
        raise FileNotFoundError(f"Không tìm thấy bảng ánh xạ: {mpath}")

    if out_dir is not None and _find_masked_ancestor(Path(out_dir)) is not None:
        print("[WARN] Cảnh báo: thư mục --out đang nằm trong Masked/, không nên đưa cho AI Agent.")

    sm = SecretMap.load(mpath)
    ci_fakes = {fake for fake, real in sm.reverse.items() if sm.categories.get(real) in _CI_CATS}
    fn = _build_replacer(sm.reverse, ci_fakes)
    files, skipped_nessus = _collect_target_files(src, include_nessus=include_nessus)

    if not files and (src.is_file() or skipped_nessus > 0):
        out_root = (Path(out_dir) if out_dir is not None
                    else _default_restore_target(src, fn))
        return {"out": str(out_root), "map": str(mpath), "files": [],
                "entries": len(sm.reverse), "skipped_nessus": skipped_nessus}

    written: list[str] = []
    if src.is_file():
        dst = (_resolve_out_file(src, out_dir, fn) if out_dir is not None
               else _default_restore_target(src, fn))
        _apply_file_transform(src, dst, fn)
        written.append(str(dst))
        out_root = dst
    else:
        out_root = Path(out_dir) if out_dir is not None else _default_restore_target(src, fn)
        out_root.mkdir(parents=True, exist_ok=True)
        for f in files:
            dst = out_root / _rewrite_rel_path_keep_prefix(f.relative_to(src), fn)
            _apply_file_transform(f, dst, fn)
            written.append(str(dst))

    return {"out": str(out_root), "map": str(mpath), "files": written,
            "entries": len(sm.reverse), "skipped_nessus": skipped_nessus}


def _scan_text_leaks(text: str, rel_label: str, loc: str,
                     secret_regex: re.Pattern | None,
                     leaks: list[dict]) -> None:
    if not text:
        return
    if text.startswith("="):
        for m in re.finditer(r'"((?:[^"]|"")*)"', text):
            _scan_text_leaks(m.group(1), rel_label, f"{loc}[formula]", secret_regex, leaks)
        return
    span_idx: tuple[tuple[int, ...], tuple[int, ...]] | None = None

    def _get_span_idx() -> tuple[tuple[int, ...], tuple[int, ...]]:
        nonlocal span_idx
        if span_idx is None:
            span_idx = _make_span_index(text)
        return span_idx

    if secret_regex is not None:
        for m in secret_regex.finditer(text):
            _tok = m.group(0)
            if _FAKE_MARKERS_RE.match(_tok):
                continue
            # Bỏ qua tiền tố của token giả hợp lệ (vd "SCAN" trong "SCAN-01").
            _follows = text[m.end():m.end() + 1]
            _window = text[m.start():m.end() + 8].split(".")[0].strip()
            if _tok and _follows in ("-", "_") and _FAKE_MARKERS_RE.match(_window):
                continue
            st, en = _get_span_idx()
            if st and _in_span_index(st, en, m.start(), m.end()):
                continue
            leaks.append({"file": rel_label, "location": loc, "kind": "secret", "value": m.group(0)})
    if "." in text:
        for m in _IP_RE.finditer(text):
            ip_s = m.group(1)
            if _is_likely_ip(text, m.start(1), m.end(1), ip_s, span_idx=_get_span_idx()):
                octets = _valid_ipv4(ip_s)
                if octets and _is_private_ip(octets):
                    leaks.append({"file": rel_label, "location": loc, "kind": "private_ip", "value": ip_s})
    if text.count(":") >= 2:
        for m in _IPV6_RE.finditer(text):
            ip6 = _valid_ipv6(m.group(1))
            if ip6 is None or not (ip6.is_link_local or ip6.is_private):
                continue
            st, en = _get_span_idx()
            if _in_span_index(st, en, m.start(1), m.end(1)):
                continue
            leaks.append({"file": rel_label, "location": loc, "kind": "ipv6", "value": m.group(1)})
    if text.count(":") >= 5 or text.count("-") >= 5:
        for m in _MAC_RE.finditer(text):
            norm = m.group(1).upper().replace("-", ":")
            if norm.startswith("00:00:5E:00:") or norm in ("00:00:00:00:00:00", "FF:FF:FF:FF:FF:FF"):
                continue
            st, en = _get_span_idx()
            if _in_span_index(st, en, m.start(), m.end()):
                continue
            leaks.append({"file": rel_label, "location": loc, "kind": "mac", "value": m.group(1)})
    if "@" in text:
        for m in _EMAIL_RE.finditer(text):
            dom = m.group(1).rsplit("@", 1)[-1].lower()
            if dom in ("example.com", "example.local", "example.org", "example.net"):
                continue
            st, en = _get_span_idx()
            if _in_span_index(st, en, m.start(), m.end()):
                continue
            leaks.append({"file": rel_label, "location": loc, "kind": "email", "value": m.group(1)})


def _scan_one_file_leaks(path: Path, rel: str, secret_regex: re.Pattern | None) -> list[dict]:
    leaks: list[dict] = []
    _scan_text_leaks(rel, rel, "filename", secret_regex, leaks)
    ext = path.suffix.lower()
    if ext in TEXT_EXTS:
        with path.open("r", encoding="utf-8-sig", errors="replace") as fh:
            for ln, line in enumerate(fh, 1):
                _scan_text_leaks(line.rstrip("\r\n"), rel, f"line:{ln}", secret_regex, leaks)
    elif ext == ".xlsx":
        for loc, val in _extract_xlsx_texts(path):
            _scan_text_leaks(val, rel, loc, secret_regex, leaks)
    elif ext == ".docx":
        for loc, val in _extract_docx_texts(path):
            _scan_text_leaks(val, rel, loc, secret_regex, leaks)
    return leaks


def _init_check_worker(secret_pattern: str | None) -> None:
    _WORKER_STATE.clear()
    _WORKER_STATE["secret_regex"] = re.compile(secret_pattern) if secret_pattern else None


def _worker_check_file(task: tuple[str, str]) -> list[dict]:
    path_str, rel = task
    return _scan_one_file_leaks(Path(path_str), rel, _WORKER_STATE.get("secret_regex"))


def check_path(target: str | Path, map_path: str | Path | None = None,
               *, workers: int | None = None) -> list[dict]:
    """Quét chống rò rỉ: trả về danh sách rò rỉ (rỗng = sạch 100%)."""
    src = Path(target)
    if not src.exists():
        raise FileNotFoundError(f"Không tìm thấy nguồn kiểm tra: {src}")

    secret_pattern = None
    secret_regex = None
    if map_path and Path(map_path).is_file():
        sm = SecretMap.load(map_path)
        secret_pattern = _build_secret_pattern(sm.forward)
        if secret_pattern:
            secret_regex = re.compile(secret_pattern)

    files = _iter_target_files(src, include_nessus=True)
    tasks = [(f, f.name if src.is_file() else f.relative_to(src).as_posix()) for f in files]
    w = resolve_workers(workers)
    total = len(tasks)
    leaks: list[dict] = []
    if total >= 2 and w > 1:
        pool_n = min(w, total)
        with ProcessPoolExecutor(
            max_workers=pool_n,
            initializer=_init_check_worker,
            initargs=(secret_pattern,),
        ) as ex:
            futs = [ex.submit(_worker_check_file, (str(f), rel)) for f, rel in tasks]
            for idx, fut in enumerate(futs, 1):
                leaks.extend(fut.result())
                _progress_step(idx, total, "check")
    else:
        for idx, (f, rel) in enumerate(tasks, 1):
            leaks.extend(_scan_one_file_leaks(f, rel, secret_regex))
            _progress_step(idx, total, "check")
    return leaks


# ---------------------------------------------------------------- giải mã tại chỗ trên outputs/
def find_secret_map(project_name_or_dir: str | Path, root: Path | None = None) -> Path | None:
    """Tìm SecretMap: ưu tiên map tổng `projects/_shared/.secret_map.json`.

    Tương thích ngược: map riêng cũ trong `projects/<DuAn>/` vẫn được tìm
    nếu map tổng chưa tồn tại.
    """
    base = Path(root) if root is not None else Path(".")
    p = Path(project_name_or_dir)
    is_file_hint = p.is_file() or (not p.is_dir() and p.suffix.lower() in (TEXT_EXTS | {".xlsx", ".docx", ".pdf"}))
    if is_file_hint:
        name = (p.parent.parent.name if p.parent.name == "work" else p.parent.name).strip()
    else:
        name = (p.parent.name if p.name == "work" else p.name).strip()
    if not name:
        return None
    candidates = [name]
    stripped = re.sub(r"_v\d+$", "", name)
    if stripped and stripped not in candidates:
        candidates.append(stripped)

    proj_root = base / "projects"
    shared_map = proj_root / "_shared" / ".secret_map.json"
    if shared_map.is_file():
        return shared_map
    if proj_root.is_dir():
        for cand_name in candidates:
            cand = proj_root / cand_name / ".secret_map.json"
            if cand.is_file():
                return cand

    maps_dir = base / "Masked" / ".maps"
    if not maps_dir.is_dir():
        return None
    for cand_name in candidates:
        cand = maps_dir / f"{cand_name}_secret_map.json"
        if cand.is_file():
            return cand
    return None


def _compile_reverse_matcher(sm: SecretMap) -> tuple[re.Pattern | None, dict[str, str]]:
    keys = sorted((k for k in sm.reverse if k), key=lambda s: (-len(s), s))
    if not keys:
        return None, {}
    ci_rev = {k.casefold(): v for k, v in sm.reverse.items() if sm.categories.get(v) in _CI_CATS}
    return re.compile("|".join(_token_pattern(k) for k in keys)), ci_rev


def _scan_plain_masked(text: str, rel_label: str, loc: str,
                       map_regex: re.Pattern | None, rev_map: dict[str, str],
                       ci_rev: dict[str, str], hits: list[dict]) -> None:
    matched_spans: list[tuple[int, int]] = []
    if map_regex is not None:
        for m in map_regex.finditer(text):
            tok = m.group(0)
            real = rev_map.get(tok)
            if real is None:
                real = ci_rev.get(tok.casefold())
            if real is not None:
                hits.append({"file": rel_label, "location": loc, "fake": tok, "real": real})
                matched_spans.append((m.start(), m.end()))
    for m in _FAKE_TOKEN_INLINE_RE.finditer(text):
        if any(not (m.end() <= s or m.start() >= e) for s, e in matched_spans):
            continue
        tok = m.group(0)
        real = rev_map.get(tok)
        if real is None:
            real = ci_rev.get(tok.casefold())
        hits.append({"file": rel_label, "location": loc, "fake": tok, "real": real})


def _scan_masked_text(text: str, rel_label: str, loc: str,
                      map_regex: re.Pattern | None, rev_map: dict[str, str],
                      ci_rev: dict[str, str], hits: list[dict]) -> None:
    if not text:
        return
    if text.startswith("="):
        for m in re.finditer(r'"((?:[^"]|"")*)"', text):
            _scan_plain_masked(m.group(1), rel_label, f"{loc}[formula]",
                               map_regex, rev_map, ci_rev, hits)
        return
    _scan_plain_masked(text, rel_label, loc, map_regex, rev_map, ci_rev, hits)


def detect_masked_tokens(target: str | Path, map_path: str | Path | None = None,
                         *, extensions: set[str] | None = None,
                         include_nessus: bool = False) -> list[dict]:
    """Phát hiện token ẩn danh (`192.0.2.x`, `HOST-xx`, …) trong `.xlsx` / văn bản."""
    src = Path(target)
    if not src.exists():
        raise FileNotFoundError(f"Không tìm thấy nguồn kiểm tra: {src}")

    exts = ({".xlsx"} | TEXT_EXTS) if extensions is None else {e.lower() for e in extensions}
    if not include_nessus:
        exts -= SKIP_EXTS_DEFAULT
    map_regex: re.Pattern | None = None
    rev_map: dict[str, str] = {}
    ci_rev: dict[str, str] = {}
    if map_path and Path(map_path).is_file():
        sm = SecretMap.load(map_path)
        map_regex, ci_rev = _compile_reverse_matcher(sm)
        rev_map = sm.reverse

    hits: list[dict] = []
    for f in _iter_target_files(src, include_nessus=include_nessus):
        if f.suffix.lower() not in exts:
            continue
        rel = f.name if src.is_file() else f.relative_to(src).as_posix()
        ext = f.suffix.lower()
        if ext in TEXT_EXTS:
            with f.open("r", encoding="utf-8-sig", errors="replace") as fh:
                for ln, line in enumerate(fh, 1):
                    _scan_masked_text(line.rstrip("\r\n"), rel, f"line:{ln}",
                                      map_regex, rev_map, ci_rev, hits)
        elif ext == ".xlsx":
            for loc, val in _extract_xlsx_texts(f):
                _scan_masked_text(val, rel, loc, map_regex, rev_map, ci_rev, hits)
        elif ext == ".docx":
            for loc, val in _extract_docx_texts(f):
                _scan_masked_text(val, rel, loc, map_regex, rev_map, ci_rev, hits)
    return hits


def _scan_file_masked_tokens(path: Path, rel: str,
                             map_regex: re.Pattern | None,
                             rev_map: dict[str, str],
                             ci_rev: dict[str, str]) -> list[dict]:
    hits: list[dict] = []
    ext = path.suffix.lower()
    if ext in TEXT_EXTS:
        with path.open("r", encoding="utf-8-sig", errors="replace") as fh:
            for ln, line in enumerate(fh, 1):
                _scan_masked_text(line.rstrip("\r\n"), rel, f"line:{ln}",
                                  map_regex, rev_map, ci_rev, hits)
    elif ext == ".xlsx":
        for loc, val in _extract_xlsx_texts(path):
            _scan_masked_text(val, rel, loc, map_regex, rev_map, ci_rev, hits)
    elif ext == ".docx":
        for loc, val in _extract_docx_texts(path):
            _scan_masked_text(val, rel, loc, map_regex, rev_map, ci_rev, hits)
    return hits


def _init_unmask_worker(reverse: dict[str, str], ci_fakes: set[str],
                        rev_pattern: str | None, ci_rev: dict[str, str]) -> None:
    _WORKER_STATE.clear()
    _WORKER_STATE["fn"] = _build_replacer(reverse, ci_fakes)
    _WORKER_STATE["rev_map"] = reverse
    _WORKER_STATE["ci_rev"] = ci_rev
    _WORKER_STATE["map_regex"] = re.compile(rev_pattern) if rev_pattern else None


def _run_unmask_in_place_file(f: Path, rel: str, dry_run: bool,
                              fn: Callable[[str], str],
                              map_regex: re.Pattern | None,
                              rev_map: dict[str, str],
                              ci_rev: dict[str, str]) -> dict:
    found = _scan_file_masked_tokens(f, rel, map_regex, rev_map, ci_rev)
    resolved = [rec for rec in found if rec.get("real") is not None]
    unres = [rec for rec in found if rec.get("real") is None]
    if not resolved:
        return {"rel": rel, "changed": False, "resolved": [], "unresolved": unres, "locked": False}
    if dry_run:
        return {"rel": rel, "changed": True, "resolved": resolved, "unresolved": unres, "locked": False}

    tmp_f = f.with_name(f".~unmask_{f.stem}_{os.getpid()}{f.suffix}")
    locked = False
    try:
        _apply_file_transform(f, tmp_f, fn)
        os.replace(tmp_f, f)
    except PermissionError:
        locked = True
    finally:
        if tmp_f.exists():
            try:
                tmp_f.unlink()
            except OSError:
                pass
    return {"rel": rel, "changed": not locked, "resolved": resolved if not locked else [],
            "unresolved": unres, "locked": locked}


def _worker_unmask_in_place_file(task: tuple[str, str, bool]) -> dict:
    path_str, rel, dry_run = task
    return _run_unmask_in_place_file(
        Path(path_str), rel, dry_run,
        _WORKER_STATE["fn"], _WORKER_STATE["map_regex"],
        _WORKER_STATE["rev_map"], _WORKER_STATE["ci_rev"],
    )


def _run_sync_ai_file(af: Path, dst: Path, ai_rel: str, work_rel: str, dry_run: bool,
                      fn: Callable[[str], str],
                      map_regex: re.Pattern | None,
                      rev_map: dict[str, str],
                      ci_rev: dict[str, str]) -> dict:
    ext = af.suffix.lower()
    found: list[dict] = []
    if ext in (TEXT_EXTS | {".xlsx", ".docx"}):
        found = _scan_file_masked_tokens(af, work_rel, map_regex, rev_map, ci_rev)
    resolved = [h for h in found if h.get("real") is not None]
    unres = [h for h in found if h.get("real") is None]
    for h in unres:
        h["file"] = ai_rel

    if dry_run:
        return {"work_rel": work_rel, "ai_rel": ai_rel, "synced": True,
                "resolved": resolved, "unresolved": unres, "locked": False, "state": None}

    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp_f = dst.with_name(f".~sync_{dst.stem}_{os.getpid()}{dst.suffix}")
    try:
        _apply_file_transform(af, tmp_f, fn)
        os.replace(tmp_f, dst)
    except PermissionError:
        return {"work_rel": work_rel, "ai_rel": ai_rel, "synced": False,
                "resolved": [], "unresolved": unres, "locked": True, "state": None}
    finally:
        if tmp_f.exists():
            try:
                tmp_f.unlink()
            except OSError:
                pass

    state = {
        "ai_rel": ai_rel,
        "src_sha256": _sha256_file(dst),
        "src_mtime_ns": dst.stat().st_mtime_ns,
        "ai_sha256": _sha256_file(af),
        "ai_mtime_ns": af.stat().st_mtime_ns,
    }
    return {"work_rel": work_rel, "ai_rel": ai_rel, "synced": True,
            "resolved": resolved, "unresolved": unres, "locked": False, "state": state}


def _worker_sync_ai_file(task: tuple[str, str, str, str, bool]) -> dict:
    af_str, dst_str, ai_rel, work_rel, dry_run = task
    return _run_sync_ai_file(
        Path(af_str), Path(dst_str), ai_rel, work_rel, dry_run,
        _WORKER_STATE["fn"], _WORKER_STATE["map_regex"],
        _WORKER_STATE["rev_map"], _WORKER_STATE["ci_rev"],
    )


def unmask_in_place(target: str | Path, map_path: str | Path,
                    *, dry_run: bool = False,
                    extensions: set[str] | None = None,
                    include_nessus: bool = False,
                    workers: int | None = None) -> dict:
    """Giải mã tại chỗ token ẩn danh khớp `secret_map.json` bằng ghi đè nguyên tử (`os.replace`)."""
    src = Path(target)
    if not src.exists():
        raise FileNotFoundError(f"Không tìm thấy nguồn giải mã: {src}")
    mpath = Path(map_path)
    if not mpath.is_file():
        raise FileNotFoundError(f"Không tìm thấy bảng ánh xạ: {mpath}")

    exts = {".xlsx"} if extensions is None else {e.lower() for e in extensions}
    if not include_nessus:
        exts -= SKIP_EXTS_DEFAULT
    sm = SecretMap.load(mpath)
    ci_fakes = {fake for fake, real in sm.reverse.items() if sm.categories.get(real) in _CI_CATS}
    fn = _build_replacer(sm.reverse, ci_fakes)
    rev_pattern = _build_reverse_pattern(sm.reverse)
    map_regex = re.compile(rev_pattern) if rev_pattern else None
    ci_rev = {k.casefold(): v for k, v in sm.reverse.items() if sm.categories.get(v) in _CI_CATS}

    raw_files, skipped_nessus = _collect_target_files(src, include_nessus=include_nessus)
    candidates = [f for f in raw_files if f.suffix.lower() in exts]
    tasks = [(f, f.name if src.is_file() else f.relative_to(src).as_posix()) for f in candidates]

    w = resolve_workers(workers)
    total = len(tasks)
    if total >= 2 and w > 1:
        pool_n = min(w, total)
        with ProcessPoolExecutor(
            max_workers=pool_n,
            initializer=_init_unmask_worker,
            initargs=(sm.reverse, ci_fakes, rev_pattern, ci_rev),
        ) as ex:
            futs = [ex.submit(_worker_unmask_in_place_file, (str(f), rel, dry_run)) for f, rel in tasks]
            results = []
            for idx, fut in enumerate(futs, 1):
                results.append(fut.result())
                _progress_step(idx, total, "unmask")
    else:
        results = []
        for idx, (f, rel) in enumerate(tasks, 1):
            results.append(_run_unmask_in_place_file(f, rel, dry_run, fn, map_regex, sm.reverse, ci_rev))
            _progress_step(idx, total, "unmask")

    files_changed: list[str] = []
    hits: list[dict] = []
    unresolved: list[dict] = []
    locked: list[str] = []
    replacements = 0
    for item in results:
        unresolved.extend(item["unresolved"])
        if item["locked"]:
            locked.append(item["rel"])
        if item["changed"]:
            files_changed.append(item["rel"])
            hits.extend(item["resolved"])
            replacements += len(item["resolved"])

    return {
        "files_scanned": len(candidates),
        "files_changed": files_changed,
        "replacements": replacements,
        "hits": hits,
        "unresolved": unresolved,
        "locked": locked,
        "map": str(mpath),
        "skipped_nessus": skipped_nessus,
    }


def _resolve_map_for_target(target: Path, map_arg: str | Path | None, root: Path | None) -> Path | None:
    if map_arg:
        cand = Path(map_arg)
        if cand.is_file():
            return cand
        print(f"  [WARN] không thấy secret_map: {cand}")
        return None
    search_dir = target.parent if target.is_file() else target
    cur = search_dir
    for _ in range(4):
        cand = cur / ".secret_map.json"
        if cand.is_file():
            return cand
        if cur.parent == cur:
            break
        cur = cur.parent
    roots: list[Path] = [search_dir.parent.parent, search_dir.parent]
    if root is not None:
        roots.append(Path(root))
    for base in roots:
        hit = find_secret_map(search_dir, root=base)
        if hit is not None:
            return hit
    return None


def auto_unmask_xlsx(target: str | Path, map_arg: str | Path | None = None,
                     no_unmask: bool = False, root: Path | None = None,
                     *, workers: int | None = None) -> dict | None:
    """Tự giải mã token ẩn danh trên file/thư mục Excel trước bước tổng hợp; cảnh báo khi thiếu map."""
    tpath = Path(target)
    exts = {".xlsx"}
    map_path = None if no_unmask else _resolve_map_for_target(tpath, map_arg, root)
    if map_path is not None:
        res = unmask_in_place(tpath, map_path, extensions=exts, workers=workers)
        if res["replacements"]:
            try:
                map_lbl = map_path.relative_to(root).as_posix() if root else str(map_path)
            except ValueError:
                map_lbl = str(map_path)
            print(f"  [INFO] Tự động giải mã {res['replacements']} token ẩn danh "
                  f"trong {len(res['files_changed'])} file Excel (từ {map_lbl})")
        if res["locked"]:
            print(f"  [WARN] Không thể ghi đè file đang mở Excel: {', '.join(res['locked'])} "
                  f"— hãy đóng Excel rồi chạy lại để cập nhật dữ liệu thật.")
        if res["unresolved"]:
            samples = ", ".join(f"{x['fake']} ({x['file']}!{x['location']})"
                                for x in res["unresolved"][:5])
            print(f"  [WARN] Còn {len(res['unresolved'])} chuỗi dạng ẩn danh không có trong secret_map "
                  f"(vd: {samples}).")
        return res

    found = detect_masked_tokens(tpath, map_path=None, extensions=exts)
    if found:
        samples = ", ".join(f"{x['fake']} ({x['file']}!{x['location']})" for x in found[:5])
        print(f"  [WARN] Phát hiện {len(found)} token dạng ẩn danh trong Excel "
              f"(vd: {samples}) — kiểm tra tránh lọt vào báo cáo.")
    return None


def _dest_from_state_key(state_key: str, work_dir: Path, report_dir: Path) -> tuple[str, Path]:
    if state_key.startswith("report/"):
        return "report", report_dir / state_key[len("report/"):]
    return "work", work_dir / state_key


def _route_ai_rel(ai_rel: str, fn: Callable[[str], str],
                  work_dir: Path, report_dir: Path) -> tuple[str, str, Path] | None:
    """Ánh xạ `ai_rel` trong ai_workspace/ -> (zone, state_key, dst_path); bỏ qua input/."""
    if ai_rel.startswith("input/"):
        return None
    if ai_rel.startswith("report/"):
        sub = ai_rel[len("report/"):]
        unmasked_sub = _rewrite_rel_path_keep_prefix(Path(sub), fn).as_posix()
        return ("report", f"report/{unmasked_sub}", report_dir / unmasked_sub)
    unmasked_rel = _rewrite_rel_path_keep_prefix(Path(ai_rel), fn).as_posix()
    return ("work", unmasked_rel, work_dir / unmasked_rel)


def find_modified_ai_files(project_paths, *, include_nessus: bool = False) -> list[str]:
    """Liệt kê các file trong `ai_workspace/<DuAn>/` có thay đổi sau lần mask gần nhất."""
    ai_dir = Path(project_paths.ai_dir)
    if not ai_dir.is_dir():
        return []
    mpath = Path(project_paths.secret_map_path)
    sm = SecretMap.load(mpath) if mpath.is_file() else SecretMap()
    by_ai_rel: dict[str, tuple[str, dict]] = {}
    for wrel, st in sm.files.items():
        if isinstance(st, dict) and st.get("ai_rel"):
            by_ai_rel[str(st["ai_rel"])] = (wrel, st)

    work_dir = Path(project_paths.work_dir)
    report_dir = Path(getattr(project_paths, "report_dir", project_paths.root / "report"))
    ci_fakes = {fake for fake, real in sm.reverse.items() if sm.categories.get(real) in _CI_CATS}
    fn = _build_replacer(sm.reverse, ci_fakes) if sm.reverse else (lambda s: s)

    files, _ = _collect_target_files(ai_dir, include_nessus=include_nessus)
    changed: list[str] = []
    for af in files:
        ai_rel = af.relative_to(ai_dir).as_posix()
        if ai_rel.startswith("input/"):
            continue
        rec = by_ai_rel.get(ai_rel)
        if rec is not None:
            state_key, st = rec
            _, dst_f = _dest_from_state_key(state_key, work_dir, report_dir)
            if _sha256_file(af) != st.get("ai_sha256") or not dst_f.is_file():
                changed.append(ai_rel)
        else:
            routed = _route_ai_rel(ai_rel, fn, work_dir, report_dir)
            if routed is None:
                continue
            _, _, dst = routed
            if not dst.exists() or af.stat().st_mtime_ns > dst.stat().st_mtime_ns:
                changed.append(ai_rel)
    return sorted(changed)


def sync_unmask_project(project_paths, *, dry_run: bool = False,
                        from_ai: bool = True, in_place: bool = True,
                        include_nessus: bool = False,
                        workers: int | None = None,
                        force: bool = False) -> dict:
    """Đồng bộ & giải mã từ `ai_workspace/<DuAn>/` về `work/` và `report/` + giải mã tại chỗ `work/`."""
    mpath = Path(project_paths.secret_map_path)
    if not mpath.is_file():
        raise FileNotFoundError(
            f"Không tìm thấy {mpath.name} cho dự án '{project_paths.name}' — hãy chạy `ncs.py mask {project_paths.name}` trước."
        )

    sm = SecretMap.load(mpath)
    ci_fakes = {fake for fake, real in sm.reverse.items() if sm.categories.get(real) in _CI_CATS}
    fn = _build_replacer(sm.reverse, ci_fakes)
    rev_pattern = _build_reverse_pattern(sm.reverse)
    map_regex = re.compile(rev_pattern) if rev_pattern else None
    ci_rev = {k.casefold(): v for k, v in sm.reverse.items() if sm.categories.get(v) in _CI_CATS}
    w = resolve_workers(workers)

    ai_dir = Path(project_paths.ai_dir)
    work_dir = Path(project_paths.work_dir)
    report_dir = Path(getattr(project_paths, "report_dir", project_paths.root / "report"))
    synced_files: list[str] = []
    synced_work_files: list[str] = []
    synced_report_files: list[str] = []
    toc_updated: list[str] = []
    toc_warnings: list[str] = []
    sync_hits: list[dict] = []
    unresolved: list[dict] = []
    locked: list[str] = []
    skipped_nessus = 0

    if from_ai and ai_dir.is_dir():
        by_ai_rel: dict[str, tuple[str, dict]] = {
            str(st["ai_rel"]): (wrel, st)
            for wrel, st in sm.files.items()
            if isinstance(st, dict) and st.get("ai_rel")
        }
        ai_files, sk_ai = _collect_target_files(ai_dir, include_nessus=include_nessus)
        skipped_nessus += sk_ai

        sync_tasks: list[tuple[Path, Path, str, str]] = []
        route_zone: dict[str, tuple[str, Path]] = {}
        for af in ai_files:
            ai_rel = af.relative_to(ai_dir).as_posix()
            if ai_rel.startswith("input/"):
                continue
            rec = by_ai_rel.get(ai_rel)
            if rec is not None:
                state_key, st = rec
                zone, dst = _dest_from_state_key(state_key, work_dir, report_dir)
                needs_sync = bool(force) or (_sha256_file(af) != st.get("ai_sha256")) or (not dst.is_file())
            else:
                routed = _route_ai_rel(ai_rel, fn, work_dir, report_dir)
                if routed is None:
                    continue
                zone, state_key, dst = routed
                needs_sync = bool(force) or (not dst.exists()) or (af.stat().st_mtime_ns > dst.stat().st_mtime_ns)
            if needs_sync:
                if not dry_run:
                    dst.parent.mkdir(parents=True, exist_ok=True)
                sync_tasks.append((af, dst, ai_rel, state_key))
                route_zone[state_key] = (zone, dst)

        total = len(sync_tasks)
        if total >= 2 and w > 1:
            pool_n = min(w, total)
            with ProcessPoolExecutor(
                max_workers=pool_n,
                initializer=_init_unmask_worker,
                initargs=(sm.reverse, ci_fakes, rev_pattern, ci_rev),
            ) as ex:
                futs = [
                    ex.submit(_worker_sync_ai_file, (str(af), str(dst), ai_rel, state_key, dry_run))
                    for af, dst, ai_rel, state_key in sync_tasks
                ]
                sync_results = []
                for idx, fut in enumerate(futs, 1):
                    sync_results.append(fut.result())
                    _progress_step(idx, total, "sync-unmask")
        else:
            sync_results = []
            for idx, (af, dst, ai_rel, state_key) in enumerate(sync_tasks, 1):
                sync_results.append(_run_sync_ai_file(
                    af, dst, ai_rel, state_key, dry_run, fn, map_regex, sm.reverse, ci_rev,
                ))
                _progress_step(idx, total, "sync-unmask")

        report_docx_to_update: list[tuple[str, Path]] = []
        for item in sync_results:
            unresolved.extend(item["unresolved"])
            skey = item["work_rel"]
            zone, dst_p = route_zone.get(skey, ("work", work_dir / skey))
            if item["locked"]:
                locked.append(skey)
            if item["synced"]:
                synced_files.append(skey)
                if zone == "report":
                    synced_report_files.append(skey)
                    if not dry_run and dst_p.suffix.lower() == ".docx":
                        report_docx_to_update.append((skey, dst_p))
                else:
                    synced_work_files.append(skey)
                sync_hits.extend(item["resolved"])
                if item["state"] is not None:
                    sm.files[skey] = item["state"]

        if not dry_run and synced_files:
            sm.save(mpath)

        if report_docx_to_update:
            try:
                from . import report as report_mod
                for skey, dst_p in report_docx_to_update:
                    ok, err = report_mod.update_toc(dst_p)
                    if ok:
                        toc_updated.append(skey)
                    elif err:
                        toc_warnings.append(f"{skey}: {err}")
            except Exception as exc:
                toc_warnings.append(str(exc))

    in_place_res = {
        "files_scanned": 0,
        "files_changed": [],
        "replacements": 0,
        "hits": [],
        "unresolved": [],
        "locked": [],
        "skipped_nessus": 0,
    }
    if in_place and work_dir.is_dir():
        exts = {".xlsx", ".nessus"} if include_nessus else {".xlsx"}
        in_place_res = unmask_in_place(
            work_dir, mpath, dry_run=dry_run, extensions=exts,
            include_nessus=include_nessus, workers=workers,
        )
        skipped_nessus += int(in_place_res.get("skipped_nessus") or 0)
        for lk in in_place_res.get("locked") or []:
            if lk not in locked:
                locked.append(lk)
        unresolved.extend(in_place_res.get("unresolved") or [])

    return {
        "map": str(mpath),
        "synced_files": synced_files,
        "synced_work_files": synced_work_files,
        "synced_report_files": synced_report_files,
        "toc_updated": toc_updated,
        "toc_warnings": toc_warnings,
        "sync_hits": sync_hits,
        "in_place_files": in_place_res["files_changed"],
        "in_place_replacements": in_place_res["replacements"],
        "in_place_hits": in_place_res["hits"],
        "files_scanned": in_place_res["files_scanned"],
        "locked": locked,
        "unresolved": unresolved,
        "skipped_nessus": skipped_nessus,
    }
