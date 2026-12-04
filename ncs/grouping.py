"""Gom nhóm lỗ hổng theo Docs/VA_Grouped.txt.

Group_Key = [Sản phẩm / Hệ điều hành] + [Loại xử lý]
Loại xử lý chỉ có 3: Patch/Upgrade · Config · Specific.

3 chốt an toàn:
  Chốt 1 — không trộn tầng ưu tiên; mức độ nhóm = MAX; giữ đếm riêng C/H/M/L.
  Chốt 2 — tiêu đề nhóm tự sinh chuỗi phân rã + CVSS cao nhất.
  Chốt 3 — Zero-Miss Check trước khi xuất: SUM(Crit nhóm) == Crit gốc, tương tự High.
"""
from __future__ import annotations

import re
from collections import defaultdict

from .theme import SEV_CRIT, SEV_HIGH, SEV_INT, SEV_LOW, SEV_MED, SEV_ORDER

# ---------------------------------------------------------------- CPE → tên đẹp
CPE_BRAND = {
    ("microsoft", ".net_core"): ".NET Core",
    ("microsoft", "asp.net_core"): "ASP.NET Core",
    ("microsoft", ".net_framework"): "Microsoft .NET Framework",
    ("microsoft", "windows"): "Microsoft Windows",
    ("microsoft", "windows_server"): "Microsoft Windows Server",
    ("vmware", "tools"): "VMware Tools",
    ("microsoft", "azure_stack_hci"): "Azure Stack HCI",
    ("linux", "linux_kernel"): "Linux Kernel",
    ("apache", "http_server"): "Apache HTTP Server",
    ("apache", "tomcat"): "Apache Tomcat",
    ("openbsd", "openssh"): "OpenSSH",
    ("openssl", "openssl"): "OpenSSL",
    ("php", "php"): "PHP",
    ("python", "python"): "Python",
    ("oracle", "mysql"): "MySQL",
    ("postgresql", "postgresql"): "PostgreSQL",
    ("isc", "bind"): "BIND",
    ("nginx", "nginx"): "Nginx",
    ("samba", "samba"): "Samba",
    ("curl", "curl"): "curl",
    ("gnu", "glibc"): "GNU C Library",
}

_BRAND_WORDS = {
    "php": "PHP", "ssl": "SSL", "tls": "TLS", "smb": "SMB", "ssh": "SSH",
    "snmp": "SNMP", "rdp": "RDP", "http": "HTTP", "https": "HTTPS",
    "dns": "DNS", "ntp": "NTP", "ftp": "FTP", "icmp": "ICMP", "sql": "SQL",
    "api": "API", "usn": "USN", "cve": "CVE", "kb": "KB", "eol": "EoL",
    "openssl": "OpenSSL", "openssh": "OpenSSH", "nginx": "Nginx",
    "tomcat": "Tomcat", "vmware": "VMware", "microsoft": "Microsoft",
    "windows": "Windows", "linux": "Linux", "ubuntu": "Ubuntu",
    "apache": "Apache", "java": "Java", "jre": "JRE", "jdk": "JDK",
}

# Tên sản phẩm cần viết đúng thương hiệu (khớp sau khi ghép token)
_BRAND_FIX = [
    (r"(?i)\bmicrosoft\s*\.?\s*net\s*core\b", ".NET Core"),
    (r"(?i)\bmicrosoft\s*\.?\s*net\s*framework\b", "Microsoft .NET Framework"),
    (r"(?i)\basp\s*\.?\s*net\s*core\b", "ASP.NET Core"),
    (r"(?i)\bazure\s*stack\s*hci\b", "Azure Stack HCI"),
    (r"(?i)\bvmware\s*tools\b", "VMware Tools"),
    (r"(?i)\blinux\s*kernel\b", "Linux Kernel"),
    (r"(?i)\bapache\s*http\s*server\b", "Apache HTTP Server"),
    (r"(?i)\bapache\s*tomcat\b", "Apache Tomcat"),
    (r"(?i)\bgnu\s*c\s*library\b", "GNU C Library"),
    (r"(?i)^tls$", "TLS/SSL"),
]


def _brand_fix(text: str) -> str:
    out = text
    for pat, rep in _BRAND_FIX:
        out = re.sub(pat, rep, out)
    return out


def _pretty_tokens(text: str) -> str:
    out = []
    for tok in re.split(r"[\s_]+", text.strip()):
        if not tok:
            continue
        low = tok.lower()
        if low in _BRAND_WORDS:
            out.append(_BRAND_WORDS[low])
        elif re.fullmatch(r"[\d.\-+x]+", tok):
            out.append(tok)
        elif tok[0].isalpha():
            out.append(tok[0].upper() + tok[1:])
        else:
            out.append(tok)
    return " ".join(out)


# Ưu tiên CPE hệ điều hành: càng cụ thể càng đứng trước
_OS_PRIORITY = [
    ("windows_server", 0), ("windows", 1), ("azure_stack_hci", 2),
    ("ubuntu_linux", 3), ("debian_linux", 3), ("centos", 3), ("redhat", 3),
    ("rocky_linux", 3), ("almalinux", 3), ("oracle_linux", 3), ("suse", 3),
    ("linux_kernel", 4),
]


def _os_rank(product: str) -> int:
    for key, rank in _OS_PRIORITY:
        if product.startswith(key):
            return rank
    return 9


def _split_cpes(cpes: list[str]) -> list[str]:
    """Một thẻ <cpe> có thể chứa nhiều CPE phân tách bởi xuống dòng."""
    out = []
    for raw in cpes or []:
        for tok in re.split(r"[\s,]+", (raw or "").strip()):
            if tok.lower().startswith("cpe:"):
                out.append(tok)
    return out


def product_from_cpe(cpes: list[str]) -> str:
    """cpe:/a:vendor:product[:ver] → tên sản phẩm. CPE hệ điều hành được ưu tiên."""
    app, os_best, os_rank = "", "", 99
    for cpe in _split_cpes(cpes):
        parts = cpe.split(":")
        if len(parts) < 4 or not parts[1].startswith("/"):
            continue
        kind = parts[1].lstrip("/")
        vendor, product = parts[2].lower(), parts[3].lower()
        if product in ("any", "*", "all", ""):
            continue
        name = CPE_BRAND.get((vendor, product)) or _pretty_tokens(product)
        if kind == "o":
            r = _os_rank(product)
            if r < os_rank:
                os_best, os_rank = name, r
        elif kind == "a" and not app:
            app = name
    return os_best or app


# ---------------------------------------------------------------- plugin_name → product
_STRIP_HEAD = re.compile(r"^(?:Multiple|Unsupported|Obsolete)\s+", re.I)
_STRIP_TAIL = re.compile(
    r"\s*(?:\((?:[^()]*)\)\s*)*$")
_SUFFIX = re.compile(
    r"\s*(?:SEoL|EoL|End\s*of\s*Life|Unsupported\s+Version|Obsolete\s+Version|"
    r"Multiple\s+Vulnerabilit(?:y|ies)|Vulnerabilit(?:y|ies)|"
    r"Security\s+Updates?|Detection|Checks?|Information|Advisory|"
    r"Remote\s+Date\s+Disclosure|Not\s+Required|Not\s+Enabled)\s*$", re.I)
_VER_CUT = re.compile(
    r"\s*(?:<|>|=|before|prior to|earlier than|\bversion\b|\bv?\d+(?:\.\d+)+)", re.I)


def product_from_name(name: str) -> str:
    n = (name or "").strip()
    n = _STRIP_HEAD.sub("", n)
    for sep in (" : ", ": ", " - ", " — "):
        if sep in n:
            n = n.split(sep)[0]
    n = n.split("<")[0]
    n = _STRIP_TAIL.sub("", n)
    for _ in range(3):
        new = _SUFFIX.sub("", n).strip(" :-–—,")
        if new == n:
            break
        n = new
    n = _VER_CUT.split(n)[0].strip(" :-–—,")
    if not n or len(n) > 60:
        return ""
    return _brand_fix(_pretty_tokens(n))


# ---------------------------------------------------------------- protocol fallback
PROTO_RULES = [
    (r"\bssl\b|\btls\b|cipher|certificate|sweet32|rc4|3des|renegotiation|hsts|ocsp",
     "TLS/SSL"),
    (r"\bsmb\b|netbios|llmnr|signing", "SMB"),
    (r"\bssh\b|sshd", "SSH"),
    (r"\bsnmp\b", "SNMP"),
    (r"\brdp\b|terminal services|remote desktop", "RDP"),
    (r"icmp|timestamp", "ICMP"),
    (r"\bhttp\b|\bweb\b|trace|track|put method|directory listing", "HTTP"),
    (r"\bdns\b", "DNS"),
    (r"\bntp\b", "NTP"),
    (r"\bftp\b", "FTP"),
    (r"\bsmtp\b|mail", "SMTP"),
    (r"\bldap\b", "LDAP"),
]


def protocol_of(name: str, svcs: list[str] | None = None) -> str:
    low = (name or "").lower()
    for pat, label in PROTO_RULES:
        if re.search(pat, low):
            return label
    for s in svcs or []:
        s = (s or "").lower()
        if s in ("www", "http", "https"):
            return "HTTP"
        if s in ("ssl", "tls"):
            return "TLS/SSL"
    return ""


# ---------------------------------------------------------------- loại xử lý
PATCH_PAT = re.compile(
    r"end of life|unsupported|seol|\beol\b|obsolete|no longer supported|"
    r"security update|security updates|cumulative update|\bkb\d{5,}|"
    r"missing (?:security )?(?:update|patch)|"
    r"vulnerabilit(?:y|ies)|"
    r"<|prior to|before version|outdated|"
    r"\busn-\d+|advisory", re.I)

CONFIG_PAT = re.compile(
    r"\bssl\b|\btls\b|cipher|certificate|sweet32|rc4|3des|renegotiation|hsts|ocsp|"
    r"smb signing|signing not required|"
    r"nla\b|network level authentication|"
    r"icmp timestamp|timestamp request|"
    r"http trace|http track|trace method|track method|"
    r"unquoted service path|service path|"
    r"microcode|spectre|meltdown|speculative|\bbhi\b|\bmds\b|"
    r"mitigation|enablecertpaddingcheck|"
    r"anonymous ftp|cleartext|plaintext|unencrypted|"
    r"default (?:account|password|credential)|"
    r"directory listing|web server.*information|"
    r"terminal services|rdp.*encryption|"
    r"snmp.*community|snmp.*public|"
    r"tls 1\.[01]|sslv[23]|sslv2", re.I)


def action_of(row: dict) -> str:
    name = (row.get("plugin_name") or "")
    low = name.lower()
    fam = (row.get("plugin_family") or "").lower()
    if CONFIG_PAT.search(low):
        # cấu hình thắng khi plugin thuần cấu hình (không kèm version constraint)
        if not re.search(r"<\s*\d", low):
            return "Config"
    if PATCH_PAT.search(low) or fam.startswith(("windows : microsoft bulletins",
                                                "ubuntu local", "debian local",
                                                "centos local", "red hat local",
                                                "amazon linux local", "oracle linux local")):
        return "Patch"
    if CONFIG_PAT.search(low):
        return "Config"
    return "Specific"


ACTION_LABEL = {
    "Patch": "Nâng cấp / Vá phiên bản",
    "Config": "Chỉnh cấu hình",
    "Specific": "Lỗ hổng đặc thù",
}


def product_of(row: dict) -> str:
    name = row.get("plugin_name") or ""
    svcs = row.get("svcs") or []
    act = action_of(row)
    # 1) Lỗi cấu hình → tên giao thức (cách sửa nằm ở cấu hình giao thức)
    if act == "Config":
        proto = protocol_of(name, svcs)
        if proto:
            return proto
    # 2) CPE là chuẩn nhất
    p = product_from_cpe(row.get("cpes") or [])
    if p:
        return p
    # 3) Tiền tố plugin_name
    p = product_from_name(name)
    if p:
        return p
    # 4) Giao thức / Khác
    return protocol_of(name, svcs) or "Khác"


def group_key(row: dict) -> tuple[str, str, str]:
    prod = product_of(row)
    act = action_of(row)
    return prod, act, f"{prod}||{act}"


# ---------------------------------------------------------------- gom nhóm
def _uniq_join(items, limit=6, more="(+{n})"):
    seen, out = set(), []
    for it in items:
        s = (it or "").strip()
        if not s or s in seen:
            continue
        seen.add(s)
        out.append(s)
    if len(out) <= limit:
        return "; ".join(out), 0
    return "; ".join(out[:limit]), len(out) - limit


def _top_cves(rows, limit=10):
    scored = {}
    for r in rows:
        sc = r.get("cvss3") or r.get("cvss2") or 0.0
        for cve in r.get("cves") or []:
            scored[cve] = max(scored.get(cve, 0.0), sc)
    if not scored:
        return "—", 0
    ordered = sorted(scored.items(), key=lambda kv: (-kv[1], kv[0]))
    head = [k for k, _ in ordered[:limit]]
    hidden = len(ordered) - len(head)
    txt = ", ".join(head) + (f"; +{hidden} CVE khác" if hidden else "")
    return txt, len(ordered)


def compress_ports(ports) -> str:
    buckets, special = defaultdict(list), []
    for p in ports or []:
        m = re.fullmatch(r"(\d+)/(\w+)", str(p).strip())
        if not m:
            s = str(p).strip()
            if s and s not in special:
                special.append(s)
            continue
        buckets[m.group(2)].append(int(m.group(1)))
    parts = []
    for proto in sorted(buckets):
        nums = sorted(set(buckets[proto]))
        i = 0
        while i < len(nums):
            j = i
            while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
                j += 1
            parts.append(f"{nums[i]}/{proto}" if i == j else f"{nums[i]}-{nums[j]}/{proto}")
            i = j + 1
    return ", ".join(special + parts)


def build_groups(rows: list[dict]) -> tuple[list[dict], dict]:
    """rows = output của nessus.dedup_vulns(). Trả về (groups, counters)."""
    buckets: dict[str, list[dict]] = defaultdict(list)
    for r in rows:
        _, _, key = group_key(r)
        buckets[key].append(r)

    groups = []
    for key, members in buckets.items():
        prod, act, _ = group_key(members[0])
        counts = {SEV_CRIT: 0, SEV_HIGH: 0, SEV_MED: 0, SEV_LOW: 0}
        for m in members:
            sev = SEV_INT.get(int(m.get("severity") or 0), "Thông tin")
            if sev in counts:
                counts[sev] += 1
        sev_max = min((SEV_INT.get(int(m.get("severity") or 0), "Thông tin")
                       for m in members), key=lambda s: SEV_ORDER.get(s, 9))
        # Mức độ (báo cáo) = MAX của Rủi ro thực tế trong nhóm (bỏ dòng ⚠ nhập tay / chưa có Exposure)
        rep = [m.get("report_level") for m in members
               if m.get("report_level") and not m.get("manual")]
        rep_max = min(rep, key=lambda s: SEV_ORDER.get(s, 9)) if rep else ""
        cvss_max = max(filter(None, [m.get("cvss3") or m.get("cvss2") for m in members]),
                       default=None)
        cves, n_cve = _top_cves(members)
        mskb, n_kb = _uniq_join([k for m in members for k in (m.get("mskb") or [])], 8)
        sols, n_sol = _uniq_join([m.get("solution") for m in members], 4)
        names, n_name = _uniq_join([m.get("plugin_name") for m in members], 4)
        host_ips = sorted({m["host"].ip for m in members})
        host_names = sorted({m["host"].label for m in members})
        ports = compress_ports([p for m in members for p in (m.get("ports") or [])])
        svcs, _ = _uniq_join([s for m in members for s in (m.get("svcs") or [])], 6)
        os_list, _ = _uniq_join([m["host"].os for m in members], 4)
        scans, _ = _uniq_join([m["host"].scan_name for m in members], 3)
        dates, _ = _uniq_join([(m["host"].end or "")[:10] for m in members], 3)

        n = len(members)
        parts = []
        for label, cnt in ((SEV_CRIT, counts[SEV_CRIT]), (SEV_HIGH, counts[SEV_HIGH]),
                           (SEV_MED, counts[SEV_MED]), (SEV_LOW, counts[SEV_LOW])):
            if cnt:
                parts.append(f"{cnt} {label}")
        breakdown = f"{n} phát hiện ({', '.join(parts)})"
        if cvss_max:
            breakdown += f" — CVSS cao nhất: {cvss_max:.1f}"

        title = f"{prod} — {ACTION_LABEL[act]}"
        if act == "Patch":
            title = f"{prod} — Thiếu bản vá / phiên bản lỗi thời"

        groups.append({
            "key": key, "product": prod, "action": act,
            "title": title, "breakdown": breakdown,
            "severity": sev_max, "cvss_max": cvss_max,
            "report_level": rep_max,
            "n_crit": counts[SEV_CRIT], "n_high": counts[SEV_HIGH],
            "n_med": counts[SEV_MED], "n_low": counts[SEV_LOW],
            "n_vulns": len({m["plugin_id"] for m in members}),
            "n_instances": n,
            "hosts": host_ips, "host_names": host_names,
            "n_hosts": len(host_ips),
            "cves": cves, "n_cve": n_cve,
            "mskb": mskb or "—", "n_kb": n_kb,
            "os_list": os_list or "—",
            "plugin_names": names, "n_plugin": n_name,
            "ports": ports or "—", "svcs": svcs or "—",
            "solutions": sols or "—", "n_solution": n_sol,
            "scans": scans or "—", "dates": dates or "—",
            "members": members,
            "cwe": sorted({c for m in members for c in (m.get("cwe") or [])}),
            "kev": any(m.get("kev") for m in members),
            "synopsis": (members[0].get("synopsis") or ""),
            "description": (members[0].get("description") or ""),
        })

    groups.sort(key=lambda g: (SEV_ORDER.get(g["severity"], 9),
                               -float(g["cvss_max"] or 0), -g["n_instances"]))
    for i, g in enumerate(groups, 1):
        g["code"] = f"MC-{i:02d}"

    counters = zero_miss_check(rows, groups)
    return groups, counters


def zero_miss_check(rows: list[dict], groups: list[dict]) -> dict:
    """Chốt 3 — dừng ngay nếu lệch số lượng C/H."""
    total_crit = sum(1 for r in rows if int(r.get("severity") or 0) == 4)
    total_high = sum(1 for r in rows if int(r.get("severity") or 0) == 3)
    sum_crit = sum(g["n_crit"] for g in groups)
    sum_high = sum(g["n_high"] for g in groups)
    missing = [r.get("plugin_name") for r in rows
               if int(r.get("severity") or 0) >= 3 and not group_key(r)[2]]
    if missing:
        raise SystemExit(f"[ZERO-MISS] {len(missing)} dòng C/H không có mã nhóm: {missing[:5]}")
    if sum_crit != total_crit:
        raise SystemExit(f"[ZERO-MISS] Crit lệch: nhóm={sum_crit} gốc={total_crit}")
    if sum_high != total_high:
        raise SystemExit(f"[ZERO-MISS] High lệch: nhóm={sum_high} gốc={total_high}")
    return {"total_crit": total_crit, "total_high": total_high,
            "sum_crit": sum_crit, "sum_high": sum_high, "ok": True}
