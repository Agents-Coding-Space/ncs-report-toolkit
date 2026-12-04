"""Parser .nessus (streaming) → Host / Vuln / Audit.

Bẫy đã xử lý:
  B1. Bỏ toàn bộ subtree <Policy> (vài MB, không dùng).
  B2. Compliance item nhận diện bằng attr compliance="true" HOẶC child <compliance>.
  B3. Namespace compliance: http://www.nessus.org/cm
  B4. Item preamble (".audit - Checklist ...", "Nhóm kiểm tra riêng ...") bị loại.
  B5. plugin_output của cùng (host, plugin) có thể khác nhau theo port → dedup có đánh dấu.
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path

CM = "{http://www.nessus.org/cm}"

CODE_RE = re.compile(r"^((?:WIN|LNX|MC|TBM)-[A-Z]+-\d+)")
PREAMBLE_RE = re.compile(
    r"^(\S+\.audit\s*[-–]|Nhóm kiểm tra riêng theo vai trò|"
    r"Checklist cấu hình an toàn máy chủ|Server is Domain Controller)",
    re.I,
)


# ---------------------------------------------------------------- dataclasses
@dataclass
class Vuln:
    plugin_id: str = ""
    plugin_name: str = ""
    plugin_family: str = ""
    port: str = "0"
    svc_name: str = ""
    protocol: str = "tcp"
    severity: int = 0
    cvss3: float | None = None
    cvss3_vector: str = ""
    cvss2: float | None = None
    cvss2_vector: str = ""
    risk_factor: str = ""
    cves: list[str] = field(default_factory=list)
    mskb: list[str] = field(default_factory=list)
    xrefs: list[str] = field(default_factory=list)
    see_also: list[str] = field(default_factory=list)
    solution: str = ""
    synopsis: str = ""
    description: str = ""
    plugin_output: str = ""
    cpes: list[str] = field(default_factory=list)
    vpr: float | None = None
    kev: bool = False
    cwe: list[str] = field(default_factory=list)
    seol: bool = False
    unsupported: bool = False
    publication: str = ""
    host_ip: str = ""
    # --- trường bổ sung cho sheet "Dữ liệu gốc Nessus" ---
    plugin_type: str = ""
    script_version: str = ""
    modified: str = ""
    cvss3_temporal: float | None = None
    cvss3_temporal_vector: str = ""
    cvss2_temporal: float | None = None
    cvss2_temporal_vector: str = ""
    cvss3_impact: float | None = None
    epss: float | None = None
    exploit_available: str = ""
    exploit_ease: str = ""
    exploit_maturity: str = ""
    threat_recency: str = ""
    threat_intensity: str = ""
    threat_sources: str = ""
    age_of_vuln: str = ""
    product_coverage: str = ""
    vuln_publication: str = ""
    patch_publication: str = ""
    usn: list[str] = field(default_factory=list)
    installed_pkg: list[str] = field(default_factory=list)
    fixed_pkg: list[str] = field(default_factory=list)

    @property
    def port_label(self) -> str:
        return f"{self.port}/{self.protocol}"


@dataclass
class Audit:
    code: str = ""
    check_name: str = ""
    text: str = ""
    cap_do: str = ""
    result: str = ""            # PASSED / FAILED / WARNING / ERROR
    actual_value: str = ""
    policy_value: str = ""
    info: str = ""
    solution: str = ""
    reference: str = ""
    benchmark: str = ""
    benchmark_version: str = ""
    audit_file: str = ""
    error: str = ""
    host_ip: str = ""


@dataclass
class Host:
    ip: str = ""
    hostname: str = ""
    netbios: str = ""
    os: str = ""
    os_family: str = ""          # WIN | LNX | ""
    credentialed: bool = False
    mac: str = ""
    cpes: list[str] = field(default_factory=list)
    start: str = ""
    end: str = ""
    scan_name: str = ""
    vulns: list[Vuln] = field(default_factory=list)
    audits: list[Audit] = field(default_factory=list)
    # --- gắn từ `2. Danh mục tài sản` ---
    asset_id: str = ""
    role: str = ""
    owner: str = ""
    vlan: str = ""
    zone: str = ""
    device: str = ""
    critical: str = ""
    env: str = ""
    virt: str = ""
    note: str = ""

    @property
    def label(self) -> str:
        return self.hostname or self.netbios or self.ip


@dataclass
class ScanResult:
    hosts: list[Host] = field(default_factory=list)
    counters: dict = field(default_factory=dict)
    files: list[str] = field(default_factory=list)


# ---------------------------------------------------------------- helpers
def _txt(el, tag: str) -> str:
    if el is None:
        return ""
    node = el.find(tag)
    if node is None:
        node = el.find(CM + tag)
    return (node.text or "").strip() if node is not None else ""


def _all(el, tag: str) -> list[str]:
    out = []
    for node in el.findall(tag):
        v = (node.text or "").strip()
        if v:
            out.append(v)
    return out


def _fnum(v) -> float | None:
    try:
        f = float(v)
        return f if f > 0 else None
    except (TypeError, ValueError):
        return None


_PKG_RE = {
    "installed": re.compile(r"^\s*-?\s*Installed package\s*:\s*(.+?)\s*$", re.I | re.M),
    "fixed": re.compile(r"^\s*-?\s*Fixed package\s*:\s*(.+?)\s*$", re.I | re.M),
}


def _pkgs(output: str, kind: str) -> list[str]:
    """Bóc 'Installed package : x' / 'Fixed package : y' khỏi plugin_output."""
    return [m.strip() for m in _PKG_RE[kind].findall(output or "") if m.strip()]


def _is_compliance(el) -> bool:
    """Bẫy: cờ compliance là CHILD ELEMENT <compliance>true</compliance>,
    không phải attribute; các field compliance-* lại nằm trong namespace cm."""
    if el.get("compliance") == "true":
        return True
    flag = el.find("compliance")
    if flag is not None and (flag.text or "").strip().lower() == "true":
        return True
    if el.find(CM + "compliance") is not None:
        return True
    return el.find(CM + "compliance-check-name") is not None


def _os_family(os_text: str, cpes: list[str]) -> str:
    low = (os_text or "").lower()
    joined = " ".join(cpes).lower()
    if "windows" in low or "cpe:/o:microsoft:windows" in joined:
        return "WIN"
    if any(k in low for k in ("linux", "ubuntu", "centos", "red hat", "debian",
                              "rocky", "alma", "suse", "oracle linux")):
        return "LNX"
    if "cpe:/o:" in joined:
        if "microsoft" in joined:
            return "WIN"
        if any(k in joined for k in ("linux", "ubuntu", "debian", "centos", "redhat")):
            return "LNX"
    return ""


def parse_compliance_name(name: str) -> tuple[str, str, str]:
    """'WIN-AUTH-01 (Cấp độ 1) Đổi tên tài khoản' → (code, cap_do, text)."""
    m = CODE_RE.match(name or "")
    code = m.group(1) if m else ""
    rest = (name or "")[len(code):].strip()
    cap = ""
    mc = re.match(r"^\(([^)]*)\)\s*(.*)$", rest)
    if mc:
        cap = mc.group(1).strip()
        rest = mc.group(2).strip()
    return code, cap, rest


# ---------------------------------------------------------------- main parse
def parse_file(path: str | Path, counters: dict | None = None) -> list[Host]:
    path = Path(path)
    counters = counters if counters is not None else {}
    c = counters
    for k in ("items", "compliance", "vuln_ge1", "preamble", "audit_rows",
              "vuln_rows", "hosts"):
        c.setdefault(k, 0)
    c.setdefault("files", [])

    hosts: list[Host] = []
    cur: Host | None = None
    scan_name = ""

    context = ET.iterparse(str(path), events=("start", "end"))
    _, root = next(context)
    depth_skip = 0

    for event, el in context:
        tag = el.tag
        if event == "start":
            if tag == "Policy":
                depth_skip = 1
            elif depth_skip:
                depth_skip += 1
            elif tag == "ReportHost":
                cur = Host()
                cur.ip = el.get("name", "")
                cur.scan_name = scan_name
            continue

        # ---- end events
        if depth_skip:
            depth_skip -= 1
            continue

        if tag == "Report":
            scan_name = el.get("name", "") or scan_name

        elif tag == "ReportHost":
            if cur is not None:
                props = el.find("HostProperties")
                if props is not None:
                    for t in props.findall("tag"):
                        k = t.get("name", "")
                        v = (t.text or "").strip()
                        if not v:
                            continue
                        if k == "host-ip":
                            cur.ip = v
                        elif k == "hostname":
                            cur.hostname = v
                        elif k == "netbios-name":
                            cur.netbios = v
                        elif k in ("operating-system", "os"):
                            cur.os = cur.os or v
                        elif k == "Credentialed_Scan":
                            cur.credentialed = v.lower() == "true"
                        elif k == "mac-address":
                            cur.mac = v
                        elif k == "HOST_START":
                            cur.start = v
                        elif k == "HOST_END":
                            cur.end = v
                        elif k == "cpe" or re.fullmatch(r"cpe-\d+", k):
                            cur.cpes.append(v)
                cur.os_family = _os_family(cur.os, cur.cpes)
                hosts.append(cur)
                cur = None
            el.clear()

        elif tag == "ReportItem" and cur is not None:
            c["items"] += 1
            is_comp = _is_compliance(el)
            if is_comp:
                c["compliance"] += 1
                name = _txt(el, "compliance-check-name")
                code, cap, text = parse_compliance_name(name)
                if not code:
                    if PREAMBLE_RE.match(name or ""):
                        c["preamble"] += 1
                    else:
                        c["preamble"] += 1
                    el.clear()
                    continue
                a = Audit(
                    code=code, check_name=name, text=text, cap_do=cap,
                    result=_txt(el, "compliance-result").upper(),
                    actual_value=_txt(el, "compliance-actual-value"),
                    policy_value=_txt(el, "compliance-policy-value"),
                    info=_txt(el, "compliance-info"),
                    solution=_txt(el, "compliance-solution"),
                    reference=_txt(el, "compliance-reference"),
                    benchmark=_txt(el, "compliance-benchmark-name"),
                    benchmark_version=_txt(el, "compliance-benchmark-version"),
                    audit_file=_txt(el, "compliance-audit-file"),
                    error=_txt(el, "compliance-error"),
                    host_ip=cur.ip,
                )
                cur.audits.append(a)
                c["audit_rows"] += 1
            else:
                sev = int(el.get("severity", "0") or 0)
                if sev >= 1:
                    c["vuln_ge1"] += 1
                v = Vuln(
                    plugin_id=el.get("pluginID", ""),
                    plugin_name=el.get("pluginName", ""),
                    plugin_family=el.get("pluginFamily", ""),
                    port=el.get("port", "0"),
                    svc_name=el.get("svc_name", ""),
                    protocol=el.get("protocol", "tcp"),
                    severity=sev,
                    cvss3=_fnum(_txt(el, "cvss3_base_score")),
                    cvss3_vector=_txt(el, "cvss3_vector"),
                    cvss2=_fnum(_txt(el, "cvss_base_score")),
                    cvss2_vector=_txt(el, "cvss_vector"),
                    risk_factor=_txt(el, "risk_factor"),
                    cves=_all(el, "cve"),
                    mskb=_all(el, "mskb"),
                    xrefs=_all(el, "xref"),
                    see_also=_all(el, "see_also"),
                    solution=_txt(el, "solution"),
                    synopsis=_txt(el, "synopsis"),
                    description=_txt(el, "description"),
                    plugin_output=_txt(el, "plugin_output"),
                    cpes=_all(el, "cpe"),
                    vpr=_fnum(_txt(el, "vpr_score")),
                    kev=(el.find("cisa-known-exploited") is not None),
                    cwe=_all(el, "cwe"),
                    seol=(el.find("seol_date") is not None),
                    unsupported=_txt(el, "unsupported_by_vendor").lower() == "true",
                    publication=_txt(el, "plugin_publication_date"),
                    host_ip=cur.ip,
                    plugin_type=_txt(el, "plugin_type"),
                    script_version=_txt(el, "script_version"),
                    modified=_txt(el, "plugin_modification_date"),
                    cvss3_temporal=_fnum(_txt(el, "cvss3_temporal_score")),
                    cvss3_temporal_vector=_txt(el, "cvss3_temporal_vector"),
                    cvss2_temporal=_fnum(_txt(el, "cvss_temporal_score")),
                    cvss2_temporal_vector=_txt(el, "cvss_temporal_vector"),
                    cvss3_impact=_fnum(_txt(el, "cvssV3_impactScore")),
                    epss=_fnum(_txt(el, "epss_score")),
                    exploit_available=_txt(el, "exploit_available"),
                    exploit_ease=_txt(el, "exploitability_ease"),
                    exploit_maturity=_txt(el, "exploit_code_maturity"),
                    threat_recency=_txt(el, "threat_recency"),
                    threat_intensity=_txt(el, "threat_intensity_last_28"),
                    threat_sources=_txt(el, "threat_sources_last_28"),
                    age_of_vuln=_txt(el, "age_of_vuln"),
                    product_coverage=_txt(el, "product_coverage"),
                    vuln_publication=_txt(el, "vuln_publication_date"),
                    patch_publication=_txt(el, "patch_publication_date"),
                    usn=_all(el, "usn"),
                    installed_pkg=_pkgs(_txt(el, "plugin_output"), "installed"),
                    fixed_pkg=_pkgs(_txt(el, "plugin_output"), "fixed"),
                )
                if v.severity >= 1:
                    cur.vulns.append(v)
                    c["vuln_rows"] += 1
            el.clear()

    c["hosts"] += len(hosts)
    c["files"].append(str(path))
    return hosts


def parse_paths(paths: list[str | Path]) -> ScanResult:
    """Nhận danh sách file hoặc thư mục, trả về ScanResult đã gộp host theo IP."""
    files: list[Path] = []
    for p in paths:
        p = Path(p)
        if p.is_dir():
            files.extend(sorted(p.rglob("*.nessus")))
        elif p.exists():
            files.append(p)
    counters: dict = {}
    merged: dict[str, Host] = {}
    order: list[str] = []
    for f in files:
        for h in parse_file(f, counters):
            key = h.ip
            if key in merged:
                tgt = merged[key]
                tgt.vulns.extend(h.vulns)
                tgt.audits.extend(h.audits)
                tgt.hostname = tgt.hostname or h.hostname
                tgt.netbios = tgt.netbios or h.netbios
                tgt.os = tgt.os or h.os
                tgt.os_family = tgt.os_family or h.os_family
                tgt.mac = tgt.mac or h.mac
                tgt.credentialed = tgt.credentialed or h.credentialed
                tgt.cpes.extend(h.cpes)
            else:
                merged[key] = h
                order.append(key)
    return ScanResult(hosts=[merged[k] for k in order],
                      counters=counters,
                      files=[str(f) for f in files])


def dedup_vulns(hosts: list[Host]) -> tuple[list[dict], dict]:
    """Gộp (host, plugin) → 1 dòng; giữ mọi biến thể output/port.

    Trả về (rows, counters) với counters in được bảng đối soát.
    """
    rows: list[dict] = []
    c = {"items": 0, "pairs": 0, "multi_output": 0}
    for h in hosts:
        buckets: dict[str, dict] = {}
        for v in h.vulns:
            c["items"] += 1
            key = v.plugin_id
            b = buckets.get(key)
            if b is None:
                b = {
                    "host": h, "plugin_id": v.plugin_id, "plugin_name": v.plugin_name,
                    "plugin_family": v.plugin_family, "severity": v.severity,
                    "plugin_type": v.plugin_type, "svc_name": v.svc_name,
                    "cvss3": v.cvss3, "cvss3_vector": v.cvss3_vector,
                    "cvss2": v.cvss2, "cvss2_vector": v.cvss2_vector,
                    "risk_factor": v.risk_factor, "cves": list(v.cves),
                    "mskb": list(v.mskb), "xrefs": list(v.xrefs),
                    "solution": v.solution, "synopsis": v.synopsis,
                    "description": v.description, "cpes": list(v.cpes),
                    "vpr": v.vpr, "kev": v.kev, "cwe": list(v.cwe),
                    "seol": v.seol, "unsupported": v.unsupported,
                    "publication": v.publication,
                    "patch_publication": v.patch_publication,
                    "usn": list(v.usn),
                    "installed_pkg": list(v.installed_pkg),
                    "fixed_pkg": list(v.fixed_pkg),
                    "outputs": [], "ports": [], "svcs": [],
                }
                buckets[key] = b
                rows.append(b)
            b["severity"] = max(b["severity"], v.severity)
            b["cvss3"] = max(filter(None, [b["cvss3"], v.cvss3]), default=None)
            b["cvss2"] = max(filter(None, [b["cvss2"], v.cvss2]), default=None)
            for cc in v.cves:
                if cc not in b["cves"]:
                    b["cves"].append(cc)
            for kk in v.mskb:
                if kk not in b["mskb"]:
                    b["mskb"].append(kk)
            for uu in v.usn:
                if uu not in b["usn"]:
                    b["usn"].append(uu)
            for xx in v.xrefs:
                if xx not in b["xrefs"]:
                    b["xrefs"].append(xx)
            for pp in v.installed_pkg:
                if pp not in b["installed_pkg"]:
                    b["installed_pkg"].append(pp)
            for pp in v.fixed_pkg:
                if pp not in b["fixed_pkg"]:
                    b["fixed_pkg"].append(pp)
            b["patch_publication"] = b["patch_publication"] or v.patch_publication
            b["plugin_type"] = b["plugin_type"] or v.plugin_type
            b["svc_name"] = b["svc_name"] or v.svc_name
            b["seol"] = b["seol"] or v.seol
            b["unsupported"] = b["unsupported"] or v.unsupported
            for cp in v.cpes:
                if cp not in b["cpes"]:
                    b["cpes"].append(cp)
            pl = v.port_label
            if pl not in b["ports"]:
                b["ports"].append(pl)
            if v.svc_name and v.svc_name not in b["svcs"]:
                b["svcs"].append(v.svc_name)
            if v.plugin_output:
                if v.plugin_output not in b["outputs"]:
                    b["outputs"].append(v.plugin_output)
        c["pairs"] += len(buckets)
    for r in rows:
        if len(r["outputs"]) > 1:
            c["multi_output"] += 1
    return rows, c
