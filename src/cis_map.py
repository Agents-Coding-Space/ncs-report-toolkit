"""Ánh xạ Checklist tiếng Việt → CIS ID của đúng đời OS dự án (đa phiên bản).

4 tầng so khớp (dừng ở tầng đầu tiên thành công):

  T0  Cache `Assets/config/cis_mapping_cache.json`  (đã duyệt lần trước)
  T1  CIS ID có sẵn trong checklist VÀ tồn tại trong Catalog  → khớp tuyệt đối
      hoặc Tech_Key trùng (reg_item / audit_policy_subcategory / right_type /
      tham số sshd|sysctl|pam …)
  T2  Policy_Key trùng (cụm `'...'` đã chuẩn hoá)
  T3  Fuzzy ≥ 0.82 trên chuỗi đã lọc từ nhiễu
  T4  Không khớp → Manual, KHÔNG bịa mã

Không hardcode danh sách OS / phần mềm: mọi thứ suy ra từ nội dung Checklist
và Catalog đọc từ `.audit` / `.nessus` / Excel CIS.
"""
from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path

from . import audit_src

# ---------------------------------------------------------------- màu trạng thái
FILL_OK = "FFE2EFDA"        # xanh lá — khớp chắc chắn
FILL_HINT = "FFFFF2CC"      # vàng nhạt — gợi ý, cần duyệt
FILL_MANUAL = "FFFFE699"    # vàng đậm — Manual / chọn tay

TIER_LABEL = {
    0: "✓ Từ cache",
    1: "✓ Khớp CIS ID / Tech_Key",
    2: "✓ Khớp Policy_Key",
    3: "⚠ Gợi ý",
    4: "Manual / Cần chọn tay",
}
TIER_FILL = {0: FILL_OK, 1: FILL_OK, 2: FILL_OK, 3: FILL_HINT, 4: FILL_MANUAL}

CACHE_PATH = Path(__file__).resolve().parent.parent / "Assets" / "config" / "cis_mapping_cache.json"

FUZZY_TH = 0.82

# ---------------------------------------------------------------- chuẩn hoá
_NOISE = re.compile(
    r"\b(ensure|configure|verify|check|is set to|are set to|set to|enabled|disabled|"
    r"enable|disable|required|recommended|must be|should be|the following|"
    r"l1|l2|bl|ng|dc only|ms only|dc|ms|level \d)\b",
    re.I,
)
_PUNCT = re.compile(r"[^a-z0-9]+")
_ID_IN_TEXT = re.compile(r"(?<![\d.])(\d+(?:\.\d+){1,6})(?![\d.])")
_LEVEL_IN_TEXT = re.compile(r"\((L\d(?:[-,\s]*[A-Z]{2})*|BL|NG)\)", re.I)


def ascii_fold(text: str) -> str:
    """Bỏ dấu tiếng Việt (Nguyễn → Nguyen) để key đọc được, không thành 'nguy n'."""
    s = unicodedata.normalize("NFD", text or "")
    s = s.replace("đ", "d").replace("Đ", "D")
    return "".join(ch for ch in s if not unicodedata.combining(ch))


def norm_text(text: str) -> str:
    """Bỏ từ nhiễu + dấu câu → chuỗi so khớp."""
    s = ascii_fold(text).lower()
    s = _NOISE.sub(" ", s)
    s = _PUNCT.sub(" ", s)
    return re.sub(r"\s+", " ", s).strip()


def parse_ids(text: str) -> list[tuple[str, str, str]]:
    """Bóc mọi cụm `5.1.20 (L1) Ensure ...` trong 1 ô tham chiếu CIS.

    Trả [(id, level, title_en)]. Không trả các số không phải CIS ID
    (ví dụ `CIS Controls v8: 5.1` bị loại vì thiếu cụm tiêu đề theo sau).
    """
    out: list[tuple[str, str, str]] = []
    seen: set[str] = set()
    for raw_line in re.split(r"[\n;]", text or ""):
        line = raw_line.strip()
        if not line:
            continue
        for m in _ID_IN_TEXT.finditer(line):
            cid = m.group(1)
            if cid in seen:
                continue
            tail = line[m.end():]
            lvl = ""
            lm = re.match(r"\s*\(([^)]*)\)", tail)
            if lm:
                lvl = lm.group(1).strip()
                tail = tail[lm.end():]
            title = tail.strip(" :-–—")
            if not lvl and not title:
                continue                     # số trần (CIS Controls v8: 5.1) → bỏ
            seen.add(cid)
            out.append((cid, lvl, title))
    return out


# ---------------------------------------------------------------- kết quả
@dataclass
class Match:
    cis_ids: str = ""
    level: str = ""
    form: str = "Manual"
    status: str = ""
    tier: int = 4
    score: float = 0.0
    policy_key: str = ""
    tech_key: str = ""
    title_en: str = ""
    note: str = ""

    @property
    def fill(self) -> str:
        return TIER_FILL.get(self.tier, FILL_MANUAL)


@dataclass
class RowInput:
    code: str = ""
    title: str = ""            # Hạng mục kiểm tra (tiếng Việt)
    cis_ref: str = ""          # Tham chiếu CIS (nguồn)
    method: str = ""           # Lệnh / phương pháp kiểm tra
    criteria: str = ""         # Tiêu chí đạt
    level: str = ""            # Cấp độ từ
    policy_key: str = ""
    tech_key: str = ""
    row: int = 0


@dataclass
class Cache:
    path: Path = CACHE_PATH
    data: dict = field(default_factory=dict)

    def load(self) -> "Cache":
        try:
            raw = json.loads(Path(self.path).read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                self.data = raw.get("entries") or {}
        except (OSError, ValueError):
            self.data = {}
        return self

    def get(self, bench: str, code: str) -> dict | None:
        return ((self.data.get(bench) or {}).get(code)) or None

    def put(self, bench: str, code: str, rec: dict) -> None:
        self.data.setdefault(bench, {})[code] = rec

    def save(self) -> Path:
        p = Path(self.path)
        p.parent.mkdir(parents=True, exist_ok=True)
        payload = {"_comment": "Cache ánh xạ CIS ID — sinh bởi map_cis_checklist.py --learn. "
                               "Xoá file để map lại từ đầu.",
                   "entries": self.data}
        p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return p


def bench_key(catalog: audit_src.Catalog) -> str:
    """Khoá cache = nhãn benchmark hiển thị (khớp đúng nhãn ghi trong file Mapped)."""
    name = (catalog.benchmark_name or "").strip() or "unknown"
    ver = (catalog.benchmark_version or "").strip()
    return norm_text(f"{name} v{ver}" if ver else name)


# ---------------------------------------------------------------- matcher
class Matcher:
    def __init__(self, catalog: audit_src.Catalog, cache: Cache | None = None):
        self.cat = catalog
        self.cache = cache or Cache().load()
        self.bench = bench_key(catalog)
        self._by_policy: dict[str, list[audit_src.CisItem]] = {}
        for it in catalog.items:
            self._by_policy.setdefault(it.policy_key, []).append(it)
        self._norm_titles = [(it, norm_text(it.title_en)) for it in catalog.items]

    # -- T1: CIS ID có sẵn
    def _tier1_ids(self, row: RowInput) -> Match | None:
        cands = parse_ids(row.cis_ref)
        if not cands:
            return None
        hit_ids, levels = [], []
        for cid, lvl, _title in cands:
            if cid in self.cat.by_id:
                hit_ids.append(cid)
                lv = lvl or self.cat.by_id[cid].level
                if lv and lv not in levels:
                    levels.append(lv)
        if not hit_ids:
            return None
        return Match(cis_ids="; ".join(hit_ids), level=", ".join(levels),
                     form="Automated", status=TIER_LABEL[1], tier=1, score=1.0)

    # -- T1: Tech_Key
    def _tier1_tech(self, row: RowInput) -> Match | None:
        text = "\n".join((row.method, row.tech_key, row.title, row.criteria))
        toks = self.cat.strong_tokens(text)
        if not toks:
            return None
        best: tuple[int, int, audit_src.CisItem] | None = None
        second = 0
        for it in self.cat.items:
            hit = toks & it.tokens
            if not hit:
                continue
            score = len(hit)
            df = sum(self.cat.df.get(t, 1) for t in hit)
            key = (score, -df)
            if best is None or key > (best[0], best[1]):
                if best is not None:
                    second = max(second, best[0])
                best = (score, -df, it)
            else:
                second = max(second, score)
        if best is None:
            return None
        score, _negdf, item = best
        # 1 token đặc trưng vẫn đủ nếu không có đối thủ ngang điểm
        if score < 2 and second >= score:
            return None
        if score < 1:
            return None
        return Match(cis_ids=item.cis_id, level=item.level, form="Automated",
                     status=TIER_LABEL[1], tier=1, score=1.0,
                     title_en=item.title_en, policy_key=item.policy_key,
                     tech_key="|".join(sorted(toks & item.tokens)))

    # -- T2: Policy_Key
    def _tier2(self, row: RowInput) -> Match | None:
        keys = []
        if row.policy_key:
            keys.append(audit_src.norm_policy(row.policy_key))
        for _cid, _lvl, title in parse_ids(row.cis_ref):
            if title:
                keys.append(audit_src.norm_policy(title))
        keys.append(audit_src.norm_policy(row.title))
        for k in keys:
            if not k:
                continue
            hits = self._by_policy.get(k)
            if hits:
                it = hits[0]
                return Match(cis_ids=it.cis_id, level=it.level, form="Automated",
                             status=TIER_LABEL[2], tier=2, score=1.0,
                             title_en=it.title_en, policy_key=k)
        return None

    # -- T3: Fuzzy
    def _tier3(self, row: RowInput) -> Match | None:
        probes = []
        for _cid, _lvl, title in parse_ids(row.cis_ref):
            if title:
                probes.append(norm_text(title))
        if row.policy_key:
            probes.append(norm_text(row.policy_key))
        if row.title:
            probes.append(norm_text(row.title))
        probes = [p for p in probes if len(p) >= 8]
        if not probes:
            return None
        best: tuple[float, audit_src.CisItem] | None = None
        for probe in probes:
            for item, norm in self._norm_titles:
                if not norm:
                    continue
                r = SequenceMatcher(None, probe, norm).ratio()
                if best is None or r > best[0]:
                    best = (r, item)
            if best and best[0] >= 0.97:
                break
        if best is None or best[0] < FUZZY_TH:
            return None
        r, item = best
        return Match(cis_ids=item.cis_id, level=item.level, form="Automated",
                     status=f"{TIER_LABEL[3]} ({r * 100:.0f}%) — cần duyệt",
                     tier=3, score=r, title_en=item.title_en,
                     policy_key=item.policy_key)

    # -- tổng
    def match(self, row: RowInput) -> Match:
        cached = self.cache.get(self.bench, row.code) if row.code else None
        if cached:
            return Match(cis_ids=cached.get("cis_ids", ""), level=cached.get("level", ""),
                         form=cached.get("form", "Automated"),
                         status=TIER_LABEL[0], tier=0, score=1.0,
                         policy_key=cached.get("policy_key", ""),
                         tech_key=cached.get("tech_key", ""),
                         title_en=cached.get("title_en", ""))
        for fn in (self._tier1_ids, self._tier1_tech, self._tier2, self._tier3):
            got = fn(row)
            if got is not None:
                return got
        return Match(status=TIER_LABEL[4], tier=4, form="Manual",
                     policy_key=audit_src.norm_policy(row.policy_key or row.title),
                     tech_key=row.tech_key)


# ---------------------------------------------------------------- seed
def seed_keys(row: RowInput) -> tuple[str, str]:
    """Sinh `Policy_Key` + `Tech_Key` cho 1 dòng checklist (không cần tiếng Anh)."""
    policy = row.policy_key
    if not policy:
        for _cid, _lvl, title in parse_ids(row.cis_ref):
            if title:
                policy = audit_src.norm_policy(title)
                break
    if not policy:
        policy = audit_src.norm_policy(row.title)
    tech = row.tech_key
    if not tech:
        toks = audit_src.tech_tokens("\n".join((row.method, row.criteria, row.title)))
        tech = "|".join(sorted(toks))
    return policy, tech
