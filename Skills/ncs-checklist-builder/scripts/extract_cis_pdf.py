#!/usr/bin/env python3
"""Bóc mục lục / tiêu đề tiêu chí từ PDF CIS Benchmark.

Hai chế độ:

``--toc``    Mục lục đầy đủ (cả `(Automated)` lẫn `(Manual)`) → JSON `sections` +
             `items`, dùng để đặt tên nhóm và bổ sung tiêu chí Manual mà file
             `.audit` không có.
``--items``  Chỉ quét thân tài liệu, bóc tiêu đề + khối `Audit:` của từng tiêu chí
             → dùng khi PDF không có mục lục chuẩn hoặc cần nội dung kiểm tra.

Ví dụ
-----
    python scripts/extract_cis_pdf.py "skills/pdf_CIS/CIS_Ubuntu_Linux_24.04_LTS_Benchmark_v2.0.0.pdf" \
        --toc --out sections_ubuntu24.json

    python scripts/extract_cis_pdf.py ... --items --out items_ubuntu24.json --max-pages 400

    # Sinh thẳng target Manual để merge vào catalog
    python scripts/extract_cis_pdf.py ... --items --catalog-target \
        --sheet Checklist_Ubuntu24 --os "Ubuntu 24.04 LTS" --role Server \
        --out manual_ubuntu24.json
"""
from __future__ import annotations

import argparse
import re
from collections import OrderedDict
from datetime import datetime
from pathlib import Path

import _common as C

# `5.4.1.6 Ensure … (Automated) ......... 693`
DOT_LEADER = re.compile(
    r"^(?P<id>\d+(?:\.\d+)*)\s+(?P<title>.+?)\s*\.{2,}\s*(?P<page>\d+)\s*$")
# Dòng mục lục không có `(Automated)/(Manual)` — chỉ là đề mục
PLAIN_LEADER = re.compile(
    r"^(?P<id>\d+(?:\.\d+)*)\s+(?P<title>[^.]{2,120}?)\s*\.{2,}\s*(?P<page>\d+)\s*$")
# Tiêu đề trong thân tài liệu
HEADING = re.compile(
    r"^(?P<id>\d+(?:\.\d+)+)\s+(?P<title>.+?)\s*\((?P<form>Automated|Manual)\)\s*$")
FORM_TAIL = re.compile(r"\((Automated|Manual)\)\s*$", re.I)
PAGE_NOISE = re.compile(r"^(Page \d+|Internal Only - General|\s*)$", re.I)


# ================================================================ PDF backend
def open_pdf(path: Path):
    try:
        import pymupdf  # type: ignore
        return pymupdf.open(str(path)), "pymupdf"
    except Exception:
        pass
    try:
        from pypdf import PdfReader  # type: ignore
        reader = PdfReader(str(path))

        class _Wrap:
            page_count = len(reader.pages)

            def __getitem__(self, i):
                class _P:
                    def __init__(self, txt):
                        self._t = txt

                    def get_text(self, *a, **k):
                        return self._t
                return _P(reader.pages[i].extract_text() or "")
        return _Wrap(), "pypdf"
    except Exception as exc:
        raise RuntimeError(f"cần pymupdf hoặc pypdf để đọc PDF: {exc}")


def page_text(doc, idx: int) -> str:
    try:
        return doc[idx].get_text()
    except Exception:
        return ""


def pdf_label(path: Path) -> tuple[str, str]:
    """Suy ra (tên benchmark, phiên bản) từ tên file — chỉ để hiển thị."""
    stem = path.stem
    m = re.search(r"v(\d+(?:\.\d+)+)", stem, re.I)
    version = m.group(1) if m else ""
    name = re.sub(r"[_\-]+", " ", stem[: m.start()] if m else stem).strip()
    name = re.sub(r"\s+", " ", name)
    return name, version


# ================================================================ chế độ --toc
# Mục lục CIS có 3 kiểu dòng: `… (Automated) ....... 43`, `… (Automated)46`
# và dòng bị wrap giữa tiêu đề. Cách ổn định nhất: gộp cả khối mục lục thành
# MỘT chuỗi rồi quét bằng regex, thay vì xử lý từng dòng.
ITEM_SCAN = re.compile(
    r"(?<![\d.])(\d+(?:\.\d+)*)\s+(.{3,400}?)\s*\((Automated|Manual)\)"
    r"\s*\.{0,}\s*(\d{1,4})(?![\d.])", re.S)
SECTION_SCAN = re.compile(
    r"(?<![\d.])(\d+(?:\.\d+)*)\s+([A-Z][^.]{2,110}?)\s*\.{2,}\s*(\d{1,4})(?![\d.])")


def _toc_blob(doc, max_pages: int) -> str:
    """Gộp các trang mục lục thành 1 chuỗi đã khử header/footer."""
    parts: list[str] = []
    for i in range(min(max_pages, getattr(doc, "page_count", max_pages))):
        text = page_text(doc, i)
        if not text:
            continue
        if i > 3 and re.search(r"^\s*Recommendations\s*$", text, re.M):
            break
        for raw in text.splitlines():
            line = raw.strip()
            if not line or PAGE_NOISE.match(line):
                continue
            parts.append(line)
    return " ".join(parts)


def _section_score(title: str) -> int:
    """Điểm tin cậy của một đề mục — loại mảnh vụn do wrap trang.

    Đề mục thật: ngắn, không chứa `Ensure`, không chứa dấu nháy đơn, không
    bắt đầu bằng chữ thường, không chứa `'` hoặc `(Automated)`.
    """
    t = C.norm_space(title)
    if not t or len(t) < 3 or len(t) > 140:
        return 0
    low = t.lower()
    if any(bad in low for bad in ("ensure ", "automated", "manual", "set to",
                                  "is set", "'", "page ")):
        return 0
    if not t[0].isupper():
        return 0
    if t.endswith(("and", "or", "of", "the", "to", "is", "are", "a", "an")):
        return 0
    return 100 - len(t)


def _prefixes(item_ids: set[str]) -> list[str]:
    """Mọi tiền tố hợp lệ của các CIS ID: `5.4.2.1` → {5, 5.4, 5.4.2}."""
    out: set[str] = set()
    for cid in item_ids:
        parts = cid.split(".")
        for i in range(1, len(parts)):
            out.add(".".join(parts[:i]))
    return sorted(out, key=lambda s: (-len(s.split(".")), s))


def parse_toc(doc, max_pages: int) -> tuple[dict[str, str], list[dict]]:
    """Trả ({section_id: title}, [item…]) từ mục lục.

    Đề mục chỉ được nhận khi mã của nó là **tiền tố của một CIS ID thật** —
    cách này loại bỏ hoàn toàn số trang / front-matter bị regex bắt nhầm.
    """
    blob = _toc_blob(doc, max_pages)
    if not blob:
        return {}, []

    sections: "OrderedDict[str, str]" = OrderedDict()
    items: list[dict] = []
    item_ids: set[str] = set()

    for m in ITEM_SCAN.finditer(blob):
        sid = m.group(1)
        title = C.norm_space(FORM_TAIL.sub("", C.norm_space(m.group(2))))
        if not title or sid in item_ids:
            continue
        # bỏ mảnh vụn do wrap cắt giữa tiêu đề
        if len(title) < 8 or not re.match(r"^[A-Z]", title):
            continue
        item_ids.add(sid)
        items.append({"cis_id": sid, "title_en": title,
                      "form": m.group(3).capitalize(), "page": int(m.group(4))})

    prefixes = _prefixes(item_ids)
    if prefixes:
        alt = "|".join(re.escape(p) for p in prefixes)
        rx = re.compile(
            rf"(?<![\d.])({alt})\s+([^.]{{2,160}}?)\s*\.{{2,}}\s*\d{{1,4}}(?![\d.])")
        best: dict[str, tuple[int, str]] = {}
        for m in rx.finditer(blob):
            sid = m.group(1)
            title = C.norm_space(m.group(2)).strip(" .-–—")
            score = _section_score(title)
            if score <= 0:
                continue
            if sid not in best or score > best[sid][0]:
                best[sid] = (score, title)
        for sid, (_score, title) in best.items():
            sections[sid] = title
    return sections, items


# ================================================================ chế độ --items
def _clean_audit_block(block: str) -> str:
    """Bỏ header/footer trang, gộp dòng bị ngắt, giữ lệnh nguyên văn."""
    out: list[str] = []
    for raw in block.splitlines():
        line = raw.rstrip()
        if PAGE_NOISE.match(line.strip()):
            continue
        out.append(line)
    text = "\n".join(out)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def parse_items(doc, max_pages: int, want_manual_only: bool) -> list[dict]:
    """Quét thân tài liệu, bóc tiêu đề + khối `Audit:`."""
    items: list[dict] = []
    seen: set[str] = set()
    cur: dict | None = None
    buf: list[str] = []
    mode = ""

    def flush() -> None:
        nonlocal cur, buf, mode
        if cur is not None and buf:
            body = _clean_audit_block("\n".join(buf))
            if mode == "audit":
                cur["audit_text"] = body[:4000]
            elif mode == "desc":
                cur["description"] = body[:1200]
        cur, buf, mode = None, [], ""

    total = min(max_pages, getattr(doc, "page_count", max_pages))
    for i in range(total):
        text = page_text(doc, i)
        if not text:
            continue
        for raw in text.splitlines():
            line = raw.strip()
            m = HEADING.match(line)
            if m:
                flush()
                cid = m.group("id")
                if cid in seen:
                    continue
                form = m.group("form").capitalize()
                if want_manual_only and form != "Manual":
                    continue
                seen.add(cid)
                cur = {"cis_id": cid, "title_en": C.norm_space(m.group("title")),
                       "form": form, "page": i + 1, "audit_text": "", "description": ""}
                items.append(cur)
                mode = ""
                continue
            if cur is None:
                continue
            low = line.lower().rstrip(":")
            if low in ("audit", "audit procedure"):
                flush()
                mode = "audit"
                continue
            if low in ("description", "rationale", "remediation", "references",
                       "additional information", "profile applicability",
                       "impact", "notes", "cis controls"):
                flush()
                mode = "desc" if low == "description" else ""
                continue
            if mode:
                buf.append(line)
    flush()
    return items


# ================================================================ main
def main(argv: list[str] | None = None) -> int:
    C.ensure_utf8()
    p = argparse.ArgumentParser(
        description="Bóc mục lục / tiêu chí từ PDF CIS Benchmark.",
        epilog=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("pdf", help="Đường dẫn PDF CIS Benchmark")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--toc", action="store_true", help="Bóc mục lục (mặc định)")
    g.add_argument("--items", action="store_true", help="Bóc tiêu chí trong thân tài liệu")
    p.add_argument("--out", required=True, metavar="JSON", help="File JSON đầu ra")
    p.add_argument("--max-pages", type=int, default=0,
                   help="Giới hạn số trang quét (0 = toàn bộ)")
    p.add_argument("--manual-only", action="store_true",
                   help="Chỉ giữ tiêu chí (Manual) — dùng khi bù vào .audit")
    p.add_argument("--catalog-target", action="store_true",
                   help="Xuất JSON dạng catalog target để merge vào extract_audit.py")
    p.add_argument("--sheet", default="", help="Tên sheet đích (với --catalog-target)")
    p.add_argument("--os", default="", help="Hệ điều hành & phiên bản")
    p.add_argument("--role", default="", help="DC / MS / Server / Workstation")
    p.add_argument("--group", default="", help="Tên nhóm mặc định cho mọi tiêu chí")
    args = p.parse_args(argv)

    path = Path(args.pdf)
    if not path.exists():
        C.err(f"không thấy PDF: {path}")
        return 2

    try:
        doc, backend = open_pdf(path)
    except Exception as exc:
        C.err(str(exc))
        return 3

    max_pages = args.max_pages or getattr(doc, "page_count", 0) or 10_000
    bench_name, bench_version = pdf_label(path)
    C.say(f"PDF: {path.name} · {getattr(doc, 'page_count', '?')} trang · backend {backend}")

    if args.items:
        items = parse_items(doc, max_pages, args.manual_only)
        sections: dict[str, str] = {}
    else:
        sections, items = parse_toc(doc, max_pages)
        if args.manual_only:
            items = [x for x in items if x["form"] == "Manual"]

    if not items and not sections:
        C.err("không bóc được mục nào — PDF có thể là bản scan (cần OCR).")
        return 4

    payload: dict
    if args.catalog_target:
        if not args.sheet:
            C.err("--catalog-target cần --sheet")
            return 2
        recs = []
        for it in items:
            cid = it["cis_id"]
            desc = C.truncate(it.get("description", ""), 1200)
            recs.append({
                "cis_id": cid,
                "level": "",
                "form": it.get("form") or "Manual",
                "group": args.group or sections.get(cid.split(".")[0]) or "Khác",
                "title_en": it.get("title_en", ""),
                "title_vi": "",
                "description": desc,
                "impact": "",
                "criteria": "",
                "expected": "",
                "customer_value": "",
                "method": it.get("audit_text", ""),
                "check_type": "Thủ công (PDF)",
                "recommend": "",
                "reference": f"{bench_name} v{bench_version}".strip(),
                "risk": "",
                "cap_do": "",
                "tcvn_basis": "",
                "cis_ref": C.cis_ref_text(cid),
                "cis_controls": "",
                "cross_ref": "",
                "map_status": "",
                "policy_key": C.norm_key(it.get("title_en", "")),
                "tech_key": "",
                "info": desc,
                "audit_type": "PDF",
                "source": path.name,
            })
        groups = list(OrderedDict.fromkeys(r["group"] for r in recs))
        payload = {
            "schema": C.SCHEMA_VERSION,
            "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "targets": [{
                "id": C.ascii_slug(args.sheet, 30),
                "sheet": args.sheet,
                "os_family": C.detect_family(args.sheet, args.os, bench_name),
                "os": args.os or bench_name,
                "role": args.role,
                "standard": "CIS",
                "benchmark": bench_name,
                "benchmark_version": bench_version,
                "profile": "",
                "groups": groups,
                "sources": [{"file": str(path), "standard": "CIS",
                             "benchmark": bench_name, "version": bench_version,
                             "items": len(recs)}],
                "stats": {"items": len(recs), "merged_duplicates": 0, "skipped": 0},
                "items": recs,
            }],
        }
    else:
        payload = {
            "schema": "ncs-cis-pdf/1",
            "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "pdf": str(path),
            "benchmark": bench_name,
            "version": bench_version,
            "pages": getattr(doc, "page_count", None),
            "sections": dict(sections),
            "items": items,
            "stats": {"sections": len(sections), "items": len(items),
                      "automated": sum(1 for x in items if x.get("form") == "Automated"),
                      "manual": sum(1 for x in items if x.get("form") == "Manual")},
        }

    out = Path(args.out)
    C.write_json(out, payload)

    C.hr("KẾT QUẢ")
    if args.catalog_target:
        tgt = payload["targets"][0]
        C.say(f"  Target     : {tgt['sheet']} (họ {tgt['os_family']})")
        C.say(f"  Tiêu chí   : {len(tgt['items'])} · nhóm {len(tgt['groups'])}")
    else:
        st = payload["stats"]
        C.say(f"  Đề mục     : {st['sections']}")
        C.say(f"  Tiêu chí   : {st['items']} (Automated {st['automated']} · Manual {st['manual']})")
        for sid, title in list(sections.items())[:10]:
            C.say(f"    {sid:<10} {title[:70]}")
        if len(sections) > 10:
            C.say(f"    … và {len(sections) - 10} đề mục nữa")
    C.ok(f"JSON: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
