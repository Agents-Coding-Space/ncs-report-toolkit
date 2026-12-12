"""Sinh DOCX từ Assets/SAMPLE.docx (bản mới) rồi xuất PDF qua Word COM.

Chiến lược: KHÔNG dựng lại từ đầu, KHÔNG dùng index cứng.
  · Nạp SAMPLE.docx, thay token [placeholder] toàn cục.
  · Định vị bảng/blố cục theo *nội dung header* và *style* (bền với việc template bị sửa).
  · Bảng động: giữ header, xoá dòng mẫu, nhân bản dòng template rồi điền.
  · Khối "finding card" (§4.3): nhân bản nguyên cụm paragraph+table của MC-01.
"""
from __future__ import annotations

import copy
import re
import shutil
import subprocess
from collections import Counter, defaultdict
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import audit_metrics, cvss, master_input, theme
from .theme import (PRIO_FILL, PRIO_FONT, PRIO_LABEL, RESULT_RANK, RESULT_VI)

# ---------------------------------------------------------------- helpers
def _iter_body(doc):
    body = doc.element.body
    for i, ch in enumerate(list(body)):
        tag = ch.tag.split("}")[-1]
        if tag == "tbl":
            yield i, "tbl", Table(ch, doc)
        elif tag == "p":
            yield i, "p", Paragraph(ch, doc)


def _p_text(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def _table_header(tbl: Table) -> str:
    try:
        return " | ".join((c.text or "").strip() for c in tbl.rows[0].cells)
    except Exception:
        return ""


def find_tables(doc, *needles, min_rows=None) -> list[Table]:
    out = []
    for _, kind, obj in _iter_body(doc):
        if kind != "tbl":
            continue
        hdr = _table_header(obj)
        if all(n.lower() in hdr.lower() for n in needles):
            if min_rows is None or len(obj.rows) >= min_rows:
                out.append(obj)
    return out


def find_para(doc, pred, start_idx: int = 0):
    for i, kind, obj in _iter_body(doc):
        if i < start_idx or kind != "p":
            continue
        if pred(obj):
            return i, obj
    return None, None


def _clear_cell(cell):
    """Xoá toàn bộ nội dung đoạn (run, hyperlink, bookmark…) nhưng GIỮ pPr.

    Lưu ý: `paragraph.runs` KHÔNG bao gồm run nằm trong <w:hyperlink>, nên phải
    xoá theo XML để không bị nhân đôi text khi template có hyperlink.
    """
    for p in cell.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    p = cell.paragraphs[0]
    for ch in list(p._p):
        if ch.tag != qn("w:pPr"):
            p._p.remove(ch)
    return p


def _proto_rpr(cell):
    """Lấy rPr của run đầu tiên trong ô làm khuôn định dạng.

    Ô trống trong template thường không có run → fallback sang rPr của ô khác
    cùng dòng (cùng bảng luôn đồng nhất font size).
    """
    for p in cell.paragraphs:
        for r in p.runs:
            rpr = r._r.find(qn("w:rPr"))
            if rpr is not None:
                return copy.deepcopy(rpr)
    # fallback 1: rPr của paragraph mark
    for p in cell.paragraphs:
        ppr = p._p.find(qn("w:pPr"))
        if ppr is not None:
            rpr = ppr.find(qn("w:rPr"))
            if rpr is not None:
                return copy.deepcopy(rpr)
    # fallback 2: ô khác trong cùng dòng
    tr = cell._tc.getparent()
    if tr is not None:
        for tc in tr.findall(qn("w:tc")):
            if tc is cell._tc:
                continue
            for rpr in tc.iter(qn("w:rPr")):
                if rpr.find(qn("w:sz")) is not None:
                    return copy.deepcopy(rpr)
    return None


def set_cell(cell, text, bold=None, size=None, align=None, color=None,
             italic=None, keep_fmt=True, highlight=False):
    """Ghi text vào ô, GIỮ NGUYÊN font/size/màu của template.

    keep_fmt=True  → sao chép rPr của run gốc rồi chỉ ghi đè tham số được truyền.
    keep_fmt=False → dùng font mặc định của style (dùng cho ô trống trong template).
    highlight=True → bật w:highlight yellow (ô thiếu dữ liệu, cần người review điền).
    """
    proto = _proto_rpr(cell) if keep_fmt else None
    if proto is not None:
        for hl in proto.findall(qn("w:highlight")):
            proto.remove(hl)
    p = _clear_cell(cell)
    if align:
        p.alignment = align
    lines = str(text).split("\n") if text is not None else [""]
    run = None
    for n, line in enumerate(lines):
        if n:
            p.add_run().add_break()
        run = p.add_run(line)
    if proto is not None and run is not None:
        # áp rPr cho MỌI run trong đoạn (kể cả run chứa break)
        for r in p.runs:
            old = r._r.find(qn("w:rPr"))
            if old is not None:
                r._r.remove(old)
            r._r.insert(0, copy.deepcopy(proto))
        # template đã khai báo cỡ chữ → tôn trọng template, không ghi đè
        if proto.find(qn("w:sz")) is not None:
            size = None
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    if highlight:
        _apply_highlight(cell)
    return cell


def _apply_highlight(cell) -> None:
    """Bật w:highlight=darkYellow cho mọi run trong ô (đánh dấu thiếu dữ liệu)."""
    for p in cell.paragraphs:
        for r in p.runs:
            rpr = r._r.find(qn("w:rPr"))
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                r._r.insert(0, rpr)
            for old in rpr.findall(qn("w:highlight")):
                rpr.remove(old)
            hl = OxmlElement("w:highlight")
            hl.set(qn("w:val"), "yellow")
            rpr.append(hl)


def _text_color(cell, hex_color: str | None) -> None:
    """Chỉ đổi màu chữ (không tô nền)."""
    for p in cell.paragraphs:
        for r in p.runs:
            if hex_color:
                r.font.color.rgb = RGBColor.from_string(hex_color)
            else:
                rpr = r._r.find(qn("w:rPr"))
                if rpr is not None:
                    for el in rpr.findall(qn("w:color")):
                        rpr.remove(el)


def _set_link_cell(cell, anchor: str) -> None:
    """Dựng lại ô 'Liên kết' thành 2 hyperlink nội bộ trỏ đúng bookmark của host."""
    p = _clear_cell(cell)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for n, label in enumerate(("Lỗ hổng", "Cấu hình")):
        if n:
            p.add_run().add_break()
        hl = OxmlElement("w:hyperlink")
        hl.set(qn("w:anchor"), anchor)
        hl.set(qn("w:history"), "1")
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        for tag, val in (("w:color", "0563C1"), ("w:sz", "21")):
            el = OxmlElement(tag)
            el.set(qn("w:val"), val)
            rpr.append(el)
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rpr.append(u)
        r.append(rpr)
        t = OxmlElement("w:t")
        t.text = label
        r.append(t)
        hl.append(r)
        p._p.append(hl)


def shade_cell(cell, fill: str | None) -> None:
    """Đặt màu nền ô (w:shd) — None để bỏ tô."""
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    if not fill:
        return
    el = OxmlElement("w:shd")
    el.set(qn("w:val"), "clear")
    el.set(qn("w:color"), "auto")
    el.set(qn("w:fill"), fill.replace("#", "").upper())
    tcPr.append(el)


# màu theo template SAMPLE.docx (bảng 3.3 / 3.4 / 6.1 và bảng kết quả phụ lục)
# (fill, chữ, bold) — bold=None nghĩa là giữ nguyên như template
SEV_STYLE = {"Nghiêm trọng": ("C00000", "FFFFFF", True),
             "Cao": ("E26B0A", "FFFFFF", True),
             "Trung bình": ("FFC000", "000000", True),
             "Thấp": ("70AD47", "FFFFFF", True),
             "Thông tin": (None, None, None)}

_EXP_COLOR = {
    "Cao": "C00000",
    "Trung bình": "806000",
    "Thấp": "375623",
}

def _prio_style() -> dict:
    """SAMPLE.docx: P1..P4 tô nền, chữ mặc định — màu đọc từ ncs_config.json."""
    return {k: (v, None, None) for k, v in PRIO_FILL.items()}

RESULT_STYLE = {"PASSED": ("E2EFDA", "375623", True),
                "FAILED": ("FBE2D5", "C00000", True),
                "CAUTION": ("FFE699", "833C00", True),
                "WARNING": ("FFF2CC", "9C6500", True),
                "ERROR": ("F8CBAD", "833C00", True),
                "N/A": ("F2F2F2", "595959", True),
                "UNASSESSED": ("F2F2F2", "595959", True),
                "": (None, None, None)}

TOTAL_FILL = "DEEAF6"
SUMMARY_WARN_HDR_FILL = "FFC000"


def style_cell(cell, table: dict, key: str) -> None:
    """Tô nền + màu chữ theo bảng tra; key lạ → bỏ tô (tránh dính màu dòng mẫu).

    color=None → XOÁ w:color để chữ kế thừa màu mặc định (đen) như SAMPLE.
    """
    fill, color, bold = table.get(key, (None, None, None))
    shade_cell(cell, fill)
    for p in cell.paragraphs:
        for r in p.runs:
            if bold is not None:
                r.font.bold = bold
            rpr = r._r.find(qn("w:rPr"))
            if color:
                r.font.color.rgb = RGBColor.from_string(color)
            elif rpr is not None:
                for el in rpr.findall(qn("w:color")):
                    rpr.remove(el)


def add_row(tbl: Table, template_idx: int = -1):
    """Nhân bản 1 dòng (mặc định dòng cuối) và trả về dòng mới."""
    src = tbl.rows[template_idx]._tr
    new = copy.deepcopy(src)
    tbl._tbl.append(new)
    return tbl.rows[-1]


def clear_data_rows(tbl: Table, keep: int = 1) -> None:
    while len(tbl.rows) > keep:
        tbl._tbl.remove(tbl.rows[-1]._tr)


def ensure_rows(tbl: Table, n: int, keep: int = 1, template_idx: int = -1):
    """Giữ `keep` dòng đầu, nhân bản dòng `template_idx` (mặc định dòng cuối) n lần."""
    src = copy.deepcopy(tbl.rows[template_idx]._tr)
    clear_data_rows(tbl, keep)
    rows = []
    for _ in range(max(0, n)):
        new = copy.deepcopy(src)
        tbl._tbl.append(new)
        rows.append(tbl.rows[-1])
    return rows


def _sub_paragraph(paragraph, pat, mapping: dict[str, str], mark: str) -> int:
    """Thay token kể cả khi bị tách qua nhiều run, chỉ tô vàng đúng phần [Cần điền ...]."""
    runs = paragraph.runs
    if not runs:
        return 0
    full = "".join(r.text or "" for r in runs)
    if not full:
        return 0
    matches = list(pat.finditer(full))
    if not matches:
        return 0

    spans: list[tuple[int, int]] = []
    pos = 0
    for r in runs:
        ln = len(r.text or "")
        spans.append((pos, pos + ln))
        pos += ln

    n = 0
    for m in reversed(matches):
        m_start, m_end = m.start(), m.end()
        repl = mapping[m.group(0)]
        i0 = next(i for i, (a, b) in enumerate(spans) if b > m_start)
        i1 = next(i for i, (a, b) in enumerate(spans) if b >= m_end)
        rel_s = m_start - spans[i0][0]
        rel_e = m_end - spans[i1][0]
        if i0 == i1:
            t = runs[i0].text or ""
            runs[i0].text = t[:rel_s] + repl + t[rel_e:]
            if mark in repl:
                _highlight_run(runs[i0])
        else:
            prefix = (runs[i0].text or "")[:rel_s]
            suffix = (runs[i1].text or "")[rel_e:]
            for k in range(i0 + 1, i1):
                runs[k].text = ""
            if not prefix:
                runs[i0].text = repl
                runs[i1].text = suffix
                if mark in repl:
                    _highlight_run(runs[i0])
            elif not suffix:
                runs[i0].text = prefix
                runs[i1].text = repl
                if mark in repl:
                    _highlight_run(runs[i1])
            elif i0 + 1 < i1:
                runs[i0].text = prefix
                runs[i0 + 1].text = repl
                runs[i1].text = suffix
                if mark in repl:
                    _highlight_run(runs[i0 + 1])
            else:
                runs[i0].text = prefix
                runs[i1].text = suffix
                new_r = OxmlElement("w:r")
                proto_rpr = runs[i1]._r.find(qn("w:rPr")) or runs[i0]._r.find(qn("w:rPr"))
                if proto_rpr is not None:
                    rpr = copy.deepcopy(proto_rpr)
                    for hl in rpr.findall(qn("w:highlight")):
                        rpr.remove(hl)
                    new_r.append(rpr)
                wt = OxmlElement("w:t")
                if repl.startswith(" ") or repl.endswith(" "):
                    wt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                wt.text = repl
                new_r.append(wt)
                if mark in repl:
                    _highlight_run(new_r)
                runs[i1]._r.addprevious(new_r)
        n += 1
    return n


def replace_text_everywhere(doc, mapping: dict[str, str]) -> int:
    """Thay token trong mọi paragraph + table cell (kể cả tách qua nhiều run).

    Highlight vàng của template được xoá trước khi thay; sau khi thay, run nào còn
    chứa token `[Cần điền ...]` sẽ được bật lại highlight để người review thấy ngay.
    """
    n = 0
    pat = re.compile("|".join(re.escape(k) for k in sorted(mapping, key=len, reverse=True)))
    mark = theme.MISSING_TMPL.split("{")[0]

    _clear_highlights(doc)
    for p in doc.paragraphs:
        n += _sub_paragraph(p, pat, mapping, mark)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    n += _sub_paragraph(p, pat, mapping, mark)
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            for p in hf.paragraphs:
                n += _sub_paragraph(p, pat, mapping, mark)
    # Textbox / shape trên trang bìa không nằm trong doc.paragraphs → quét thẳng w:t
    for t in doc.element.body.iter(qn("w:t")):
        if t.text and pat.search(t.text):
            t.text = pat.sub(lambda m: mapping[m.group(0)], t.text)
            n += 1
        if t.text and mark in t.text:
            r = t.getparent()
            if r is not None and r.tag == qn("w:r"):
                _highlight_run(r)
    return n


def _highlight_run(run) -> None:
    """Bật w:highlight yellow cho 1 run (nhận cả docx Run và element w:r)."""
    el = run._r if hasattr(run, "_r") else run
    rpr = el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        el.insert(0, rpr)
    for old in rpr.findall(qn("w:highlight")):
        rpr.remove(old)
    hl = OxmlElement("w:highlight")
    hl.set(qn("w:val"), "yellow")
    rpr.append(hl)


def _clear_highlights(doc) -> None:
    """Bỏ highlight vàng của token mẫu (kể cả textbox/shape trên trang bìa)."""
    for hl in list(doc.element.body.iter(qn("w:highlight"))):
        hl.getparent().remove(hl)
    for sec in doc.sections:
        for part in (sec.header, sec.footer):
            for hl in list(part._element.iter(qn("w:highlight"))):
                hl.getparent().remove(hl)


def delete_element(el) -> None:
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def clone_block(elements: list, after=None) -> list:
    """Deepcopy danh sách element, chèn ngay sau `after` (mặc định: sau element cuối)."""
    anchor = after if after is not None else elements[-1]
    parent = anchor.getparent()
    idx = list(parent).index(anchor)
    new_els = []
    for e in elements:
        new = copy.deepcopy(e)
        idx += 1
        parent.insert(idx, new)
        new_els.append(new)
    return new_els


# ---------------------------------------------------------------- dữ liệu phụ trợ
def _level(g: dict) -> str:
    """Mức độ dùng cho DOCX = giá trị đã review trong _VA.xlsx.

    Ưu tiên `report_level` (Excel cột W / Mức độ tính lại) → fallback `severity`
    (MAX severity gốc Nessus) khi người dùng chưa review.
    """
    return (g.get("report_level") or g.get("severity") or "")


def _rollup_host(host, checklist) -> list[tuple]:
    """Roll-up kết quả Audit theo từng Mã kiểm tra — khớp Bảng 5.2/5.3 và _Audit.xlsx."""
    fam = getattr(host, "os_family", "") or ""
    crits = checklist.criteria(fam) if checklist else []
    if crits:
        out = []
        for crit in crits:
            wanted = {crit.code} | set(crit.cis_ids)
            items = [a for a in host.audits if a.code in wanted]
            if not items:
                res = "WARNING" if crit.is_manual else ""
            else:
                res = max(items, key=lambda a: RESULT_RANK.get(a.result, 0)).result
            out.append((crit, res))
        return out
    by_code: dict[str, list] = defaultdict(list)
    for a in host.audits:
        by_code[a.code or ""].append(a)
    idx = checklist.index(fam) if checklist else {}
    return [
        (idx.get(code), max(items, key=lambda a: RESULT_RANK.get(a.result, 0)).result)
        for code, items in by_code.items()
    ]


def _extra_status_cols(cols: list[str]) -> list[str]:
    """Các cột trạng thái hiện thêm ngoài PASSED/FAILED (vd CAUTION, custom)."""
    return [c for c in cols if c not in ("PASSED", "FAILED")]


def _status_fill(key: str) -> str:
    st = audit_metrics.status_by_key(key)
    fill = (st or {}).get("fill") or (RESULT_STYLE.get(key, (None,))[0])
    return str(fill)[-6:] if fill else "FFE699"


def _insert_extra_status_cols(tbl, *, header_row_idx: int, after_col: int,
                              expected_cells: int, extras: list[str],
                              new_w: int, shrink_col: int,
                              merge_header_row0: bool = False) -> int:
    """Chèn lần lượt các cột trạng thái phụ sau cột Failed. Trả về số cột đã chèn.

    Chỉ chèn khi bảng đang có đúng số ô kỳ vọng (tránh chèn trùng lên mẫu đã
    có sẵn cột phụ). Header mới dùng nhãn tiếng Việt từ schema + màu nền của
    trạng thái (CAUTION giữ màu cam mẫu cũ SUMMARY_WARN_HDR_FILL).
    """
    inserted = 0
    for key in extras:
        if len(tbl.rows[header_row_idx].cells) != expected_cells + inserted:
            break
        _insert_table_col(tbl, after_col=after_col + inserted, shrink_col=shrink_col,
                          new_w=new_w, merge_header_row0=merge_header_row0)
        cell = tbl.rows[header_row_idx].cells[after_col + 1 + inserted]
        set_cell(cell, audit_metrics.column_label(key), bold=True,
                 align=WD_ALIGN_PARAGRAPH.CENTER)
        shade_cell(cell, SUMMARY_WARN_HDR_FILL if key == "CAUTION" else _status_fill(key))
        _text_color(cell, "FFFFFF")
        inserted += 1
    return inserted


def _host_stats(hosts, checklist, groups=None, cols: list[str] | None = None):
    """Thống kê theo host.

    crit/high/med/low = số NHÓM nguyên nhân (MC-xx) ảnh hưởng host đó — khớp bảng
    4.1 với 4.2 (mỗi nhóm là 1 dòng). pass/fail/na/warn = số MÃ KIỂM TRA đã roll-up
    để khớp 100% Bảng 2.1/2.2/5.1 với Bảng 5.2/5.3 và file _Audit.xlsx.
    """
    by_host = defaultdict(lambda: Counter())
    for g in (groups or []):
        for ip in g.get("hosts") or []:
            by_host[ip][_level(g)] += 1
    cols_eff = list(cols) if cols else audit_metrics.resolve_summary_columns()
    out = {}
    for h in hosts:
        cnt = Counter(v.severity for v in h.vulns)
        res = Counter(r for _, r in _rollup_host(h, checklist))
        gc = by_host[h.ip]
        n_pass = res.get("PASSED", 0)
        n_fail = res.get("FAILED", 0) + res.get("ERROR", 0)
        n_caut = res.get("CAUTION", 0)
        _m = audit_metrics.calc_audit_metrics(res)
        out[h.ip] = {
            "crit": gc.get("Nghiêm trọng", 0), "high": gc.get("Cao", 0),
            "med": gc.get("Trung bình", 0), "low": gc.get("Thấp", 0),
            "info": gc.get("Thông tin", 0),
            "raw_crit": cnt.get(4, 0), "raw_high": cnt.get(3, 0),
            "raw_med": cnt.get(2, 0), "raw_low": cnt.get(1, 0), "raw_info": cnt.get(0, 0),
            "pass": n_pass, "fail": n_fail, "caution": n_caut, "na": res.get("N/A", 0),
            "warn": res.get("WARNING", 0) + res.get("", 0),
            "counts": dict(res),
            "disp": audit_metrics.display_counts(res, cols_eff),
            "metrics": _m,
            "rate": _m["pass_rate_str"],
        }
    return out


def _normalize_os(os_str: str) -> str:
    """Chuẩn hoá tên HĐH: gộp bản patch/build cùng đời, tách khác phiên bản (2016 vs 2022)."""
    s = re.sub(r"\s+", " ", (os_str or "")).strip()
    if not s:
        return "Không xác định"
    s = re.sub(r"^Linux\s+Kernel\s+[\d.\-\w]+\s+on\s+", "", s, flags=re.I)
    s = re.sub(r"\b(Ubuntu\s+\d+\.\d+)\.\d+\b", r"\1", s, flags=re.I)
    s = re.sub(r"\s*\(?Build\s+\d+[^)]*\)?", "", s, flags=re.I)
    return re.sub(r"\s+", " ", s).strip() or "Không xác định"


def _os_groups(hosts):
    """Nhóm host theo (os_family, os_normalized, benchmark) → danh sách host."""
    g = defaultdict(list)
    for h in hosts:
        bench = (getattr(h, "benchmark_name", "") or "").strip().lower()
        g[(h.os_family, _normalize_os(h.os), bench)].append(h)
    return g


# Thứ tự + nhãn phụ lục theo họ HĐH. Chỉ sinh phụ lục cho họ có host thực tế, đánh liên tiếp từ A.
APPX_ORDER = ("WIN", "LNX", "NET", "ESXI", "UNIX", "OTHER")
APPX_LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
APPX_FAMILY_LABEL = {
    "WIN": "WINDOWS",
    "LNX": "LINUX",
    "NET": "THIẾT BỊ MẠNG",
    "ESXI": "MÁY CHỦ ẢO HOÁ ESXI",
    "UNIX": "UNIX",
    "OTHER": "HỆ ĐIỀU HÀNH KHÁC",
}
APPX_HEADING_SUFFIX = {
    "WIN": "DÀNH CHO HỆ ĐIỀU HÀNH WINDOWS",
    "LNX": "DÀNH CHO HỆ ĐIỀU HÀNH LINUX",
    "NET": "DÀNH CHO THIẾT BỊ MẠNG",
    "ESXI": "DÀNH CHO MÁY CHỦ ẢO HOÁ ESXI",
    "UNIX": "DÀNH CHO HỆ ĐIỀU HÀNH UNIX",
    "OTHER": "DÀNH CHO HỆ ĐIỀU HÀNH KHÁC",
}


def _present_families(os_groups) -> list[str]:
    """Danh sách họ HĐH/thiết bị thực tế có host, sắp xếp theo APPX_ORDER."""
    present = [fam for fam in APPX_ORDER if any(k[0] == fam for k in os_groups)]
    for k in os_groups:
        fam = k[0]
        if fam and fam not in present:
            present.append(fam)
    return present


def _appendix_plan(os_groups) -> list[tuple[str, tuple]]:
    """[(nhãn phụ lục, key)] — đánh liên tiếp từ A (A.1, A.2, B.1, …) theo các họ có thật."""
    plan: list[tuple[str, tuple]] = []
    for fam, letter in zip(_present_families(os_groups), APPX_LETTERS):
        for i, key in enumerate(k for k in os_groups if k[0] == fam):
            plan.append((f"{letter}.{i + 1}", key))
    return plan


def _cvss_appendix_letter(os_groups) -> str:
    """Chữ cái dành cho phụ lục CVSS v3 (đứng ngay sau N họ HĐH/thiết bị thực tế)."""
    idx = len(_present_families(os_groups))
    return APPX_LETTERS[idx] if idx < len(APPX_LETTERS) else "Z"


def _appendix_of(hosts) -> dict[str, str]:
    """host.ip → nhãn phụ lục (A.1, A.2, B.1, …) — dùng cho ghi chú mục 5.3."""
    out: dict[str, str] = {}
    for label, key in _appendix_plan(_os_groups(hosts)):
        for h in _os_groups(hosts)[key]:
            out[h.ip] = label
    return out


def _family_of_heading(text: str) -> str:
    """Đoán họ HĐH từ tiêu đề 'PHỤ LỤC x. … DÀNH HỆ ĐIỀU HÀNH …'."""
    up = (text or "").upper()
    for fam, label in APPX_FAMILY_LABEL.items():
        if label in up:
            return fam
    return ""


# ---------------------------------------------------------------- main
def build(ctx: dict, out_docx: Path, template: Path,
          show_warning: bool | None = None, audit_cols: str | list[str] | None = None) -> dict:
    project = ctx["project"]
    date = ctx["date"]
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    checklist = ctx["checklist"]
    meta = ctx.get("meta", {})
    show_warn = bool(ctx.get("show_warning", False)) if show_warning is None else bool(show_warning)
    if audit_cols is None:
        audit_cols = ctx.get("audit_cols")
    cols = audit_metrics.resolve_summary_columns(audit_cols, show_warning=show_warn)
    ctx["audit_cols"] = cols

    doc = Document(str(template))
    stats = _host_stats(hosts, checklist, groups, cols=cols)
    tot = Counter()
    tot_counts: Counter = Counter()
    for s in stats.values():
        for k in ("pass", "fail", "caution", "na", "warn"):
            tot[k] += s[k]
        tot_counts.update(s.get("counts") or {})
    # VA đếm theo nhóm nguyên nhân (1 nhóm = 1 dòng ở Mục 4.2), không cộng dồn per-host
    for g in groups:
        key = {"Nghiêm trọng": "crit", "Cao": "high", "Trung bình": "med",
               "Thấp": "low", "Thông tin": "info"}.get(_level(g))
        if key:
            tot[key] += 1

    tot["disp"] = audit_metrics.display_counts(tot_counts, cols)  # type: ignore[assignment]
    tot["metrics"] = audit_metrics.calc_audit_metrics(tot_counts)  # type: ignore[assignment]
    tot["counts"] = dict(tot_counts)  # type: ignore[assignment]

    _fill_metadata(doc, meta, project, date, hosts, _cvss_label(groups))
    _fill_scope(doc, hosts)
    _fill_summary(doc, hosts, stats, tot, show_warning=show_warn, cols=cols)
    _fill_va_overview(doc, hosts, stats, tot)
    _fill_va_list(doc, groups)
    _fill_finding_cards(doc, groups)
    _fill_audit_overview(doc, hosts, stats)
    _fill_group_stats(doc, hosts, checklist, cols=cols)
    _fill_per_host_blocks(doc, hosts, checklist, stats, show_warning=show_warn, cols=cols)
    _fill_roadmap(doc, groups)
    _fill_conclusion(doc, meta, hosts, groups, stats, tot)
    _fill_appendix(doc, hosts, checklist)
    _ensure_appendix_c(doc, cvss_letter=_cvss_appendix_letter(_os_groups(hosts)))
    _strip_update_fields(doc)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return {"path": str(out_docx)}


def _strip_update_fields(doc) -> None:
    """Gỡ `<w:updateFields>` trong `word/settings.xml` để mở `.docx` không bật popup hỏi Yes/No."""
    settings = doc.settings.element
    for el in list(settings.findall(qn("w:updateFields"))):
        settings.remove(el)


# ---------------------------------------------------------------- 1. metadata
def _need(label: str) -> str:
    return theme.need(label)


def _fill_metadata(doc, meta, project, date, hosts, cvss_label="CVSS v3.1"):
    """Điền metadata từ Master. Thiếu trường nào → token `[Cần điền ...]` + vàng.

    KHÔNG fallback về ngày chạy script, KHÔNG bịa tên khách hàng / hợp đồng /
    tiêu chuẩn / công cụ. Người review nhìn thấy ngay ô vàng cần điền.
    """
    customer = (meta.get("customer") or "").strip()
    system = (meta.get("system") or project or "").strip()
    period = (meta.get("period") or "").strip()
    staff = (meta.get("staff") or "").strip()
    version = master_input.normalize_version(meta.get("version"))
    issued = master_input.normalize_issued(meta.get("issued"))
    contract = (meta.get("contract") or "").strip()
    contract_no = (meta.get("contract_no") or "").strip()
    contract_date = (meta.get("contract_date") or "").strip()
    approval_doc = (meta.get("approval_doc") or "").strip()
    approval_date = (meta.get("approval_date") or "").strip()
    classification = (meta.get("classification") or "").strip()
    benchmark = (meta.get("benchmark") or "").strip()
    if not benchmark:
        # fallback: ghép benchmark thực tế parse từ .nessus (không bịa tên bộ chuẩn)
        seen: list[str] = []
        for h in hosts:
            b = (getattr(h, "benchmark_name", "") or "").strip()
            if b and b not in seen:
                seen.append(b)
        benchmark = "; ".join(seen)
    va_tool = (meta.get("va_tool") or "").strip()
    scope = (meta.get("scope") or "").strip()
    method = (meta.get("method") or "").strip()
    scope_val = scope or (
        "Kiểm tra, đánh giá an toàn thông tin cho các máy chủ của đơn vị "
        "(rà quét lỗ hổng bảo mật và kiểm tra cấu hình an toàn)"
    )
    has_cred = any(getattr(h, "credentialed", False) for h in hosts)
    method_val = method or (
        "Rà quét có xác thực (credentialed) và kiểm tra cấu hình an toàn"
        if has_cred else
        "Rà quét không xác thực (uncredentialed)"
    )
    doc_name = (meta.get("doc_name") or "").strip()
    author = (meta.get("author") or "").strip()
    reviewer = (meta.get("reviewer") or "").strip()
    approver = (meta.get("approver") or "").strip()
    cvss_short = re.sub(r"^CVSS\s+", "", cvss_label, flags=re.I).strip() or cvss_label

    # 1) thay token trong toàn tài liệu TRƯỚC (hàm này xoá mọi highlight cũ)
    repl_map = {
        "[Khách hàng]": customer or _need("Khách hàng"),
        "[Đơn vị được đánh giá]": customer or _need("Khách hàng"),
        "[Tên hệ thống]": system,
        "[Tên hệ thống thông tin của đơn vị]": system,
        "[Số hợp đồng]": contract_no or _need("Số hợp đồng"),
        "[Ngày ký hợp đồng]": contract_date or _need("Ngày ký hợp đồng"),
        "[Thời gian đánh giá]": period or _need("Thời gian đánh giá"),
        "[Văn bản phê duyệt phạm vi]": approval_doc or _need("Văn bản phê duyệt phạm vi"),
        "[Ngày phê duyệt]": approval_date or _need("Ngày phê duyệt"),
        "CIS Benchmark [Tên bộ tiêu chuẩn, phiên bản, mức áp dụng]":
            benchmark or _need("Bộ tiêu chuẩn đánh giá"),
        "CVSS [Phiên bản áp dụng]": cvss_label,
        "CVSS v3.1": cvss_label,        # câu phương pháp luận trong SAMPLE
        "[Tên bộ tiêu chuẩn, phiên bản, mức áp dụng]":
            benchmark or _need("Bộ tiêu chuẩn đánh giá"),
        "[Phiên bản áp dụng]": cvss_short,
        "[Nessus Professional]": va_tool or _need("Công cụ rà quét"),
        "[CIS Benchmark cho hệ điều hành máy chủ]":
            benchmark or _need("Bộ tiêu chuẩn đánh giá"),
        "[Số lượng thiết bị/máy chủ]": str(len(hosts)),
        "[Danh sách giới hạn hoặc ngoại lệ]": _need("Danh sách ngoại lệ"),
        "[công cụ rà quét lỗ hổng]": va_tool or _need("Công cụ rà quét"),
        "[Liệt kê máy chủ theo Phụ lục 01 Hợp đồng: tên – hostname – IP – vai trò]":
            f"{len(hosts)} máy chủ (xem Mục 1.4)",
        "[Liệt kê máy chủ theo Phụ lục 01 Hợp đồng: tên – hostname – IP – vai trò – HĐH]":
            f"{len(hosts)} máy chủ (xem Mục 1.4)",
        "[Số, ngày hợp đồng]": contract or _need("Số, ngày hợp đồng"),
        "[Tên khách hàng / đơn vị được đánh giá]": customer or _need("Khách hàng"),
        "[Hình thức đánh giá]": method_val,
        "[tháng/năm]": _month_year(issued) or _need("tháng/năm"),
        "[Từ ngày … đến ngày …] (theo Biên bản làm việc)":
            period or _need("Thời gian đánh giá"),
        "[Danh sách nhân sự thực hiện từng nội dung]": staff or _need("Nhân sự thực hiện"),
        "[Phiên bản] / [ngày phát hành]":
            f"{version or _need('Phiên bản')} / {issued or _need('Ngày phát hành')}",
        "[Người lập]": author or _need("Người lập"),
        "[Người soát xét]": reviewer or _need("Người soát xét"),
        "[Người phê duyệt]": approver or _need("Người phê duyệt"),
        "[Tên tài liệu]": doc_name or _need("Tên tài liệu"),
        "[Phiên bản]": version or _need("Phiên bản"),
        "[Ngày phát hành]": issued or _need("Ngày phát hành"),
        "[Công cụ rà quét lỗ hổng]": va_tool or _need("Công cụ rà quét"),
        "[Hệ điều hành máy chủ]": ", ".join(sorted({h.os or "—" for h in hosts}))[:200],
    }
    if "mã độc" not in f"{scope} {method}".lower():
        repl_map["; rà quét mã độc, dấu hiệu xâm nhập trên máy chủ"] = ""
    replace_text_everywhere(doc, repl_map)

    # 2) bảng "Tên tài liệu" — điền ô + highlight vàng khi thiếu
    tbls = find_tables(doc, "Tên tài liệu")
    if not tbls:
        return
    t = tbls[0]
    mapping = {
        "Hệ thống thông tin": (system, False),
        "Hạng mục": (scope_val, False),
        "Khách hàng / đơn vị sử dụng": (customer, True),
        "Hình thức đánh giá": (method_val, False),
        "Thời gian đánh giá thực tế": (period, True),
        "Nhân sự thực hiện": (staff, True),
        "Phiên bản": (f"{version or _need('Phiên bản')} / "
                       f"{issued or _need('Ngày phát hành')}", not (version and issued)),
        "Đối tượng đánh giá": (f"{len(hosts)} máy chủ trong phạm vi (xem Mục 1.4)", False),
        "Căn cứ thực hiện": (contract, True),
        "Độ mật / phạm vi lưu hành": (classification, True),
    }
    labels = {
        "Khách hàng / đơn vị sử dụng": "Khách hàng",
        "Thời gian đánh giá thực tế": "Thời gian đánh giá",
        "Nhân sự thực hiện": "Nhân sự thực hiện",
        "Căn cứ thực hiện": "Căn cứ thực hiện",
        "Độ mật / phạm vi lưu hành": "Độ mật / phạm vi lưu hành",
    }
    for row in t.rows:
        key = (row.cells[0].text or "").strip()
        if key not in mapping or len(row.cells) < 2:
            continue
        val, yellow = mapping[key]
        if not val:
            set_cell(row.cells[1], _need(labels.get(key, key)), highlight=True)
        else:
            has_need = theme.MISSING_MARK in val
            set_cell(row.cells[1], val, highlight=has_need or (yellow and not val.strip()))


def _month_year(date: str) -> str:
    """'04/12/2026' hoặc '12/2026' → 'tháng 12 năm 2026'."""
    s = (date or "").strip()
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        return f"tháng {int(m.group(2))} năm {m.group(3)}"
    m = re.fullmatch(r"(\d{1,2})/(\d{4})", s)
    if m:
        return f"tháng {int(m.group(1))} năm {m.group(2)}"
    return s


# ---------------------------------------------------------------- 2. phạm vi
def _fill_scope(doc, hosts):
    tbls = find_tables(doc, "Hostname", "IP", "Vai trò")
    for t in tbls[:2]:
        rows = ensure_rows(t, len(hosts), keep=1, template_idx=1)
        for i, (row, h) in enumerate(zip(rows, hosts), 1):
            set_cell(row.cells[0], i, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell(row.cells[1], h.label)
            set_cell(row.cells[2], h.ip, align=WD_ALIGN_PARAGRAPH.CENTER)
            role = (h.role or h.device or "").strip()
            if role:
                set_cell(row.cells[3], role)
            else:
                set_cell(row.cells[3], _need("Vai trò thiết bị"), highlight=True)
    # bảng ngoại lệ: KHÔNG bịa "Không có ngoại lệ" — để trống + vàng
    if len(tbls) >= 2:
        t = tbls[1]
        rows = ensure_rows(t, 1, keep=1, template_idx=1)
        if rows:
            set_cell(rows[0].cells[0], "—", align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell(rows[0].cells[1], _need("Danh sách ngoại lệ"), highlight=True)
            set_cell(rows[0].cells[2], "—")
            set_cell(rows[0].cells[3], "—")


# ---------------------------------------------------------------- 3. tóm tắt
def _tc_w(tc) -> int:
    tcPr = tc.find(qn("w:tcPr"))
    tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
    if tcW is not None:
        try:
            return int(tcW.get(qn("w:w")) or 0)
        except ValueError:
            return 0
    return 0


def _set_tc_w(tc, new_w: int) -> None:
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.insert(0, tcW)
    tcW.set(qn("w:w"), str(max(200, int(new_w))))
    tcW.set(qn("w:type"), "dxa")


def _tc_span(tc) -> int:
    tcPr = tc.find(qn("w:tcPr"))
    gs = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
    if gs is not None:
        try:
            return max(1, int(gs.get(qn("w:val")) or 1))
        except ValueError:
            return 1
    return 1


def _insert_table_col(tbl, after_col: int, shrink_col: int, new_w: int,
                      merge_header_row0: bool = False) -> None:
    """Chèn 1 cột mới sau `after_col` (0-based logic), trích `new_w` twips từ `shrink_col`."""
    grid = tbl._tbl.tblGrid
    grid_cols = grid.findall(qn("w:gridCol")) if grid is not None else []
    if 0 <= shrink_col < len(grid_cols):
        old_sw = int(grid_cols[shrink_col].get(qn("w:w")) or 0)
        if old_sw > new_w + 400:
            grid_cols[shrink_col].set(qn("w:w"), str(old_sw - new_w))
    if grid is not None and 0 <= after_col < len(grid_cols):
        new_gc = OxmlElement("w:gridCol")
        new_gc.set(qn("w:w"), str(new_w))
        grid.insert(list(grid).index(grid_cols[after_col]) + 1, new_gc)

    for r_idx, row in enumerate(tbl.rows):
        tr = row._tr
        cur = 0
        shrink_tc = target_tc = None
        for tc in tr.findall(qn("w:tc")):
            span = _tc_span(tc)
            lo, hi = cur, cur + span - 1
            if lo <= shrink_col <= hi:
                shrink_tc = tc
            if lo <= after_col <= hi:
                target_tc = tc
            cur += span

        if shrink_tc is not None and shrink_tc is not target_tc:
            old_w = _tc_w(shrink_tc)
            if old_w > new_w + 400:
                _set_tc_w(shrink_tc, old_w - new_w)

        if target_tc is None:
            continue
        if r_idx == 0 and merge_header_row0:
            tcPr = target_tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                target_tc.insert(0, tcPr)
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is None:
                gs = OxmlElement("w:gridSpan")
                tcPr.append(gs)
            gs.set(qn("w:val"), str(_tc_span(target_tc) + 1))
            old_tw = _tc_w(target_tc)
            if old_tw:
                _set_tc_w(target_tc, old_tw + new_w)
        else:
            new_tc = copy.deepcopy(target_tc)
            new_pr = new_tc.find(qn("w:tcPr"))
            if new_pr is not None:
                old_gs = new_pr.find(qn("w:gridSpan"))
                if old_gs is not None:
                    new_pr.remove(old_gs)
            _set_tc_w(new_tc, new_w)
            tr.insert(list(tr).index(target_tc) + 1, new_tc)


def _fill_summary(doc, hosts, stats, tot, show_warning: bool = False, cols: list[str] | None = None):
    cols = list(cols) if cols else audit_metrics.resolve_summary_columns(show_warning=show_warning)
    extras = _extra_status_cols(cols)
    tot_disp = tot.get("disp") or {}
    tbls = find_tables(doc, "Phạm vi tổng hợp")
    if tbls:
        t = tbls[0]
        if len(t.rows) >= 3:
            _insert_extra_status_cols(t, header_row_idx=1, after_col=5, expected_cells=6,
                                      extras=extras, new_w=950, shrink_col=0,
                                      merge_header_row0=True)
            row = t.rows[2]
            vals = [f"Toàn bộ {len(hosts)} thiết bị/máy chủ", tot["crit"], tot["high"],
                    tot["med"], tot_disp.get("PASSED", tot["pass"]),
                    tot_disp.get("FAILED", tot["fail"])]
            vals += [tot_disp.get(k, 0) for k in extras]
            for i, v in enumerate(vals):
                if i < len(row.cells):
                    set_cell(row.cells[i], v,
                             align=WD_ALIGN_PARAGRAPH.CENTER if i else None)

    tbls = find_tables(doc, "Thiết bị / Máy chủ")
    if tbls:
        t = tbls[0]
        inserted = 0
        if len(t.rows) >= 2:
            inserted = _insert_extra_status_cols(
                t, header_row_idx=1, after_col=6, expected_cells=8,
                extras=extras, new_w=700, shrink_col=1, merge_header_row0=True)
            if not inserted and len(t.rows[1].cells) > 8:
                inserted = len(t.rows[1].cells) - 8
        rows = ensure_rows(t, len(hosts), keep=2, template_idx=2)
        link_col = 7 + inserted
        for i, (row, h) in enumerate(zip(rows, hosts), 1):
            s = stats[h.ip]
            disp = s.get("disp") or {}
            vals = [i, f"{h.label} / {h.ip}", s["crit"], s["high"], s["med"],
                    disp.get("PASSED", s["pass"]), disp.get("FAILED", s["fail"])]
            vals += [disp.get(k, 0) for k in extras]
            vals.append(None)
            for c, v in enumerate(vals):
                if c < len(row.cells) and v is not None:
                    set_cell(row.cells[c], v,
                             align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
            if len(row.cells) > link_col:
                _set_link_cell(row.cells[link_col], f"Detail_Host_{i:02d}")


# ---------------------------------------------------------------- 4. VA overview
def _cvss_label(groups) -> str:
    """Nhãn phiên bản CVSS khớp vector thực tế của dữ liệu (3.0 / 3.1)."""
    vers = sorted({g.get("cvss_version") for g in (groups or []) if g.get("cvss_version")})
    if not vers:
        return f"CVSS v{cvss.VERSION or '3.1'}"
    return "CVSS " + " / ".join(f"v{v}" for v in vers)


def _fill_va_overview(doc, hosts, stats, tot=None):
    if tot is None:
        tot = Counter()
        for s in (stats or {}).values():
            for k in ("crit", "high", "med", "low", "info"):
                tot[k] += s.get(k, 0)

    for _, kind, t in _iter_body(doc):
        if kind != "tbl" or len(t.rows) < 2 or len(t.columns) != 4:
            continue
        hdr = _table_header(t).lower()
        r1_first = (t.rows[1].cells[0].text or "").strip().lower()
        if all(w in hdr for w in ("nghiêm trọng", "cao", "trung bình")) and r1_first.startswith("số lượng"):
            row = t.rows[1]
            vals = [tot.get("crit", 0), tot.get("high", 0), tot.get("med", 0)]
            for idx, v in enumerate(vals, 1):
                set_cell(row.cells[idx], v, bold=(idx == 1 and bool(v)),
                         align=WD_ALIGN_PARAGRAPH.CENTER)
            _text_color(row.cells[1], "C00000" if tot.get("crit") else None)
            return

    tbls = find_tables(doc, "Hostname", "Địa chỉ IP", "Nghiêm trọng")
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(hosts), keep=1, template_idx=1)
    for row, h in zip(rows, hosts):
        s = stats[h.ip]
        vals = [h.label, h.ip, s["crit"], s["high"], s["med"]]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c >= 2 else None)
        # SAMPLE: ô "Nghiêm trọng" tô FBE2D5 + chữ C00000 bold khi có phát hiện
        cell = row.cells[2]
        if s["crit"]:
            shade_cell(cell, "FBE2D5")
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.bold = True
                    r.font.color.rgb = RGBColor.from_string("C00000")
        else:
            shade_cell(cell, None)


# ---------------------------------------------------------------- 5. VA list
def _fill_va_list(doc, groups):
    tbls = find_tables(doc, "Mã", "Lỗ hổng", "Mức độ", "CVSS")
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(groups), keep=1, template_idx=1)
    if not groups:
        return
    for row, g in zip(rows, groups):
        # SAMPLE dùng hostname ở cột "Đối tượng ảnh hưởng" (không phải IP)
        names = g.get("host_names") or g["hosts"]
        vals = [g["code"], g["title"], _level(g),
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                "\n".join(names[:6]) + (f"\n(+{len(names) - 6})" if len(names) > 6 else "")]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 2, 3) else None)
        style_cell(row.cells[2], SEV_STYLE, _level(g))


# ---------------------------------------------------------------- 6. finding cards
def _fill_finding_cards(doc, groups):
    """Nhân bản cụm MC-01: Mini-title + bảng 5x4 + Mô tả + Ảnh hưởng + Khuyến nghị."""
    if not groups:
        return
    body = doc.element.body
    children = list(body)
    start = None
    for i, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "p":
            continue
        txt = _p_text(ch).strip()
        if txt.startswith("MC-01.") or txt.startswith("4.3.1."):
            start = i
            break
    if start is None:
        return

    # cụm mẫu: 9 phần tử
    # (Mini-title, tbl, p trống, 'Mô tả', desc, 'Ảnh hưởng', impact, 'Khuyến nghị', rec)
    proto = children[start:start + 9]
    # xoá toàn bộ phần còn lại của §4.3 (từ phần tử thứ 8 tới trước Heading "5.")
    end = None
    for i in range(start + 9, len(children)):
        ch = children[i]
        if ch.tag.split("}")[-1] == "p":
            txt = _p_text(ch).strip()
            if txt.startswith("5. CHI TIẾT"):
                end = i
                break
    if end is not None:
        for ch in children[start + 9:end]:
            delete_element(ch)

    # Nhân bản hết khung trống trước khi fill (tránh _set_multi_para thêm <w:p> làm lệch proto/cursor)
    cards = [proto]
    cursor = proto[-1]
    for _ in groups[1:]:
        new_els = clone_block(proto, after=cursor)
        cards.append(new_els)
        cursor = new_els[-1]
    for els, g in zip(cards, groups):
        _fill_one_card(doc, els, g)


def _fill_one_card(doc, els, g):
    p_title = Paragraph(els[0], doc)
    # giữ style Mini-title, thay text
    for r in list(p_title.runs):
        r._r.getparent().remove(r._r)
    run = p_title.add_run(f"{g['code']}. {g['title']}")
    run.font.bold = True
    _keep_with_next(p_title)

    tbl = Table(els[1], doc)
    added = len(tbl.rows) < 5
    if len(tbl.rows) >= 3:
        while len(tbl.rows) < 5:
            add_row(tbl, template_idx=2)
    rows = tbl.rows
    if len(rows) >= 5:
        lvl = _level(g)
        set_cell(rows[0].cells[1], lvl, bold=True)
        style_cell(rows[0].cells[1], SEV_STYLE, lvl)
        ver = g.get("cvss_version")
        if ver and "cvss" in (rows[0].cells[2].text or "").lower():
            set_cell(rows[0].cells[2], f"CVSS v{ver}")
        set_cell(rows[0].cells[3], f"{g['cvss_max']:.1f}" if g.get("cvss_max") else "—", bold=True)

        set_cell(rows[1].cells[1], ", ".join(g["hosts"][:4]))
        set_cell(rows[1].cells[3], _prio_label(lvl), bold=True)
        _text_color(rows[1].cells[3], _prio_font(lvl))

        cves = (g.get("cves") or "").strip()
        if not cves or cves == "—":
            cves = ", ".join((g.get("cwe") or [])[:8]) or "—"
        set_cell(rows[2].cells[1], cves[:300])

        set_cell(rows[3].cells[0], "CVSS Vector")
        if added:
            shade_cell(rows[3].cells[0], "F2F2F2")
        vec = (g.get("cvss_vector") or "").strip() or "—"
        set_cell(rows[3].cells[1], vec)
        _text_color(rows[3].cells[1], None)

        set_cell(rows[4].cells[0], "Khả năng khai thác thực tế")
        if added:
            shade_cell(rows[4].cells[0], "F2F2F2")
        exp = (g.get("exposure") or "").strip()
        shade_cell(rows[4].cells[1], None)
        if exp:
            set_cell(rows[4].cells[1], exp, bold=True)
            _text_color(rows[4].cells[1], _EXP_COLOR.get(exp))
        else:
            set_cell(rows[4].cells[1], _need("Khả năng khai thác"), highlight=True)
            _text_color(rows[4].cells[1], None)

    # Mô tả
    locked = g.get("_master_locked") or set()
    raw_desc = (g.get("description") or g.get("synopsis") or "").strip()
    if "description" in locked and "\n" in raw_desc:
        desc_lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in raw_desc.replace("\r\n", "\n").splitlines()]
        desc_lines = [ln for ln in desc_lines if ln]
        desc = "\n".join(desc_lines) if desc_lines else g["breakdown"]
    else:
        desc = _squash(raw_desc) or g["breakdown"]
    if desc and desc[-1] not in ".!?…":
        desc += "."
    extra = []
    if g["mskb"] and g["mskb"] != "—":
        extra.append(f"Bản vá/Advisory liên quan: {_kb_list(g['mskb'])}.")
    extra.append(f"Phân bố mức độ: {g['breakdown']}; ảnh hưởng "
                 f"{g['n_hosts']} máy chủ.")
    desc_full = (desc + ("\n" if "\n" in desc else " ") + " ".join(extra)) if extra else desc
    _set_multi_para(Paragraph(els[4], doc), desc_full)
    _keep_with_next(Paragraph(els[3], doc))

    _set_multi_para(Paragraph(els[6], doc), _impact_text(g),
                    highlight=not (g.get("impact") or "").strip())
    _keep_with_next(Paragraph(els[5], doc))

    raw_sol = str(g.get("solutions") or "").strip()
    if "solutions" in locked and "\n" in raw_sol:
        sol_lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in raw_sol.replace("\r\n", "\n").splitlines()]
        rec = "\n".join(ln for ln in sol_lines if ln)
    else:
        rec = _squash(raw_sol)
    if rec and rec != "—":
        if g["n_solution"]:
            rec += f" (còn {g['n_solution']} khuyến nghị khác trong tệp đính kèm)."
        _set_multi_para(Paragraph(els[8], doc), rec)
    else:
        _set_multi_para(Paragraph(els[8], doc), _need("Khuyến nghị khắc phục"),
                        highlight=True)
    _keep_with_next(Paragraph(els[7], doc))


def _set_para_text(p: Paragraph, text: str, highlight: bool = False):
    """Thay text nhưng giữ nguyên font/size/màu của run ĐẦU TIÊN.

    Chỉ lấy rPr của run đầu (không lấy run sau) để không kéo size của token
    highlight sang toàn đoạn — vd "5.3.1. Máy chủ [hostname] – [IP]" có run
    giữa là 10.5pt, còn phần đầu kế thừa style Normal.

    highlight=True → bật w:highlight yellow (đoạn thiếu dữ liệu cần người điền).
    """
    proto = None
    runs = p.runs
    if runs:
        rpr = runs[0]._r.find(qn("w:rPr"))
        if rpr is not None:
            proto = copy.deepcopy(rpr)
            for hl in proto.findall(qn("w:highlight")):
                proto.remove(hl)
    for ch in list(p._p):
        if ch.tag not in (qn("w:pPr"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            p._p.remove(ch)
    run = p.add_run(text)
    if proto is not None:
        old = run._r.find(qn("w:rPr"))
        if old is not None:
            run._r.remove(old)
        run._r.insert(0, copy.deepcopy(proto))
    if highlight:
        _highlight_run(run)
    return run


def _ensure_min_space_after(p_el, after_twips: str = "80") -> None:
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        pPr.append(sp)
    cur = sp.get(qn("w:after"))
    if cur is None or cur == "0":
        sp.set(qn("w:after"), after_twips)


def _set_multi_para(p: Paragraph, text: str, highlight: bool = False) -> list:
    """Tách mọi dòng xuống hàng (`\\n`) thành từng `<w:p>` riêng để tránh `<w:br/>` làm giãn chữ Justify."""
    norm = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in norm.split("\n")]
    lines = [ln for ln in lines if ln]
    if not lines:
        _set_para_text(p, "", highlight=highlight)
        return [p._p]

    orig_ppr = p._p.find(qn("w:pPr"))
    proto_ppr = copy.deepcopy(orig_ppr) if orig_ppr is not None else None
    proto_rpr = None
    if p.runs:
        rpr = p.runs[0]._r.find(qn("w:rPr"))
        if rpr is not None:
            proto_rpr = copy.deepcopy(rpr)
            for hl in proto_rpr.findall(qn("w:highlight")):
                proto_rpr.remove(hl)

    _set_para_text(p, lines[0], highlight=highlight)
    if len(lines) == 1:
        return [p._p]

    _ensure_min_space_after(p._p)
    created = [p._p]
    cursor = p._p
    for idx, line in enumerate(lines[1:], 1):
        new_p = OxmlElement("w:p")
        if proto_ppr is not None:
            new_p.append(copy.deepcopy(proto_ppr))
        if idx < len(lines) - 1:
            _ensure_min_space_after(new_p)
        new_r = OxmlElement("w:r")
        if proto_rpr is not None:
            new_r.append(copy.deepcopy(proto_rpr))
        if highlight:
            _highlight_run(new_r)
        wt = OxmlElement("w:t")
        if line.startswith(" ") or line.endswith(" "):
            wt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        wt.text = line
        new_r.append(wt)
        new_p.append(new_r)
        cursor.addnext(new_p)
        cursor = new_p
        created.append(new_p)
    return created


def _keep_with_next(p: Paragraph) -> None:
    """Giữ tiêu đề mini-title dính với bảng bên dưới, tránh mồ côi cuối trang."""
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:keepNext", "w:keepLines"):
        if pPr.find(qn(tag)) is None:
            pPr.append(OxmlElement(tag))


def _set_row_header(tr, enabled: bool) -> None:
    """Bật/tắt `<w:tblHeader/>` trong `<w:trPr>` (chỉ row 0 được lặp khi sang trang)."""
    trPr = tr.find(qn("w:trPr"))
    if trPr is None:
        if not enabled:
            return
        trPr = OxmlElement("w:trPr")
        tr.insert(0, trPr)
    for old in trPr.findall(qn("w:tblHeader")):
        trPr.remove(old)
    if enabled:
        trPr.append(OxmlElement("w:tblHeader"))


def _set_row_cant_split(tr) -> None:
    """Ngăn một dòng bảng bị cắt đôi qua 2 trang (`<w:cantSplit/>`)."""
    trPr = tr.find(qn("w:trPr"))
    if trPr is None:
        trPr = OxmlElement("w:trPr")
        tr.insert(0, trPr)
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def _keep_row_with_next(tr) -> None:
    """Giữ dòng tiêu đề nhóm dính với dòng tiêu chí đầu tiên bên dưới."""
    for p_el in tr.iter(qn("w:p")):
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
        for tag in ("w:keepNext", "w:keepLines"):
            if pPr.find(qn(tag)) is None:
                pPr.append(OxmlElement(tag))


def _squash(text: str, limit: int = 700) -> str:
    t = re.sub(r"\s+", " ", (text or "")).strip()
    t = re.sub(r"\s+-\s+", "; ", t)          # bullet "-" của Nessus → "; "
    t = re.sub(r"(;\s*)+", "; ", t).strip(" ;")
    return t[:limit] + ("…" if len(t) > limit else "")


def _kb_list(mskb: str) -> str:
    """'5126043; 5126044' → 'KB5126043, KB5126044' (tối đa 8, phần dư ghi (+n))."""
    items = [k.strip() for k in re.split(r"[;,]", mskb or "") if k.strip()]
    items = [k if k.upper().startswith("KB") else f"KB{k}" for k in items]
    head = items[:8]
    return ", ".join(head) + (f" (+{len(items) - 8})" if len(items) > 8 else "")


def _prio_label(sev: str) -> str:
    """Nhãn ưu tiên KHÔNG kèm thời hạn (báo cáo không ghi ngày). Rỗng = không xác định."""
    return PRIO_LABEL.get(sev, "") if sev else ""


def _prio_font(sev: str) -> str:
    """Màu chữ nhãn ưu tiên theo mức độ (P1..P4); '' = giữ màu mặc định."""
    return PRIO_FONT.get(_prio_key(sev), "") if sev else ""


def _prio_key(sev: str) -> str:
    """Mức độ → khóa PRIO_STYLE ('' = không tô)."""
    return {"Nghiêm trọng": "P1", "Cao": "P2", "Trung bình": "P3",
            "Thấp": "P4"}.get(sev, "")


def _impact_text(g) -> str:
    """Mục "Ảnh hưởng" — lấy nguyên văn người dùng nhập ở cột cuối _VA.xlsx.

    Chưa nhập → theo `impact.fallback` trong Assets/config/ncs_config.json:
      "placeholder" (in token [Cần điền Ảnh hưởng] + vàng) hoặc "blank" (để trống).
    Script KHÔNG tự suy diễn ảnh hưởng từ metric CVSS.
    """
    txt = (g.get("impact") or "").strip()
    if txt:
        return txt
    if theme.IMPACT_FALLBACK == "blank":
        return ""
    return theme.IMPACT_PLACEHOLDER


# ---------------------------------------------------------------- 7. audit overview
def _fill_audit_overview(doc, hosts, stats):
    # Mẫu mới dùng header "Tỉ lệ Đạt"; mẫu cũ "Tỉ lệ Pass" vẫn được nhận diện (tương thích ngược)
    tbls = (find_tables(doc, "STT", "Hostname", "IP", "Hệ điều hành", "Tỉ lệ Đạt")
            or find_tables(doc, "STT", "Hostname", "IP", "Hệ điều hành", "Tỉ lệ Pass"))
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(hosts), keep=1, template_idx=1)
    for i, (row, h) in enumerate(zip(rows, hosts), 1):
        s = stats[h.ip]
        vals = [i, h.label, h.ip, h.os or "—", s["rate"]]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 3 else None)


# ---------------------------------------------------------------- 8. group stats
def _group_stats(hosts, checklist):
    agg = defaultdict(Counter)
    for h in hosts:
        for crit, res in _rollup_host(h, checklist):
            grp = (crit.group or "Khác") if crit else "Khác"
            agg[grp][res] += 1
    return agg


def _ordered_groups(agg, hosts, checklist):
    """Giữ thứ tự nhóm theo checklist gốc; nhóm lạ xếp cuối."""
    order: list[str] = []
    for h in hosts:
        for g in checklist.group_order(h.os_family):
            if g not in order:
                order.append(g)
    items = list(agg.items())
    items.sort(key=lambda kv: (order.index(kv[0]) if kv[0] in order else 999, kv[0]))
    return items


def _fill_group_stats(doc, hosts, checklist, cols: list[str] | None = None):
    t = None
    in_stats = False
    for _, kind, obj in _iter_body(doc):
        if kind == "p":
            if _is_toc(obj):
                continue
            txt = (obj.text or "").strip().lower()
            if "thống kê theo nhóm nội dung" in txt:
                in_stats = True
                continue
            if in_stats and re.match(r"^5\.[23]\.\d+\.\s*máy chủ", txt):
                break
        elif kind == "tbl" and in_stats:
            hdr = _table_header(obj).lower()
            _hdr_en = "passed" in hdr and "failed" in hdr
            _hdr_vi = "không đạt" in hdr and "đạt" in hdr
            if "nhóm nội dung" in hdr and (_hdr_en or _hdr_vi):
                t = obj
                break
    if t is None:
        return
    cols = list(cols) if cols else audit_metrics.resolve_summary_columns()
    extras = _extra_status_cols(cols)
    _insert_extra_status_cols(t, header_row_idx=0, after_col=3, expected_cells=5,
                              extras=extras, new_w=1177, shrink_col=1)
    agg = _group_stats(hosts, checklist)
    items = _ordered_groups(agg, hosts, checklist)
    rows = ensure_rows(t, len(items) + 1, keep=1, template_idx=1)
    tot_res: Counter = Counter()
    for i, (row, (grp, res)) in enumerate(zip(rows, items), 1):
        tot_res.update(res)
        disp = audit_metrics.display_counts(res, cols)
        _m = audit_metrics.calc_audit_metrics(res)
        vals = ([i, grp, disp.get("PASSED", 0), disp.get("FAILED", 0)]
                + [disp.get(k, 0) for k in extras] + [_m["pass_rate_str"]])
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
        # SAMPLE T15: PASSED 92D050, FAILED + Tỉ lệ FBE2D5; cột phụ tô màu trạng thái
        if len(row.cells) > 4:
            shade_cell(row.cells[2], "92D050")
            shade_cell(row.cells[3], "FBE2D5")
            for j, k in enumerate(extras):
                if 4 + j < len(row.cells):
                    shade_cell(row.cells[4 + j],
                               SUMMARY_WARN_HDR_FILL if k == "CAUTION" else _status_fill(k))
            shade_cell(row.cells[4 + len(extras)], "FBE2D5")
    if len(rows) > len(items):
        row = rows[len(items)]
        disp_t = audit_metrics.display_counts(tot_res, cols)
        _mt = audit_metrics.calc_audit_metrics(tot_res)
        vals = (["", "Tổng cộng", disp_t.get("PASSED", 0), disp_t.get("FAILED", 0)]
                + [disp_t.get(k, 0) for k in extras] + [_mt["pass_rate_str"]])
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, bold=True,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
                shade_cell(row.cells[c], TOTAL_FILL)


# ---------------------------------------------------------------- 9. per-host 5.3
def _fill_per_host_blocks(doc, hosts, checklist, stats, show_warning: bool = False,
                          cols: list[str] | None = None):
    """§5.2 / §5.3: 3 khối mẫu. Dùng đúng số host, xoá/thêm khối."""
    if not hosts:
        return
    body = doc.element.body
    children = list(body)
    # tìm paragraph "5.2.1. Máy chủ" hoặc "5.3.1. Máy chủ"
    first = None
    prefix = "5.2"
    for i, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "p":
            continue
        m = re.match(r"^(5\.[23])\.\d+\.\s*Máy chủ", _p_text(ch).strip())
        if m:
            first = i
            prefix = m.group(1)
            break
    if first is None:
        return
    # khối = [p tiêu đề, p ghi chú, tbl, p trống]
    proto = children[first:first + 4]
    # xoá các khối mẫu còn lại + mọi thứ tới Heading "6."
    end = None
    for i in range(first + 4, len(children)):
        ch = children[i]
        if ch.tag.split("}")[-1] == "p" and _p_text(ch).strip().startswith("6. KHUYẾN NGHỊ"):
            end = i
            break
    if end is not None:
        for ch in children[first + 4:end]:
            delete_element(ch)

    agg = _group_stats(hosts, checklist)
    group_names = [g for g, _ in _ordered_groups(agg, hosts, checklist)]

    # bản đồ host → nhãn phụ lục (A.1, A.2, …, B.1, C.1 …)
    appendix_of = _appendix_of(hosts)

    cols_eff = list(cols) if cols else audit_metrics.resolve_summary_columns(show_warning=show_warning)
    _fill_one_host_block(doc, proto, hosts[0], checklist, group_names, 1,
                         appendix_of, prefix=prefix, show_warning=show_warning, cols=cols_eff)
    cursor = proto[-1]
    for n, h in enumerate(hosts[1:], 2):
        new_els = clone_block(proto, after=cursor)
        _fill_one_host_block(doc, new_els, h, checklist, group_names, n,
                             appendix_of, prefix=prefix, show_warning=show_warning, cols=cols_eff)
        cursor = new_els[-1]


def _set_appendix_note(p: Paragraph, apx_label: str) -> None:
    """'Ghi chú: Xem chi tiết tại ' + hyperlink 'phụ lục X.Y' trỏ xuống Appendix_X_Y."""
    proto = None
    if p.runs:
        rpr = p.runs[0]._r.find(qn("w:rPr"))
        if rpr is not None:
            proto = copy.deepcopy(rpr)
            for hl in proto.findall(qn("w:highlight")):
                proto.remove(hl)
    for ch in list(p._p):
        if ch.tag not in (qn("w:pPr"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            p._p.remove(ch)

    lead = p.add_run("Ghi chú: Xem chi tiết tại ")
    if proto is not None:
        old = lead._r.find(qn("w:rPr"))
        if old is not None:
            lead._r.remove(old)
        lead._r.insert(0, copy.deepcopy(proto))

    anchor = f"Appendix_{apx_label.replace('.', '_')}"
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), anchor)
    hl.set(qn("w:history"), "1")
    r = OxmlElement("w:r")
    rpr = copy.deepcopy(proto) if proto is not None else OxmlElement("w:rPr")
    for tag in ("w:color", "w:u"):
        for old in rpr.findall(qn(tag)):
            rpr.remove(old)
    if rpr.find(qn("w:i")) is None:
        rpr.append(OxmlElement("w:i"))
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rpr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = f"phụ lục {apx_label}"
    r.append(t)
    hl.append(r)
    p._p.append(hl)


def _fill_one_host_block(doc, els, host, checklist, group_names, seq, appendix_of,
                         prefix: str = "5.2", show_warning: bool = False,
                         cols: list[str] | None = None):
    p = Paragraph(els[0], doc)
    _set_para_text(p, f"{prefix}.{seq}. Máy chủ ")
    # Không set size: để cả dòng kế thừa style Normal, tránh lệch cỡ chữ với phần tiêu đề
    p.add_run(f"{host.label} – {host.ip}")
    _keep_with_next(p)
    if len(els) > 1:
        note = Paragraph(els[1], doc)
        apx = appendix_of.get(host.ip, "")
        if apx:
            _set_appendix_note(note, apx)
            _keep_with_next(note)
        else:
            delete_element(els[1])

    tbl = Table(els[2], doc)
    cols = list(cols) if cols else audit_metrics.resolve_summary_columns(show_warning=show_warning)
    extras = _extra_status_cols(cols)
    if len(tbl.rows) >= 1:
        _insert_extra_status_cols(tbl, header_row_idx=0, after_col=3, expected_cells=5,
                                  extras=extras, new_w=1177, shrink_col=1)

    per = defaultdict(Counter)
    for crit, res in _rollup_host(host, checklist):
        grp = (crit.group or "Khác") if crit else "Khác"
        per[grp][res] += 1
    host_groups = [g for g, _ in _ordered_groups(per, [host], checklist)] or list(group_names)
    rows = ensure_rows(tbl, len(host_groups) + 1, keep=1, template_idx=1)
    tot_res: Counter = Counter()
    for i, (row, grp) in enumerate(zip(rows, host_groups), 1):
        res = per.get(grp, Counter())
        tot_res.update(res)
        disp = audit_metrics.display_counts(res, cols)
        _m = audit_metrics.calc_audit_metrics(res)
        vals = ([i, grp, disp.get("PASSED", 0), disp.get("FAILED", 0)]
                + [disp.get(k, 0) for k in extras] + [_m["pass_rate_str"]])
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
        if len(row.cells) > 4:
            shade_cell(row.cells[2], "92D050")
            shade_cell(row.cells[3], "FBE2D5")
            for j, k in enumerate(extras):
                if 4 + j < len(row.cells):
                    shade_cell(row.cells[4 + j],
                               "FFE699" if k == "CAUTION" else _status_fill(k))
                    if k == "CAUTION":
                        _text_color(row.cells[4 + j], "833C00")
            shade_cell(row.cells[4 + len(extras)], "FBE2D5")
    if len(rows) > len(host_groups):
        row = rows[len(host_groups)]
        disp_t = audit_metrics.display_counts(tot_res, cols)
        _mt = audit_metrics.calc_audit_metrics(tot_res)
        vals = (["", "Tổng cộng", disp_t.get("PASSED", 0), disp_t.get("FAILED", 0)]
                + [disp_t.get(k, 0) for k in extras] + [_mt["pass_rate_str"]])
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, bold=True,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
                shade_cell(row.cells[c], TOTAL_FILL)


# ---------------------------------------------------------------- 10. roadmap
def _set_roadmap_status(cell, text: str, color_hex: str | None) -> None:
    """Tách 2 run cho ô Trạng thái: '☐' dùng Segoe UI Symbol, chữ dùng font mặc định."""
    p = _clear_cell(cell)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    txt = str(text or "")
    rgb = RGBColor.from_string(color_hex) if color_hex else None

    def _style_run(run, symbol_font: bool = False) -> None:
        run.font.size = Pt(9)
        if rgb is not None:
            run.font.color.rgb = rgb
        if symbol_font:
            rpr = run._r.get_or_add_rPr()
            for old in rpr.findall(qn("w:rFonts")):
                rpr.remove(old)
            rf = OxmlElement("w:rFonts")
            rf.set(qn("w:ascii"), "Segoe UI Symbol")
            rf.set(qn("w:hAnsi"), "Segoe UI Symbol")
            rf.set(qn("w:cs"), "Segoe UI Symbol")
            rpr.insert(0, rf)

    if txt.startswith("☐"):
        r1 = p.add_run(txt[0])
        _style_run(r1, symbol_font=True)
        rest = txt[1:]
        if rest:
            r2 = p.add_run(rest)
            _style_run(r2, symbol_font=False)
    else:
        r = p.add_run(txt)
        _style_run(r, symbol_font=False)


def _fill_roadmap(doc, groups):
    tbls = find_tables(doc, "Ưu tiên", "Mã", "Nội dung", "Trạng thái")
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(groups), keep=1, template_idx=1)
    if not groups:
        return
    for row, g in zip(rows, groups):
        vals = [_prio_label(_level(g)), g["code"], g["title"],
                ", ".join(g["hosts"][:5]) + (f" (+{len(g['hosts']) - 5})" if len(g["hosts"]) > 5 else "")]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 1) else None)
        style_cell(row.cells[0], _prio_style(), _prio_key(_level(g)))
        if len(row.cells) > 4:
            _set_roadmap_status(row.cells[4], theme.ROADMAP_STATUS, theme.ROADMAP_STATUS_FONT)


# ---------------------------------------------------------------- 11. kết luận
def _fill_conclusion(doc, meta, hosts, groups, stats, tot):
    """Xoá sạch đoạn mẫu giả ở '7. KẾT LUẬN' → điền từ Master hoặc tóm tắt số liệu thật + vàng."""
    body = doc.element.body
    children = list(body)
    start = None
    for i, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        if (p.text or "").strip().startswith("7. KẾT LUẬN"):
            start = i
            break
    if start is None:
        return

    end = len(children)
    for i in range(start + 1, len(children)):
        ch = children[i]
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip().upper()
        if (p.style is not None and p.style.name == "Heading 2" and txt) or txt.startswith("PHỤ LỤC"):
            end = i
            break

    proto_p = next((copy.deepcopy(ch) for ch in children[start + 1:end]
                    if ch.tag.split("}")[-1] == "p" and _p_text(ch).strip()), None)
    for ch in children[start + 1:end]:
        delete_element(ch)

    def _append_p(text: str, highlight: bool = False) -> None:
        nonlocal anchor
        if proto_p is not None:
            el = copy.deepcopy(proto_p)
            anchor.getparent().insert(list(anchor.getparent()).index(anchor) + 1, el)
            _set_para_text(Paragraph(el, doc), text, highlight=highlight)
        else:
            np = doc.add_paragraph()
            el = np._p
            anchor.getparent().insert(list(anchor.getparent()).index(anchor) + 1, el)
            r = np.add_run(text)
            if highlight:
                _highlight_run(r)
        anchor = el

    anchor = children[start]
    custom = (meta.get("conclusion") or "").strip()
    if custom:
        for line in custom.splitlines():
            line = line.strip()
            if line:
                _append_p(line, highlight=False)
        return

    _m = tot.get("metrics") if hasattr(tot, "get") else None
    if not _m:
        _m = audit_metrics.calc_audit_metrics(
            tot.get("counts") or {"PASSED": tot["pass"], "FAILED": tot["fail"],
                                   "N/A": tot.get("na", 0), "CAUTION": tot.get("caution", 0),
                                   "WARNING": tot.get("warn", 0)})
    total_audit = _m["applicable"]
    rate = _m["pass_rate_str"]
    total_va = tot["crit"] + tot["high"] + tot["med"] + tot["low"]
    summary = (
        f"Qua đánh giá an toàn thông tin trên {len(hosts)} máy chủ, hệ thống ghi nhận "
        f"{total_va} nhóm lỗ hổng bảo mật ({tot['crit']} Nghiêm trọng, {tot['high']} Cao, "
        f"{tot['med']} Trung bình, {tot['low']} Thấp) và kết quả kiểm tra cấu hình an toàn "
        f"đạt {tot['pass']}/{total_audit} tiêu chí ({rate})."
    )
    _append_p(summary, highlight=False)
    _append_p(_need("Kết luận chi tiết và kiến nghị ưu tiên"), highlight=True)


# ---------------------------------------------------------------- 12. phụ lục
def _is_toc(p) -> bool:
    return p.style is not None and (p.style.name or "").lower().startswith("toc")


def _appendix_os_label(key: tuple, os_groups: dict) -> str:
    """Tên HĐH hiển thị trên heading A.x/B.x; tự nối benchmark nếu trùng phiên bản OS."""
    fam, os_norm = key[0], key[1]
    if sum(1 for k in os_groups if (k[0], k[1]) == (fam, os_norm)) <= 1:
        return os_norm
    bench = next((getattr(h, "benchmark_name", "") or "" for h in os_groups[key]
                  if (getattr(h, "benchmark_name", "") or "").strip()), "").strip()
    return f"{os_norm} ({bench})" if bench else f"{os_norm} (Chưa xác định chuẩn)"


def _find_cvss_heading(doc):
    """Tìm paragraph Heading 2 của phụ lục CVSS v3 trong thân tài liệu."""
    fallback = None
    for ch in doc.element.body:
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        up = (p.text or "").strip().upper()
        if not up.startswith("PHỤ LỤC"):
            continue
        if "CVSS" in up:
            return ch
        if fallback is None and up.startswith("PHỤ LỤC C"):
            fallback = ch
    return fallback


def _fill_appendix(doc, hosts, checklist):
    """Dựng động PHỤ LỤC A, B, C… liên tiếp cho đúng các họ HĐH thực tế trước phụ lục CVSS."""
    os_groups = _os_groups(hosts)
    fams = _present_families(os_groups)
    plan = _appendix_plan(os_groups)

    blocks = _collect_appendix_blocks(doc)
    if not blocks:
        return

    body = doc.element.body
    children = list(body)
    first_outer_idx = None
    for i, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if p.style is not None and p.style.name == "Heading 2" and txt.upper().startswith("PHỤ LỤC") \
                and "CVSS" not in txt.upper():
            first_outer_idx = i
            break

    cvss_el = _find_cvss_heading(doc)
    if first_outer_idx is None:
        return

    # Khuôn mẫu Heading 2 phụ lục, đoạn mô tả đầu (nếu có) và 1 khối phụ lục bảng gộp
    proto_h2 = copy.deepcopy(children[first_outer_idx])
    proto_sub = next((b for b in blocks if len(b["tables"]) == 1), blocks[0])
    proto_sub_els = [copy.deepcopy(el) for el in proto_sub["elements"]]

    intro_els = []
    first_sub_idx = blocks[0]["start"]
    for el in children[first_outer_idx + 1:first_sub_idx]:
        if el.tag.split("}")[-1] != "p":
            continue
        t = _p_text(el).strip()
        if not t or t.startswith("Áp dụng cho") or t.startswith("[hostname") or "[IP]" in t:
            continue
        intro_els.append(copy.deepcopy(el))

    # Xoá sạch toàn bộ phần phụ lục cũ từ PHỤ LỤC A đến ngay trước phụ lục CVSS (hoặc sectPr)
    end_idx = children.index(cvss_el) if cvss_el is not None else len(children)
    if cvss_el is None:
        for i in range(first_outer_idx, len(children)):
            if children[i].tag.split("}")[-1] == "sectPr":
                end_idx = i
                break
        anchor = children[end_idx] if end_idx < len(children) else None
    else:
        anchor = cvss_el

    for ch in children[first_outer_idx:end_idx]:
        if ch.tag.split("}")[-1] != "sectPr":
            delete_element(ch)

    def _insert_before_anchor(el) -> None:
        if anchor is not None:
            anchor.addprevious(el)
        else:
            body.append(el)

    plan_by_fam: dict[str, list[tuple[str, tuple]]] = {}
    for label, key in plan:
        plan_by_fam.setdefault(key[0], []).append((label, key))

    for fam, letter in zip(fams, APPX_LETTERS):
        h2_el = copy.deepcopy(proto_h2)
        suffix = APPX_HEADING_SUFFIX.get(fam, APPX_HEADING_SUFFIX["OTHER"])
        _set_para_text(
            Paragraph(h2_el, doc),
            f"PHỤ LỤC {letter}. KẾT QUẢ KIỂM TRA CẤU HÌNH AN TOÀN {suffix}",
        )
        _insert_before_anchor(h2_el)
        if letter == "A":
            for iel in intro_els:
                _insert_before_anchor(copy.deepcopy(iel))

        for label, key in plan_by_fam.get(fam, ()):
            new_els = [copy.deepcopy(el) for el in proto_sub_els]
            for el in new_els:
                _insert_before_anchor(el)
            blk = {
                "elements": new_els,
                "tables": [Table(ch, doc) for ch in new_els if ch.tag.split("}")[-1] == "tbl"],
                "start": -1,
                "prefix": letter,
            }
            _fill_appendix_block(doc, blk, os_groups[key], checklist, label,
                                 _appendix_os_label(key, os_groups))

    _fix_toc_os_text(doc, os_groups)
    _rebind_detail_bookmarks(doc, hosts)
    _rebind_appendix_bookmarks(doc)


def _strip_bookmarks(body, prefix: str) -> None:
    """Xoá cặp bookmarkStart/bookmarkEnd có tên bắt đầu bằng `prefix`."""
    drop_ids = set()
    for el in list(body.iter(qn("w:bookmarkStart"))):
        name = el.get(qn("w:name")) or ""
        if name.startswith(prefix):
            bid = el.get(qn("w:id"))
            if bid is not None:
                drop_ids.add(bid)
            el.getparent().remove(el)
    if drop_ids:
        for el in list(body.iter(qn("w:bookmarkEnd"))):
            if el.get(qn("w:id")) in drop_ids:
                el.getparent().remove(el)


def _next_bookmark_id(body) -> int:
    used = [int(v) for el in body.iter(qn("w:bookmarkStart"))
            if (v := el.get(qn("w:id"))) and v.lstrip("-").isdigit()]
    return (max(used) + 1) if used else 1


def _attach_bookmark(p_el, nid: int, name: str) -> None:
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(nid))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(nid))
    pos = 1 if len(p_el) and p_el[0].tag == qn("w:pPr") else 0
    p_el.insert(pos, start)
    p_el.append(end)


def _rebind_detail_bookmarks(doc, hosts) -> None:
    """Gắn lại bookmark Detail_Host_XX vào đúng dòng host trong phụ lục."""
    body = doc.element.body
    _strip_bookmarks(body, "Detail_Host_")
    nid = _next_bookmark_id(body)
    want = {f"{h.label} ({h.ip})": f"Detail_Host_{i:02d}"
            for i, h in enumerate(hosts, 1)}
    done = set()
    for ch in body:
        if ch.tag != qn("w:p"):
            continue
        txt = "".join(t.text or "" for t in ch.iter(qn("w:t"))).strip()
        name = want.get(txt)
        if not name or name in done:
            continue
        _attach_bookmark(ch, nid, name)
        nid += 1
        done.add(name)


def _rebind_appendix_bookmarks(doc) -> None:
    """Gắn bookmark Appendix_X_Y lên từng heading X.Y. Kết quả chi tiết..."""
    body = doc.element.body
    _strip_bookmarks(body, "Appendix_")
    nid = _next_bookmark_id(body)
    done = set()
    for ch in body:
        if ch.tag != qn("w:p"):
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        m = re.match(r"^([A-Z]\.\d+)\.\s*Kết quả chi tiết", (p.text or "").strip())
        if not m:
            continue
        anchor = f"Appendix_{m.group(1).replace('.', '_')}"
        if anchor in done:
            continue
        _attach_bookmark(ch, nid, anchor)
        nid += 1
        done.add(anchor)


def _drop_empty_outer_sections(doc, families: set[str]):
    """Xoá cả mục 'PHỤ LỤC x' nếu không có HĐH tương ứng."""
    body = doc.element.body
    children = list(body)
    cur = None
    pending = []
    for ch in children:
        tag = ch.tag.split("}")[-1]
        if tag == "sectPr":
            continue
        if tag != "p":
            if cur:
                pending.append(ch)
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if p.style is not None and p.style.name == "Heading 2" and txt.upper().startswith("PHỤ LỤC"):
            _flush_outer(doc, cur, pending, families)
            pending = []
            cur = _family_of_heading(txt) or None
            if cur:
                pending.append(ch)
            continue
        if cur:
            pending.append(ch)
    _flush_outer(doc, cur, pending, families)


def _flush_outer(doc, fam, pending, families: set[str]):
    if not fam or not pending:
        return
    if fam in families:
        return
    for ch in pending:
        if ch.tag.split("}")[-1] != "sectPr":
            delete_element(ch)


def _remove_outer_appendix_apply_to(doc) -> None:
    """Xoá dòng 'Áp dụng cho:' + [hostname] ([IP]) bị lặp thừa ở đầu PHỤ LỤC A/B."""
    body = doc.element.body
    in_outer = False
    for ch in list(body):
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if p.style is not None and p.style.name == "Heading 2" and txt.upper().startswith("PHỤ LỤC"):
            in_outer = bool(_family_of_heading(txt))
            continue
        if re.match(r"^[A-Z]\.\d+\.\s*Kết quả chi tiết", txt):
            in_outer = False
            continue
        if in_outer and (
            txt.startswith("Áp dụng cho")
            or txt.startswith("[hostname")
            or (p.style is not None and p.style.name == "List Paragraph" and "[IP]" in txt)
        ):
            delete_element(ch)


def _fix_toc_os_text(doc, os_groups):
    """Cập nhật tên HĐH và chữ cái phụ lục CVSS trong TOC tĩnh cho bản --no-pdf."""
    plan = {label: key for label, key in _appendix_plan(os_groups)}
    cvss_letter = _cvss_appendix_letter(os_groups)
    for p in doc.paragraphs:
        if not _is_toc(p):
            continue
        txt = p.text or ""
        if "CVSS" in txt.upper() and "PHỤ LỤC" in txt.upper():
            for t in p._p.iter(qn("w:t")):
                if t.text and re.search(r"PHỤ LỤC\s+[A-Z]\.", t.text):
                    t.text = re.sub(r"PHỤ LỤC\s+[A-Z]\.", f"PHỤ LỤC {cvss_letter}.", t.text)
        if "[Hệ điều hành áp dụng]" not in txt:
            continue
        label = txt.strip().split(".")
        # KHÔNG đặt dấu \ trong f-string: chỉ hợp lệ từ Python 3.12 (3.10/3.11 SyntaxError)
        sub = re.sub(r"\D", "", label[1]) if len(label) > 1 else ""
        label = f"{label[0]}.{sub}" if sub else ""
        key = plan.get(label)
        os_text = _appendix_os_label(key, os_groups) if key else ""
        if os_text:
            for t in p._p.iter(qn("w:t")):
                if t.text and "[Hệ điều hành áp dụng]" in t.text:
                    t.text = t.text.replace("[Hệ điều hành áp dụng]", os_text)


def _collect_appendix_blocks(doc) -> list[dict]:
    """Trả về danh sách khối phụ lục: heading + các element con + 6 bảng."""
    body = doc.element.body
    children = list(body)
    heads = []
    for i, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if re.match(r"^[A-Z]\.\d+\.\s*Kết quả chi tiết cho nhóm hệ điều hành", txt):
            heads.append(i)
    blocks = []
    for n, start in enumerate(heads):
        stop = heads[n + 1] if n + 1 < len(heads) else len(children)
        # không vượt qua Heading 2 kế tiếp
        for j in range(start + 1, stop):
            ch = children[j]
            if ch.tag.split("}")[-1] != "p":
                continue
            p = Paragraph(ch, doc)
            if p.style is not None and p.style.name == "Heading 2" and (p.text or "").strip():
                stop = j
                break
        els = children[start:stop]
        tables = [Table(ch, doc) for ch in els if ch.tag.split("}")[-1] == "tbl"]
        prefix = (Paragraph(children[start], doc).text or "").strip()[:1].upper()
        blocks.append({"elements": els, "tables": tables, "start": start,
                       "prefix": prefix if prefix.isalpha() else "A"})
    return blocks


def _clone_appendix_block(doc, blk) -> dict:
    new_els = clone_block(blk["elements"])
    tables = [Table(ch, doc) for ch in new_els if ch.tag.split("}")[-1] == "tbl"]
    return {"elements": new_els, "tables": tables, "start": -1,
            "prefix": blk.get("prefix", "A")}


def _is_merged_appendix_table(tbl: Table) -> tuple[bool, int, int]:
    """Nhận diện bảng phụ lục gộp mới (có dòng ngăn cách N1, N2… + gridSpan=4)."""
    grp_idx = -1
    item_idx = -1
    for r_idx in range(1, len(tbl.rows)):
        tr = tbl.rows[r_idx]._tr
        tcs = tr.findall(qn("w:tc"))
        first_txt = _p_text(tcs[0]).strip() if tcs else ""
        if grp_idx < 0 and (len(tcs) == 2 or re.fullmatch(r"(?:N)?\d+", first_txt)):
            grp_idx = r_idx
            continue
        if grp_idx >= 0 and len(tcs) >= 5 and "tự bổ sung" not in first_txt.lower():
            item_idx = r_idx
            break
    return (grp_idx >= 1 and item_idx >= 1, grp_idx, item_idx)


_APPENDIX_RANK = {"ERROR": 6, "FAILED": 5, "CAUTION": 4, "WARNING": 3, "UNASSESSED": 2, "PASSED": 1, "N/A": 0}
_AFFECTED_LABEL = {
    "FAILED": "Không đạt",
    "ERROR": "Lỗi thực thi",
    "CAUTION": "Cảnh báo",
    "WARNING": "Thủ công",
    "UNASSESSED": "Chưa đánh giá",
}


def _host_crit_status(crit, host, wanted: set[str], fallback: str) -> str:
    its = [a for a in host.audits if a.code in wanted]
    if not its:
        return fallback
    st = max(its, key=lambda a: _APPENDIX_RANK.get(a.result, -1)).result
    return st if st in _APPENDIX_RANK else fallback


def _crit_overall(crit, fam_hosts) -> tuple[str, list[str]]:
    """Tổng hợp kết quả 1 tiêu chí trên cả nhóm máy (không để trống + đủ IP chưa đạt)."""
    wanted = {crit.code} | set(crit.cis_ids)
    fallback = "WARNING" if crit.is_manual else "UNASSESSED"
    per_host = [(h.ip, _host_crit_status(crit, h, wanted, fallback)) for h in fam_hosts]

    if per_host:
        overall = max((st for _, st in per_host), key=lambda s: _APPENDIX_RANK.get(s, -1))
    else:
        overall = fallback

    affected = [(ip, st) for ip, st in per_host if st in _AFFECTED_LABEL]
    if not affected:
        return overall, []
    distinct = {st for _, st in affected}
    if len(distinct) == 1:
        return overall, [ip for ip, _ in affected]
    return overall, [f"{ip} ({_AFFECTED_LABEL[st]})" for ip, st in affected]


def _crit_recommend_groups(crit, fam_hosts, overall: str = "") -> list[tuple[str, str]]:
    """Gộp khuyến nghị 1 tiêu chí thành danh sách `(ips_str, txt)` theo từng nhóm nội dung."""
    wanted = {crit.code} | set(crit.cis_ids)
    fallback = "WARNING" if crit.is_manual else "UNASSESSED"
    base_raw = (crit.recommend or "").strip()
    base_rec = "" if base_raw == "—" else base_raw

    grouped: dict[str, list[str]] = {}
    for h in fam_hosts:
        st = _host_crit_status(crit, h, wanted, fallback)
        rec_map = getattr(h, "audit_recommends", None) or {}
        custom = (rec_map.get(crit.code) or "").strip()
        if custom == "—":
            custom = ""
        has_custom = bool(custom and custom != base_rec)
        if st not in ("FAILED", "ERROR", "CAUTION") and not has_custom:
            continue
        txt = custom or base_rec
        if not txt:
            continue
        ips = grouped.setdefault(txt, [])
        if h.ip and h.ip not in ips:
            ips.append(h.ip)

    return [(", ".join(ips), txt) for txt, ips in grouped.items()]


def _crit_recommend(crit, fam_hosts, overall: str = "") -> str:
    """Gộp khuyến nghị 1 tiêu chí: chỉ giữ 1 đoạn nếu giống nhau, ngược lại gắn tiền tố IP."""
    groups = _crit_recommend_groups(crit, fam_hosts, overall)
    if not groups:
        return ""
    if len(groups) == 1:
        return groups[0][1]
    return "\n".join(f"• {ips_str}: {txt}" for ips_str, txt in groups)


def _set_recommend_cell(cell, groups: list[tuple[str, str]]) -> None:
    """Trình bày ô Khuyến nghị: >=2 nhóm tách mỗi ý thành 1 đoạn `<w:p>` riêng + in đậm `• IP:`."""
    if not groups:
        set_cell(cell, "")
        return
    if len(groups) == 1:
        set_cell(cell, groups[0][1])
        return

    proto_rpr = _proto_rpr(cell)
    if proto_rpr is not None:
        for hl in proto_rpr.findall(qn("w:highlight")):
            proto_rpr.remove(hl)
    raw_ppr = cell.paragraphs[0]._p.find(qn("w:pPr")) if cell.paragraphs else None
    proto_ppr = copy.deepcopy(raw_ppr) if raw_ppr is not None else None
    p0 = _clear_cell(cell)

    def _apply_rpr(run, bold: bool) -> None:
        if proto_rpr is not None:
            old = run._r.find(qn("w:rPr"))
            if old is not None:
                run._r.remove(old)
            run._r.insert(0, copy.deepcopy(proto_rpr))
        run.font.bold = bold

    last_idx = len(groups) - 1
    for idx, (ips_str, txt) in enumerate(groups):
        if idx == 0:
            p = p0
        else:
            p = cell.add_paragraph()
            if proto_ppr is not None:
                old_ppr = p._p.find(qn("w:pPr"))
                if old_ppr is not None:
                    p._p.remove(old_ppr)
                p._p.insert(0, copy.deepcopy(proto_ppr))
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(5) if idx < last_idx else Pt(0)

        r_prefix = p.add_run(f"• {ips_str}: ")
        _apply_rpr(r_prefix, bold=True)
        for li, line in enumerate(txt.split("\n")):
            if li:
                r_br = p.add_run()
                r_br.add_break()
                _apply_rpr(r_br, bold=False)
            r_txt = p.add_run(line)
            _apply_rpr(r_txt, bold=False)


def _fill_appendix_block(doc, blk, fam_hosts, checklist, label, os_text):
    fam = fam_hosts[0].os_family
    crits = checklist.criteria(fam)
    buckets = defaultdict(list)
    for c in crits:
        buckets[c.group or "Khác"].append(c)
    order = checklist.group_order(fam)
    ordered = sorted(buckets.keys(), key=lambda g: (order.index(g) if g in order else 99, g))

    merged_tbl = blk["tables"][0] if len(blk["tables"]) == 1 else None
    is_merged, grp_idx, item_idx = (
        _is_merged_appendix_table(merged_tbl) if merged_tbl is not None else (False, -1, -1)
    )
    if is_merged and merged_tbl is not None:
        _set_row_header(merged_tbl.rows[0]._tr, True)
        proto_grp = copy.deepcopy(merged_tbl.rows[grp_idx]._tr)
        proto_item = copy.deepcopy(merged_tbl.rows[item_idx]._tr)
        _set_row_header(proto_grp, False)
        _set_row_header(proto_item, False)
        _set_row_cant_split(proto_grp)
        _set_row_cant_split(proto_item)
        _keep_row_with_next(proto_grp)
        clear_data_rows(merged_tbl, keep=1)
        for gi, grp_name in enumerate(ordered, 1):
            merged_tbl._tbl.append(copy.deepcopy(proto_grp))
            grow = merged_tbl.rows[-1]
            set_cell(grow.cells[0], str(gi), bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            if len(grow.cells) > 1:
                set_cell(grow.cells[1], grp_name, bold=True)
            for i, crit in enumerate(buckets.get(grp_name, []), 1):
                overall, fail_ips = _crit_overall(crit, fam_hosts)
                merged_tbl._tbl.append(copy.deepcopy(proto_item))
                irow = merged_tbl.rows[-1]
                vals = [f"{gi}.{i}", crit.title, RESULT_VI.get(overall, overall),
                        "\n".join(fail_ips) if fail_ips else ""]
                for c, v in enumerate(vals):
                    if c < len(irow.cells):
                        set_cell(irow.cells[c], v,
                                 align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 2) else None)
                if len(irow.cells) > 4:
                    _set_recommend_cell(irow.cells[4], _crit_recommend_groups(crit, fam_hosts, overall))
                style_cell(irow.cells[2], RESULT_STYLE, overall)
    else:
        for gi, tbl in enumerate(blk["tables"]):
            grp = ordered[gi] if gi < len(ordered) else None
            items = buckets.get(grp, []) if grp else []
            rows = ensure_rows(tbl, len(items), keep=1, template_idx=1)
            for i, (row, crit) in enumerate(zip(rows, items), 1):
                overall, fail_ips = _crit_overall(crit, fam_hosts)
                vals = [i, crit.title, RESULT_VI.get(overall, overall),
                        "\n".join(fail_ips) if fail_ips else ""]
                for c, v in enumerate(vals):
                    if c < len(row.cells):
                        set_cell(row.cells[c], v,
                                 align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 2) else None)
                if len(row.cells) > 4:
                    _set_recommend_cell(row.cells[4], _crit_recommend_groups(crit, fam_hosts, overall))
                style_cell(row.cells[2], RESULT_STYLE, overall)

    _rewrite_appendix_heading(doc, blk, label, os_text, fam_hosts)
    _rewrite_group_headings(doc, blk, label, ordered)


_CVSS_METRIC_ROWS = (
    ("AV – Attack Vector", "Network (N), Adjacent (A), Local (L), Physical (P)",
     "Cách thức và phạm vi tiếp cận để khai thác lỗ hổng (từ mạng ngoài, mạng lân cận, cục bộ hay tiếp xúc vật lý)."),
    ("AC – Attack Complexity", "Low (L), High (H)",
     "Mức độ phức tạp của điều kiện kỹ thuật mà kẻ tấn công phải vượt qua để khai thác thành công."),
    ("PR – Privileges Required", "None (N), Low (L), High (H)",
     "Mức đặc quyền tài khoản mà kẻ tấn công cần có trước khi thực hiện khai thác."),
    ("UI – User Interaction", "None (N), Required (R)",
     "Lỗ hổng có đòi hỏi người dùng hợp lệ thực hiện thao tác (mở tệp, nhấp liên kết…) hay không."),
    ("S – Scope", "Unchanged (U), Changed (C)",
     "Việc khai thác có vượt ra ngoài phạm vi bảo mật ban đầu sang thành phần/hệ thống khác hay không."),
    ("C – Confidentiality", "None (N), Low (L), High (H)",
     "Mức độ ảnh hưởng tới tính bí mật (rò rỉ dữ liệu, thông tin cấu hình hoặc khóa xác thực)."),
    ("I – Integrity", "None (N), Low (L), High (H)",
     "Mức độ ảnh hưởng tới tính toàn vẹn (sửa đổi, chèn hoặc làm sai lệch dữ liệu/hệ thống)."),
    ("A – Availability", "None (N), Low (L), High (H)",
     "Mức độ ảnh hưởng tới tính sẵn sàng (gián đoạn dịch vụ, treo ứng dụng hoặc từ chối dịch vụ)."),
)


def _set_cell_borders(cell, color: str = "BFBFBF") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    borders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tcPr.append(borders)


def _ensure_appendix_c(doc, cvss_letter: str = "C") -> None:
    """Cập nhật chữ cái phụ lục CVSS v3 (PHỤ LỤC B/C/E…) và chèn bảng 8 chỉ số nếu trống."""
    cvss_el = _find_cvss_heading(doc)
    if cvss_el is None:
        return
    p_cvss = Paragraph(cvss_el, doc)
    cur_txt = (p_cvss.text or "").strip()
    new_txt = re.sub(r"^PHỤ LỤC\s+[A-Z]\.", f"PHỤ LỤC {cvss_letter}.", cur_txt, flags=re.I)
    if new_txt == cur_txt and not cur_txt.upper().startswith(f"PHỤ LỤC {cvss_letter}."):
        new_txt = f"PHỤ LỤC {cvss_letter}. CÁC CHỈ SỐ ĐÁNH GIÁ THEO CVSS V3"
    if new_txt != cur_txt:
        _set_para_text(p_cvss, new_txt)

    body = doc.element.body
    children = list(body)
    start = children.index(cvss_el)

    end = len(children)
    for i in range(start + 1, len(children)):
        ch = children[i]
        tag = ch.tag.split("}")[-1]
        if tag == "sectPr":
            end = i
            break
        if tag == "p":
            p = Paragraph(ch, doc)
            if p.style is not None and p.style.name == "Heading 2" and (p.text or "").strip():
                end = i
                break

    has_tbl = any(
        ch.tag.split("}")[-1] == "tbl" and len(Table(ch, doc).rows) >= 8
        for ch in children[start + 1:end]
    )
    if has_tbl:
        return

    for ch in children[start + 1:end]:
        if ch.tag.split("}")[-1] != "sectPr":
            delete_element(ch)

    anchor = children[start]
    intro = doc.add_paragraph(
        "Hệ thống sử dụng chuẩn CVSS v3 để lượng hóa mức độ nghiêm trọng của lỗ hổng bảo mật "
        "dựa trên 8 chỉ số cơ bản dưới đây:"
    )
    anchor.getparent().insert(list(anchor.getparent()).index(anchor) + 1, intro._p)

    tbl = doc.add_table(rows=1 + len(_CVSS_METRIC_ROWS), cols=3)
    intro._p.getparent().insert(list(intro._p.getparent()).index(intro._p) + 1, tbl._tbl)

    hdrs = ("Chỉ số", "Giá trị", "Ý nghĩa")
    for c, title in enumerate(hdrs):
        cell = tbl.rows[0].cells[c]
        shade_cell(cell, "1F3864")
        _set_cell_borders(cell, "1F3864")
        set_cell(cell, title, bold=True, size=10,
                 align=WD_ALIGN_PARAGRAPH.CENTER if c < 2 else WD_ALIGN_PARAGRAPH.LEFT,
                 color=RGBColor.from_string("FFFFFF"), keep_fmt=False)
    for ri, (metric, vals, desc) in enumerate(_CVSS_METRIC_ROWS, 1):
        row = tbl.rows[ri]
        bg = "F2F6FC" if ri % 2 == 0 else None
        for c, txt in enumerate((metric, vals, desc)):
            cell = row.cells[c]
            shade_cell(cell, bg)
            _set_cell_borders(cell)
            set_cell(cell, txt, bold=(c == 0), size=10, keep_fmt=False)


def _rewrite_group_headings(doc, blk, label, ordered):
    """A.1.3. Nhóm 3: … → đúng tên nhóm thực tế trong checklist."""
    seq = 0
    for ch in blk["elements"]:
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        m = re.match(r"^[A-Z]\.\d+\.(\d+)\.\s*Nhóm\s*\d+\s*:", txt)
        if not m:
            continue
        seq += 1
        if seq <= len(ordered):
            _set_para_text(p, f"{label}.{seq}. Nhóm {seq}: {ordered[seq - 1]}")
        else:
            nxt = ch.getnext()
            delete_element(ch)
            if nxt is not None and nxt.tag.split("}")[-1] == "tbl":
                delete_element(nxt)


def _rewrite_appendix_heading(doc, blk, label, os_text, fam_hosts):
    """Đổi heading A.x/B.x và thay danh sách [hostname] ([IP]) bằng host thực tế."""
    host_iter = iter(fam_hosts)
    used = 0
    seen_head = False
    for ch in blk["elements"]:
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if not seen_head and re.match(r"^[A-Z]\.\d+\.\s*Kết quả chi tiết", txt):
            _set_para_text(p, f"{label}. Kết quả chi tiết cho nhóm hệ điều hành {os_text}")
            seen_head = True
            continue
        if txt.startswith("[hostname") or (p.style is not None and
                                            p.style.name == "List Paragraph" and
                                            "[IP]" in txt):
            h = next(host_iter, None)
            if h is not None:
                _set_para_text(p, f"{h.label} ({h.ip})")
                used += 1
            else:
                delete_element(ch)
    # thêm host còn thiếu bằng cách nhân bản dòng List Paragraph cuối
    if used < len(fam_hosts):
        anchor = None
        for ch in blk["elements"]:
            if ch.tag.split("}")[-1] == "p":
                p = Paragraph(ch, doc)
                if p.style is not None and p.style.name == "List Paragraph" and not _is_toc(p):
                    anchor = ch
        for h in fam_hosts[used:]:
            if anchor is None:
                break
            new = copy.deepcopy(anchor)
            anchor.getparent().insert(list(anchor.getparent()).index(anchor) + 1, new)
            _set_para_text(Paragraph(new, doc), f"{h.label} ({h.ip})")
            anchor = new


# ---------------------------------------------------------------- PDF
LAST_PDF_ERROR = ""


def _word_update_and_export(docx_path: Path, pdf_path: Path | None = None) -> tuple[str, str]:
    """Mở Word COM cập nhật Mục lục/số trang + lưu `.docx`; chỉ xuất PDF khi `pdf_path` khác None."""
    try:
        import win32com.client as win32
    except ImportError as exc:
        return "", f"thiếu pywin32 (pip install pywin32): {exc}"
    try:
        import pythoncom
    except ImportError:
        pythoncom = None

    com_init = False
    word = None
    doc = None
    try:
        if pythoncom is not None:
            try:
                pythoncom.CoInitialize()
                com_init = True
            except Exception:
                pass
        win32_dynamic = getattr(win32, "dynamic", None)
        if win32_dynamic is None:
            try:
                from win32com.client import dynamic as win32_dynamic
            except Exception:
                win32_dynamic = None
        try:
            word = win32.DispatchEx("Word.Application")
        except Exception as exc:
            err_txt = str(exc)
            is_gen_py = (
                isinstance(exc, AttributeError)
                or "CLSIDToPackageMap" in err_txt
                or "CLSIDToClassMap" in err_txt
                or "gen_py" in err_txt
            )
            if not is_gen_py:
                raise
            if win32_dynamic is not None and hasattr(win32_dynamic, "Dispatch"):
                try:
                    word = win32_dynamic.Dispatch("Word.Application")
                except Exception as exc2:
                    err2 = str(exc2)
                    if (hasattr(win32_dynamic, "DumbDispatch")
                            and (isinstance(exc2, AttributeError)
                                 or "CLSIDTo" in err2 or "gen_py" in err2)):
                        word = win32_dynamic.DumbDispatch("Word.Application")
                    else:
                        raise
            else:
                word = win32.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path), ReadOnly=False, AddToRecentFiles=False)
        for _step in (
            lambda: doc.Repaginate(),
            lambda: [toc.Update() for toc in doc.TablesOfContents],
            lambda: doc.Fields.Update(),
            lambda: doc.Repaginate(),
            lambda: [toc.UpdatePageNumbers() for toc in doc.TablesOfContents],
            lambda: doc.Save(),
        ):
            try:
                _step()
            except Exception:
                pass
        if pdf_path is not None:
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            doc.ExportAsFixedFormat(OutputFileName=str(pdf_path), ExportFormat=17)
            return str(pdf_path), ""
        return str(docx_path), ""
    except Exception as exc:
        return "", (f"Word COM ({type(exc).__name__}: {exc}) — "
                    f"kiểm tra file PDF đang mở hoặc tiến trình WINWORD.EXE treo ngầm")
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        if com_init and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        _cleanup_word_temp(docx_path.parent)


def _export_pdf_word(docx_path: Path, pdf_path: Path) -> tuple[str, str]:
    return _word_update_and_export(docx_path, pdf_path)


def update_toc(docx_path: Path) -> tuple[bool, str]:
    """Cập nhật Mục lục và số trang trong `.docx` qua Word COM (không xuất PDF)."""
    docx_p = Path(docx_path).resolve()
    out, err = _word_update_and_export(docx_p, pdf_path=None)
    return bool(out), err


def _export_pdf_libreoffice(docx_path: Path, pdf_path: Path) -> tuple[str, str]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return "", "không có LibreOffice (soffice)"
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf",
             "--outdir", str(pdf_path.parent), str(docx_path)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120,
        )
    except Exception as exc:
        return "", f"LibreOffice ({type(exc).__name__}: {exc})"
    if proc.returncode != 0:
        msg = (proc.stderr or proc.stdout or "").strip()
        return "", f"LibreOffice (rc={proc.returncode}): {msg}"
    generated = pdf_path.parent / f"{docx_path.stem}.pdf"
    if generated.is_file() and generated.resolve() != pdf_path.resolve():
        shutil.move(str(generated), str(pdf_path))
    if not pdf_path.is_file():
        return "", "LibreOffice không tạo ra file PDF"
    return str(pdf_path), ""


def export_pdf_with_reason(docx_path: Path, pdf_path: Path | None = None) -> tuple[str, str]:
    """Xuất PDF qua Word COM (fallback LibreOffice); trả (đường_dẫn_pdf, lý_do_lỗi)."""
    global LAST_PDF_ERROR
    docx_p = Path(docx_path).resolve()
    pdf_p = Path(pdf_path).resolve() if pdf_path else docx_p.with_suffix(".pdf")

    out, word_err = _export_pdf_word(docx_p, pdf_p)
    if out:
        LAST_PDF_ERROR = ""
        return out, ""

    out_lo, lo_err = _export_pdf_libreoffice(docx_p, pdf_p)
    if out_lo:
        LAST_PDF_ERROR = ""
        return out_lo, ""

    if word_err.startswith("thiếu pywin32") and lo_err.startswith("không có LibreOffice"):
        reason = f"{word_err}; và {lo_err}"
    elif lo_err.startswith("không có LibreOffice"):
        reason = word_err
    else:
        reason = f"{word_err}; fallback LibreOffice: {lo_err}"
    LAST_PDF_ERROR = reason
    return "", reason


def export_pdf(docx_path: Path, pdf_path: Path | None = None) -> str:
    """Xuất PDF qua Word COM (fallback LibreOffice); trả đường dẫn PDF hoặc ''."""
    out, _ = export_pdf_with_reason(docx_path, pdf_path)
    return out


def _cleanup_word_temp(folder: Path) -> None:
    """Xoá file tạm Word để lại (~WRD*.tmp, ~$*.docx)."""
    for pat in ("~WRD*.tmp", "~$*.docx", "~$*.doc"):
        for f in folder.glob(pat):
            try:
                f.unlink()
            except OSError:
                pass
