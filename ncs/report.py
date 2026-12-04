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
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

from .theme import RESULT_RANK, RESULT_VI, SEV_INT, SEV_ORDER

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


def set_cell(cell, text, bold=None, size=None, align=None, color=None, italic=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if align:
        p.alignment = align
    run = p.add_run(str(text) if text is not None else "")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    return cell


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


def replace_text_everywhere(doc, mapping: dict[str, str]) -> int:
    """Thay token trong mọi paragraph + table cell, giữ định dạng run."""
    n = 0
    pat = re.compile("|".join(re.escape(k) for k in sorted(mapping, key=len, reverse=True)))

    def sub_runs(paragraph):
        nonlocal n
        for run in paragraph.runs:
            if not run.text:
                continue
            new = pat.sub(lambda m: mapping[m.group(0)], run.text)
            if new != run.text:
                run.text = new
                n += 1

    for p in doc.paragraphs:
        sub_runs(p)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    sub_runs(p)
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            for p in hf.paragraphs:
                sub_runs(p)
    # Textbox / shape trên trang bìa không nằm trong doc.paragraphs → quét thẳng w:t
    for t in doc.element.body.iter(qn("w:t")):
        if t.text and pat.search(t.text):
            t.text = pat.sub(lambda m: mapping[m.group(0)], t.text)
            n += 1
    _clear_highlights(doc)
    return n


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
def _host_stats(hosts, checklist):
    out = {}
    for h in hosts:
        cnt = Counter(v.severity for v in h.vulns)
        res = Counter(a.result for a in h.audits)
        n_pass = res.get("PASSED", 0)
        n_fail = res.get("FAILED", 0) + res.get("ERROR", 0)
        total = n_pass + n_fail
        out[h.ip] = {
            "crit": cnt.get(4, 0), "high": cnt.get(3, 0), "med": cnt.get(2, 0),
            "low": cnt.get(1, 0), "info": cnt.get(0, 0),
            "pass": n_pass, "fail": n_fail, "na": res.get("N/A", 0) + res.get("", 0),
            "warn": res.get("WARNING", 0),
            "rate": f"{n_pass / total * 100:.1f}%" if total else "—",
        }
    return out


def _os_groups(hosts):
    """Nhóm host theo (os_family, os_string) → danh sách host."""
    g = defaultdict(list)
    for h in hosts:
        g[(h.os_family, h.os or "Không xác định")].append(h)
    return g


# ---------------------------------------------------------------- main
def build(ctx: dict, out_docx: Path, template: Path) -> dict:
    project = ctx["project"]
    date = ctx["date"]
    hosts = ctx["hosts"]
    groups = ctx["groups"]
    rows = ctx["rows"]
    checklist = ctx["checklist"]
    meta = ctx.get("meta", {})

    doc = Document(str(template))
    stats = _host_stats(hosts, checklist)
    tot = Counter()
    for s in stats.values():
        for k in ("crit", "high", "med", "low", "pass", "fail", "na", "warn"):
            tot[k] += s[k]

    _fill_metadata(doc, meta, project, date, hosts)
    _fill_scope(doc, hosts)
    _fill_summary(doc, hosts, stats, tot)
    _fill_va_overview(doc, hosts, stats)
    _fill_va_list(doc, groups)
    _fill_finding_cards(doc, groups)
    _fill_audit_overview(doc, hosts, stats)
    _fill_group_stats(doc, hosts, checklist)
    _fill_per_host_blocks(doc, hosts, checklist, stats)
    _fill_roadmap(doc, groups)
    _fill_conclusion(doc, hosts, groups, tot)
    _fill_appendix(doc, hosts, checklist)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return {"path": str(out_docx)}


# ---------------------------------------------------------------- 1. metadata
def _fill_metadata(doc, meta, project, date, hosts):
    tbls = find_tables(doc, "Tên tài liệu")
    if tbls:
        t = tbls[0]
        mapping = {
            "Hệ thống thông tin": meta.get("system") or project,
            "Khách hàng / đơn vị sử dụng": meta.get("customer") or "[Khách hàng]",
            "Thời gian đánh giá thực tế": meta.get("period") or date,
            "Nhân sự thực hiện": meta.get("staff") or "NCS",
            "Phiên bản": f"{meta.get('version') or '1.0'} / {meta.get('issued') or date}",
            "Đối tượng đánh giá": f"{len(hosts)} máy chủ trong phạm vi (xem Mục 1.4)",
            "Căn cứ thực hiện": meta.get("contract") or "Hợp đồng giữa Khách hàng và NCS",
            "Độ mật / phạm vi lưu hành": meta.get("classification") or "Hạn chế truy cập – chỉ lưu hành nội bộ",
        }
        for row in t.rows:
            key = (row.cells[0].text or "").strip()
            if key in mapping and len(row.cells) > 1:
                set_cell(row.cells[1], mapping[key], size=10)

    replace_text_everywhere(doc, {
        "[Khách hàng]": meta.get("customer") or "Khách hàng",
        "[Đơn vị được đánh giá]": meta.get("customer") or "Khách hàng",
        "[Tên hệ thống]": meta.get("system") or project,
        "[Tên hệ thống thông tin của đơn vị]": meta.get("system") or project,
        "[Số hợp đồng]": meta.get("contract_no") or "…",
        "[Ngày ký hợp đồng]": meta.get("contract_date") or "…",
        "[Thời gian đánh giá]": meta.get("period") or date,
        "[Văn bản phê duyệt phạm vi]": meta.get("approval_doc") or "Biên bản thống nhất phạm vi",
        "[Ngày phê duyệt]": meta.get("approval_date") or date,
        "CIS Benchmark [Tên bộ tiêu chuẩn, phiên bản, mức áp dụng]":
            "Bộ tiêu chuẩn TCVN 11930:2017",
        "CVSS [Phiên bản áp dụng]": "CVSS v3.1",
        "[Tên bộ tiêu chuẩn, phiên bản, mức áp dụng]": "TCVN 11930:2017",
        "[Phiên bản áp dụng]": "CVSS v3.1",
        "[Nessus Professional]": "Nessus Professional",
        "[CIS Benchmark cho hệ điều hành máy chủ]": "TCVN 11930:2017",
        "[Số lượng thiết bị/máy chủ]": str(len(hosts)),
        "[Danh sách giới hạn hoặc ngoại lệ]": "Không có ngoại lệ",
        "[công cụ rà quét lỗ hổng]": "Nessus Professional",
        "[Liệt kê máy chủ theo Phụ lục 01 Hợp đồng: tên – hostname – IP – vai trò]":
            f"{len(hosts)} máy chủ (xem Mục 1.4)",
        "[Liệt kê máy chủ theo Phụ lục 01 Hợp đồng: tên – hostname – IP – vai trò – HĐH]":
            f"{len(hosts)} máy chủ (xem Mục 1.4)",
        "[Số, ngày hợp đồng]": meta.get("contract") or "…",
        "[Tên khách hàng / đơn vị được đánh giá]": meta.get("customer") or "Khách hàng",
        "[tháng/năm]": _month_year(date),
        "[Từ ngày … đến ngày …] (theo Biên bản làm việc)": meta.get("period") or date,
        "[Danh sách nhân sự thực hiện từng nội dung]": meta.get("staff") or "NCS",
        "[Phiên bản] / [ngày phát hành]": f"{meta.get('version') or '1.0'} / {meta.get('issued') or date}",
        "[Người lập]": meta.get("author") or "…",
        "[Người soát xét]": meta.get("reviewer") or "…",
        "[Người phê duyệt]": meta.get("approver") or "…",
        "[Tên tài liệu]": meta.get("doc_name") or "Báo cáo đánh giá an toàn thông tin",
        "[Phiên bản]": meta.get("version") or "1.0",
        "[Ngày phát hành]": meta.get("issued") or date,
        "[Công cụ rà quét lỗ hổng]": meta.get("va_tool") or "Nessus Professional",
        "[Hệ điều hành máy chủ]": ", ".join(sorted({h.os or "—" for h in hosts}))[:200],
    })


def _month_year(date: str) -> str:
    """'04/12/2026' → 'tháng 12 năm 2026'."""
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", (date or "").strip())
    if not m:
        return date or ""
    return f"tháng {int(m.group(2))} năm {m.group(3)}"


# ---------------------------------------------------------------- 2. phạm vi
def _fill_scope(doc, hosts):
    tbls = find_tables(doc, "Hostname", "IP", "Vai trò")
    for t in tbls[:2]:
        rows = ensure_rows(t, len(hosts), keep=1, template_idx=1)
        for i, (row, h) in enumerate(zip(rows, hosts), 1):
            set_cell(row.cells[0], i, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell(row.cells[1], h.label, size=10)
            set_cell(row.cells[2], h.ip, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell(row.cells[3], h.role or h.device or
                     ("Máy chủ" if h.os_family else "Thiết bị"), size=10)
    # bảng ngoại lệ: để 1 dòng "Không có"
    if len(tbls) >= 2:
        t = tbls[1]
        rows = ensure_rows(t, 1, keep=1, template_idx=1)
        if rows:
            set_cell(rows[0].cells[0], "—", size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell(rows[0].cells[1], "Không có ngoại lệ", size=10)
            set_cell(rows[0].cells[2], "—", size=10)
            set_cell(rows[0].cells[3], "—", size=10)


# ---------------------------------------------------------------- 3. tóm tắt
def _fill_summary(doc, hosts, stats, tot):
    tbls = find_tables(doc, "Phạm vi tổng hợp")
    if tbls:
        t = tbls[0]
        if len(t.rows) >= 3:
            row = t.rows[2]
            vals = [f"Toàn bộ {len(hosts)} thiết bị/máy chủ", tot["crit"], tot["high"],
                    tot["med"], tot["pass"], tot["fail"]]
            for i, v in enumerate(vals):
                if i < len(row.cells):
                    set_cell(row.cells[i], v, size=10,
                             align=WD_ALIGN_PARAGRAPH.CENTER if i else None)

    tbls = find_tables(doc, "Thiết bị / Máy chủ")
    if tbls:
        t = tbls[0]
        rows = ensure_rows(t, len(hosts), keep=2, template_idx=2)
        for i, (row, h) in enumerate(zip(rows, hosts), 1):
            s = stats[h.ip]
            vals = [i, f"{h.label} / {h.ip}", s["crit"], s["high"], s["med"],
                    s["pass"], s["fail"], "Lỗ hổng\nCấu hình"]
            for c, v in enumerate(vals):
                if c < len(row.cells):
                    set_cell(row.cells[c], v, size=9,
                             align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)


# ---------------------------------------------------------------- 4. VA overview
def _fill_va_overview(doc, hosts, stats):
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
                set_cell(row.cells[c], v, size=9,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c >= 2 else None)


# ---------------------------------------------------------------- 5. VA list
def _fill_va_list(doc, groups):
    tbls = find_tables(doc, "Mã", "Lỗ hổng", "Mức độ", "CVSS")
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(groups), keep=1, template_idx=1)
    for row, g in zip(rows, groups):
        vals = [g["code"], g["title"], g["severity"],
                round(g["cvss_max"], 1) if g["cvss_max"] else "—",
                "\n".join(g["hosts"][:6]) + (f"\n(+{len(g['hosts']) - 6})" if len(g["hosts"]) > 6 else "")]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 2, 3) else None)


# ---------------------------------------------------------------- 6. finding cards
def _fill_finding_cards(doc, groups):
    """Nhân bản cụm MC-01 (Mini-title + bảng 4x4 + Mô tả + Khuyến nghị)."""
    body = doc.element.body
    children = list(body)
    start = None
    for i, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "p":
            continue
        txt = _p_text(ch)
        if txt.strip().startswith("MC-01."):
            start = i
            break
    if start is None:
        return

    # cụm mẫu: 7 phần tử (Mini-title, tbl, p trống, 'Mô tả', desc, 'Khuyến nghị', rec)
    proto = children[start:start + 7]
    # xoá toàn bộ phần còn lại của §4.3 (từ phần tử thứ 8 tới trước Heading "5.")
    end = None
    for i in range(start + 7, len(children)):
        ch = children[i]
        if ch.tag.split("}")[-1] == "p":
            txt = _p_text(ch).strip()
            if txt.startswith("5. CHI TIẾT"):
                end = i
                break
    if end is not None:
        for ch in children[start + 7:end]:
            delete_element(ch)

    # điền bản gốc
    _fill_one_card(doc, proto, groups[0])
    # nhân bản tuần tự: mỗi bản chèn sau bản trước để giữ đúng thứ tự nhóm
    cursor = proto[-1]
    for g in groups[1:]:
        new_els = clone_block(proto, after=cursor)
        _fill_one_card(doc, new_els, g)
        cursor = new_els[-1]


def _fill_one_card(doc, els, g):
    p_title = Paragraph(els[0], doc)
    # giữ style Mini-title, thay text
    for r in list(p_title.runs):
        r._r.getparent().remove(r._r)
    run = p_title.add_run(f"{g['code']}. {g['title']}")
    run.font.bold = True
    run.font.size = Pt(11)
    _keep_with_next(p_title)

    tbl = Table(els[1], doc)
    rows = tbl.rows
    if len(rows) >= 4:
        set_cell(rows[0].cells[1], g["severity"], size=9, bold=True)
        set_cell(rows[0].cells[3], f"{g['cvss_max']:.1f}" if g["cvss_max"] else "—",
                 size=9, bold=True)
        set_cell(rows[1].cells[1], ", ".join(g["hosts"][:4]), size=9)
        set_cell(rows[1].cells[3], _prio_label(g["severity"]), size=9)
        set_cell(rows[2].cells[1], g["cves"][:300], size=9)
        set_cell(rows[3].cells[1], _exposure_note(g), size=9)
        set_cell(rows[3].cells[3], _risk_note(g), size=9)    # Mức độ rủi ro thực tế

    # Mô tả
    desc = (g.get("description") or g.get("synopsis") or "").strip()
    desc = _squash(desc) or g["breakdown"]
    if desc and desc[-1] not in ".!?…":
        desc += "."
    extra = []
    if g["mskb"] and g["mskb"] != "—":
        extra.append(f"Bản vá/Advisory liên quan: {_kb_list(g['mskb'])}.")
    extra.append(f"Nhóm gồm {g['n_vulns']} lỗ hổng trên {g['n_hosts']} máy chủ "
                 f"({g['breakdown']}).")
    _set_para_text(Paragraph(els[4], doc), " ".join([desc] + extra))
    _keep_with_next(Paragraph(els[3], doc))

    rec = _squash(g["solutions"]) or "Cập nhật bản vá và cấu hình theo khuyến nghị của nhà sản xuất."
    if g["n_solution"]:
        rec += f" (còn {g['n_solution']} khuyến nghị khác trong tệp đính kèm)."
    _set_para_text(Paragraph(els[6], doc), rec)
    _keep_with_next(Paragraph(els[5], doc))


def _set_para_text(p: Paragraph, text: str):
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    p.add_run(text)


def _keep_with_next(p: Paragraph) -> None:
    """Giữ tiêu đề mini-title dính với bảng bên dưới, tránh mồ côi cuối trang."""
    pPr = p._p.get_or_add_pPr()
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
    return {"Nghiêm trọng": "P1 – Khẩn cấp (07 ngày)",
            "Cao": "P2 – Cao (30 ngày)",
            "Trung bình": "P3 – Trung bình (90 ngày)",
            "Thấp": "P4 – Theo kế hoạch",
            "Thông tin": "Theo dõi"}.get(sev, "P3")


def _exposure_note(g) -> str:
    exps = Counter(m.get("exposure") or "Chưa xác định" for m in g["members"])
    if not exps:
        return ""
    return ", ".join(f"{k}: {v}" for k, v in exps.most_common())


def _risk_note(g) -> str:
    """Mức độ rủi ro thực tế = ma trận CVSS × Exposure (lấy mức cao nhất trong nhóm)."""
    risks = Counter(m.get("risk_actual") or "Chưa xác định" for m in g["members"])
    order = {"Nghiêm trọng": 0, "Cao": 1, "Trung bình": 2, "Thấp": 3,
             "Chưa xác định": 8, "—": 9}
    top = sorted(risks, key=lambda k: order.get(k, 9))[0]
    if top == "Chưa xác định":
        return "Chưa xác định (thiếu vùng mạng)"
    manual = sum(1 for m in g["members"] if m.get("manual"))
    txt = f"{top} ({risks[top]}/{len(g['members'])} phát hiện)"
    if manual:
        txt += f" — {manual} dòng ⚠ nhập tay"
    return txt


# ---------------------------------------------------------------- 7. audit overview
def _fill_audit_overview(doc, hosts, stats):
    tbls = find_tables(doc, "STT", "Hostname", "IP", "Hệ điều hành", "Tỉ lệ Pass")
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(hosts), keep=1, template_idx=1)
    for i, (row, h) in enumerate(zip(rows, hosts), 1):
        s = stats[h.ip]
        vals = [i, h.label, h.ip, h.os or "—", s["rate"]]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 3 else None)


# ---------------------------------------------------------------- 8. group stats
def _group_stats(hosts, checklist):
    agg = defaultdict(Counter)
    for h in hosts:
        idx = checklist.index(h.os_family)
        for a in h.audits:
            crit = idx.get(a.code)
            if not crit:
                continue
            agg[crit.group or "Khác"][a.result] += 1
    return agg


def _ordered_groups(agg, hosts, checklist):
    """Giữ thứ tự nhóm theo checklist gốc; nhóm lạ xếp cuối."""
    fam = hosts[0].os_family if hosts else ""
    order = checklist.group_order(fam)
    items = list(agg.items())
    items.sort(key=lambda kv: (order.index(kv[0]) if kv[0] in order else 99, kv[0]))
    return items


def _fill_group_stats(doc, hosts, checklist):
    agg = _group_stats(hosts, checklist)
    tbls = find_tables(doc, "Nhóm nội dung", "PASSED", "FAILED")
    if not tbls:
        return
    # bảng đầu tiên = §5.2; các bảng sau = §5.3 per-host (xử lý riêng)
    t = tbls[0]
    items = _ordered_groups(agg, hosts, checklist)
    rows = ensure_rows(t, len(items) + 1, keep=1, template_idx=1)
    tp = tf = 0
    for i, (row, (grp, res)) in enumerate(zip(rows, items), 1):
        npass = res.get("PASSED", 0)
        nfail = res.get("FAILED", 0) + res.get("ERROR", 0)
        tp += npass
        tf += nfail
        total = npass + nfail
        vals = [i, grp, npass, nfail, f"{npass / total * 100:.1f}%" if total else "—"]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
    if len(rows) > len(items):
        row = rows[len(items)]
        total = tp + tf
        vals = ["", "Tổng cộng", tp, tf, f"{tp / total * 100:.1f}%" if total else "—"]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9, bold=True,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)


# ---------------------------------------------------------------- 9. per-host 5.3
def _fill_per_host_blocks(doc, hosts, checklist, stats):
    """§5.3: 3 khối mẫu. Dùng đúng số host, xoá/thêm khối."""
    body = doc.element.body
    children = list(body)
    # tìm paragraph "5.3.1. Máy chủ"
    idxs = [i for i, ch in enumerate(children)
            if ch.tag.split("}")[-1] == "p" and "5.3.1. Máy chủ" in _p_text(ch)]
    if not idxs:
        return
    first = idxs[0]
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

    # bản đồ host → nhãn phụ lục (A.1, A.2, …, B.1, …)
    os_groups = _os_groups(hosts)
    win = [k for k in os_groups if k[0] == "WIN"]
    lnx = [k for k in os_groups if k[0] == "LNX"]
    appendix_of = {}
    for prefix, keys in (("A", win), ("B", lnx)):
        for i, key in enumerate(keys):
            for h in os_groups[key]:
                appendix_of[h.ip] = f"{prefix}.{i + 1}"

    _fill_one_host_block(doc, proto, hosts[0], checklist, group_names, 1, appendix_of)
    cursor = proto[-1]
    for n, h in enumerate(hosts[1:], 2):
        new_els = clone_block(proto, after=cursor)
        _fill_one_host_block(doc, new_els, h, checklist, group_names, n, appendix_of)
        cursor = new_els[-1]


def _fill_one_host_block(doc, els, host, checklist, group_names, seq, appendix_of):
    p = Paragraph(els[0], doc)
    _set_para_text(p, f"5.3.{seq}. Máy chủ {host.label} – {host.ip}")
    if len(els) > 1:
        note = Paragraph(els[1], doc)
        _set_para_text(note, f"Ghi chú: Xem chi tiết tại phụ lục {appendix_of.get(host.ip, 'A.1')}")

    tbl = Table(els[2], doc)
    idx = checklist.index(host.os_family)
    per = defaultdict(Counter)
    for a in host.audits:
        crit = idx.get(a.code)
        if not crit:
            continue
        per[crit.group or "Khác"][a.result] += 1
    rows = ensure_rows(tbl, len(group_names) + 1, keep=1, template_idx=1)
    tp = tf = 0
    for i, (row, grp) in enumerate(zip(rows, group_names), 1):
        res = per.get(grp, Counter())
        npass = res.get("PASSED", 0)
        nfail = res.get("FAILED", 0) + res.get("ERROR", 0)
        tp += npass
        tf += nfail
        total = npass + nfail
        vals = [i, grp, npass, nfail, f"{npass / total * 100:.1f}%" if total else "—"]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)
    if len(rows) > len(group_names):
        row = rows[len(group_names)]
        total = tp + tf
        vals = ["", "Tổng cộng", tp, tf, f"{tp / total * 100:.1f}%" if total else "—"]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9, bold=True,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c != 1 else None)


# ---------------------------------------------------------------- 10. roadmap
def _fill_roadmap(doc, groups):
    tbls = find_tables(doc, "Ưu tiên", "Mã", "Nội dung", "Trạng thái")
    if not tbls:
        return
    t = tbls[0]
    rows = ensure_rows(t, len(groups), keep=1, template_idx=1)
    for row, g in zip(rows, groups):
        vals = [_prio_label(g["severity"]), g["code"], g["title"],
                ", ".join(g["hosts"][:5]) + (f" (+{len(g['hosts']) - 5})" if len(g["hosts"]) > 5 else ""),
                "☐ Chưa thực hiện"]
        for c, v in enumerate(vals):
            if c < len(row.cells):
                set_cell(row.cells[c], v, size=9,
                         align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 1, 4) else None)


# ---------------------------------------------------------------- 11. kết luận
def _fill_conclusion(doc, hosts, groups, tot):
    # thay 2 đoạn kết luận
    paras = [p for p in doc.paragraphs if (p.text or "").strip()]
    target = None
    for p in paras:
        if (p.text or "").startswith("Kết quả rà quét mã độc"):
            target = p
            break
    if target is not None:
        n_crit = sum(g["n_crit"] for g in groups)
        n_high = sum(g["n_high"] for g in groups)
        _set_para_text(target,
                       f"Kết quả rà quét ghi nhận {len(hosts)} máy chủ trong phạm vi, "
                       f"tổng hợp thành {len(groups)} nhóm nguyên nhân gốc với "
                       f"{n_crit} phát hiện mức Nghiêm trọng và {n_high} phát hiện mức Cao. "
                       f"Về cấu hình an toàn, có {tot['pass']} tiêu chí Đạt và "
                       f"{tot['fail']} tiêu chí Không đạt trên toàn bộ máy chủ.")
    for p in paras:
        if (p.text or "").startswith("NCS khuyến nghị") and "ưu tiên khắc phục" in (p.text or ""):
            top = [g for g in groups if g["severity"] in ("Nghiêm trọng", "Cao")][:3]
            names = "; ".join(f"{g['code']} ({g['title']})" for g in top) or "—"
            _set_para_text(p,
                           f"NCS khuyến nghị ưu tiên khắc phục các nhóm lỗ hổng mức Nghiêm trọng "
                           f"và Cao, trước hết là: {names}. Đồng thời triển khai lộ trình tại "
                           f"Mục 6.1 và kiểm tra lại sau khi hoàn tất.")
            break


# ---------------------------------------------------------------- 12. phụ lục
APPENDIX_HEADINGS = [
    "Nhóm 1: Kiểm tra, đánh giá tổng quan máy chủ",
    "Nhóm 2: Chính sách an toàn",
    "Nhóm 3: Chính sách tài khoản",
    "Nhóm 4: Quản trị qua kênh truyền an toàn",
    "Nhóm 5: Cấu hình AV/Host Firewall",
    "Nhóm 6: Giám sát log",
]


def _is_toc(p) -> bool:
    return p.style is not None and (p.style.name or "").lower().startswith("toc")


def _fill_appendix(doc, hosts, checklist):
    """Mỗi nhóm HĐH thực tế → 1 khối phụ lục. Khối mẫu được nhân bản / xoá theo nhu cầu."""
    os_groups = _os_groups(hosts)
    win = [k for k in os_groups if k[0] == "WIN"]
    lnx = [k for k in os_groups if k[0] == "LNX"]

    blocks = _collect_appendix_blocks(doc)
    if not blocks:
        return

    # gán khối theo tiền tố heading, không theo vị trí
    by_prefix = {"A": [], "B": []}
    for blk in blocks:
        by_prefix[blk["prefix"]].append(blk)

    plan = []
    for prefix, keys in (("A", win), ("B", lnx)):
        pool = by_prefix.get(prefix, [])
        for i, key in enumerate(keys):
            if i < len(pool):
                plan.append((f"{prefix}.{i + 1}", key, pool[i]))
            else:
                plan.append((f"{prefix}.{i + 1}", key, None))
        for extra in pool[len(keys):]:
            for el in extra["elements"]:
                delete_element(el)

    # tạo khối còn thiếu bằng cách nhân bản khối cuối cùng của cùng tiền tố
    for idx, (label, key, blk) in enumerate(plan):
        if blk is not None:
            continue
        prefix = label.split(".")[0]
        pool = [p for p in plan if p[2] is not None and p[0].startswith(prefix)]
        src = pool[-1][2] if pool else (blocks[-1] if blocks else None)
        if src is None:
            continue
        plan[idx] = (label, key, _clone_appendix_block(doc, src))

    for label, key, blk in plan:
        if blk is None:
            continue
        fam, os_text = key
        _fill_appendix_block(doc, blk, os_groups[key], checklist, label, os_text)

    _drop_empty_outer_sections(doc, bool(win), bool(lnx))
    _fill_outer_appendix_hosts(doc, os_groups)
    _fix_toc_os_text(doc, os_groups)


def _drop_empty_outer_sections(doc, has_win: bool, has_lnx: bool):
    """Xoá cả mục 'PHỤ LỤC A/B' nếu không có HĐH tương ứng."""
    body = doc.element.body
    children = list(body)
    cur = None
    pending = []
    for ch in children:
        if ch.tag.split("}")[-1] != "p":
            if cur is not None:
                pending.append(ch)
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if p.style is not None and p.style.name == "Heading 2" and txt.upper().startswith("PHỤ LỤC"):
            _flush_outer(doc, cur, pending, has_win, has_lnx)
            pending = []
            up = txt.upper()
            cur = "WIN" if "WINDOWS" in up else ("LNX" if "LINUX" in up else None)
            if cur:
                pending.append(ch)
            continue
        if cur is not None:
            pending.append(ch)
    _flush_outer(doc, cur, pending, has_win, has_lnx)


def _flush_outer(doc, fam, pending, has_win, has_lnx):
    if fam is None or not pending:
        return
    keep = has_win if fam == "WIN" else has_lnx
    if keep:
        return
    for ch in pending:
        delete_element(ch)


def _fill_outer_appendix_hosts(doc, os_groups):
    """Điền danh sách host cho khối 'PHỤ LỤC A/B' (trước heading A.1/B.1)."""
    body = doc.element.body
    children = list(body)
    cur_fam = None
    pending = []
    for ch in children:
        if ch.tag.split("}")[-1] != "p":
            continue
        p = Paragraph(ch, doc)
        if _is_toc(p):
            continue
        txt = (p.text or "").strip()
        if p.style is not None and p.style.name == "Heading 2" and txt.upper().startswith("PHỤ LỤC"):
            cur_fam = "WIN" if "WINDOWS" in txt.upper() else ("LNX" if "LINUX" in txt.upper() else None)
            pending = []
            continue
        if re.match(r"^[AB]\.\d+\.\s*Kết quả chi tiết", txt):
            cur_fam = None
            continue
        if cur_fam and (txt.startswith("[hostname") or ("[IP]" in txt and
                                                       p.style is not None and
                                                       p.style.name == "List Paragraph")):
            pending.append((ch, p))
            continue
        if pending and txt and not txt.startswith("Áp dụng cho"):
            _apply_outer_hosts(pending, cur_fam, os_groups)
            pending = []
    if pending:
        _apply_outer_hosts(pending, cur_fam, os_groups)


def _apply_outer_hosts(pending, fam, os_groups):
    hosts = [h for k, v in os_groups.items() if k[0] == fam for h in v]
    for i, (ch, p) in enumerate(pending):
        if i < len(hosts):
            _set_para_text(p, f"{hosts[i].label} ({hosts[i].ip})")
        else:
            delete_element(ch)


def _fix_toc_os_text(doc, os_groups):
    """Thay token [Hệ điều hành áp dụng] trong TOC để bản --no-pdf cũng đúng."""
    win = [k for k in os_groups if k[0] == "WIN"]
    lnx = [k for k in os_groups if k[0] == "LNX"]
    for p in doc.paragraphs:
        if not _is_toc(p):
            continue
        txt = p.text or ""
        if "[Hệ điều hành áp dụng]" not in txt:
            continue
        label = txt.strip().split(".")[0]
        os_text = ""
        if label.startswith("A"):
            n = int(re.sub(r"\D", "", label) or 1) - 1
            os_text = win[n][1] if n < len(win) else ""
        elif label.startswith("B"):
            n = int(re.sub(r"\D", "", label) or 1) - 1
            os_text = lnx[n][1] if n < len(lnx) else ""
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
        if re.match(r"^[AB]\.\d+\.\s*Kết quả chi tiết cho nhóm hệ điều hành", txt):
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
                       "prefix": prefix if prefix in ("A", "B") else "A"})
    return blocks


def _clone_appendix_block(doc, blk) -> dict:
    new_els = clone_block(blk["elements"])
    tables = [Table(ch, doc) for ch in new_els if ch.tag.split("}")[-1] == "tbl"]
    return {"elements": new_els, "tables": tables, "start": -1,
            "prefix": blk.get("prefix", "A")}


def _fill_appendix_block(doc, blk, fam_hosts, checklist, label, os_text):
    fam = fam_hosts[0].os_family
    crits = checklist.criteria(fam)
    buckets = defaultdict(list)
    for c in crits:
        buckets[c.group or "Khác"].append(c)
    order = checklist.group_order(fam)
    ordered = sorted(buckets.keys(), key=lambda g: (order.index(g) if g in order else 99, g))

    for gi, tbl in enumerate(blk["tables"]):
        grp = ordered[gi] if gi < len(ordered) else None
        items = buckets.get(grp, []) if grp else []
        rows = ensure_rows(tbl, len(items), keep=1, template_idx=1)
        for i, (row, crit) in enumerate(zip(rows, items), 1):
            results = []
            fail_ips = []
            for h in fam_hosts:
                its = [a for a in h.audits if a.code == crit.code]
                if not its:
                    continue
                worst = max(its, key=lambda a: RESULT_RANK.get(a.result, 0)).result
                results.append(worst)
                if worst in ("FAILED", "ERROR"):
                    fail_ips.append(h.ip)
            overall = max(results, key=lambda s: RESULT_RANK.get(s, 0)) if results else ""
            vals = [i, crit.title, RESULT_VI.get(overall, overall),
                    "\n".join(fail_ips) if fail_ips else "",
                    (crit.recommend or "") if overall in ("FAILED", "ERROR") else ""]
            for c, v in enumerate(vals):
                if c < len(row.cells):
                    set_cell(row.cells[c], v, size=8,
                             align=WD_ALIGN_PARAGRAPH.CENTER if c in (0, 2) else None)

    _rewrite_appendix_heading(doc, blk, label, os_text, fam_hosts)
    _rewrite_group_headings(doc, blk, label, ordered)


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
        m = re.match(r"^[AB]\.\d+\.(\d+)\.\s*Nhóm\s*\d+\s*:", txt)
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
        if not seen_head and re.match(r"^[AB]\.\d+\.\s*Kết quả chi tiết", txt):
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
def export_pdf(docx_path: Path, pdf_path: Path | None = None) -> str:
    """Xuất PDF qua Word COM; trả về đường dẫn PDF hoặc '' nếu không có Word."""
    docx_path = Path(docx_path).resolve()
    pdf_path = Path(pdf_path).resolve() if pdf_path else docx_path.with_suffix(".pdf")
    try:
        import win32com.client as win32
    except ImportError:
        return ""
    word = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path), ReadOnly=False)
        try:
            for toc in doc.TablesOfContents:
                toc.Update()
        except Exception:
            pass
        try:
            doc.Fields.Update()
        except Exception:
            pass
        doc.SaveAs(str(pdf_path), FileFormat=17)
        doc.Close(SaveChanges=-1)
        _cleanup_word_temp(docx_path.parent)
        return str(pdf_path)
    except Exception:
        return ""
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def _cleanup_word_temp(folder: Path) -> None:
    """Xoá file tạm Word để lại (~WRD*.tmp, ~$*.docx)."""
    for pat in ("~WRD*.tmp", "~$*.docx", "~$*.doc"):
        for f in folder.glob(pat):
            try:
                f.unlink()
            except OSError:
                pass
