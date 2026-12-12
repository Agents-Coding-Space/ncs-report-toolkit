"""Công cụ DOCX cho v2.0.2: mask riêng file Word + parse bảng phụ lục Audit.

- `mask_docx_file`: tái sử dụng `.secret_map.json` của dự án, phát hiện thực thể
  mới (IP/email/domain do sửa tay thêm) rồi bổ sung vào map, xuất Markdown đã
  mask cho AI đọc kèm bản `.docx` đã mask. Thay thế trên text đã gộp runs nên
  IP bị Word tách nhiều `<w:t>` vẫn được thay sạch 100%.
- `parse_audit_tables`: duyệt `doc.tables`, chỉ giữ bảng Audit/Kiểm tra tuân thủ
  (header có Mã/Tiêu chí + Trạng thái/Kết quả), bỏ bảng VA (CVE/CVSS/Port/Plugin)
  và bảng thông tin chung/mục lục; chuẩn hoá trạng thái + tính thống kê Đạt /
  Không đạt / N/A theo đối tượng và toàn dự án.
"""
from __future__ import annotations

import re
import shutil
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import audit_metrics, sanitizer

# ------------------------------------------------------------------ tiện ích text
def _cell_text(cell) -> str:
    return "\n".join(p.text for p in cell.paragraphs).strip()


def _explicit_texts(doc) -> list[str]:
    """Toàn bộ text đọc qua python-docx: paragraphs + bảng + header/footer."""
    texts: list[str] = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    texts.append(cell.text)
    for section in doc.sections:
        for part in (section.header, section.footer):
            try:
                texts.extend(p.text for p in part.paragraphs)
                for table in part.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            if cell.text.strip():
                                texts.append(cell.text)
            except Exception:
                continue
    return texts


def _body_blocks(doc):
    """Duyệt paragraph/table theo đúng thứ tự trong thân tài liệu."""
    for child in doc.element.body.iterchildren():
        if child.tag.endswith("}p"):
            yield Paragraph(child, doc)
        elif child.tag.endswith("}tbl"):
            yield Table(child, doc)


def _md_escape(text: str) -> str:
    return (text.replace("\r\n", "\n").replace("\r", "\n")
            .replace("\n", "<br>").replace("|", "\\|").strip())


def build_masked_markdown(docx_path: str | Path, fn) -> str:
    """Dựng Markdown từ toàn bộ paragraphs/tables, áp hàm thay thế `fn` lên text đã gộp runs."""
    doc = Document(str(docx_path))
    lines: list[str] = []
    for block in _body_blocks(doc):
        if isinstance(block, Paragraph):
            raw = block.text.strip()
            if not raw:
                continue
            masked = _md_escape(fn(raw))
            style = (getattr(block.style, "name", "") or "")
            m = re.match(r"Heading\s+(\d+)", style, re.I)
            if style.casefold() == "title":
                lines.append(f"# {masked}")
            elif m:
                lines.append(f"{'#' * min(int(m.group(1)), 6)} {masked}")
            else:
                lines.append(masked)
            lines.append("")
        else:
            rows_out: list[list[str]] = []
            for row in block.rows:
                seen: set[int] = set()
                cells: list[str] = []
                for cell in row.cells:
                    key = id(cell._tc)
                    if key in seen:  # ô merged lặp lại -> để trống, giữ đúng số cột
                        cells.append("")
                        continue
                    seen.add(key)
                    cells.append(_md_escape(fn(_cell_text(cell))))
                if any(cells):
                    rows_out.append(cells)
            if not rows_out:
                continue
            width = max(len(r) for r in rows_out)
            rows_out = [r + [""] * (width - len(r)) for r in rows_out]
            lines.append("| " + " | ".join(rows_out[0]) + " |")
            lines.append("| " + " | ".join("---" for _ in range(width)) + " |")
            for r in rows_out[1:]:
                lines.append("| " + " | ".join(r) + " |")
            lines.append("")
    return "\n".join(lines).rstrip() + "\n"


# ------------------------------------------------------------------ mask DOCX
def mask_docx_file(src: str | Path, map_path: str | Path, out_dir: str | Path,
                   *, project_name: str | None = None,
                   make_docx: bool = True) -> dict:
    """Mask 1 file `.docx` bằng map sẵn có của dự án.

    Phát hiện thực thể mới chưa có trong map (IPv4/email/domain/host…) từ nội
    dung đã gộp runs + tên file, bổ sung vào map và lưu lại; sau đó thay thế
    theo thứ tự độ dài giảm dần (chống thay nhầm chuỗi con như `10.0.0.1`
    trong `10.0.0.10`) rồi quét rò rỉ lần cuối trên bản đầu ra.
    """
    src_p = Path(src)
    if not src_p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file DOCX: {src_p}")
    mpath = Path(map_path)
    sm = sanitizer.SecretMap.load(mpath)
    before = dict(sm.forward)
    if project_name:
        sm.register_project(project_name)
    known_ips: set[str] = {k for k, c in sm.categories.items() if c == "ip"}

    sanitizer._discover_text(sm, src_p.stem, known_ips)
    for _, val in sanitizer._extract_docx_texts(src_p):
        sanitizer._discover_text(sm, val, known_ips)
    doc = Document(str(src_p))
    for text in _explicit_texts(doc):
        sanitizer._discover_text(sm, text, known_ips)

    new_entries = {k: v for k, v in sm.forward.items() if k not in before}
    if new_entries:
        sm.save(mpath)

    ci_keys = {k for k, cat in sm.categories.items() if cat in sanitizer._CI_CATS}
    fn = sanitizer._build_replacer(sm.forward, ci_keys)

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    masked_stem = fn(src_p.stem)
    md_path = out / f"{masked_stem}_masked.md"
    md_path.write_text(build_masked_markdown(src_p, fn), encoding="utf-8")

    docx_path = out / f"{masked_stem}_masked.docx"
    if make_docx:
        sanitizer._apply_file_transform(src_p, docx_path, fn)

    # Quét sót lần cuối trên đầu ra (secret còn lẫn + IP nội bộ chưa được mask)
    secret_pattern = sanitizer._build_secret_pattern(sm.forward)
    secret_regex = re.compile(secret_pattern) if secret_pattern else None
    leaks: list[dict] = []
    sanitizer._scan_text_leaks(md_path.name, md_path.name, "filename", secret_regex, leaks)
    for ln, line in enumerate(md_path.read_text(encoding="utf-8", errors="replace").splitlines(), 1):
        sanitizer._scan_text_leaks(line, md_path.name, f"line:{ln}", secret_regex, leaks)
    if make_docx:
        for _, val in sanitizer._extract_docx_texts(docx_path):
            sanitizer._scan_text_leaks(val, docx_path.name, "docx", secret_regex, leaks)

    return {
        "md": str(md_path),
        "docx": str(docx_path) if make_docx else "",
        "map": str(mpath),
        "new_entries": new_entries,
        "leaks": leaks,
        "entries": len(sm.forward),
    }


# ------------------------------------------------------------------ parse Audit
def _deaccent(s: str) -> str:
    # Đ/đ không phân tách được bằng NFD nên phải map tường minh về d/D
    s = str(s or "").replace("đ", "d").replace("Đ", "D")
    return "".join(c for c in unicodedata.normalize("NFD", s)
                   if unicodedata.category(c) != "Mn").lower()


def _norm_header(s: str) -> str:
    return " ".join(_deaccent(s).split()).strip()


_VA_HEADER_RE = re.compile(r"\bcve\b|\bcvss\b|\bplugin\b|\bport\b")


def _is_va_header(headers_norm: list[str]) -> bool:
    return any(_VA_HEADER_RE.search(h) for h in headers_norm)


def _find_col(headers_norm: list[str], predicates, exclude: set[int] | None = None) -> int | None:
    exclude = exclude or set()
    for idx, h in enumerate(headers_norm):
        if idx in exclude:
            continue
        if any(p(h) for p in predicates):
            return idx
    return None


def normalize_status(raw: str) -> str:
    """Chuẩn hoá trạng thái về nhãn tiếng Việt trong schema Audit (config).

    Nhận diện mọi alias (Đạt/Pass, Không đạt/Failed, Cảnh báo, Cần kiểm tra thủ
    công, Lỗi thực thi, Không áp dụng/N-A, Chưa đánh giá + trạng thái custom
    khai báo trong ncs_config.json); không khớp → ``Khác``. ``N/A`` giữ nguyên
    dạng ngắn để tương thích format đầu ra cũ.
    """
    key = audit_metrics.normalize_status_key(raw or "")
    if key is None:
        return "Khác"
    if key == "N/A":
        return "N/A"
    return audit_metrics.column_label(key)


def status_key_of(raw: str) -> str | None:
    return audit_metrics.normalize_status_key(raw or "")


_STATUS_ORDER = ("Đạt", "Không đạt", "Cảnh báo", "Cần kiểm tra thủ công",
                 "Lỗi thực thi", "N/A", "Chưa đánh giá", "Khác")


def summarize_rows(rows: list[dict]) -> dict:
    """Thống kê theo đối tượng/nhóm + toàn dự án.

    Mỗi bucket gồm ``counts``/``pct`` theo nhãn hiển thị cộng thêm
    ``applicable = Tổng - Không áp dụng`` và ``pass_rate`` (% Đạt trên số có
    áp dụng, None khi mẫu số = 0) theo `audit_metrics.calc_audit_metrics`.
    """
    def _bucket(items: list[dict]) -> dict:
        total = len(items)
        counts = {st: sum(1 for r in items if r.get("status") == st) for st in _STATUS_ORDER}
        for r in items:
            lab = str(r.get("status") or "Khác")
            if lab not in counts:
                counts[lab] = sum(1 for x in items if str(x.get("status") or "Khác") == lab)
        pcts = {st: (round(n * 100.0 / total, 1) if total else 0.0) for st, n in counts.items()}
        by_key: Counter = Counter()
        for r in items:
            k = r.get("status_key") or audit_metrics.normalize_status_key(
                str(r.get("status") or r.get("status_raw") or ""))
            by_key[str(k) if k else "Khác"] += 1
        m = audit_metrics.calc_audit_metrics(by_key)
        return {"total": total, "counts": counts, "pct": pcts,
                "applicable": m["applicable"], "na": m["na"],
                "pass_rate": m["pass_rate"], "pass_rate_str": m["pass_rate_str"]}

    groups: dict[str, list[dict]] = {}
    for r in rows:
        groups.setdefault(str(r.get("group") or "Chung"), []).append(r)
    by_group = {g: _bucket(groups[g]) for g in sorted(groups, key=str.casefold)}
    return {"total": _bucket(rows), "by_group": by_group}


def parse_audit_tables(docx_path: str | Path) -> tuple[list[dict], dict, dict]:
    """Trích xuất dòng checklist Audit từ các bảng Audit trong DOCX.

    Trả về `(rows, summary, info)`; `info` gồm số bảng đã quét/bỏ qua (VA/khác).
    """
    doc = Document(str(docx_path))
    rows: list[dict] = []
    info = {"tables_total": len(doc.tables), "tables_audit": 0,
            "tables_va_skipped": 0, "tables_other_skipped": 0}

    code_pred = [lambda h: re.search(r"\bma\b", h) is not None,
                 lambda h: "control id" in h or h.strip() == "id"]
    criteria_pred = [lambda h: "tieu chi" in h, lambda h: h.strip() == "hang muc",
                     lambda h: "control" in h, lambda h: "noi dung" in h]
    status_pred = [lambda h: "trang thai" in h, lambda h: "ket qua" in h,
                   lambda h: "danh gia" in h, lambda h: h.strip() in ("status", "result")]
    group_pred = [lambda h: "nhom" in h, lambda h: "he thong" in h,
                  lambda h: "doi tuong" in h, lambda h: "system" in h or "group" in h]
    note_pred = [lambda h: "ghi chu" in h, lambda h: "khuyen nghi" in h,
                 lambda h: "nhan xet" in h, lambda h: "bang chung" in h or "evidence" in h]

    for t_idx, table in enumerate(doc.tables, 1):
        if not table.rows:
            info["tables_other_skipped"] += 1
            continue
        headers = [_norm_header(c.text) for c in table.rows[0].cells]
        if _is_va_header(headers):
            info["tables_va_skipped"] += 1
            continue
        code_col = _find_col(headers, code_pred)
        criteria_col = _find_col(headers, criteria_pred, exclude={code_col} if code_col is not None else set())
        status_col = _find_col(headers, status_pred)
        has_code_or_criteria = code_col is not None or criteria_col is not None
        if status_col is None or not has_code_or_criteria:
            info["tables_other_skipped"] += 1
            continue
        group_col = _find_col(headers, group_pred)
        note_cols: list[int] = []
        for idx, h in enumerate(headers):
            if any(p(h) for p in note_pred):
                note_cols.append(idx)
        info["tables_audit"] += 1

        def _cell(row, col):
            if col is None or col >= len(row.cells):
                return ""
            return " ".join(row.cells[col].text.split())

        for row in list(table.rows)[1:]:
            code = _cell(row, code_col)
            criteria = _cell(row, criteria_col)
            status_raw = _cell(row, status_col)
            group = _cell(row, group_col) or "Chung"
            notes = " | ".join(x for x in (_cell(row, c) for c in note_cols) if x)
            if not any((code, criteria, status_raw, notes)):
                continue
            # Bỏ dòng lặp lại header khi bảng bị chèn trang
            if (_norm_header(code) == headers[code_col] if code_col is not None else False) \
                    and _norm_header(status_raw) == headers[status_col]:
                continue
            if criteria_col is None:
                criteria = code
            if code_col is None:
                code = criteria
            rows.append({
                "group": group,
                "code": code,
                "criteria": criteria,
                "status": normalize_status(status_raw),
                "status_key": status_key_of(status_raw),
                "status_raw": status_raw,
                "note": notes,
                "table": t_idx,
            })
    return rows, summarize_rows(rows), info


def write_audit_from_docx_xlsx(rows: list[dict], summary: dict, out_path: str | Path) -> Path:
    """Ghi chi tiết + bảng tổng hợp thống kê ra XLSX `<DuAn>_Audit_From_Docx.xlsx`."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    thin = Side(style="thin", color="FF808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font = Font(bold=True, color="FFFFFFFF", size=11)
    hdr_fill = PatternFill("solid", fgColor="FF2E5496")

    def _header(ws, headers, widths):
        for c, h in enumerate(headers, 1):
            cell = ws.cell(1, c, h)
            cell.font = hdr_font
            cell.fill = hdr_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False

    ws = wb.active
    ws.title = "Audit_From_Docx"
    _header(ws, ["STT", "Nhóm/Hệ thống", "Mã tiêu chí", "Tiêu chí", "Trạng thái",
                 "Ghi chú/Khuyến nghị", "Bảng nguồn"], [6, 22, 16, 52, 14, 52, 12])
    for i, r in enumerate(rows, 1):
        vals = [i, r.get("group", ""), r.get("code", ""), r.get("criteria", ""),
                r.get("status", ""), r.get("note", ""), r.get("table", "")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(i + 1, c, v)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True,
                                       horizontal="center" if c in (1, 3, 5, 7) else "left")
            if c == 5:
                cell.font = Font(bold=True, size=11)

    ws2 = wb.create_sheet("Summary")
    _header(ws2, ["Đối tượng", "Tổng số tiêu chí", "Đạt", "% Đạt", "Không đạt",
                  "% Không đạt", "N/A", "% N/A", "Khác", "% Khác",
                  "Có áp dụng", "% tuân thủ"],
            [30, 18, 10, 10, 13, 12, 10, 10, 10, 12, 13, 12])

    def _summary_cells(label, bucket):
        counts, pcts = bucket.get("counts") or {}, bucket.get("pct") or {}
        total = bucket.get("total", 0)
        applicable = bucket.get("applicable")
        if applicable is None:
            applicable = max(total - counts.get("N/A", 0), 0)
        pass_rate = bucket.get("pass_rate")
        if pass_rate is None:
            pass_rate = bucket.get("pass_rate_str") or (
                round(counts.get("Đạt", 0) * 100.0 / applicable, 1) if applicable else "—")
        return [label, total, counts.get("Đạt", 0), pcts.get("Đạt", 0.0),
                counts.get("Không đạt", 0), pcts.get("Không đạt", 0.0),
                counts.get("N/A", 0), pcts.get("N/A", 0.0),
                counts.get("Khác", 0), pcts.get("Khác", 0.0),
                applicable, pass_rate]

    r_idx = 2
    for group, bucket in (summary.get("by_group") or {}).items():
        for c, v in enumerate(_summary_cells(group, bucket), 1):
            cell = ws2.cell(r_idx, c, v)
            cell.border = border
            cell.alignment = Alignment(vertical="center",
                                       horizontal="left" if c == 1 else "center")
            if c in (4, 6, 8, 10, 12):
                cell.number_format = '0.0"%"'
        r_idx += 1
    for c, v in enumerate(_summary_cells("TỔNG TOÀN DỰ ÁN", summary.get("total") or
                                         {"total": 0, "counts": {s: 0 for s in _STATUS_ORDER},
                                          "pct": {s: 0.0 for s in _STATUS_ORDER}}), 1):
        cell = ws2.cell(r_idx, c, v)
        cell.border = border
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(vertical="center",
                                   horizontal="left" if c == 1 else "center")
        if c in (4, 6, 8, 10, 12):
            cell.number_format = '0.0"%"'

    wb.save(str(out))
    wb.close()
    return out


def write_audit_masked_outputs(rows: list[dict], summary: dict, info: dict,
                               out_dir: str | Path, base_name: str, fn) -> tuple[Path, Path]:
    """Ghi JSON + Markdown đã mask cho luồng `parse-docx --masked`."""
    import json as _json

    def _map_row(r):
        return {
            "group": fn(str(r.get("group", ""))),
            "code": fn(str(r.get("code", ""))),
            "criteria": fn(str(r.get("criteria", ""))),
            "status": r.get("status", ""),
            "note": fn(str(r.get("note", ""))),
            "table": r.get("table", ""),
        }

    def _map_bucket(b):
        return {"total": b.get("total", 0), "counts": b.get("counts", {}), "pct": b.get("pct", {})}

    masked_rows = [_map_row(r) for r in rows]
    masked_summary = {
        "total": _map_bucket(summary.get("total") or {"total": 0, "counts": {}, "pct": {}}),
        "by_group": {fn(str(g)): _map_bucket(b)
                     for g, b in (summary.get("by_group") or {}).items()},
    }
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    json_path = out / f"{base_name}_Audit_From_Docx.json"
    json_path.write_text(_json.dumps(
        {"rows": masked_rows, "summary": masked_summary, "tables": info},
        ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    md_path = out / f"{base_name}_Audit_From_Docx.md"
    lines = [f"# Tổng hợp Audit từ DOCX — {base_name}", ""]
    total = masked_summary["total"]
    lines.append(f"- Tổng số tiêu chí: {total['total']}")
    for st in _STATUS_ORDER:
        lines.append(f"- {st}: {total['counts'].get(st, 0)} ({total['pct'].get(st, 0.0)}%)")
    lines += ["", "## Chi tiết theo đối tượng", "",
              "| Đối tượng | Tổng | Đạt | Không đạt | N/A | Khác |",
              "|---|---|---|---|---|---|"]
    for group, b in masked_summary["by_group"].items():
        cc = b["counts"]
        lines.append(f"| {group} | {b['total']} | {cc.get('Đạt', 0)} | "
                     f"{cc.get('Không đạt', 0)} | {cc.get('N/A', 0)} | {cc.get('Khác', 0)} |")
    lines += ["", "## Dòng kiểm tra", "",
              "| Nhóm/Hệ thống | Mã | Tiêu chí | Trạng thái | Ghi chú |",
              "|---|---|---|---|---|"]
    for r in masked_rows:
        lines.append("| " + " | ".join(_md_escape(str(r.get(k, "")))
                                       for k in ("group", "code", "criteria", "status", "note")) + " |")
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return json_path, md_path


# ------------------------------------------------------------------ recalc DOCX (v2.0.3)
def parse_docx_appendix(docx_path: str | Path) -> dict:
    """Detect các bảng chi tiết Phụ lục Audit trong DOCX và trích xuất dòng kiểm tra.

    Duyệt thân tài liệu theo thứ tự: đoạn văn dạng ``<hostname> (<IP>)`` (danh sách
    "Áp dụng cho:") đặt host hiện hành cho bảng ngay sau; hàng nhóm (ô Kết quả trùng
    ô Tiêu chí do merge dọc trong mẫu) được dùng làm nhóm hiện hành và bị bỏ qua
    khỏi dữ liệu chi tiết. Trạng thái chuẩn hoá theo schema trong config.
    """
    doc = Document(str(docx_path))
    rows: list[dict] = []
    hosts: dict[str, dict] = {}
    current_host = {"label": "", "ip": ""}
    current_group = ""
    tables_audit = 0

    def _register_host(label: str, ip: str) -> None:
        key = ip or label
        if key and key not in hosts:
            hosts[key] = {"label": label, "ip": ip}

    for block in _body_blocks(doc):
        if isinstance(block, Paragraph):
            txt = (block.text or "").strip()
            if not txt:
                continue
            m_ip = re.search(r"\((\d{1,3}(?:\.\d{1,3}){3})\)", txt)
            m_head = re.match(r"^5\.[23]\.\d+\.\s*Máy chủ\s+(.+?)(?:\s*[-–—]\s*(\S+))?\s*$", txt)
            if m_head:
                current_host = {"label": m_head.group(1).strip(),
                                "ip": (m_head.group(2) or "").strip()}
                _register_host(current_host["label"], current_host["ip"])
            elif m_ip and len(txt) <= 160:
                label = txt[:m_ip.start()].strip().strip(" -–—:")
                label = re.sub(r"^[\s\-•·\d\.\)]+", "", label).strip()
                if label and not label.startswith("["):
                    current_host = {"label": label, "ip": m_ip.group(1)}
                    _register_host(label, m_ip.group(1))
            continue

        table = block
        if not table.rows:
            continue
        headers = [_norm_header(c.text) for c in table.rows[0].cells]
        if _is_va_header(headers):
            continue
        status_col = _find_col(headers, [lambda h: "ket qua" in h,
                                         lambda h: "trang thai" in h,
                                         lambda h: "danh gia" in h,
                                         lambda h: h.strip() in ("status", "result")])
        criteria_col = _find_col(headers, [lambda h: "cau hinh an toan" in h,
                                           lambda h: "tieu chi" in h,
                                           lambda h: "hang muc" in h,
                                           lambda h: "noi dung" in h])
        if status_col is None or criteria_col is None:
            continue
        code_col = _find_col(headers, [lambda h: h.strip() == "stt",
                                       lambda h: "ma kiem tra" in h or h.strip() == "ma",
                                       lambda h: "ma tieu chi" in h])
        note_col = _find_col(headers, [lambda h: "khuyen nghi" in h,
                                       lambda h: "ghi chu" in h])
        aff_col = _find_col(headers, [lambda h: "may chu anh huong" in h,
                                      lambda h: "doi tuong" in h])
        tables_audit += 1

        def _cell(row, col):
            if col is None or col >= len(row.cells):
                return ""
            return " ".join(row.cells[col].text.split())

        for row in list(table.rows)[1:]:
            code = _cell(row, code_col)
            criteria = _cell(row, criteria_col)
            status_raw = _cell(row, status_col)
            if criteria and _norm_header(criteria) == _norm_header(status_raw):
                current_group = criteria
                continue
            if not any((code, criteria, status_raw)):
                continue
            host_label = current_host.get("label", "")
            host_ip = current_host.get("ip", "")
            if not host_label and not host_ip:
                host_label = "Chung"
                _register_host(host_label, "")
            rows.append({
                "host_label": host_label,
                "host_ip": host_ip,
                "group": current_group or "Chung",
                "code": code,
                "criteria": criteria,
                "status": normalize_status(status_raw),
                "status_key": status_key_of(status_raw),
                "status_raw": status_raw,
                "note": _cell(row, note_col),
                "hosts_affected": _cell(row, aff_col),
            })

    by_host: dict[str, dict] = {}
    for key, hv in hosts.items():
        hrows = [r for r in rows if (r.get("host_ip") or r.get("host_label")) == key]
        counter: Counter = Counter()
        group_counters: dict[str, Counter] = {}
        for r in hrows:
            ck = str(r.get("status_key") or r.get("status") or "Khác")
            counter[ck] += 1
            group_counters.setdefault(str(r.get("group") or "Chung"), Counter())[ck] += 1
        by_host[key] = {"label": hv["label"], "ip": hv["ip"],
                        "metrics": audit_metrics.calc_audit_metrics(counter),
                        "group_counters": group_counters}
    groups: list[str] = []
    for r in rows:
        g = str(r.get("group") or "Chung")
        if g not in groups:
            groups.append(g)
    return {
        "rows": rows,
        "hosts": list(hosts.values()),
        "groups": groups,
        "by_host": by_host,
        "summary": summarize_rows(rows),
        "info": {"tables_audit": tables_audit, "rows": len(rows)},
    }


def _recalc_header_style(ws, headers, widths):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    thin = Side(style="thin", color="FF808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = Font(bold=True, color="FFFFFFFF", size=11)
        cell.fill = PatternFill("solid", fgColor="FF2E5496")
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    return border


def write_recalc_xlsx(parsed: dict, out_path: str | Path, cols: list[str]) -> Path:
    """Xuất XLSX chuẩn báo cáo từ dữ liệu Phụ lục đã parse, công thức COUNTIFS động.

    Sheet `Checklist` (chi tiết), `Summary` (theo máy) và `Tổng hợp nhóm` (theo
    nhóm) — mọi số liệu tổng hợp là công thức trên sheet chi tiết; cột
    `% tuân thủ`/`Tỉ lệ Đạt` = Đạt/(Tổng − Không áp dụng) theo từng dòng.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    sts = audit_metrics.get_statuses()
    cols_excel = audit_metrics.excel_columns_for_summary(cols, sts)
    rows = parsed.get("rows") or []
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws = wb.active
    ws.title = "Checklist"
    border = _recalc_header_style(
        ws, ["STT", "Hostname", "IP", "Mã kiểm tra", "Nhóm", "Hạng mục kiểm tra",
             "Kết quả", "Khuyến nghị khắc phục", "Máy chủ ảnh hưởng"],
        [6, 24, 16, 14, 26, 54, 16, 48, 24])
    for i, r in enumerate(rows, 1):
        sk = r.get("status_key")
        result_val = audit_metrics.column_label(sk, sts) if sk else (r.get("status_raw") or r.get("status", ""))
        vals = [i, r.get("host_label", ""), r.get("host_ip", ""), r.get("code", ""),
                r.get("group", ""), r.get("criteria", ""), result_val,
                r.get("note", ""), r.get("hosts_affected", "")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(i + 1, c, v)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True,
                                       horizontal="center" if c in (1, 3, 4, 7) else "left")
            if c == 7:
                cell.font = Font(bold=True, size=11)
    last_det = max(1 + len(rows), 1)

    def _status_formula(key: str, crit_range: str, crit_ref: str | None,
                        res_range: str) -> str:
        labels = audit_metrics.labels_for_display_key(key, cols_excel, sts)
        if key == "UNASSESSED":
            for lab in audit_metrics.residual_labels(cols_excel, sts):
                if lab not in labels:
                    labels.append(lab)
        terms = []
        for lab in labels:
            esc = str(lab).replace('"', '""')
            if crit_ref is None:
                terms.append(f'COUNTIF({res_range},"{esc}")')
            else:
                terms.append(f'COUNTIFS({crit_range},{crit_ref},{res_range},"{esc}")')
        return "=" + "+".join(terms)

    def _pct_formula(pass_l: str, na_l: str, total_ref: str, r: int) -> str:
        if not re.match(r"^\$?[A-Z]+\d+$", total_ref):
            total_ref = f"{total_ref}{r}"
        return f'=IF(({total_ref}-${na_l}{r})=0,"—",${pass_l}{r}/({total_ref}-${na_l}{r}))'

    # ---- Summary theo máy (Hostname ở Checklist!$B, Kết quả ở $G)
    ws_sum = wb.create_sheet("Summary")
    sum_headers = (["STT", "Hostname", "Số tiêu chí"]
                   + [audit_metrics.excel_header(k) for k in cols_excel] + ["% tuân thủ"])
    _recalc_header_style(ws_sum, sum_headers,
                         [6, 26, 13] + [16 if k == "UNASSESSED" else 11 for k in cols_excel] + [12])
    host_b = f"Checklist!$B$2:$B${last_det}"
    res_g = f"Checklist!$G$2:$G${last_det}"
    pass_col_sum = get_column_letter(4 + cols_excel.index("PASSED")) if "PASSED" in cols_excel else "E"
    na_col_sum = get_column_letter(4 + cols_excel.index("N/A")) if "N/A" in cols_excel else "H"
    for i, hv in enumerate(parsed.get("hosts") or [], 1):
        r = i + 1
        label = str(hv.get("label") or "")
        ws_sum.cell(r, 1, i).border = border
        c = ws_sum.cell(r, 2, label)
        c.border = border
        esc = label.replace('"', '""')
        ws_sum.cell(r, 3, f'=COUNTIF({host_b},"{esc}")').border = border
        for j, key in enumerate(cols_excel):
            cell = ws_sum.cell(r, 4 + j, _status_formula(key, host_b, f'"{esc}"', res_g))
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        pct = ws_sum.cell(r, 4 + len(cols_excel),
                          _pct_formula(pass_col_sum, na_col_sum, "$C", r))
        pct.border = border
        pct.number_format = '0.0"%"'
        pct.alignment = Alignment(horizontal="center", vertical="center")

    # ---- Tổng hợp nhóm (Nhóm ở Checklist!$E)
    ws_grp = wb.create_sheet("Tổng hợp nhóm")
    grp_headers = (["STT", "Nhóm nội dung", "Số tiêu chí"]
                   + [audit_metrics.excel_header(k) for k in cols_excel] + ["Tỉ lệ Đạt"])
    _recalc_header_style(ws_grp, grp_headers,
                         [6, 44, 13] + [16 if k == "UNASSESSED" else 11 for k in cols_excel] + [12])
    grp_e = f"Checklist!$E$2:$E${last_det}"
    pass_col_grp = get_column_letter(4 + cols_excel.index("PASSED")) if "PASSED" in cols_excel else "E"
    na_col_grp = get_column_letter(4 + cols_excel.index("N/A")) if "N/A" in cols_excel else "H"
    groups = parsed.get("groups") or []
    for i, gname in enumerate(groups, 1):
        r = i + 1
        ws_grp.cell(r, 1, i).border = border
        ws_grp.cell(r, 2, gname).border = border
        esc = str(gname).replace('"', '""')
        ws_grp.cell(r, 3, f'=COUNTIF({grp_e},"{esc}")').border = border
        for j, key in enumerate(cols_excel):
            cell = ws_grp.cell(r, 4 + j, _status_formula(key, grp_e, f'"{esc}"', res_g))
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        pct = ws_grp.cell(r, 4 + len(cols_excel),
                          _pct_formula(pass_col_grp, na_col_grp, "$C", r))
        pct.border = border
        pct.number_format = '0.0"%"'
        pct.alignment = Alignment(horizontal="center", vertical="center")
    if groups:
        r = len(groups) + 2
        ws_grp.cell(r, 2, "Tổng cộng").font = Font(bold=True, size=11)
        ws_grp.cell(r, 3, f"=COUNTIF({grp_e},\"<>\")").border = border
        for j, key in enumerate(cols_excel):
            ref = None if key == "UNASSESSED" else f'"{audit_metrics.column_label(key, sts)}"'
            if key == "UNASSESSED":
                labels = audit_metrics.labels_for_display_key(key, cols_excel, sts)
                for lab in audit_metrics.residual_labels(cols_excel, sts):
                    if lab not in labels:
                        labels.append(lab)
                f = "=" + "+".join(f'COUNTIF({res_g},"{str(lab).replace(chr(34), chr(34)*2)}")'
                                   for lab in labels)
            elif key == "FAILED":
                labs = audit_metrics.labels_for_display_key(key, cols_excel, sts)
                f = "=" + "+".join(f'COUNTIF({res_g},"{str(lab).replace(chr(34), chr(34)*2)}")'
                                   for lab in labs)
            else:
                f = f'=COUNTIF({res_g},"{str(audit_metrics.column_label(key, sts)).replace(chr(34), chr(34)*2)}")'
            cell = ws_grp.cell(r, 4 + j, f)
            cell.border = border
            cell.font = Font(bold=True, size=11)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        pct = ws_grp.cell(r, 4 + len(cols_excel), _pct_formula(pass_col_grp, na_col_grp, "$C", r))
        pct.border = border
        pct.font = Font(bold=True, size=11)
        pct.number_format = '0.0"%"'
        pct.alignment = Alignment(horizontal="center", vertical="center")

    wb.save(str(out))
    wb.close()
    return out


def _set_cell_text(cell, text, bold: bool = False) -> None:
    val = "" if text is None else str(text)
    if cell.paragraphs:
        p = cell.paragraphs[0]
        if p.runs:
            p.runs[0].text = val
            if bold:
                p.runs[0].bold = True
            for r in p.runs[1:]:
                r.text = ""
        else:
            run = p.add_run(val)
            run.bold = bold or None
        for extra in cell.paragraphs[1:]:
            for r in extra.runs:
                r.text = ""
    else:
        cell.text = val


def _insert_docx_col(tbl, after_idx: int, new_w: int = 1200) -> None:
    """Chèn 1 cột sau index `after_idx` (đơn giản, không xử lý merge phức)."""
    import copy as _copy
    from docx.oxml.ns import qn as _qn
    grid = tbl._tbl.tblGrid
    gcs = grid.findall(_qn("w:gridCol")) if grid is not None else []
    if grid is not None and 0 <= after_idx < len(gcs):
        new_gc = _copy.deepcopy(gcs[after_idx])
        new_gc.set(_qn("w:w"), str(new_w))
        grid.insert(list(grid).index(gcs[after_idx]) + 1, new_gc)
    for row in tbl.rows:
        tr = row._tr
        tcs = tr.findall(_qn("w:tc"))
        if not tcs:
            continue
        idx = min(after_idx, len(tcs) - 1)
        target = tcs[idx]
        tcPr = target.find(_qn("w:tcPr"))
        span_el = tcPr.find(_qn("w:gridSpan")) if tcPr is not None else None
        if span_el is not None and int(span_el.get(_qn("w:val")) or 1) > 1:
            span_el.set(_qn("w:val"), str(int(span_el.get(_qn("w:val"))) + 1))
            continue
        new_tc = _copy.deepcopy(target)
        new_pr = new_tc.find(_qn("w:tcPr"))
        if new_pr is not None:
            gs = new_pr.find(_qn("w:gridSpan"))
            if gs is not None:
                new_pr.remove(gs)
            w_el = new_pr.find(_qn("w:tcW"))
            if w_el is not None:
                w_el.set(_qn("w:w"), str(new_w))
        for p_el in new_tc.findall(_qn("w:p")):
            for t_el in p_el.iter(_qn("w:t")):
                t_el.text = ""
        tr.insert(list(tr).index(target) + 1, new_tc)


def _ensure_docx_rows(tbl, needed_data_rows: int, header_rows: int = 1) -> None:
    import copy as _copy
    while len(tbl.rows) - header_rows < needed_data_rows and len(tbl.rows) > header_rows:
        tmpl = tbl.rows[header_rows]._tr
        tbl._tbl.append(_copy.deepcopy(tmpl))


def update_docx_summary_tables(docx_path: str | Path, parsed: dict,
                               cols: list[str]) -> Path:
    """Tính lại & ghi đè số liệu các bảng tổng hợp ngay trong DOCX (có backup).

    Cập nhật: bảng tổng quan theo máy (header chứa ``Tỉ lệ Đạt``), bảng thống kê
    theo nhóm (§5.1) và các bảng theo máy §5.2/5.3 (bắt theo tiêu đề
    ``Máy chủ <hostname> – <IP>``). Cột trạng thái phụ trong `cols` chưa có trong
    bảng sẽ được chèn sau cột Không đạt. Các bảng Phụ lục chi tiết (nguồn số
    liệu) và bảng VA được giữ nguyên. Trả về đường dẫn file backup.
    """
    src = Path(docx_path)
    backup = src.with_name(f"{src.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{src.suffix}")
    shutil.copy2(src, backup)
    doc = Document(str(src))
    sts = audit_metrics.get_statuses()
    extras = [c for c in cols if c not in ("PASSED", "FAILED")]
    by_host = parsed.get("by_host") or {}
    hosts = parsed.get("hosts") or []

    # Đếm gộp toàn dự án theo nhóm
    global_counters: dict[str, Counter] = {}
    for hv in by_host.values():
        for gname, cnt in (hv.get("group_counters") or {}).items():
            global_counters.setdefault(str(gname), Counter()).update(cnt)
    global_order = list(parsed.get("groups") or global_counters.keys())

    def _headers(tbl) -> list[str]:
        if not tbl.rows:
            return []
        return [_norm_header(c.text) for c in tbl.rows[0].cells]

    def _fill_group_table(tbl, counters_by_group: dict, order: list[str]) -> bool:
        headers = _headers(tbl)
        group_idx = _find_col(headers, [lambda h: "nhom" in h])
        pass_idx = _find_col(headers, [lambda h: h.strip() in ("dat", "pass", "passed"),
                                       lambda h: "dat" in h and "khong" not in h and "ti le" not in h])
        fail_idx = _find_col(headers, [lambda h: "khong dat" in h,
                                       lambda h: h.strip() in ("failed", "fail")])
        rate_idx = _find_col(headers, [lambda h: "ti le" in h])
        if group_idx is None or pass_idx is None or fail_idx is None or rate_idx is None:
            return False
        # Chèn cột phụ còn thiếu sau cột Không đạt
        for key in extras:
            lab_n = _norm_header(audit_metrics.column_label(key, sts))
            key_n = _norm_header(key)
            cur_headers = _headers(tbl)
            if any(h == lab_n or h == key_n for h in cur_headers):
                continue
            _insert_docx_col(tbl, fail_idx)
            _set_cell_text(tbl.rows[0].cells[fail_idx + 1],
                           audit_metrics.column_label(key, sts), bold=True)
            rate_idx += 1
        headers = _headers(tbl)
        pass_idx = _find_col(headers, [lambda h: h.strip() in ("dat", "pass", "passed"),
                                       lambda h: "dat" in h and "khong" not in h and "ti le" not in h])
        fail_idx = _find_col(headers, [lambda h: "khong dat" in h,
                                       lambda h: h.strip() in ("failed", "fail")])
        rate_idx = _find_col(headers, [lambda h: "ti le" in h])
        extra_idx = {}
        for key in extras:
            lab_n = _norm_header(audit_metrics.column_label(key, sts))
            key_n = _norm_header(key)
            extra_idx[key] = _find_col(headers, [lambda h, ln=lab_n, kn=key_n: h == ln or h == kn])
        has_total = len(tbl.rows) > 1 and _norm_header(
            tbl.rows[-1].cells[group_idx].text) == "tong cong"
        needed = len(order) + (1 if has_total else 0)
        _ensure_docx_rows(tbl, needed, header_rows=1)
        tot_counter: Counter = Counter()
        for i, gname in enumerate(order, 1):
            cnt = counters_by_group.get(str(gname), Counter())
            tot_counter.update(cnt)
            disp = audit_metrics.display_counts(cnt, cols)
            m = audit_metrics.calc_audit_metrics(cnt)
            row = tbl.rows[i]
            if len(row.cells) > 0 and _norm_header(tbl.rows[0].cells[0].text) in ("stt", ""):
                _set_cell_text(row.cells[0], i)
            _set_cell_text(row.cells[group_idx], gname)
            _set_cell_text(row.cells[pass_idx], disp.get("PASSED", 0))
            _set_cell_text(row.cells[fail_idx], disp.get("FAILED", 0))
            for key, cidx in extra_idx.items():
                if cidx is not None and cidx < len(row.cells):
                    _set_cell_text(row.cells[cidx], disp.get(key, 0))
            if rate_idx < len(row.cells):
                _set_cell_text(row.cells[rate_idx], m["pass_rate_str"])
        if has_total and len(tbl.rows) > 1 + len(order):
            row = tbl.rows[1 + len(order)]
            disp_t = audit_metrics.display_counts(tot_counter, cols)
            m_t = audit_metrics.calc_audit_metrics(tot_counter)
            _set_cell_text(row.cells[pass_idx], disp_t.get("PASSED", 0), bold=True)
            _set_cell_text(row.cells[fail_idx], disp_t.get("FAILED", 0), bold=True)
            for key, cidx in extra_idx.items():
                if cidx is not None and cidx < len(row.cells):
                    _set_cell_text(row.cells[cidx], disp_t.get(key, 0), bold=True)
            if rate_idx < len(row.cells):
                _set_cell_text(row.cells[rate_idx], m_t["pass_rate_str"], bold=True)
        return True

    def _fill_overview(tbl) -> bool:
        headers = _headers(tbl)
        hn_idx = _find_col(headers, [lambda h: "hostname" in h])
        ip_idx = _find_col(headers, [lambda h: h.strip() == "ip" or "dia chi ip" in h])
        rate_idx = _find_col(headers, [lambda h: "ti le" in h])
        if hn_idx is None or rate_idx is None:
            return False
        needed = len(hosts)
        _ensure_docx_rows(tbl, needed, header_rows=1)
        used: set[int] = set()
        for hv in hosts:
            label, ip = str(hv.get("label") or ""), str(hv.get("ip") or "")
            chosen = None
            for r_idx in range(1, len(tbl.rows)):
                if r_idx in used:
                    continue
                row = tbl.rows[r_idx]
                ip_cell = row.cells[ip_idx].text.strip() if ip_idx is not None and ip_idx < len(row.cells) else ""
                hn_cell = row.cells[hn_idx].text.strip() if hn_idx < len(row.cells) else ""
                if (ip and ip_cell == ip) or (label and _norm_header(hn_cell) == _norm_header(label)):
                    chosen = r_idx
                    break
            if chosen is None:
                for r_idx in range(1, len(tbl.rows)):
                    if r_idx not in used:
                        chosen = r_idx
                        break
            if chosen is None:
                break
            used.add(chosen)
            row = tbl.rows[chosen]
            _set_cell_text(row.cells[hn_idx], label)
            if ip_idx is not None and ip_idx < len(row.cells):
                _set_cell_text(row.cells[ip_idx], ip)
            ent = by_host.get(ip or label) or {}
            rate_str = (ent.get("metrics") or {}).get("pass_rate_str", "—")
            if rate_idx < len(row.cells):
                _set_cell_text(row.cells[rate_idx], rate_str)
        return True

    last_heading = ""
    for block in _body_blocks(doc):
        if isinstance(block, Paragraph):
            txt = (block.text or "").strip()
            style = getattr(block.style, "name", "") or ""
            if txt and (style.lower().startswith("heading") or re.match(r"^5\.[23]\.\d+\.", txt)):
                last_heading = txt
            continue
        tbl = block
        headers = _headers(tbl)
        joined = " ".join(headers)
        if _is_va_header(headers):
            continue
        is_appendix = ("ket qua" in joined or "trang thai" in joined) and \
            ("cau hinh an toan" in joined or "tieu chi" in joined)
        if is_appendix:
            continue
        if "hostname" in joined and ("ti le dat" in joined or "ti le pass" in joined):
            _fill_overview(tbl)
            continue
        if "nhom noi dung" in joined and ("dat" in joined or "passed" in joined):
            m_host = re.match(r"^5\.[23]\.\d+\.\s*Máy chủ\s+(.+?)(?:\s*[-–—]\s*(\S+))?\s*$",
                              last_heading)
            if m_host:
                hlabel = m_host.group(1).strip()
                hip = (m_host.group(2) or "").strip()
                ent = by_host.get(hip) or by_host.get(hlabel)
                if ent is None:
                    for hv in by_host.values():
                        if _norm_header(hv.get("label", "")) == _norm_header(hlabel):
                            ent = hv
                            break
                if ent is not None:
                    gc = {str(g): Counter(c) for g, c in (ent.get("group_counters") or {}).items()}
                    _fill_group_table(tbl, gc, list(gc.keys()))
            else:
                _fill_group_table(tbl, global_counters, global_order)

    doc.save(str(src))
    return backup
