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
import unicodedata
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import sanitizer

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
    """Chuẩn hoá trạng thái về `Đạt` / `Không đạt` / `N/A` / `Khác`."""
    s = " ".join(_deaccent(raw or "").split()).strip(" .;:")
    if not s:
        return "Khác"
    if s in ("n/a", "na") or "khong ap dung" in s or "khong danh gia" in s:
        return "N/A"
    if "khong dat" in s or s in ("fail", "failed", "failure") or s.startswith("fail"):
        return "Không đạt"
    if s == "dat" or s.startswith("pass"):
        return "Đạt"
    return "Khác"


_STATUS_ORDER = ("Đạt", "Không đạt", "N/A", "Khác")


def summarize_rows(rows: list[dict]) -> dict:
    """Thống kê theo đối tượng/nhóm + toàn dự án: số lượng & % từng trạng thái."""
    def _bucket(items: list[dict]) -> dict:
        total = len(items)
        counts = {st: sum(1 for r in items if r.get("status") == st) for st in _STATUS_ORDER}
        pcts = {st: (round(counts[st] * 100.0 / total, 1) if total else 0.0)
                for st in _STATUS_ORDER}
        return {"total": total, "counts": counts, "pct": pcts}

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
                  "% Không đạt", "N/A", "% N/A", "Khác", "% Khác"],
            [30, 18, 10, 10, 13, 12, 10, 10, 10, 10])

    def _summary_cells(label, bucket):
        counts, pcts = bucket["counts"], bucket["pct"]
        return [label, bucket["total"], counts["Đạt"], pcts["Đạt"], counts["Không đạt"],
                pcts["Không đạt"], counts["N/A"], pcts["N/A"], counts["Khác"], pcts["Khác"]]

    r_idx = 2
    for group, bucket in (summary.get("by_group") or {}).items():
        for c, v in enumerate(_summary_cells(group, bucket), 1):
            cell = ws2.cell(r_idx, c, v)
            cell.border = border
            cell.alignment = Alignment(vertical="center",
                                       horizontal="left" if c == 1 else "center")
            if c in (4, 6, 8, 10):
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
        if c in (4, 6, 8, 10):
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
