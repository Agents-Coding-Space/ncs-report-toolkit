#!/usr/bin/env python3
"""Sinh `Checklist_<DuAn>.xlsx` từ JSON catalog — chuẩn 100% schema.

Đọc catalog do `extract_audit.py` / `extract_cis_pdf.py` sinh ra, ghi workbook
đúng 30 cột, đúng vị trí header (dòng 5), dropdown, freeze panes, tô vàng ô
không có nguồn, sheet `_CIS_Catalog` tra cứu.

Ví dụ
-----
    python scripts/build_checklist_xlsx.py --catalog catalog.json \
        --out Outputs/DuAn/Checklist_DuAn.xlsx \
        --master Assets/Master.xlsx --project "Ngân hàng ABC" --date 04/12/2026

    # ghi đè metadata / thêm ngưỡng CS KH
    python scripts/build_checklist_xlsx.py --catalog catalog.json --out out.xlsx \
        --set "Tiêu chuẩn áp dụng=CIS Benchmark" --set "Cấp độ áp dụng=Level 1 (L1)" \
        --customer-policy customer_policy.json

    # chỉ build 1 target trong catalog nhiều target
    python scripts/build_checklist_xlsx.py --catalog catalog.json --out out.xlsx \
        --target Checklist_Win2022_DC

    # bù tiêu chí Manual bóc từ PDF vào đúng sheet đã có trong catalog
    python scripts/build_checklist_xlsx.py --catalog catalog.json --out out.xlsx \
        --merge-catalog manual_ubuntu24.json
"""
from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path

import _common as C

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError as exc:  # pragma: no cover
    raise SystemExit("cần openpyxl: pip install openpyxl") from exc

THIN = Side(style="thin", color=C.BORDER_COLOR)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ================================================================ style helpers
def font(size=10, bold=False, color=C.BLACK, italic=False):
    return Font(name=C.FONT_NAME, size=size, bold=bold, color=color, italic=italic)


def fill(color):
    return PatternFill("solid", fgColor=color)


def align(h="left", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, text_rotation=0)


# ================================================================ chuẩn hoá item
def normalise_item(raw: dict, family: str, seq: int, section_seq: dict) -> dict:
    """Chuẩn hoá 1 item thô → dict đủ khoá schema, không bịa dữ liệu."""
    cis_id = C.norm_space(raw.get("cis_id"))
    level = C.norm_space(raw.get("level") or raw.get("cap_do"))
    form = C.norm_space(raw.get("form")) or "Automated"
    if form.lower().startswith("man"):
        form = "Manual"
    elif form.lower().startswith("auto"):
        form = "Automated"

    group = C.norm_space(raw.get("group"))
    title = C.norm_space(raw.get("title_vi") or raw.get("title") or raw.get("title_en"))
    criteria = C.norm_space(raw.get("criteria"))
    method = str(raw.get("method") or "").strip()
    recommend = C.norm_space(raw.get("recommend"))
    reference = C.norm_space(raw.get("reference"))
    risk = C.norm_space(raw.get("risk"))
    cust = C.norm_space(raw.get("customer_value"))

    # Mã kiểm tra: ưu tiên mã nguồn nếu khớp CODE_RE, ngược lại sinh mới
    code = C.norm_space(raw.get("code"))
    if not C.valid_code(code):
        section = _section_token(cis_id, group)
        section_seq[section] = section_seq.get(section, 0) + 1
        code = C.make_code(family, section, section_seq[section])

    # Không bịa: giá trị cấm → rỗng
    if C.is_forbidden(risk):
        risk = ""
    if risk and risk not in C.RISKS:
        risk = ""
    if C.is_forbidden(cis_id):
        cis_id = ""

    policy = C.norm_space(raw.get("policy_key"))
    if not policy:
        policy = C.norm_key(title or cis_id or code)
    tech = C.norm_space(raw.get("tech_key"))
    if not tech:
        tech = C.tech_key("\n".join((method, criteria, title)))

    # Cột mở rộng: chỉ lấy từ nguồn, không suy diễn
    description = C.truncate(raw.get("description"), 1200)
    impact = C.truncate(raw.get("impact"), 900)
    expected = C.truncate(raw.get("expected"), 300)
    check_type = C.humanize_check_type(raw.get("check_type") or raw.get("audit_type"))
    tcvn_basis = C.norm_space(raw.get("tcvn_basis"))
    cis_ref = C.norm_space(raw.get("cis_ref")) or C.cis_ref_text(cis_id, level)
    cis_controls = C.norm_space(raw.get("cis_controls"))
    cross_ref = C.norm_space(raw.get("cross_ref"))
    if not cross_ref and reference:
        cross_ref = C.format_cross_ref(reference)
    if not cis_controls and reference:
        cis_controls = C.extract_cis_controls(reference)
    if not tcvn_basis and reference and "TCVN" in reference.upper():
        m = re.search(r"TCVN 11930:2017\s*[–\-]\s*([0-9.]+)", reference)
        tcvn_basis = m.group(1) if m else ""
    if not description and not criteria:
        description = ""
    if not description:
        description = C.truncate(criteria, 400)

    return {
        "stt": seq,
        "code": code,
        "cis_id": cis_id,
        "cis_level": level,
        "cap_do": C.norm_space(raw.get("cap_do")),
        "form": form,
        "group": group or "Khác",
        "title": title or cis_id or code,
        "description": description,
        "impact": impact,
        "risk": risk,
        "criteria": criteria,
        "expected": expected,
        "customer_value": cust,
        "method": method,
        "check_type": check_type,
        "recommend": recommend,
        "reference": reference,
        "tcvn_basis": tcvn_basis,
        "cis_ref": cis_ref if cis_id else "",
        "cis_controls": cis_controls,
        "cross_ref": cross_ref,
        "scope": C.norm_space(raw.get("scope")),
        "actual": C.norm_space(raw.get("actual")),
        "verdict": C.norm_space(raw.get("verdict")),
        "evidence": C.norm_space(raw.get("evidence")),
        "note": C.norm_space(raw.get("note")),
        "policy_key": policy,
        "tech_key": tech,
        "map_status": C.norm_space(raw.get("map_status")),
        "_raw": raw,
    }


def _section_token(cis_id: str, group: str) -> str:
    """Token phần cho `Mã kiểm tra`: số đầu CIS ID hoặc chữ từ nhóm."""
    import re
    if cis_id and re.match(r"^\d", cis_id):
        return cis_id.split(".")[0]
    m = re.match(r"^[A-Z]{2,6}-([A-Z0-9]+)-\d+$", cis_id or "")
    if m:
        return m.group(1)
    words = [w for w in re.findall(r"[A-Za-zÀ-ỹ]+", group or "") if len(w) >= 2]
    if words:
        return C.ascii_slug(words[0], 6).upper().replace("-", "") or "GEN"
    return "GEN"


# ================================================================ sheet builders
def build_info_sheet(ws, meta: dict, targets: list[dict]) -> None:
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 78
    ws.column_dimensions["D"].width = 3

    ws.merge_cells("B1:C1")
    cell = ws["B1"]
    cell.value = "THÔNG TIN CHUNG — CHECKLIST ĐÁNH GIÁ CẤU HÌNH AN TOÀN"
    cell.font = font(15, True, C.WHITE)
    cell.fill = fill(C.NAVY)
    cell.alignment = align("center", "center")
    ws.row_dimensions[1].height = 34

    ws.merge_cells("B2:C2")
    sub = ws["B2"]
    sub.value = (f"{meta.get('Dự án / Khách hàng', '')} · {meta.get('Tiêu chuẩn áp dụng', '')} "
                 f"{meta.get('Phiên bản chuẩn', '')}").strip(" ·")
    sub.font = font(11, False, "FF44546A", italic=True)
    sub.alignment = align("center", "center")
    ws.row_dimensions[2].height = 22

    row = 4
    for _key, label in C.INFO_FIELDS:
        lc = ws.cell(row, 2, label)
        lc.font = font(10, True)
        lc.fill = fill("FFDEEAF6")
        lc.border = BORDER
        lc.alignment = align("left", "center")

        val = C.norm_space(meta.get(label, ""))
        vc = ws.cell(row, 3, val if val else None)
        vc.font = font(10)
        vc.border = BORDER
        vc.alignment = align("left", "center")
        if not val:
            vc.fill = fill(C.YELLOW)
        ws.row_dimensions[row].height = 20
        row += 1

    row += 1
    hdr = ws.cell(row, 2, "DANH MỤC SHEET TIÊU CHÍ")
    hdr.font = font(11, True, C.WHITE)
    hdr.fill = fill(C.NAVY_2)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
    hdr.alignment = align("center", "center")
    row += 1

    heads = ("Sheet", "Nội dung", "Số tiêu chí")
    for i, h in enumerate(heads):
        cell = ws.cell(row, 2 + i, h)
        cell.font = font(10, True, C.WHITE)
        cell.fill = fill(C.GRAY_HDR)
        cell.border = BORDER
        cell.alignment = align("center", "center")
    row += 1

    for tgt in targets:
        vals = (tgt["sheet"],
                f"{tgt.get('os', '')} · {tgt.get('role', '')} · {tgt.get('standard', '')}".strip(" ·"),
                len(tgt.get("items") or []))
        for i, v in enumerate(vals):
            cell = ws.cell(row, 2 + i, v)
            cell.font = font(10)
            cell.border = BORDER
            cell.alignment = align("left" if i < 2 else "center", "center")
        row += 1

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_checklist_sheet(ws, target: dict, items: list[dict], meta: dict) -> int:
    """Ghi 1 sheet tiêu chí. Trả về dòng cuối cùng có dữ liệu."""
    widths = {i: col[2] for i, col in enumerate(C.COLUMNS, 1)}
    for i, w in widths.items():
        ws.column_dimensions[get_column_letter(i)].width = w

    # --- khối tiêu đề 3 dòng
    last_col = len(C.COLUMNS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    t = ws.cell(1, 1, f"CHECKLIST ĐÁNH GIÁ CẤU HÌNH AN TOÀN — {target.get('os', '').upper()}")
    t.font = font(14, True, C.WHITE)
    t.fill = fill(C.NAVY)
    t.alignment = align("center", "center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    sub = ws.cell(2, 1, " · ".join(x for x in (
        target.get("standard", ""),
        f"{target.get('benchmark', '')} v{target.get('benchmark_version', '')}".strip(),
        f"Vai trò: {target.get('role')}" if target.get("role") else "",
        f"Cấp độ: {target.get('profile')}" if target.get("profile") else "",
    ) if x))
    sub.font = font(10, False, "FF44546A", italic=True)
    sub.alignment = align("center", "center")
    ws.row_dimensions[2].height = 20

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
    note = ws.cell(3, 1, "Ô vàng đậm = chưa có nguồn dữ liệu, auditor phải điền. "
                         "Ô vàng nhạt = cột phụ chưa có nguồn, cần rà. "
                         "Cột Phạm vi / Kết quả thực tế / Đánh giá / Bằng chứng / Ghi chú "
                         "để trắng cho auditor. Policy_Key / Tech_Key / Trạng thái Mapping ẩn.")
    note.font = font(9, False, "FF9C6500", italic=True)
    note.fill = fill(C.YELLOW_SOFT)
    note.alignment = align("left", "center")
    ws.row_dimensions[3].height = 18

    # --- header dòng 5
    for i, (key, header, _w, hidden, _halign) in enumerate(C.COLUMNS, 1):
        cell = ws.cell(C.HDR_ROW, i, header)
        cell.font = font(10, True, C.WHITE)
        cell.fill = fill(C.GRAY_HDR if hidden else C.NAVY_2)
        cell.alignment = align("center", "center")
        cell.border = BORDER
        if hidden:
            ws.column_dimensions[get_column_letter(i)].hidden = True
    ws.row_dimensions[C.HDR_ROW].height = 40

    # --- dữ liệu
    # Cột phụ chỉ tô vàng nhạt khi cả sheet CÓ ít nhất 1 giá trị (cột không áp
    # dụng cho bộ chuẩn này thì để trắng, tránh biến sheet thành biển vàng).
    soft_active = {k for k in C.SOFT_FIELDS
                   if any(not C.is_blank(it.get(k)) for it in items)}

    row = C.FIRST_DATA_ROW
    for it in items:
        for i, (key, _h, _w, _hid, halign) in enumerate(C.COLUMNS, 1):
            value = it.get(key)
            cell = ws.cell(row, i, value if value not in ("", None) else None)
            cell.font = font(9)
            cell.border = BORDER
            cell.alignment = align(halign, "center")
            if key == "code":
                cell.font = font(9, True, "FF1F3864")
            elif key == "title":
                cell.font = font(9, True, "FF000000")

        # C4: ô bắt buộc không có nguồn → vàng đậm
        for key in C.HARD_FIELDS:
            if C.is_blank(it.get(key)):
                ws.cell(row, C.COL_INDEX[key]).fill = fill(C.YELLOW)
        # Cột phụ: vàng nhạt, chỉ khi cột đó có dữ liệu ở dòng khác
        for key in C.SOFT_FIELDS:
            if key in soft_active and C.is_blank(it.get(key)):
                ws.cell(row, C.COL_INDEX[key]).fill = fill(C.YELLOW_SOFT)

        ws.row_dimensions[row].height = _row_height(it)
        row += 1

    last_row = row - 1

    # --- dropdown
    span = max(last_row + 50, last_row)
    dv_form = DataValidation(
        type="list", formula1='"' + ",".join(C.FORMS) + '"', allow_blank=False,
        showDropDown=False, errorTitle="Hình thức không hợp lệ",
        error="Chọn: " + ", ".join(C.FORMS))
    dv_form.add(f"{get_column_letter(C.COL_INDEX['form'])}{C.FIRST_DATA_ROW}:"
                f"{get_column_letter(C.COL_INDEX['form'])}{span}")
    ws.add_data_validation(dv_form)

    dv_risk = DataValidation(
        type="list", formula1='"' + ",".join(C.RISKS) + '"', allow_blank=True,
        showDropDown=False, errorTitle="Mức độ rủi ro không hợp lệ",
        error="Chọn: " + ", ".join(C.RISKS) + " (hoặc để trống + vàng)")
    dv_risk.add(f"{get_column_letter(C.COL_INDEX['risk'])}{C.FIRST_DATA_ROW}:"
                f"{get_column_letter(C.COL_INDEX['risk'])}{span}")
    ws.add_data_validation(dv_risk)

    dv_verdict = DataValidation(
        type="list", formula1='"' + ",".join(C.VERDICTS) + '"', allow_blank=True,
        showDropDown=False, errorTitle="Đánh giá không hợp lệ",
        error="Chọn: " + ", ".join(C.VERDICTS))
    dv_verdict.add(f"{get_column_letter(C.COL_INDEX['verdict'])}{C.FIRST_DATA_ROW}:"
                   f"{get_column_letter(C.COL_INDEX['verdict'])}{span}")
    ws.add_data_validation(dv_verdict)

    # --- khung nhìn / in
    ws.freeze_panes = f"C{C.FIRST_DATA_ROW}"
    ws.auto_filter.ref = f"A{C.HDR_ROW}:{get_column_letter(last_col)}{max(last_row, C.HDR_ROW)}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"1:{C.HDR_ROW}"
    return last_row


def _row_height(item: dict) -> float:
    """Ước lượng chiều cao theo nội dung dài nhất (giới hạn 18..120).

    Chỉ xét các cột văn bản dài (width ≥ 40) để 30 cột không đẩy mọi dòng lên 120.
    """
    longest = 0
    for key, _h, width, _hid, _al in C.COLUMNS:
        if width < 40:
            continue
        text = str(item.get(key) or "")
        if not text:
            continue
        per_line = max(10, int(width * 1.05))
        lines = sum(max(1, -(-len(seg) // per_line)) for seg in text.split("\n"))
        longest = max(longest, lines)
    return max(18.0, min(120.0, 12.0 * longest + 6))


def build_catalog_sheet(ws, targets: list[dict]) -> None:
    """Sheet tra cứu — header `CIS ID (gốc)` để toolkit KHÔNG nhận nhầm."""
    heads = ("STT", "Sheet", "CIS ID (gốc)", "Level", "Hình thức", "Nhóm",
             "Tiêu đề (EN)", "Policy_Key", "Đã có trong checklist?")
    widths = (5, 24, 13, 10, 11, 26, 66, 34, 20)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for i, h in enumerate(heads, 1):
        cell = ws.cell(1, i, h)
        cell.font = font(10, True, C.WHITE)
        cell.fill = fill(C.NAVY)
        cell.alignment = align("center", "center")
        cell.border = BORDER
    ws.row_dimensions[1].height = 30

    row = 2
    stt = 0
    for tgt in targets:
        used = {it.get("cis_id") for it in tgt.get("items") or [] if it.get("cis_id")}
        for raw in tgt.get("catalog_items") or tgt.get("items") or []:
            cid = C.norm_space(raw.get("cis_id"))
            if not cid:
                continue
            stt += 1
            vals = (stt, tgt["sheet"], cid, C.norm_space(raw.get("level")),
                    C.norm_space(raw.get("form")) or "Automated",
                    C.norm_space(raw.get("group")), C.norm_space(raw.get("title_en")),
                    C.norm_space(raw.get("policy_key")),
                    "Có" if cid in used else "Chưa")
            for i, v in enumerate(vals, 1):
                cell = ws.cell(row, i, v)
                cell.font = font(9)
                cell.border = BORDER
                cell.alignment = align("left" if i in (6, 7, 8) else "center", "center")
            if cid not in used:
                ws.cell(row, 9).fill = fill(C.YELLOW)
            row += 1

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{max(1, row - 1)}"
    ws.sheet_view.showGridLines = False


# ================================================================ main
def merge_extra_targets(catalog: dict, extra: list[dict]) -> list[str]:
    """Gộp target từ catalog phụ (vd. tiêu chí Manual bóc từ PDF) vào catalog chính.

    Cùng `sheet` ⇒ gộp theo `cis_id`: dòng đã có thì **giữ nguyên** (nguồn `.audit`
    đáng tin hơn), dòng thiếu thì append. Khác `sheet` ⇒ thêm target mới.
    """
    notes: list[str] = []
    by_sheet = {str(t.get("sheet", "")): t for t in catalog.get("targets") or []}
    for src in extra:
        for tgt in src.get("targets") or []:
            sheet = str(tgt.get("sheet", ""))
            if not sheet:
                continue
            base = by_sheet.get(sheet)
            if base is None:
                catalog["targets"].append(tgt)
                by_sheet[sheet] = tgt
                notes.append(f"{sheet}: thêm target mới ({len(tgt.get('items') or [])} tiêu chí)")
                continue
            have = {C.norm_space(i.get("cis_id")) for i in base.get("items") or []
                    if i.get("cis_id")}
            added = 0
            for item in tgt.get("items") or []:
                cid = C.norm_space(item.get("cis_id"))
                if cid and cid in have:
                    continue
                base.setdefault("items", []).append(item)
                if cid:
                    have.add(cid)
                added += 1
            if added:
                groups = list(dict.fromkeys(
                    [g for g in base.get("groups") or []]
                    + [i.get("group") for i in base["items"] if i.get("group")]))
                base["groups"] = groups
                notes.append(f"{sheet}: bù {added} tiêu chí từ {tgt.get('standard', '?')}")
    return notes


def build(catalog: dict, out: Path, meta: dict, only: list[str] | None,
          policy: dict | None, scope: str = "",
          exclude_groups: list[str] | None = None) -> dict:
    targets = catalog["targets"]
    if only:
        wanted = {x.lower() for x in only}
        targets = [t for t in targets if str(t.get("sheet", "")).lower() in wanted]
        if not targets:
            raise ValueError(f"không có target nào khớp --target {only}")

    wb = Workbook()
    ws_info = wb.active
    ws_info.title = C.INFO_SHEET

    used_names: set[str] = {C.INFO_SHEET}
    built: list[dict] = []
    warnings: list[str] = []
    exclude = {C.norm_key(g) for g in (exclude_groups or []) if C.norm_space(g)}

    for tgt in targets:
        sheet = C.clean_sheet_name(tgt.get("sheet") or "Checklist", used_names)
        tgt["sheet"] = sheet
        family = tgt.get("os_family") or C.detect_family(
            sheet, tgt.get("os", ""), tgt.get("benchmark", ""))
        tgt["os_family"] = family
        if family == "OTHER":
            warnings.append(f"{sheet}: không suy ra được họ HĐH — toolkit sẽ bỏ qua sheet này.")

        section_seq: dict[str, int] = {}
        items: list[dict] = []
        seen_codes: set[str] = set()
        dropped = 0
        for seq, raw in enumerate(tgt.get("items") or [], 1):
            item = normalise_item(raw, family, seq, section_seq)
            if exclude and C.norm_key(item["group"]) in exclude:
                dropped += 1
                continue
            if policy:
                item["customer_value"] = _apply_policy(item, policy) or item["customer_value"]
            if scope and not item["scope"]:
                item["scope"] = scope
            while item["code"] in seen_codes:
                section_seq["DUP"] = section_seq.get("DUP", 0) + 1
                item["code"] = C.make_code(family, "DUP", section_seq["DUP"])
            seen_codes.add(item["code"])
            items.append(item)

        if dropped:
            warnings.append(f"{sheet}: bỏ {dropped} tiêu chí thuộc nhóm out-of-scope")
        if not items:
            warnings.append(f"{sheet}: không có tiêu chí nào.")
            continue

        ws = wb.create_sheet(sheet)
        last = build_checklist_sheet(ws, tgt, items, meta)
        tgt["items"] = items
        tgt["last_row"] = last
        built.append(tgt)

    if not built:
        raise ValueError("không có sheet tiêu chí nào được tạo")

    # metadata
    info = dict(meta)
    if not info.get("Phiên bản chuẩn"):
        info["Phiên bản chuẩn"] = " · ".join(sorted({
            f"{t.get('benchmark', '')} v{t.get('benchmark_version', '')}".strip()
            for t in built if t.get("benchmark")}))
    if not info.get("Tiêu chuẩn áp dụng"):
        info["Tiêu chuẩn áp dụng"] = " · ".join(
            sorted({t.get("standard", "") for t in built if t.get("standard")}))
    if not info.get("Hệ điều hành / Thiết bị"):
        info["Hệ điều hành / Thiết bị"] = " · ".join(
            sorted({t.get("os", "") for t in built if t.get("os")}))
    if not info.get("Cấp độ áp dụng"):
        info["Cấp độ áp dụng"] = " · ".join(
            sorted({t.get("profile", "") for t in built if t.get("profile")}))
    if not info.get("Phạm vi đánh giá"):
        info["Phạm vi đánh giá"] = " · ".join(
            f"{t.get('os', '')} ({t.get('role', '')})".strip() if t.get("role")
            else str(t.get("os", "")) for t in built if t.get("os"))
    if not info.get("Ngày lập"):
        info["Ngày lập"] = datetime.now().strftime("%d/%m/%Y")
    if not info.get("Nguồn dữ liệu"):
        info["Nguồn dữ liệu"] = ", ".join(sorted({
            s.get("file", "") for t in built for s in t.get("sources", [])
            if s.get("file")}))
    build_info_sheet(ws_info, info, built)

    # sheet tra cứu
    for tgt in built:
        tgt.setdefault("catalog_items", tgt.get("items"))
    ws_cat = wb.create_sheet(C.CATALOG_SHEET)
    build_catalog_sheet(ws_cat, built)

    wb.calculation.fullCalcOnLoad = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    total = sum(len(t["items"]) for t in built)
    return {"path": str(out), "sheets": [t["sheet"] for t in built],
            "targets": built, "items": total, "warnings": warnings, "meta": info}


_POLICY_VERBS = (
    "ensure", "enforce", "configure", "set", "specify", "restrict", "limit",
    "enable", "disable", "prevent", "allow", "block", "turn on", "turn off",
)


def _policy_forms(text: str) -> list[str]:
    """Các dạng chuẩn hoá của 1 tiêu đề để so khớp ngưỡng CS KH.

    Bỏ tiền tố động từ (`Ensure`, `Configure`, `Set`…) và phần trong ngoặc kép
    để `Ensure 'Minimum password length' is set to …` khớp được với khoá
    `minimum password length`, nhưng KHÔNG khớp nhầm với
    `Relax minimum password length limits`.
    """
    out: list[str] = []
    k = C.norm_key(text)
    if k:
        out.append(k)
    for chunk in re.findall(r"['\"‘’“”]([^'\"‘’“”]{2,})['\"‘’“”]", str(text or "")):
        q = C.norm_key(chunk)
        if q:
            out.append(q)
    for base in list(out):
        for verb in _POLICY_VERBS:
            if base.startswith(verb + " "):
                out.append(base[len(verb) + 1:])
    return list(dict.fromkeys(out))


def _apply_policy(item: dict, policy: dict) -> str:
    """Tra ngưỡng CS KH: khớp tuyệt đối trên Policy_Key / tên thiết lập trong ngoặc kép."""
    if not policy:
        return ""
    table: dict[str, str] = {}
    for pat, text in policy.items():
        for form in _policy_forms(pat):
            table.setdefault(form, C.norm_space(text))
    if not table:
        return ""
    for key in ("policy_key", "title"):
        for form in _policy_forms(item.get(key, "")):
            if form in table:
                return table[form]
    return ""


def load_master_meta(master: Path) -> dict:
    """Đọc metadata từ Master.xlsx (không bắt buộc)."""
    if not master or not Path(master).exists():
        return {}
    from openpyxl import load_workbook

    wb = load_workbook(str(master), data_only=True, read_only=True)
    out: dict[str, str] = {}
    try:
        if "1. Thông tin khách hàng" not in wb.sheetnames:
            return {}
        ws = wb["1. Thông tin khách hàng"]
        mapping = {
            "tên khách hàng": "Dự án / Khách hàng",
            "hệ thống thông tin": "Hệ thống thông tin",
            "tiêu chuẩn": "Tiêu chuẩn áp dụng",
            "benchmark áp dụng": "Phiên bản chuẩn",
            "hạng mục thực hiện": "Phạm vi đánh giá",
            "nhân sự thực hiện": "Người lập",
        }
        for r in range(4, ws.max_row + 1):
            label = C.norm_space(ws.cell(r, 1).value).lower()
            val = C.norm_space(ws.cell(r, 2).value)
            key = mapping.get(label)
            if key and val:
                out[key] = val
    finally:
        wb.close()
    return out


def main(argv: list[str] | None = None) -> int:
    C.ensure_utf8()
    p = argparse.ArgumentParser(
        description="Sinh Checklist_<DuAn>.xlsx chuẩn 30 cột từ JSON catalog.",
        epilog=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--catalog", required=True, help="JSON catalog (extract_audit / extract_cis_pdf)")
    p.add_argument("--out", required=True, help="File .xlsx đầu ra")
    p.add_argument("--master", help="Master.xlsx để lấy metadata (tuỳ chọn)")
    p.add_argument("--project", default="", help="Dự án / Khách hàng")
    p.add_argument("--system", default="", help="Hệ thống thông tin")
    p.add_argument("--standard", default="", help="Tiêu chuẩn áp dụng")
    p.add_argument("--version", default="", help="Phiên bản chuẩn")
    p.add_argument("--profile", default="", help="Cấp độ áp dụng (L1 / L1+L2 / Cấp độ 3)")
    p.add_argument("--date", default="", help="Ngày lập DD/MM/YYYY")
    p.add_argument("--author", default="", help="Người lập")
    p.add_argument("--reviewer", default="", help="Người soát xét")
    p.add_argument("--set", action="append", default=[], metavar="LABEL=VALUE",
                   help="Ghi đè 1 trường metadata (lặp lại được)")
    p.add_argument("--target", action="append", default=[], metavar="SHEET",
                   help="Chỉ build các sheet này (lặp lại được)")
    p.add_argument("--merge-catalog", action="append", default=[], metavar="JSON",
                   help="Catalog phụ cần gộp (vd. tiêu chí Manual bóc từ PDF); lặp lại được")
    p.add_argument("--customer-policy", metavar="JSON",
                   help='{"password history": "Ngưỡng KH: 12"} → cột Giá trị theo CS KH')
    p.add_argument("--scope", default="", metavar="TEXT",
                   help="Điền cột Phạm vi cho mọi dòng (vd. 'DMZ', 'LAN', 'Máy chủ Core')")
    p.add_argument("--exclude-group", action="append", default=[], metavar="TÊN",
                   help="Loại bỏ tiêu chí thuộc nhóm out-of-scope (lặp lại được)")
    args = p.parse_args(argv)

    cat_path = Path(args.catalog)
    if not cat_path.exists():
        C.err(f"không thấy catalog: {cat_path}")
        return 2
    try:
        catalog = C.load_catalog(cat_path)
    except Exception as exc:
        C.err(str(exc))
        return 3

    meta = load_master_meta(Path(args.master)) if args.master else {}
    overrides = {
        "Dự án / Khách hàng": args.project,
        "Hệ thống thông tin": args.system,
        "Tiêu chuẩn áp dụng": args.standard,
        "Phiên bản chuẩn": args.version,
        "Cấp độ áp dụng": args.profile,
        "Ngày lập": args.date,
        "Người lập": args.author,
        "Người soát xét": args.reviewer,
    }
    for pair in args.set:
        if "=" not in pair:
            C.warn(f"--set {pair!r} thiếu '=' — bỏ qua")
            continue
        k, v = pair.split("=", 1)
        overrides[k.strip()] = v.strip()
    for k, v in overrides.items():
        if v:
            meta[k] = v

    policy = {}
    if args.customer_policy:
        try:
            policy = C.read_json(args.customer_policy)
        except Exception as exc:
            C.err(f"không đọc được --customer-policy: {exc}")
            return 3

    for extra_path in args.merge_catalog:
        try:
            extra = C.load_catalog(Path(extra_path))
        except Exception as exc:
            C.err(f"không đọc được --merge-catalog {extra_path}: {exc}")
            return 3
        for note in merge_extra_targets(catalog, [extra]):
            C.say(f"  gộp: {note}")

    out = Path(args.out)
    try:
        result = build(catalog, out, meta, args.target, policy, args.scope,
                       args.exclude_group)
    except Exception as exc:
        C.err(f"build thất bại: {exc}")
        return 4

    C.hr("ĐÃ SINH CHECKLIST")
    C.say(f"  File    : {result['path']}")
    C.say(f"  Sheet   : {len(result['sheets'])} → {', '.join(result['sheets'])}")
    C.say(f"  Tiêu chí: {result['items']}")
    for tgt in result["targets"]:
        auto = sum(1 for i in tgt["items"] if i["form"] == "Automated")
        C.say(f"    · {tgt['sheet']:<30} {len(tgt['items']):>4} "
              f"(Auto {auto} · Manual {len(tgt['items']) - auto}) "
              f"họ {tgt['os_family']}")
    for w in result["warnings"]:
        C.warn(w)
    C.ok(f"xong: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
