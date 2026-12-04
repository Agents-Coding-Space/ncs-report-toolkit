#!/usr/bin/env python3
"""Kiểm định chất lượng `Checklist_<DuAn>.xlsx` trước khi bàn giao.

Chạy 5 quy tắc cấm + 6 kiểm tra bổ sung + đối chiếu khả năng đọc của
`ncs-report-toolkit` (nếu trỏ `--toolkit`).

Mã thoát: 0 = PASS (0 FAIL), 1 = có FAIL, 2 = không đọc được file.

Ví dụ
-----
    python scripts/validate_checklist.py Outputs/DuAn/Checklist_DuAn.xlsx

    # kèm đối chiếu toolkit thật
    python scripts/validate_checklist.py Outputs/DuAn/Checklist_DuAn.xlsx \
        --toolkit F:/WORK/NCS_Bao_Cao/Template/scripts

    # xuất báo cáo JSON cho CI
    python scripts/validate_checklist.py Checklist.xlsx --json report.json --strict
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

import _common as C

try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except ImportError as exc:  # pragma: no cover
    raise SystemExit("cần openpyxl: pip install openpyxl") from exc

SEV_FAIL, SEV_WARN, SEV_INFO = "FAIL", "WARN", "INFO"


class Report:
    def __init__(self) -> None:
        self.rows: list[dict] = []

    def add(self, sev: str, rule: str, sheet: str, detail: str, cell: str = "") -> None:
        self.rows.append({"severity": sev, "rule": rule, "sheet": sheet,
                          "cell": cell, "detail": detail})

    def count(self, sev: str) -> int:
        return sum(1 for r in self.rows if r["severity"] == sev)

    @property
    def failed(self) -> bool:
        return self.count(SEV_FAIL) > 0


# ================================================================ đọc workbook
def find_checklist_sheets(wb) -> list[tuple[str, object, int, dict]]:
    """Tìm mọi sheet có header chứa `Mã kiểm tra` hoặc `CIS ID` (như toolkit)."""
    out = []
    for name in wb.sheetnames:
        if name == C.INFO_SHEET:
            continue
        ws = wb[name]
        for r in range(1, min(ws.max_row or 1, 30) + 1):
            vals = {C.norm_space(ws.cell(r, c).value): c
                    for c in range(1, (ws.max_column or 1) + 1)}
            if "Mã kiểm tra" in vals or "CIS ID" in vals:
                out.append((name, ws, r, vals))
                break
    return out


def read_rows(ws, hdr_row: int, cols: dict) -> list[dict]:
    rows = []
    for r in range(hdr_row + 1, (ws.max_row or 0) + 1):
        rec = {"_row": r}
        for key, header in ((k, h) for k, h in zip(C.COL_KEYS, C.COL_HEADERS)):
            col = cols.get(header)
            rec[key] = ws.cell(r, col).value if col else None
        if any(not C.is_blank(rec[k]) for k in ("code", "cis_id", "title")):
            rows.append(rec)
    return rows


# ================================================================ 5 quy tắc cấm
def check_c1_merged(ws, hdr_row: int, sheet: str, rep: Report) -> None:
    for rng in ws.merged_cells.ranges:
        if rng.max_row > hdr_row:
            rep.add(SEV_FAIL, "C1-merge", sheet,
                    f"vùng dữ liệu bị merge {rng.coord} (dòng > {hdr_row})", rng.coord)


def check_c2_group(rows: list[dict], sheet: str, rep: Report) -> None:
    variants: dict[str, set[str]] = {}
    for rec in rows:
        raw = rec.get("group")
        text = C.norm_space(raw)
        if not text:
            rep.add(SEV_FAIL, "C2-group-empty", sheet,
                    f"dòng {rec['_row']}: cột Nhóm rỗng",
                    f"{get_column_letter(C.COL_INDEX['group'])}{rec['_row']}")
            continue
        if text != str(raw):
            rep.add(SEV_WARN, "C2-group-space", sheet,
                    f"dòng {rec['_row']}: Nhóm có khoảng trắng thừa {raw!r}",
                    f"{get_column_letter(C.COL_INDEX['group'])}{rec['_row']}")
        variants.setdefault(C.norm_key(text), set()).add(text)
    for _key, seen in variants.items():
        if len(seen) > 1:
            rep.add(SEV_FAIL, "C2-group-variant", sheet,
                    f"cùng nhóm nhưng khác chính tả: {sorted(seen)}")


def check_c3_duplicate(rows: list[dict], sheet: str, rep: Report) -> None:
    counter = Counter(C.norm_space(r.get("code")) for r in rows if not C.is_blank(r.get("code")))
    for code, n in counter.items():
        if n > 1:
            rep.add(SEV_FAIL, "C3-dup-code", sheet, f"mã {code!r} xuất hiện {n} lần")


def check_c4_c5_missing(ws, rows: list[dict], sheet: str, rep: Report) -> None:
    """C4: ô trống phải vàng. C5: ô trống không được chứa placeholder cấm."""
    for key, header in (("cis_id", "CIS ID"), ("risk", "Mức độ rủi ro")):
        col = C.COL_INDEX[key]
        # Sheet không dùng CIS ID (vd. TCVN/STIG) ⇒ 1 thông báo thay vì N dòng nhiễu
        all_blank = key == "cis_id" and all(C.is_blank(r.get("cis_id")) for r in rows)
        for rec in rows:
            cell = ws.cell(rec["_row"], col)
            value = rec.get(key)
            if C.is_blank(value):
                color = (cell.fill.fgColor.rgb or "") if cell.fill and cell.fill.fgColor else ""
                if str(color).upper() not in (C.YELLOW, C.YELLOW_SOFT):
                    rep.add(SEV_FAIL, f"C4-{key}-not-yellow", sheet,
                            f"dòng {rec['_row']}: {header} trống nhưng KHÔNG tô vàng "
                            f"(fill={color or 'none'})", cell.coordinate)
                if not all_blank:
                    rep.add(SEV_INFO, f"C4-{key}-blank", sheet,
                            f"dòng {rec['_row']}: {header} trống — auditor phải điền",
                            cell.coordinate)
            elif C.is_forbidden(value):
                rep.add(SEV_FAIL, f"C5-{key}-placeholder", sheet,
                        f"dòng {rec['_row']}: {header} = {value!r} (placeholder bị cấm)",
                        cell.coordinate)
            elif key == "cis_id":
                bad = [t for t in C.split_cis_ids(value) if not C.CIS_ID_FULL.match(t)]
                raw = [t for t in str(value).replace("\n", ";").replace(",", ";").split(";")
                       if t.strip()]
                if not bad and len(C.split_cis_ids(value)) != len(raw):
                    bad = [t.strip() for t in raw]
                if bad:
                    rep.add(SEV_WARN, "C4-cis-id-format", sheet,
                            f"dòng {rec['_row']}: CIS ID = {value!r} — token không khớp "
                            f"\\d+(\\.\\d+)+: {bad[:3]}", cell.coordinate)
        if all_blank:
            rep.add(SEV_INFO, "C4-cis_id-none", sheet,
                    f"cả {len(rows)} dòng không có CIS ID (chuẩn không dùng CIS ID) — "
                    f"đã tô vàng, auditor điền nếu có nguồn")


# ================================================================ kiểm tra bổ sung
def check_header(sheet: str, cols: dict, sheet_type: str, rep: Report) -> None:
    if sheet_type == "catalog":
        return
    missing = [h for h in C.REQUIRED_HEADERS if h not in cols]
    if missing:
        rep.add(SEV_FAIL, "H-header", sheet, f"thiếu header bắt buộc: {missing}")
    extra = [h for h in cols if h and h not in C.COL_HEADERS]
    if extra:
        rep.add(SEV_WARN, "H-extra", sheet, f"cột ngoài schema: {extra}")


def check_code_format(rows: list[dict], sheet: str, rep: Report) -> None:
    for rec in rows:
        code = C.norm_space(rec.get("code"))
        if not code:
            rep.add(SEV_FAIL, "V-code-empty", sheet,
                    f"dòng {rec['_row']}: Mã kiểm tra rỗng → toolkit bỏ qua dòng",
                    f"{get_column_letter(C.COL_INDEX['code'])}{rec['_row']}")
        elif not C.valid_code(code):
            rep.add(SEV_FAIL, "V-code-format", sheet,
                    f"dòng {rec['_row']}: mã {code!r} không khớp CODE_RE "
                    f"^[A-Z]{{2,6}}-[A-Z0-9]+-\\d+$ → toolkit bỏ qua",
                    f"{get_column_letter(C.COL_INDEX['code'])}{rec['_row']}")


def check_form_risk(rows: list[dict], sheet: str, rep: Report) -> None:
    for rec in rows:
        form = C.norm_space(rec.get("form"))
        if form not in C.FORMS:
            rep.add(SEV_FAIL, "V-form", sheet,
                    f"dòng {rec['_row']}: Hình thức = {form!r} (chỉ nhận {C.FORMS})",
                    f"{get_column_letter(C.COL_INDEX['form'])}{rec['_row']}")
        risk = C.norm_space(rec.get("risk"))
        if risk and risk not in C.RISKS:
            rep.add(SEV_FAIL, "V-risk", sheet,
                    f"dòng {rec['_row']}: Mức độ rủi ro = {risk!r} (chỉ nhận {C.RISKS})",
                    f"{get_column_letter(C.COL_INDEX['risk'])}{rec['_row']}")


def check_keys(rows: list[dict], sheet: str, rep: Report) -> None:
    for rec in rows:
        if C.is_blank(rec.get("policy_key")):
            rep.add(SEV_WARN, "K-policy", sheet,
                    f"dòng {rec['_row']}: Policy_Key rỗng → cis_map rơi xuống fuzzy",
                    f"{get_column_letter(C.COL_INDEX['policy_key'])}{rec['_row']}")
        if C.is_blank(rec.get("tech_key")):
            rep.add(SEV_WARN, "K-tech", sheet,
                    f"dòng {rec['_row']}: Tech_Key rỗng → giảm độ chính xác map",
                    f"{get_column_letter(C.COL_INDEX['tech_key'])}{rec['_row']}")


def check_auditor_blank(ws, rows: list[dict], sheet: str, rep: Report) -> None:
    """Cột của auditor phải để trắng + KHÔNG tô vàng (tránh hiểu nhầm là thiếu nguồn)."""
    for rec in rows:
        for key in C.AUDITOR_FIELDS:
            cell = ws.cell(rec["_row"], C.COL_INDEX[key])
            color = (cell.fill.fgColor.rgb or "") if cell.fill and cell.fill.fgColor else ""
            if str(color).upper() in (C.YELLOW, C.YELLOW_SOFT):
                rep.add(SEV_FAIL, "A-yellow", sheet,
                        f"dòng {rec['_row']}: cột {key!r} của auditor bị tô vàng "
                        f"(gây hiểu nhầm thiếu nguồn)", cell.coordinate)


def check_verdict(rows: list[dict], sheet: str, rep: Report) -> None:
    for rec in rows:
        val = C.norm_space(rec.get("verdict"))
        if val and val not in C.VERDICTS:
            rep.add(SEV_WARN, "V-verdict", sheet,
                    f"dòng {rec['_row']}: Đánh giá = {val!r} (chuẩn: {C.VERDICTS})",
                    f"{get_column_letter(C.COL_INDEX['verdict'])}{rec['_row']}")


def check_dropdowns(ws, sheet: str, rep: Report) -> None:
    """Kiểm tra dropdown tồn tại đúng cột (theo COL_INDEX, không theo chữ cái cứng)."""
    want = {
        "form": (C.COL_INDEX["form"], "Automated"),
        "risk": (C.COL_INDEX["risk"], "Nghiêm trọng"),
        "verdict": (C.COL_INDEX["verdict"], "Không đạt"),
    }
    found = {k: False for k in want}
    for dv in ws.data_validations.dataValidation:
        rng = str(dv.sqref)
        formula = str(dv.formula1 or "")
        for key, (col, token) in want.items():
            letter = get_column_letter(col)
            if re.search(rf"(^|[,\s]){letter}\d", rng) or token in formula:
                found[key] = True
    for key, label in (("form", "Hình thức"), ("risk", "Mức độ rủi ro"),
                       ("verdict", "Đánh giá")):
        if not found[key]:
            rep.add(SEV_WARN, "D-dropdown", sheet, f"thiếu dropdown {label}")


def check_family(sheet: str, ws, hdr_row: int, rep: Report) -> str:
    title_parts = []
    for r in range(1, hdr_row):
        for c in range(1, min(ws.max_column or 1, 10) + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip():
                title_parts.append(v.strip())
    fam = C.detect_family(sheet, " ".join(title_parts))
    if fam == "OTHER":
        rep.add(SEV_FAIL, "F-family", sheet,
                f"không suy ra được họ HĐH từ tên sheet {sheet!r} → toolkit rơi vào OTHER")
    return fam


def check_info_sheet(wb, rep: Report) -> dict:
    if C.INFO_SHEET not in wb.sheetnames:
        rep.add(SEV_FAIL, "I-missing", C.INFO_SHEET, "thiếu sheet 'Thông tin chung'")
        return {}
    ws = wb[C.INFO_SHEET]
    meta = {}
    for r in range(1, (ws.max_row or 0) + 1):
        k = C.norm_space(ws.cell(r, 2).value)
        v = C.norm_space(ws.cell(r, 3).value)
        if k and v:
            meta[k] = v
    for _key, label in C.INFO_FIELDS[:8]:
        if label not in meta:
            sev = SEV_FAIL if label in ("Tiêu chuẩn áp dụng", "Phiên bản chuẩn") else SEV_WARN
            rep.add(sev, "I-field", C.INFO_SHEET, f"thiếu trường {label!r} (cột B/C)")
    if "Phiên bản chuẩn" not in meta:
        rep.add(SEV_WARN, "I-learn", C.INFO_SHEET,
                "thiếu 'Phiên bản chuẩn' → map_cis_checklist.py --learn không có khoá cache")
    return meta


# ================================================================ toolkit
def check_toolkit(path: Path, toolkit: Path, rep: Report) -> dict:
    """Đối chiếu thật với src/checklist.py của ncs-report-toolkit."""
    result = {"toolkit": str(toolkit), "loaded": False, "families": {}, "sheets": {}}
    if not (toolkit / "src" / "checklist.py").exists():
        rep.add(SEV_WARN, "T-toolkit", "-", f"không thấy {toolkit}/src/checklist.py")
        return result
    sys.path.insert(0, str(toolkit))
    try:
        from src import checklist as ck_mod  # type: ignore
    except Exception as exc:
        rep.add(SEV_WARN, "T-import", "-", f"không import được toolkit: {exc}")
        return result
    try:
        ck = ck_mod.load(str(path))
    except Exception as exc:
        rep.add(SEV_FAIL, "T-load", "-", f"toolkit KHÔNG đọc được file: {exc}")
        return result

    result["loaded"] = True
    result["sheets"] = dict(ck.sheets)
    for fam in ck.families():
        crits = ck.criteria(fam)
        result["families"][fam] = {
            "criteria": len(crits),
            "groups": len(ck.group_order(fam)),
            "codes": len({c.code for c in crits if c.code}),
        }
        if not crits:
            rep.add(SEV_FAIL, "T-empty", fam, f"toolkit nạp họ {fam} nhưng 0 tiêu chí")
    if not result["families"]:
        rep.add(SEV_FAIL, "T-nodata", "-",
                "toolkit không nạp được tiêu chí nào (kiểm tra header/CODE_RE)")
    for sheet in result["sheets"]:
        if sheet == C.CATALOG_SHEET:
            rep.add(SEV_FAIL, "T-catalog", sheet,
                    "toolkit nhận nhầm sheet _CIS_Catalog là checklist")
    return result


# ================================================================ main
def validate(path: Path, toolkit: Path | None) -> tuple[Report, dict]:
    rep = Report()
    wb = load_workbook(str(path), data_only=False)
    stats: dict = {"file": str(path), "sheets": OrderedDict(), "total": 0,
                   "automated": 0, "manual": 0, "yellow": 0}

    meta = check_info_sheet(wb, rep)
    stats["meta"] = meta

    found = find_checklist_sheets(wb)
    if not found:
        rep.add(SEV_FAIL, "S-no-sheet", "-",
                "không có sheet nào chứa header 'Mã kiểm tra'/'CIS ID'")

    for name, ws, hdr_row, cols in found:
        is_catalog = name == C.CATALOG_SHEET
        sheet_type = "catalog" if is_catalog else "checklist"
        check_header(name, cols, sheet_type, rep)
        if is_catalog:
            stats["sheets"][name] = {"type": "catalog", "rows": 0}
            continue

        fam = check_family(name, ws, hdr_row, rep)
        rows = read_rows(ws, hdr_row, cols)
        check_c1_merged(ws, hdr_row, name, rep)
        check_c2_group(rows, name, rep)
        check_c3_duplicate(rows, name, rep)
        check_c4_c5_missing(ws, rows, name, rep)
        check_code_format(rows, name, rep)
        check_form_risk(rows, name, rep)
        check_keys(rows, name, rep)
        check_auditor_blank(ws, rows, name, rep)
        check_verdict(rows, name, rep)
        check_dropdowns(ws, name, rep)

        auto = sum(1 for r in rows if C.norm_space(r.get("form")).lower().startswith("auto"))
        manual = sum(1 for r in rows if C.norm_space(r.get("form")).lower().startswith("man"))
        groups = list(OrderedDict.fromkeys(
            C.norm_space(r.get("group")) for r in rows if C.norm_space(r.get("group"))))
        yellow = 0
        for r in rows:
            for key in ("cis_id", "risk", "criteria", "method", "recommend"):
                cell = ws.cell(r["_row"], C.COL_INDEX[key])
                color = (cell.fill.fgColor.rgb or "") if cell.fill and cell.fill.fgColor else ""
                if str(color).upper() == C.YELLOW:
                    yellow += 1
                    break

        stats["sheets"][name] = {
            "type": "checklist", "family": fam, "rows": len(rows),
            "automated": auto, "manual": manual, "groups": len(groups),
            "group_names": groups, "rows_with_yellow": yellow,
            "hdr_row": hdr_row, "last_row": rows[-1]["_row"] if rows else hdr_row,
        }
        stats["total"] += len(rows)
        stats["automated"] += auto
        stats["manual"] += manual
        stats["yellow"] += yellow

        if not rows:
            rep.add(SEV_FAIL, "S-empty", name, "sheet không có dòng dữ liệu")
        if not groups:
            rep.add(SEV_FAIL, "S-group", name, "không có nhóm nào")

    wb.close()

    if toolkit:
        stats["toolkit"] = check_toolkit(path, toolkit, rep)

    return rep, stats


def print_report(rep: Report, stats: dict) -> None:
    C.hr("KIỂM ĐỊNH CHECKLIST")
    C.say(f"File: {stats['file']}")
    meta = stats.get("meta") or {}
    for label in ("Dự án / Khách hàng", "Tiêu chuẩn áp dụng", "Phiên bản chuẩn",
                  "Cấp độ áp dụng", "Ngày lập"):
        if meta.get(label):
            C.say(f"  {label:<22}: {meta[label]}")

    C.hr("Sheet tiêu chí")
    for name, info in stats["sheets"].items():
        if info.get("type") == "catalog":
            C.say(f"  {name:<30} (tra cứu — không tính điểm)")
            continue
        C.say(f"  {name:<30} {info['rows']:>4} tiêu chí · {info['groups']} nhóm · "
              f"họ {info['family']} · Auto {info['automated']} / Manual {info['manual']}")
        C.say(f"  {'':<30} dòng cần auditor rà (có ô vàng): {info['rows_with_yellow']}")

    C.say(f"\n  TỔNG: {stats['total']} tiêu chí · Automated {stats['automated']} "
          f"· Manual {stats['manual']} · dòng có ô vàng {stats['yellow']}")

    tk = stats.get("toolkit")
    if tk:
        C.hr("Đối chiếu ncs-report-toolkit")
        if tk.get("loaded"):
            C.ok("toolkit đọc file thành công")
            for fam, info in tk["families"].items():
                C.say(f"  họ {fam:<6} {info['criteria']:>4} tiêu chí · "
                      f"{info['groups']} nhóm · {info['codes']} mã")
            C.say(f"  sheet → họ: {tk['sheets']}")
        else:
            C.err("toolkit KHÔNG đọc được file")

    C.hr("Kết quả")
    fails = [r for r in rep.rows if r["severity"] == SEV_FAIL]
    warns = [r for r in rep.rows if r["severity"] == SEV_WARN]
    infos = [r for r in rep.rows if r["severity"] == SEV_INFO]

    def dump(items, limit=25):
        for r in items[:limit]:
            where = f"{r['sheet']}!{r['cell']}" if r["cell"] else r["sheet"]
            C.say(f"  [{r['rule']}] {where}: {r['detail']}")
        if len(items) > limit:
            C.say(f"  … và {len(items) - limit} mục nữa")

    if fails:
        C.say(f"\nFAIL ({len(fails)}) — phải sửa trước khi bàn giao:")
        dump(fails)
    if warns:
        C.say(f"\nWARN ({len(warns)}) — nên sửa:")
        dump(warns, 15)
    if infos:
        C.say(f"\nINFO ({len(infos)}) — ô cần auditor xác nhận:")
        dump(infos, 10)

    C.hr()
    if fails:
        C.err(f"{len(fails)} FAIL · {len(warns)} WARN → CHƯA bàn giao được")
    else:
        C.ok(f"0 FAIL · {len(warns)} WARN · {len(infos)} ô cần auditor xác nhận → PASS")


def main(argv: list[str] | None = None) -> int:
    C.ensure_utf8()
    p = argparse.ArgumentParser(
        description="Kiểm định Checklist.xlsx theo 5 quy tắc cấm + tương thích toolkit.",
        epilog=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("checklist", help="File Checklist_<DuAn>.xlsx")
    p.add_argument("--toolkit", metavar="DIR",
                   help="Thư mục gốc ncs-report-toolkit (chứa src/checklist.py)")
    p.add_argument("--json", metavar="PATH", help="Xuất báo cáo JSON")
    p.add_argument("--strict", action="store_true", help="Coi WARN là FAIL")
    args = p.parse_args(argv)

    path = Path(args.checklist)
    if not path.exists():
        C.err(f"không thấy file: {path}")
        return 2
    try:
        rep, stats = validate(path, Path(args.toolkit) if args.toolkit else None)
    except Exception as exc:
        C.err(f"không đọc được workbook: {exc}")
        return 2

    print_report(rep, stats)

    if args.json:
        payload = {"generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                   "file": str(path), "stats": stats, "findings": rep.rows,
                   "summary": {sev: rep.count(sev) for sev in (SEV_FAIL, SEV_WARN, SEV_INFO)},
                   "result": "FAIL" if rep.failed else "PASS"}
        out = Path(args.json)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        C.ok(f"JSON: {out}")

    if rep.failed:
        return 1
    if args.strict and rep.count(SEV_WARN):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
