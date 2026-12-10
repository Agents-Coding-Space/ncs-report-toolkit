"""Tests riêng cho tính năng v2.0.1 — chạy trực tiếp như các file test còn lại (offline).

    python tests/test_v201_features.py

Bao phủ:
  1. `merge-audit`: gộp 2 file Audit lẻ đã sửa tay (đổi Kết quả, thêm Ghi chú,
     thêm tiêu chí mới) thành `<DuAn>_Audit.xlsx` giữ nguyên 100% nội dung;
     Summary dùng COUNTIFS; `report` đọc mượt từ file gộp; `--archive-legacy`.
  2. Chuẩn hoá `Phiên bản` (`v1.0`) & `Ngày phát hành` (`MM/YYYY`) ở Master
     (ô trống điền mặc định, ô số/date chuẩn hoá, giá trị người dùng giữ nguyên).
  3. `parse --out DIR` (kèm `--audit-only`), `unmask --force`, `status --dir`.
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path

from docx import Document
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

PY = sys.executable
FIX = ROOT / "tests" / "fixtures"
MASTER_TPL = ROOT / "Assets" / "Master.xlsx"
_UNSET = object()


def run_ncs(ws_root: Path, *args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["NCS_ROOT"] = str(ws_root)
    return subprocess.run(
        [PY, "ncs.py", *args],
        cwd=str(ROOT),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def _out_of(p: subprocess.CompletedProcess) -> str:
    return f"rc={p.returncode}\nSTDOUT:\n{p.stdout}\nSTDERR:\n{p.stderr}"


def _prepare_master(dst: Path, *, version=_UNSET, issued=_UNSET) -> None:
    shutil.copy2(MASTER_TPL, dst)
    wb = load_workbook(dst)
    ws1 = wb["2. Thông tin chung"]
    ws1["B4"] = "Tập đoàn Alpha"
    ws1["B5"] = "Hệ thống Core Demo"
    ws1["B6"] = "HD-2026/ALPHA-01"
    ws1["B7"] = "Nguyễn Văn An"
    if version is not _UNSET:
        ws1["B24"] = version
    if issued is not _UNSET:
        ws1["B25"] = issued
    ws2 = wb["3. Danh mục tài sản"]
    ws2["B7"] = "SRV-LNX01"
    ws2["C7"] = "10.0.0.1"
    ws2["K7"] = "DMZ"
    ws2["B8"] = "SRV-WIN02"
    ws2["C8"] = "10.0.0.2"
    ws2["K8"] = "LAN"
    wb.save(dst)
    wb.close()


def _setup_project(ws: Path, name: str) -> Path:
    p = run_ncs(ws, "init", name)
    assert p.returncode == 0, _out_of(p)
    # init tự gắn tiền tố số (vd `1.MERGEDEMO`); resolve theo phần sau dấu chấm.
    proj_root = ws / "projects"
    cands = sorted(
        (d for d in proj_root.iterdir()
         if d.is_dir() and (d.name == name or d.name.endswith(f".{name}"))),
        key=lambda d: d.name.casefold(),
    )
    root = cands[0] if cands else proj_root / name
    shutil.copy2(FIX / "fixture_small.nessus", root / "input" / "scan.nessus")
    _prepare_master(root / "input" / f"Master_{name}.xlsx")
    return root


def _info_values(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=True)
    try:
        ws = wb["2. Thông tin chung"]
        out: dict[str, object] = {}
        for r in range(1, ws.max_row + 1):
            label = str(ws.cell(r, 1).value or "").strip().lower()
            if label in ("phiên bản", "ngày phát hành"):
                out[label] = ws.cell(r, 2).value
        return out
    finally:
        wb.close()


# ---------------------------------------------------------------- merge-audit
def _make_legacy_audit(root: Path, *, hostname: str, ip: str, os_name: str,
                       os_family: str, edited_code: str, custom_code: str,
                       custom_result: str) -> Path:
    from src import build_audit, checklist as ck_mod, nessus as nes_mod

    ck = ck_mod.load(ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx")
    crits = ck.criteria(os_family)[:2]
    assert crits, f"checklist gốc thiếu tiêu chí {os_family}"
    host = nes_mod.Host(
        ip=ip, hostname=hostname, os=os_name, os_family=os_family,
        benchmark_name="CIS Benchmark", mac="AA:BB:CC:DD:EE:FF",
        audits=[
            nes_mod.Audit(code=c.code, check_name=c.title, result="FAILED",
                          actual_value=f"Evidence gốc {hostname} {c.code}",
                          host_ip=ip)
            for c in crits
        ],
    )
    folder = root / "work" / "xlsx" / f"{hostname}-{ip}"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{hostname}-{ip}_Audit.xlsx"
    build_audit.build(
        {"project": root.name, "date": "10/12/2026", "hosts": [host],
         "checklist": ck, "meta": {}, "note": ""},
        path, unified=False,
    )

    wb = load_workbook(path)
    ws = wb["Checklist"]
    hdr = {str(ws.cell(6, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    assert hdr.get("Mã kiểm tra") and hdr.get("Kết quả")
    edited_row = None
    last_row = 6
    for rr in range(7, ws.max_row + 1):
        code = str(ws.cell(rr, hdr["Mã kiểm tra"]).value or "").strip()
        if code:
            last_row = rr
        if code == edited_code and edited_row is None:
            edited_row = rr
    assert edited_row is not None, f"không tìm thấy dòng {edited_code} trong {path.name}"

    ws.cell(edited_row, hdr["Kết quả"], "Đạt")
    ws.cell(edited_row, hdr["Bằng chứng"], f"Bằng chứng đã sửa tay cho {hostname}")
    ws.cell(edited_row, hdr["Ghi chú"], "Ghi chú sửa tay merge-audit")
    ws.cell(edited_row, hdr["Khuyến nghị khắc phục"], "Khuyến nghị sửa tay merge-audit")
    ws.cell(edited_row, hdr["Mức độ rủi ro"], "Thấp")
    ws.cell(edited_row, hdr["Tham chiếu"], "Tham chiếu sửa tay")
    ws.cell(edited_row, hdr["Số sub-control"], 7)
    ws.cell(edited_row, hdr["CIS ID"], "9.9.9")
    ws.cell(edited_row, hdr["Hình thức"], "Manual")

    nr = last_row + 1
    new_vals = {
        "STT": int(ws.cell(last_row, hdr["STT"]).value or last_row - 6) + 1,
        "Mã kiểm tra": custom_code,
        "Nhóm": "Nhóm tự thêm merge-audit",
        "Hạng mục kiểm tra": f"Tiêu chí tự thêm cho {hostname}",
        "Mức độ rủi ro": "Trung bình",
        "Tiêu chí đạt (khuyến nghị)": "Đạt yêu cầu tự thêm",
        "Cách thức đánh giá": "Kiểm tra thủ công merge-audit",
        "Kết quả": custom_result,
        "Bằng chứng": "Bằng chứng tiêu chí tự thêm",
        "Ghi chú": "Dòng tự thêm tay",
        "Khuyến nghị khắc phục": "Khắc phục tiêu chí tự thêm",
        "Tham chiếu": "Ref tự thêm",
        "Số sub-control": 2,
        "CIS ID": "8.8.8",
        "Hình thức": "Manual",
    }
    for name, val in new_vals.items():
        ws.cell(nr, hdr[name], val)
    wb.save(path)
    wb.close()
    return path


def test_merge_audit_preserves_manual_edits_and_report_reads_merged(tmp_path):
    from src import audit_read, checklist as ck_mod

    ws = tmp_path / "ws"
    root = _setup_project(ws, "MERGEDEMO")

    p_parse = run_ncs(ws, "parse", "MERGEDEMO", "--force")
    assert p_parse.returncode == 0, _out_of(p_parse)
    work_dir = root / "work"
    unified_before = work_dir / "xlsx" / f"{root.name}_Audit.xlsx"
    assert unified_before.is_file()

    ck = ck_mod.load(ROOT / "Assets" / "Checklist_Danh_gia_Goc.xlsx")
    lnx_code = ck.criteria("LNX")[0].code
    win_code = ck.criteria("WIN")[0].code
    legacy1 = _make_legacy_audit(
        root, hostname="fixture-lnx-01", ip="10.0.0.1", os_name="Ubuntu 22.04",
        os_family="LNX", edited_code=lnx_code,
        custom_code="LNX-CUSTOM-99", custom_result="Đạt",
    )
    legacy2 = _make_legacy_audit(
        root, hostname="fixture-win-01", ip="10.0.0.2",
        os_name="Windows Server 2022", os_family="WIN", edited_code=win_code,
        custom_code="WIN-CUSTOM-99", custom_result="Lỗi thực thi",
    )

    p_merge = run_ncs(ws, "merge-audit", "MERGEDEMO")
    assert p_merge.returncode == 0, _out_of(p_merge)
    assert "gộp 2 file" in p_merge.stdout

    merged = work_dir / "xlsx" / f"{root.name}_Audit.xlsx"
    assert merged.is_file()
    assert audit_read.is_unified_audit(merged)

    wb = load_workbook(merged)
    try:
        assert wb.sheetnames == ["Summary", "Checklist", "Tổng hợp nhóm", "Đối soát mã"]
        ws_sum = wb["Summary"]
        sum_ips = {str(ws_sum.cell(rr, 3).value or "").strip() for rr in (8, 9)}
        assert sum_ips == {"10.0.0.1", "10.0.0.2"}
        f_pass = str(ws_sum["G8"].value or "")
        assert "COUNTIFS" in f_pass and "Checklist!$C$" in f_pass and "Checklist!$J$" in f_pass

        ws_ck = wb["Checklist"]
        assert ws_ck.freeze_panes == "D7"
        assert str(ws_ck.auto_filter.ref or "").startswith("A6:Q")
        assert len(ws_ck.data_validations.dataValidation) == 3
        assert len(list(ws_ck.conditional_formatting)) > 0

        ws_cov = wb["Đối soát mã"]
        cov_hdrs = [str(ws_cov.cell(6, c).value or "").strip() for c in range(1, 10)]
        assert "Họ HĐH" in cov_hdrs and "Số máy khớp" in cov_hdrs
    finally:
        wb.close()

    data = audit_read.read(merged)
    assert not data["warn"], data["warn"]
    by_key = {(r.get("ip"), r.get("code")): r for r in data["rows"]}
    edited = by_key[("10.0.0.1", lnx_code)]
    assert edited["result"] == "Đạt"
    assert edited["hostname"] == "fixture-lnx-01"
    assert "sửa tay" in edited["evidence"]
    assert edited["note"] == "Ghi chú sửa tay merge-audit"
    assert edited["recommend"] == "Khuyến nghị sửa tay merge-audit"
    assert edited["risk"] == "Thấp"
    assert edited["reference"] == "Tham chiếu sửa tay"
    assert edited["n"] == 7
    assert edited["cis_id"] == "9.9.9"
    assert edited["form"] == "Manual"

    custom1 = by_key[("10.0.0.1", "LNX-CUSTOM-99")]
    assert custom1["result"] == "Đạt" and custom1["group"] == "Nhóm tự thêm merge-audit"
    custom2 = by_key[("10.0.0.2", "WIN-CUSTOM-99")]
    assert custom2["result"] == "Lỗi thực thi" and custom2["n"] == 2

    man = json.loads((work_dir / "manifest.json").read_text(encoding="utf-8"))
    assert str(man.get("audit_workbook") or "").replace("\\", "/").endswith(f"{root.name}_Audit.xlsx")
    assert "merge_audit" in (man.get("stages_done") or [])

    # Mặc định giữ file lẻ; --archive-legacy mới chuyển sang _legacy_audit/.
    assert legacy1.is_file() and legacy2.is_file()
    p_status = run_ncs(ws, "status", "MERGEDEMO")
    assert p_status.returncode == 0, _out_of(p_status)
    assert "Lỗi thực thi" in p_status.stdout

    p_rep = run_ncs(ws, "report", "MERGEDEMO")
    assert p_rep.returncode == 0, _out_of(p_rep)
    docx_path = root / "report" / f"{root.name}_Report.docx"
    assert docx_path.is_file() and docx_path.stat().st_size > 1000
    doc = Document(str(docx_path))
    info_tbls = [t for t in doc.tables if "Tên tài liệu" in (t.rows[0].cells[0].text or "")]
    assert info_tbls, "DOCX thiếu bảng Thông tin tài liệu"
    ver_txt = ""
    for row in info_tbls[0].rows:
        if (row.cells[0].text or "").strip() == "Phiên bản" and len(row.cells) >= 2:
            ver_txt = (row.cells[1].text or "").strip()
    assert re.fullmatch(r"v\d+\.\d+ / \d{2}/\d{4}", ver_txt), ver_txt

    p_arch = run_ncs(ws, "merge-audit", "MERGEDEMO", "--archive-legacy")
    assert p_arch.returncode == 0, _out_of(p_arch)
    assert merged.is_file()
    assert not legacy1.exists() and not legacy2.exists()
    archived = sorted(p.name for p in (work_dir / "xlsx" / "_legacy_audit").glob("*_Audit.xlsx"))
    assert archived == sorted([legacy1.name, legacy2.name])


# ------------------------------------------------------- Phiên bản / Ngày PH
def test_normalize_version_and_issued_units():
    from src import master_input

    assert master_input.normalize_version(1) == "v1.0"
    assert master_input.normalize_version(1.0) == "v1.0"
    assert master_input.normalize_version(2.0) == "v2.0"
    assert master_input.normalize_version("1") == "v1.0"
    assert master_input.normalize_version("1.0") == "v1.0"
    assert master_input.normalize_version("v1.1") == "v1.1"
    assert master_input.normalize_version("v2.0") == "v2.0"
    assert master_input.normalize_version("1.0.1") == "1.0.1"
    assert master_input.normalize_version(None) == ""

    assert master_input.normalize_issued(date(2026, 12, 5)) == "12/2026"
    assert master_input.normalize_issued(datetime(2026, 12, 5, 9, 30)) == "12/2026"
    assert master_input.normalize_issued("05/12/2026") == "12/2026"
    assert master_input.normalize_issued("5/12/2026") == "12/2026"
    assert master_input.normalize_issued("12/2026") == "12/2026"
    assert master_input.normalize_issued("2026-12-05") == "12/2026"
    assert master_input.normalize_issued(None) == ""


def test_read_info_normalizes_excel_numeric_and_date_cells(tmp_path):
    from src import master_input

    path = tmp_path / "Master_Types.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = master_input.INFO_SHEET
    ws.cell(4, 1, "Phiên bản")
    ws.cell(4, 2, 1.0)
    ws.cell(5, 1, "Ngày phát hành")
    ws.cell(5, 2, datetime(2026, 12, 5))
    wb.save(path)
    wb.close()

    info = master_input.read_info(path)
    assert info.get("version") == "v1.0"
    assert info.get("issued") == "12/2026"


def _build_master_case(tmp_path: Path, name: str, *, version, issued,
                       report_date: str = "10/12/2026") -> dict[str, object]:
    from src import build_master, checklist as ck_mod, nessus as nes_mod

    tpl = tmp_path / f"{name}_tpl.xlsx"
    _prepare_master(tpl, version=version, issued=issued)
    crit = ck_mod.Criterion(
        code="LNX-01", group="Nhóm 1", title="Tiêu chí 1", criteria="Đạt",
        method="Manual", recommend="Khắc phục", cis="1.1", form="Manual",
        risk="Cao", os_family="LNX",
    )
    ck = ck_mod.Checklist(by_os={"LNX": [crit]})
    host = nes_mod.Host(
        ip="10.0.0.1", hostname="SRV-LNX01", os="Ubuntu 22.04",
        os_family="LNX", benchmark_name="CIS Ubuntu", mac="AA:BB:CC:DD:EE:FF",
        audits=[],
    )
    out_path = tmp_path / f"{name}_Master.xlsx"
    build_master.build(
        {"project": name, "date": report_date, "hosts": [host], "groups": [],
         "rows": [], "checklist": ck, "meta": {}, "declared": []},
        out_path, template=tpl,
    )
    return _info_values(out_path)


def test_build_master_defaults_normalizes_and_preserves_user_values(tmp_path):
    empty = _build_master_case(tmp_path, "EMPTY", version=None, issued=None)
    assert empty["phiên bản"] == "v1.0"
    assert empty["ngày phát hành"] == "12/2026"

    typed = _build_master_case(
        tmp_path, "TYPED", version=1.0, issued=datetime(2026, 12, 5),
    )
    assert typed["phiên bản"] == "v1.0"
    assert typed["ngày phát hành"] == "12/2026"

    user = _build_master_case(
        tmp_path, "USER", version="v2.0", issued="03/2026",
    )
    assert user["phiên bản"] == "v2.0"
    assert user["ngày phát hành"] == "03/2026"


# ------------------------------------------------------------------ parse --out
def test_parse_out_external_dir_and_audit_only(tmp_path):
    ws = tmp_path / "ws"
    root = _setup_project(ws, "PARSEOUT")
    assert not (root / "work" / "manifest.json").exists()

    out_dir = tmp_path / "external"
    p = run_ncs(ws, "parse", "PARSEOUT", "--out", str(out_dir))
    assert p.returncode == 0, _out_of(p)

    out_work = out_dir / root.name / "work"
    assert (out_work / "xlsx" / f"{root.name}_Audit.xlsx").is_file()
    assert (out_work / "xlsx" / f"{root.name}_Master.xlsx").is_file()
    assert list((out_work / "xlsx").rglob("*_VA.xlsx"))
    assert (out_work / "manifest.json").is_file()
    # Không ghi đè/không tạo output trong projects/<DuAn>/work/.
    assert not (root / "work" / "manifest.json").exists()
    assert not list((root / "work").rglob("*_Audit.xlsx"))

    out2 = tmp_path / "external_audit"
    p2 = run_ncs(ws, "parse", "PARSEOUT", "--out", str(out2), "--audit-only")
    assert p2.returncode == 0, _out_of(p2)
    xlsx2 = out2 / root.name / "work" / "xlsx"
    assert (xlsx2 / f"{root.name}_Audit.xlsx").is_file()
    assert not (xlsx2 / f"{root.name}_Master.xlsx").exists()


# --------------------------------------------------------------- unmask --force
def test_unmask_force_resyncs_unchanged_files(tmp_path):
    from src import audit_read

    ws = tmp_path / "ws"
    root = _setup_project(ws, "FORCEDEMO")
    p_parse = run_ncs(ws, "parse", "FORCEDEMO", "--mask")
    assert p_parse.returncode == 0, _out_of(p_parse)

    work_audit = root / "work" / "xlsx" / f"{root.name}_Audit.xlsx"
    assert work_audit.is_file()
    assert (ws / "projects" / "_shared" / ".secret_map.json").is_file()
    assert list((ws / "ai_workspace").rglob("*_Audit.xlsx"))

    p_force = run_ncs(ws, "unmask", "FORCEDEMO", "--force")
    assert p_force.returncode == 0, _out_of(p_force)
    m = re.search(r"đồng bộ work/ (\d+) file", p_force.stdout or "")
    assert m and int(m.group(1)) > 0, p_force.stdout

    data = audit_read.read(work_audit)
    assert data["rows"], data["warn"]


# ------------------------------------------------------------------ status --dir
def test_status_dir_counts_error_results(tmp_path):
    from src import audit_read, build_audit

    scan_dir = tmp_path / "scan_out"
    merged = scan_dir / "sub" / "SCAN_Audit.xlsx"
    hosts_meta = [
        {"hostname": "SRV-01", "ip": "10.0.0.1", "mac": "AA:BB", "os": "Ubuntu 22.04",
         "benchmark": "CIS", "os_family": "LNX"},
        {"hostname": "SRV-02", "ip": "10.0.0.2", "mac": "CC:DD", "os": "Windows Server 2022",
         "benchmark": "CIS", "os_family": "WIN"},
    ]
    rows = [
        {"hostname": "SRV-01", "ip": "10.0.0.1", "code": "LNX-01", "group": "G1",
         "title": "T1", "risk": "Cao", "criteria": "Đạt", "method": "Auto",
         "recommend": "Fix", "reference": "Ref", "result": "Lỗi thực thi",
         "evidence": "err", "note": "", "n": 1, "cis_id": "1.1", "form": "Automated",
         "os_family": "LNX"},
        {"hostname": "SRV-01", "ip": "10.0.0.1", "code": "LNX-02", "group": "G1",
         "title": "T2", "risk": "Cao", "criteria": "Đạt", "method": "Auto",
         "recommend": "Fix", "reference": "Ref", "result": "Lỗi thực thi",
         "evidence": "err2", "note": "", "n": 1, "cis_id": "1.2", "form": "Automated",
         "os_family": "LNX"},
        {"hostname": "SRV-02", "ip": "10.0.0.2", "code": "WIN-01", "group": "G2",
         "title": "T3", "risk": "Thấp", "criteria": "Đạt", "method": "Auto",
         "recommend": "Fix", "reference": "Ref", "result": "Đạt",
         "evidence": "ok", "note": "", "n": 1, "cis_id": "2.1", "form": "Automated",
         "os_family": "WIN"},
    ]
    build_audit.build_merged("SCAN", "10/12/2026", hosts_meta, rows, merged)

    # File khoá Excel và file Review phải bị bỏ qua khi quét đệ quy.
    shutil.copy2(merged, scan_dir / "sub" / "~$SCAN_Audit.xlsx")
    review_copy = scan_dir / "sub" / "SCAN_Audit_Review.xlsx"
    shutil.copy2(merged, review_copy)

    counts = audit_read.count_error_results_in_dir(scan_dir)
    assert counts == {"sub/SCAN_Audit.xlsx": 2}

    p = run_ncs(tmp_path / "ws_status", "status", "--dir", str(scan_dir))
    assert p.returncode == 0, _out_of(p)
    assert "Lỗi thực thi" in p.stdout
    assert "2 mục" in p.stdout

    p_missing = run_ncs(tmp_path / "ws_status", "status", "--dir", str(tmp_path / "missing"))
    assert p_missing.returncode == 2


def main() -> int:
    fails: list[str] = []

    def _run(label: str, fn, *args) -> None:
        try:
            fn(*args)
        except Exception as exc:  # noqa: BLE001 - gom mọi lỗi vào fails như các test cũ
            fails.append(f"{label}: {type(exc).__name__}: {exc}")
        else:
            print(f"  [OK] {label}")

    # Mỗi nhóm dùng thư mục tạm riêng để không nhiễm trạng thái giữa các case.
    print("=== v2.0.1: merge-audit ===")
    with tempfile.TemporaryDirectory(prefix="ncs_v201_merge_") as td:
        _run("merge-audit", test_merge_audit_preserves_manual_edits_and_report_reads_merged, Path(td))

    print("=== v2.0.1: Phiên bản / Ngày phát hành ===")
    _run("normalize units", test_normalize_version_and_issued_units)
    with tempfile.TemporaryDirectory(prefix="ncs_v201_ver_") as td:
        _run("read_info numeric/date", test_read_info_normalizes_excel_numeric_and_date_cells, Path(td))
    with tempfile.TemporaryDirectory(prefix="ncs_v201_master_") as td:
        _run("build_master defaults/preserve", test_build_master_defaults_normalizes_and_preserves_user_values, Path(td))

    print("=== v2.0.1: parse --out / unmask --force / status --dir ===")
    with tempfile.TemporaryDirectory(prefix="ncs_v201_parse_") as td:
        _run("parse --out", test_parse_out_external_dir_and_audit_only, Path(td))
    with tempfile.TemporaryDirectory(prefix="ncs_v201_force_") as td:
        _run("unmask --force", test_unmask_force_resyncs_unchanged_files, Path(td))
    with tempfile.TemporaryDirectory(prefix="ncs_v201_status_") as td:
        _run("status --dir", test_status_dir_counts_error_results, Path(td))

    if fails:
        print("FAIL")
        for f in fails:
            print(" -", f)
        return 1
    print("PASS — v2.0.1 merge-audit + Phiên bản/Ngày phát hành + parse --out + unmask --force + status --dir OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
