# AGENTS.md — ncs-report-toolkit

Bộ công cụ sinh **Báo cáo đánh giá ATTT (VA + Audit cấu hình)** từ file `.nessus`.
Luồng chuẩn v2 dùng cổng CLI duy nhất `ncs.py` với 2 vùng tách biệt: dữ liệu thật `projects/<DuAn>/` và vùng sạch cho AI `ai_workspace/<DuAn>/`.

## 1. Luồng chuẩn (End-to-End)

```text
projects/<DuAn>/
  ├── input/                       # *.nessus, Checklist_<DuAn>.xlsx, Master.xlsx, project.json
  ├── work/                        # manifest.json, <DuAn>_Audit_Review.xlsx, va_groups_vi.json
  │   └── xlsx/                    # <DuAn>_Audit.xlsx (gộp 1 sheet), <DuAn>_Master.xlsx, <Hostname>-<IP>/*_VA.xlsx
  ├── report/                      # <DuAn>_Report.docx (chỉ xuất .pdf khi truyền --pdf / --pdf-only)
  └── .secret_map.json             # Bảng ánh xạ 2 chiều (chặn tuyệt đối khỏi AI & Git)

ai_workspace/<DuAn>/               # Vùng sạch duy nhất Agent CLI / Web AI được phép đọc (hỗ trợ chạy khép kín --masked)
```

| # | Việc | Lệnh / Skill |
|---|---|---|
| 1 | Khởi tạo dự án (`input/`, `work/`, `report/`, `project.json`) | `python ncs.py init <DuAn>` |
| 2 | Dựng checklist riêng cho dự án (nếu cần) | Skill `Skills/ncs-checklist-builder/` → `projects/<DuAn>/input/Checklist_<DuAn>.xlsx` |
| 3 | Map/cập nhật CIS ID chéo phiên bản OS | `python ncs.py cis map --checklist ... --source <os>.audit` |
| 4 | Parse `.nessus` → Excel VA/Audit/Master (tô vàng `FFFFEB9C` dòng thiết bị khớp) | `python ncs.py parse <DuAn> [--mask] [--masked] [--va-only\|--audit-only\|--master-only]` |
| 5 | Rà soát nhóm & Việt hoá VA (cache 0 token) | Skill `Skills/ncs-va-grouper/` (`--system-dir projects/<DuAn>/work/xlsx`) |
| 6 | Review Audit (tuỳ chọn) hoặc review trực tiếp Excel | `python ncs.py review <DuAn> [--mask] [--masked]` → `python ncs.py review <DuAn> --apply [--masked]` |
| 7 | Đồng bộ & giải mã từ AI (cả `.xlsx` về `work/` và `.docx` về `report/`) | `python ncs.py unmask <DuAn>` |
| 8 | Sinh báo cáo (mặc định chỉ xuất `.docx`, giữ nguyên Master) | `python ncs.py report <DuAn> [--masked] [--update-master] [--master-only\|--docx-only\|--pdf-only] [--pdf]` |
| 9 | Trích xuất nhanh danh sách máy chủ (chỉ sheet `2. Danh mục tài sản`) | `python ncs.py assets [<DuAn> \| --nessus <PATH> --out <XLSX>]` |

Thứ tự ưu tiên dò input: CLI → `projects/<DuAn>/input/project.json` → `projects/<DuAn>/input/` (ưu tiên `*_Mapped.xlsx`) → `projects/_shared/` → `Assets/`.
Mặc định `ncs.py report` đọc trực tiếp `work/xlsx/<DuAn>_Master.xlsx` (không sửa Master, không tự xuất PDF); truyền `--update-master` / `--master-only` để cập nhật chế độ *Numbers-Only* + tô vàng thiết bị, và `--pdf` / `--pdf-only` khi cần xuất PDF. `ncs.py report` tự đọc `projects/<DuAn>/work/manifest.json` → **không cần** `--nessus/--checklist/--master`.

## 2. Khi nào dùng Skill vs CLI

| Tình huống | Dùng |
|---|---|
| Chưa có checklist / checklist lệch cột / cần bộ CIS-TCVN mới | Skill `ncs-checklist-builder` |
| Checklist đã có, chỉ cần map CIS ID giữa 2 phiên bản OS | `python ncs.py cis map ...` |
| Có `.nessus` mới, cần Excel để review | `python ncs.py parse <DuAn>` |
| Có `.nessus` mới, cần chạy trọn luồng AI an toàn trong sandbox | `mask --nessus-only` → `parse/review/report --masked` → `unmask` |
| Chỉ cần trích danh mục máy chủ từ `.nessus` | `python ncs.py assets [<DuAn> \| --nessus PATH --out XLSX]` |
| Ẩn danh dữ liệu để AI xử lý / đồng bộ kết quả AI về | `python ncs.py mask <DuAn> [--nessus-only\|--include-nessus]` / `python ncs.py unmask <DuAn>` |
| Nhóm VA còn `Khác`/`Specific`, nội dung còn tiếng Anh thô | Skill `ncs-va-grouper` |
| Đã review xong, cần DOCX/PDF | `python ncs.py report <DuAn>` |

5 wrapper cũ (`parse_nessus.py`, `generate_report.py`, `export_audit_review.py`, `sanitize.py`, `map_cis_checklist.py`) vẫn được giữ ở gốc repo để tương thích ngược.

## 3. Luật cứng

1. **Không mở raw** `.nessus` / `.xlsx` lớn vào context — luôn parse bằng script Python streaming.
   Agent CLI chỉ được phép đọc dữ liệu đã mask trong `ai_workspace/` (không đọc `projects/`, `inputs/`, `outputs/`).
2. **Không hardcode / không mock** trong code sản phẩm. Thiếu dữ liệu ⇒ để trống hoặc token
   `[Cần điền …]` + tô vàng `FFFFF2CC` (Excel) / `w:highlight yellow` (Word). Không tự bịa
   CVE, CVSS, KB, phiên bản, tên khách hàng.
3. **Không commit dữ liệu khách hàng**: `projects/*` (trừ `projects/README.md`), `ai_workspace/`,
   `inputs/`, `outputs/`, `Outputs/`, `Evidence/`, `Masked/`, `Restored/`, `*secret_map*.json`,
   `*.nessus` thật (chỉ cho phép `tests/fixtures/*.nessus`), `*.pdf`, `Skills/*` (trừ 2 skill).
4. **Không sửa** `Assets/SAMPLE.docx`, `Assets/Master.xlsx` (chỉ đọc làm template).
5. File Excel đang mở → đóng đúng workbook đó (COM), **không kill `EXCEL.EXE`**.
6. Giữ nguyên cỡ chữ của template — không hardcode `size=` khi template đã khai báo.
7. Sau khi sửa code, chạy **đủ 6 bộ test**:

```powershell
python tests\test_sanitizer.py
python tests\test_audit_review.py
python tests\test_smoke.py
python tests\test_cis.py
python tests\test_skills_contract.py
python tests\test_cli_unified.py
```

## 4. Hợp đồng giữa các bước (`manifest.json`)

`projects/<DuAn>/work/manifest.json` (hoặc legacy `outputs/<DuAn>/manifest.json`) là nguồn sự thật duy nhất về "dự án này đã dùng gì":

```json
{"project":"<DuAn>","nessus_paths":["..."],"checklist":"...","master":"...",
 "config":"...","audit_workbook":"...","hosts":[{"label":"","ip":"","os_family":"","va":"","audit":""}],
 "va_groups_vi":false,"stages_done":["parse"]}
```

`ncs.py parse` → `stages_done=["parse"]` · `ncs-va-grouper/apply_va_edits.py` →
`va_groups_vi=true` + `"va_enrich"` · `ncs.py report` → `"report"`.
Không sửa tay manifest; chỉ sửa qua các script trên.
