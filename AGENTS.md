# AGENTS.md — ncs-report-toolkit

Bộ công cụ sinh **Báo cáo đánh giá ATTT (VA + Audit cấu hình)** từ file `.nessus`.
Mọi dự án đóng gói trong `inputs/<DuAn>/` → sản phẩm ra `outputs/<DuAn>/`.

## 1. Luồng chuẩn (End-to-End)

```text
inputs/<DuAn>/
  ├── *.nessus                     # dữ liệu quét
  ├── Checklist_<DuAn>.xlsx        # do skill ncs-checklist-builder sinh
  └── Master.xlsx                  # (tuỳ chọn) Master riêng của dự án
```

| # | Việc | Lệnh / Skill |
|---|---|---|
| 1 | Chuẩn bị `inputs/<DuAn>/` (Master + `.nessus`) | `python parse_nessus.py --init` |
| 2 | Dựng checklist riêng cho dự án | Skill `Skills/ncs-checklist-builder/` → `inputs/<DuAn>/Checklist_<DuAn>.xlsx` |
| 3 | Map/cập nhật CIS ID chéo phiên bản OS | `python map_cis_checklist.py --checklist ... --source <os>.audit` |
| 4 | Parse → Excel theo máy + Master + `manifest.json` | `python parse_nessus.py --system <DuAn>` |
| 5 | Rà soát nhóm & Việt hoá VA (cache 0 token) | Skill `Skills/ncs-va-grouper/` |
| 6 | Auditor review dropdown (VA: `C`/`D` sheet nhóm + `D`,`K`,`N`,`O`,`P`,`Q`,`V–AC`,`AF` sheet chi tiết; Audit: `E`,`H`,`O`) → `Ctrl+S` | — |
| 7 | Sinh báo cáo | `python generate_report.py --system <DuAn>` |

`parse_nessus.py` tự dò `inputs/<DuAn>/Checklist*.xlsx` + `Master*.xlsx` (ưu tiên `*_Mapped.xlsx`).
`generate_report.py` tự đọc `outputs/<DuAn>/manifest.json` → **không cần** `--nessus/--checklist/--master`.
Tham số CLI luôn thắng manifest.

## 2. Khi nào dùng Skill vs Script

| Tình huống | Dùng |
|---|---|
| Chưa có checklist / checklist lệch cột / cần bộ CIS-TCVN mới | Skill `ncs-checklist-builder` |
| Checklist đã có, chỉ cần map CIS ID giữa 2 phiên bản OS | `map_cis_checklist.py` |
| Có `.nessus` mới, cần Excel để review | `parse_nessus.py` |
| Nhóm VA còn `Khác`/`Specific`, nội dung còn tiếng Anh thô | Skill `ncs-va-grouper` |
| Đã review xong, cần DOCX/PDF | `generate_report.py` |

Đường dẫn quy ước: `inputs/<DuAn>/` (dữ liệu vào) · `outputs/<DuAn>/` (sản phẩm) ·
`Assets/` (mẫu dùng chung: `Master.xlsx`, `SAMPLE.docx`, `Checklist_Danh_gia_Goc.xlsx`, `config/`) ·
`tests/fixtures/` (dữ liệu giả để test).

## 3. Luật cứng

1. **Không mở raw** `.nessus` / `.xlsx` lớn vào context — luôn parse bằng script Python streaming.
2. **Không hardcode / không mock** trong code sản phẩm. Thiếu dữ liệu ⇒ để trống hoặc token
   `[Cần điền …]` + tô vàng `FFFFF2CC` (Excel) / `w:highlight yellow` (Word). Không tự bịa
   CVE, CVSS, KB, phiên bản, tên khách hàng.
3. **Không commit dữ liệu khách hàng**: `inputs/`, `outputs/`, `Outputs/`, `Evidence/`,
   `*.nessus` thật (chỉ cho phép `tests/fixtures/*.nessus`), `*.pdf`, `Skills/*` (trừ 2 skill).
4. **Không sửa** `Assets/SAMPLE.docx`, `Assets/Master.xlsx` (chỉ đọc làm template).
5. File Excel đang mở → đóng đúng workbook đó (COM), **không kill `EXCEL.EXE`**.
6. Giữ nguyên cỡ chữ của template — không hardcode `size=` khi template đã khai báo.
7. Sau khi sửa code, chạy **đủ 3 bộ test**:

```powershell
python tests\test_smoke.py
python tests\test_cis.py
python tests\test_skills_contract.py
```

## 4. Hợp đồng giữa các bước (`manifest.json`)

`outputs/<DuAn>/manifest.json` là nguồn sự thật duy nhất về "dự án này đã dùng gì":

```json
{"project":"<DuAn>","nessus_paths":["..."],"checklist":"...","master":"...",
 "config":"...","hosts":[{"label":"","ip":"","os_family":"","va":"","audit":""}],
 "va_groups_vi":false,"stages_done":["parse"]}
```

`parse_nessus.py` → `stages_done=["parse"]` · `ncs-va-grouper/apply_va_edits.py` →
`va_groups_vi=true` + `"va_enrich"` · `generate_report.py` → `"report"`.
Không sửa tay manifest; chỉ sửa qua 3 script trên.
