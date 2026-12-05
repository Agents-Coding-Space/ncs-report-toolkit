# NCS Report Toolkit

`.nessus` + Checklist Excel → **VA / Audit / Master (xlsx)** → review trên Excel → **DOCX + PDF**.

```text
inputs/<DuAn>/*.nessus
        │
        ├─① parse_nessus.py ──▶ outputs/<DuAn>/xlsx/<Host>-<IP>/<Host>-<IP>_{VA,Audit}.xlsx
        │                        outputs/<DuAn>/xlsx/<DuAn>_Master.xlsx
        │                        outputs/<DuAn>/manifest.json
        │                                │  (mở Excel: dropdown + cột Ảnh hưởng + Ctrl+S)
        └─② generate_report.py ──────────▶ outputs/<DuAn>/<DuAn>_Report.docx|pdf
```

Hai bước tách rời để **không ghi đè** phần đã review tay. `manifest.json` ghi lại dự án đã dùng
`.nessus` / checklist / master nào → bước ② chạy lại **không cần truyền tham số**.

## Cài đặt

```bash
pip install python-docx openpyxl pywin32
```

Python 3.10+ · Windows + Word (xuất PDF; không có Word dùng `--no-pdf`) · Excel 2019+.

## Bắt đầu — 3 lệnh

```bash
python parse_nessus.py --init          # ⓿ tạo inputs/ + outputs/ kèm README hướng dẫn
# copy .nessus vào inputs/<DuAn>/
python parse_nessus.py                 # ① menu chọn dự án → sinh Excel để review
python generate_report.py              # ② menu chọn dự án → sinh DOCX/PDF
```

`--init` chỉ tạo thư mục, **không ghi đè** gì. Không chạy `--init` cũng được — bước ① tự tạo.

## Bố cục thư mục

```text
inputs/                        # dữ liệu vào (gitignore) — mỗi dự án 1 thư mục con
└── <DuAn>/
    ├── *.nessus               # BẮT BUỘC
    ├── Checklist_<DuAn>.xlsx  # tuỳ chọn → không có thì dùng Assets/Checklists/Checklist_Danh_gia_Goc.xlsx
    └── Master.xlsx            # tuỳ chọn → không có thì dùng Assets/Master.xlsx

outputs/                       # sản phẩm (gitignore) — script tự sinh
└── <DuAn>/
    ├── manifest.json          # dấu vết: .nessus, checklist, master, hosts, stages_done
    ├── xlsx/
    │   ├── <Host>-<IP>/
    │   │   ├── <Host>-<IP>_VA.xlsx
    │   │   └── <Host>-<IP>_Audit.xlsx
    │   └── <DuAn>_Master.xlsx
    ├── <DuAn>_Master.xlsx     # bản đã đồng bộ sau bước ②
    └── <DuAn>_Report.docx|pdf
```

Tên thư mục con trong `inputs/` = tên dự án = tên xuất hiện trong báo cáo.
Tên thư mục máy = `<Hostname>-<IP>`; thiếu hostname → chỉ `IP`.
Chạy lại cùng tên → tự tạo `_v2`, `_v3`… (`--overwrite` để ghi đè).

## Bước ① — Sinh Excel

```bash
python parse_nessus.py                       # menu
python parse_nessus.py --system DEMO         # 1 dự án
python parse_nessus.py --all                 # tất cả, không hỏi
python parse_nessus.py --nessus "D:\scan\abc.nessus" --name DEMO
python parse_nessus.py --all --qa-only       # chỉ in đối soát, không ghi file
```

Script tự dò `inputs/<DuAn>/Checklist*.xlsx` (ưu tiên `*_Mapped.xlsx`) và `Master*.xlsx`, in ra:

```text
[INFO] dùng checklist: ...\inputs\DEMO\Checklist_DEMO.xlsx  (dự án (DEMO/))
[INFO] dùng master   : ...\Assets\Master.xlsx  (mặc định Assets/Master.xlsx)
[INFO] manifest: outputs\DEMO\manifest.json
```

`--checklist` / `--master` luôn thắng tự dò. Mã nhóm `MC-xx` đánh **một lần trên toàn dự án** nên
giống nhau ở mọi file máy.

## Review trên Excel

| File | Sheet | Cột | Việc cần làm |
|---|---|---|---|
| `_VA.xlsx` | `Tổng hợp theo nhóm` | `C` `D` | chọn lại mức độ / mức độ (báo cáo) — dropdown, nền tự đổi màu |
| `_VA.xlsx` | `Tổng hợp theo nhóm` | `Y` Ảnh hưởng | nhập nội dung card MC-xx |
| `_VA.xlsx` | `Chi tiết lỗ hổng` | `D` `K` `N` `O` `P` `Q` | loại xử lý / mức CVSS / Exposure / rủi ro / mức báo cáo / ưu tiên (dropdown) |
| `_VA.xlsx` | `Chi tiết lỗ hổng` | `V–AC` + `AF` | chỉnh 8 metric CVSS + Exposure (dropdown) |
| `_Audit.xlsx` | `Checklist` | `H` | chọn `Đạt` / `Không đạt` / `N/A` / `Cần kiểm tra thủ công` (dropdown) |

Xong → **Ctrl+S** từng file. Điểm CVSS / rủi ro / ưu tiên là **công thức Excel thuần** nên đổi
dropdown là nhảy ngay; `AD/AE` (điểm & mức tính lại) bị khoá để không xoá mất công thức. Cột
`P/Q` của sheet chi tiết chỉ mở khoá ở những dòng thiếu CVSS (phải nhập tay).

Chiều cao dòng dữ liệu bị chặn ở **50pt** (~3 dòng chữ) cho bảng gọn — xem toàn văn bằng
Formula Bar hoặc kéo giãn dòng cần xem.

`Audit_Failed_Detail` không còn trong `Master.xlsx` (chi tiết đã nằm trong từng `_Audit.xlsx`);
bật lại bằng `"master": {"include_failed_detail": true}` trong `Assets/config/ncs_config.json`.

## Bước ② — Sinh báo cáo

```bash
python generate_report.py                    # menu
python generate_report.py --system DEMO
python generate_report.py --all --no-pdf
python generate_report.py --va "outputs/DEMO/xlsx/WEB-01-192.0.2.10/WEB-01-192.0.2.10_VA.xlsx"
```

Đọc `manifest.json` → không cần `--nessus` / `--checklist` / `--master`. Ra
`outputs/<DuAn>/<DuAn>_Report.docx` + `.pdf`, đồng thời đồng bộ lại `<DuAn>_Master.xlsx`.

Nhiều máy → gộp theo **mức xấu nhất** (điểm max / Exposure xấu nhất / rủi ro xấu nhất / ưu tiên
xấu nhất); `Ảnh hưởng` khác nhau giữa các máy được ghép tiền tố `[Hostname]`.

Chưa mở Excel/Ctrl+S → in `[WARN]` rồi **tự tính lại bằng Python** từ 8 cột vector, vẫn xuất báo cáo.

## Tuỳ chọn ①.5 — Việt hoá nội dung VA

Skill `Skills/ncs-va-grouper/` gộp nhóm theo nguyên nhân gốc, Việt hoá tiêu đề / mô tả / ảnh hưởng /
khuyến nghị, ghi ngược vào mọi `*_VA.xlsx` và sinh `va_groups_vi.json` cho bước ②:

```bash
python Skills/ncs-va-grouper/scripts/extract_va_groups.py --system-dir outputs/DEMO/xlsx
python Skills/ncs-va-grouper/scripts/apply_va_cache.py --in catalog/va_extracted.json
python Skills/ncs-va-grouper/scripts/apply_va_edits.py --system-dir outputs/DEMO/xlsx
python Skills/ncs-va-grouper/scripts/validate_va_enrichment.py --system-dir outputs/DEMO/xlsx
```

80–90% nhóm khớp cache = 0 token. Bỏ qua bước này vẫn chạy bước ② bình thường.

## Tuỳ chọn ⓿.5 — Map CIS đa phiên bản

Giữ **một** Checklist tiếng Việt cho mỗi họ HĐH; mỗi đời OS / phiên bản CIS chỉ map lại:

```bash
# một lần: gắn 2 cột ẩn Tech_Key / Policy_Key vào checklist gốc
python map_cis_checklist.py --seed

# mỗi dự án: map sang bộ CIS ID của đời OS đó
python map_cis_checklist.py --source Assets/portal_audits/Windows/CIS_..._L2_MS.audit

# duyệt các dòng vàng trong <Checklist>_Mapped.xlsx rồi lưu cache
python map_cis_checklist.py --learn Assets/Checklists/Checklist_Danh_gia_Goc_Mapped.xlsx
```

| Tầng | Cách khớp | Màu |
|---|---|---|
| T0 | Cache `Assets/config/cis_mapping_cache.json` | xanh `E2EFDA` |
| T1 | CIS ID có sẵn **hoặc** `Tech_Key` (dấu vân tay kỹ thuật bất biến) | xanh `E2EFDA` |
| T2 | `Policy_Key` (cụm `'…'` trong tiêu đề CIS) | xanh `E2EFDA` |
| T3 | Fuzzy ≥ 0.82 | vàng nhạt `FFF2CC` — cần duyệt |
| T4 | Không khớp | vàng đậm `FFE699`, `Hình thức = Manual`, **không bịa mã** |

`Tech_Key` bất biến nên `18.9.x` → `18.10.x` (đổi số mục) vẫn khớp. File Mapped có thêm sheet
`_CIS_Catalog`. Không ghi đè file nguồn.

## Thiếu dữ liệu = để trống + tô vàng

Script **không bịa** nội dung. Thiếu input → token `[Cần điền <nhãn>]` + **highlight vàng**
(Excel `FFFFF2CC`, Word `w:highlight=yellow`).

| Thiếu | Kết quả |
|---|---|
| Metadata Master (khách hàng, hợp đồng, nhân sự…) | `[Cần điền …]` + vàng trong DOCX |
| `Ảnh hưởng` chưa nhập | ô trống + vàng, card MC-xx không có đoạn Ảnh hưởng |
| `Khuyến nghị` Nessus rỗng | ô trống + vàng, không có câu khuyến nghị mặc định |
| Vùng mạng chưa khai báo | Exposure/Rủi ro trống + vàng, không mặc định `LAN` |
| Tiêu chuẩn đánh giá chưa khai báo | `[Cần điền Tiêu chuẩn đánh giá]` + vàng |

## Nhập tay ở đâu

| File | Vị trí | Dùng cho |
|---|---|---|
| `Assets/Master.xlsx` | `1. Thông tin khách hàng` cột B từ dòng 4 | Khách hàng, hệ thống, hợp đồng, nhân sự |
| `Assets/Master.xlsx` | `2. Danh mục tài sản` dòng 7+, cột A–O | IP, hostname, vai trò, vùng mạng (cột K), owner |
| `inputs/<DuAn>/Checklist_<DuAn>.xlsx` | theo schema 30 cột | tiêu chí audit của dự án |
| `<Host>-<IP>_VA.xlsx` | `Tổng hợp theo nhóm` cột `Y` | nội dung mục "Ảnh hưởng" của card MC-xx |
| `<Host>-<IP>_VA.xlsx` | `Chi tiết lỗ hổng` `V–AC` + `AF` | chỉnh metric CVSS + Exposure |
| `<Host>-<IP>_Audit.xlsx` | `Checklist` cột `J` | kết quả từng tiêu chí |

`Assets/Master.xlsx` **chỉ đọc**. Thiếu input → `[WARN]`, vẫn chạy, ô để trống + vàng.

## Tham số

### `parse_nessus.py`

| Tham số | Ý nghĩa |
|---|---|
| `--init` | Chỉ tạo `inputs/` + `outputs/` kèm README rồi thoát |
| `--inputs DIR` / `--out DIR` | Thư mục vào / ra (mặc định `inputs/`, `outputs/`) |
| `--nessus PATH` / `--name NAME` | Chỉ định `.nessus` cụ thể, bỏ qua menu |
| `--system NAME` / `--all` | Chọn theo tên / toàn bộ, bỏ qua menu |
| `--checklist` / `--master` / `--config` | Ghi đè tài nguyên (mặc định tự dò) |
| `--assets XLSX` / `--zones JSON` / `--zone-default ZONE` | Bổ sung tài sản, vùng mạng |
| `--customer / --system-name / --period / --staff / --date` | Ghi đè metadata (mặc định đọc Master) |
| `--qa-only` / `--overwrite` | Chỉ in đối soát / ghi đè thư mục đã có |

### `generate_report.py`

| Tham số | Ý nghĩa |
|---|---|
| `--out DIR` | Thư mục chứa kết quả parse (mặc định `outputs/`) |
| `--va XLSX` | File `_VA.xlsx` cụ thể (lặp lại được, bỏ qua menu) |
| `--nessus PATH` | Nguồn `.nessus` ngoài `inputs/` (mặc định đọc `manifest.json`) |
| `--system NAME` / `--all` | Chọn theo tên / toàn bộ |
| `--checklist` / `--master` / `--template` | Ghi đè tài nguyên |
| `--no-pdf` / `--no-master` / `--no-audit-read` | Không xuất PDF / không đồng bộ Master / không đọc ngược `_Audit.xlsx` |

## Quy tắc nghiệp vụ (tóm tắt)

- **Gom nhóm** — `Group_Key = [Sản phẩm/HĐH] + [Loại xử lý]`; 3 loại: Nâng cấp/Vá · Chỉnh cấu hình ·
  Lỗ hổng đặc thù. Sản phẩm bóc từ metadata có cấu trúc của Nessus (CPE `cpe:/a:` trước, fallback
  `cpe:/o:`), không dùng danh sách phần mềm cứng.
- **3 chốt an toàn** — mức nhóm = MAX · chuỗi phân rã tự sinh · Zero-Miss dừng nếu
  `SUM(Crit/High trong nhóm) ≠ tổng gốc`.
- **Exposure** — `AV:L`/`AV:P` → Thấp; vùng DMZ/Public/Internet → Cao; LAN/Nội bộ → Trung bình;
  MGMT/Cô lập → Thấp; chưa khai báo → **trống + vàng**.
  `Rủi ro thực tế = MATRIX[Mức CVSS][Exposure]`.
- **Nguồn vùng mạng** (giảm dần) — `--zones` → `--assets` → cột K `2. Danh mục tài sản` của
  `<DuAn>_Master.xlsx` → `Assets/Master.xlsx` → `--zone-default` (mặc định rỗng).
- **Cấu hình ngoài script** — `Assets/config/ncs_config.json`: `risk`, `labels`, `style`, `impact`,
  `va`, `overrides`. Thiếu file/khoá → mặc định trong `src/config.py` + `[WARN]`, vẫn chạy.
- **DOCX** — mức độ + ưu tiên lấy theo cột đã review trong Excel → DOCX và Excel luôn đồng bộ.
  Mọi run chèn vào đều kế thừa `rPr` của mẫu trong `SAMPLE.docx` — **không hardcode cỡ chữ**.
- **Audit** — khớp `Mã kiểm tra` **hoặc bất kỳ CIS ID** của tiêu chí; nhiều sub-control cùng mã →
  roll-up mức xấu nhất. `Hình thức = Manual` → `Cần kiểm tra thủ công` + vàng, không tính là lỗi.
- **Master (file xuất)** — khoá `Asset_ID`, đối soát `Asset_ID → IP → Hostname`, chỉ ghi **ô trống**;
  tự backup `Master_backup_<timestamp>.xlsx`.

## Cấu trúc

```text
scripts/
├── parse_nessus.py          # ① .nessus → VA/Audit/Master xlsx + manifest.json
├── generate_report.py       # ② Excel đã review → DOCX/PDF + Master
├── map_cis_checklist.py     # ⓿ seed / map / learn CIS ID đa phiên bản
├── AGENTS.md                # luồng chuẩn + luật cứng cho agent
├── src/
│   ├── pipeline.py          # lõi dùng chung: discover, resolve, manifest, write_*
│   ├── nessus.py            # parser streaming .nessus
│   ├── grouping.py          # gom nhóm + Zero-Miss
│   ├── cvss.py / cvss_excel.py / risk.py
│   ├── checklist.py / audit_src.py / cis_map.py / cis_workbook.py
│   ├── build_va.py / build_audit.py / build_master.py
│   ├── va_read.py / audit_read.py / master_input.py
│   ├── report.py            # DOCX từ SAMPLE.docx + PDF
│   └── naming.py / menu.py / config.py / theme.py / xlsx_util.py
├── Skills/
│   ├── ncs-checklist-builder/   # sinh Checklist_<DuAn>.xlsx từ .audit / PDF CIS
│   └── ncs-va-grouper/          # Việt hoá + gộp nhóm VA
├── Assets/                  # Master.xlsx, SAMPLE.docx, Checklists/, config/
├── inputs/ · outputs/       # dữ liệu vào / sản phẩm (gitignore, có README.md)
└── tests/
    ├── test_smoke.py            # end-to-end trên fixture
    ├── test_cis.py              # seed / map chéo phiên bản / cache / join CIS
    ├── test_skills_contract.py  # builder → auto-discover → manifest → report
    └── fixtures/                # *.nessus · *.audit · checklist
```

## Test

```bash
python tests/test_smoke.py
python tests/test_cis.py
python tests/test_skills_contract.py
```

Chạy **offline** trên fixture nhỏ trong `tests/fixtures/`, không cần dữ liệu thật, tự dọn temp.
