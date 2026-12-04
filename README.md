# NCS Report Toolkit

`.nessus` + Checklist Excel → **VA / Audit / Master (xlsx)** → review trên Excel → **Báo cáo DOCX + PDF**.

Chia **2 bước độc lập** để không ghi đè dữ liệu đã chỉnh:

```text
inputs/  ──parse_nessus.py──▶  outputs/<HeThong>/xlsx/*.xlsx  ──(Excel: dropdown + Ctrl+S)──▶
         ──generate_report.py──▶  outputs/<HeThong>/<HeThong>_Report.docx|pdf
```

## Cài đặt

```bash
pip install python-docx openpyxl pywin32
```

- Python 3.10+
- Windows + Microsoft Word (cập nhật Mục lục + xuất PDF). Dùng `--no-pdf` nếu không có Word.
- Excel 2019 trở lên (công thức `MAXIFS/MINIFS`).

## Bước 1 — `parse_nessus.py`

```bash
# Menu chọn hệ thống (1,2,3 / 1-4 / all)
python parse_nessus.py

# Không hỏi
python parse_nessus.py --all
python parse_nessus.py --system 1.DEMO_SYSTEM

# Chỉ định nguồn cụ thể
python parse_nessus.py --nessus "Evidence/.nessus/1.DEMO_SYSTEM" --name DEMO

# Chỉ kiểm tra dữ liệu, không ghi file
python parse_nessus.py --all --qa-only
```

Đầu ra: `outputs/<HeThong>/xlsx/<HeThong>_{VA,Audit,Master}.xlsx`.
Thư mục đã tồn tại → tự tạo `<HeThong>_v2`, `_v3`… (`--overwrite` để ghi đè).

## Bước 2 — `generate_report.py`

Trước khi chạy: mở `<HeThong>_VA.xlsx`, chỉnh dropdown CVSS/Exposure, nhập cột `Ảnh hưởng`, **Ctrl+S**.

```bash
python generate_report.py                       # menu
python generate_report.py --all
python generate_report.py --system 1.DEMO_SYSTEM
python generate_report.py --va "outputs/X/xlsx/X_VA.xlsx" --no-pdf
```

Đầu ra: `outputs/<HeThong>/<HeThong>_Report.docx` + `.pdf`, đồng bộ lại `Master.xlsx`.

Chưa mở Excel/Ctrl+S (ô công thức chưa có cached value) → script in `[WARN]` và **tự tính lại bằng Python** từ 8 cột vector, vẫn xuất báo cáo.

## Cấu trúc `_VA.xlsx` — 4 sheet

| Sheet | Nội dung |
|---|---|
| `Thông tin chung` | Trạng thái quét từng máy; số liệu đếm theo **nguyên token IP** + cột **W (Mức độ tính lại)**, fallback cột C khi W trống → tự nhảy |
| `Tổng hợp theo nhóm` | 1 dòng / nhóm `MC-xx`; cột 20–24 là công thức (`MAXIFS/MINIFS` + ma trận rủi ro); cột 25 `Ảnh hưởng` **người dùng nhập** |
| `Chi tiết lỗ hổng` | 1 dòng / (host, plugin). Cột A–U dữ liệu gốc Nessus (khoá). Cột V–AC: 8 metric CVSS (dropdown, **mở khoá**). Cột AD–AE: điểm/mức CVSS **công thức, khoá**. AF: Exposure (dropdown, mở khoá). AG–AI: rủi ro / mức báo cáo / ưu tiên (công thức) |
| `_CVSS` | `veryHidden` — bảng tra hệ số v3.1, ngưỡng mức độ, danh sách Exposure, ma trận `Mức CVSS × Exposure`, ánh xạ ưu tiên |

Bật lại 2 sheet cũ (`Dữ liệu gốc Nessus`, `Đối soát dữ liệu`) bằng `"va": {"extra_sheets": true}`.

### Công thức Excel thuần (không VBA, không macro)

Đổi dropdown ở `Chi tiết lỗ hổng` → điểm / mức / rủi ro / ưu tiên nhảy ngay, kéo theo `Tổng hợp theo nhóm` và `Thông tin chung`:

```text
AD Điểm CVSS        = ROUNDUP(ROUND(Base,5),1)        (Base dựng từ V..AC qua bảng tra _CVSS)
AE Mức CVSS         ngưỡng 9.0 / 7.0 / 4.0
AG Rủi ro thực tế   INDEX/MATCH ma trận [Mức CVSS × Exposure]
AH Mức độ báo cáo   = AG
AI Ưu tiên          INDEX/MATCH bảng P1..P4
```

Sai số dấu phẩy động được xử lý bằng `ROUND(x,5)` trước `ROUNDUP(...,1)` → khớp `math.ceil(x*10)/10` của Python.

Khoá sheet (không mật khẩu): chỉ mở `V7:AC<last>` (8 metric) + `AF7:AF<last>` (Exposure) và `Y7:Y<last>` (Ảnh hưởng); AD/AE là công thức nên **luôn khoá**. Tắt bằng `"va": {"protect": false}`.

## Nhập tay ở đâu

| File | Vị trí | Dùng cho |
|---|---|---|
| `Assets/Master.xlsx` | `1. Thông tin khách hàng` cột B từ dòng 4 | Khách hàng, hệ thống, hợp đồng, thời gian, nhân sự… |
| `Assets/Master.xlsx` | `2. Danh mục tài sản` dòng 7+, cột A–O | IP, hostname, vai trò, vùng mạng (cột K), owner |
| `<HeThong>_VA.xlsx` | `Tổng hợp theo nhóm` cột `Ảnh hưởng` | Nội dung mục "Ảnh hưởng" của card MC-xx trong báo cáo |
| `<HeThong>_VA.xlsx` | `Chi tiết lỗ hổng` cột V–AC + AF | Điều chỉnh metric CVSS + Exposure theo bối cảnh |

`Master.xlsx` **chỉ đọc**. Thiếu input → `[WARN]`, vẫn chạy, ô tương ứng để trống.

`Ảnh hưởng` để trống → theo `impact.fallback` trong `Assets/config/ncs_config.json`:
`"placeholder"` (in `[Ảnh hưởng tới máy chủ....]`) hoặc `"blank"` (để trống).

## Tham số

### `parse_nessus.py`

| Tham số | Ý nghĩa |
|---|---|
| `--inputs DIR` | Thư mục dữ liệu vào (mặc định `inputs/`, fallback `Evidence/.nessus/`) |
| `--out DIR` | Thư mục xuất (mặc định `outputs/`) |
| `--nessus PATH` | File/thư mục `.nessus` cụ thể (lặp lại được) |
| `--name NAME` | Tên hệ thống khi dùng `--nessus` |
| `--system NAME` / `--all` | Chọn theo tên / toàn bộ, bỏ qua menu |
| `--checklist` / `--master` / `--config` | Đường dẫn tài nguyên (mặc định trong `Assets/`) |
| `--assets XLSX` / `--zones JSON` / `--zone-default ZONE` | Bổ sung thông tin tài sản, vùng mạng |
| `--customer / --system-name / --period / --staff / --date` | Ghi đè metadata (mặc định đọc từ Master) |
| `--qa-only` | Chỉ in đối soát + QA |
| `--overwrite` | Ghi vào `outputs/<name>` kể cả khi đã tồn tại |

### `generate_report.py`

| Tham số | Ý nghĩa |
|---|---|
| `--out DIR` | Thư mục chứa kết quả parse (mặc định `outputs/`) |
| `--va XLSX` | File `_VA.xlsx` cụ thể (bỏ qua menu) |
| `--system NAME` / `--all` | Chọn theo tên / toàn bộ |
| `--nessus PATH` | Nguồn `.nessus` ngoài `inputs/`/`Evidence/.nessus/` (lặp lại được) |
| `--template DOCX` | Mẫu báo cáo (mặc định `Assets/SAMPLE.docx`) |
| `--no-pdf` | Chỉ xuất DOCX |
| `--no-master` | Không đồng bộ lại `Master.xlsx` |

## Quy tắc nghiệp vụ

**Gom nhóm VA** — `Group_Key = [Sản phẩm/HĐH] + [Loại xử lý]`, 3 loại: Nâng cấp/Vá · Chỉnh cấu hình · Lỗ hổng đặc thù.
Bóc sản phẩm theo **metadata có cấu trúc của Nessus**, không đoán theo tên: CPE `cpe:/a:` trước (rank theo `plugin_name`, phạt tên chung), fallback `cpe:/o:`; ngoài bảng thương hiệu → tự ghép `vendor + product`. Loại xử lý: `patch_publication` / `fixed_pkg` / `installed_pkg` / EoL / `mskb` / `usn` / xref advisory / family `… Local Security Checks` / solution mở đầu *Upgrade-Update-Apply the patch* → **Patch**; solution *Configure/Disable/Enable/Restrict* → **Config**; còn lại → **Specific**. Giao thức lấy `svc_name` trước, regex sau.

**3 chốt an toàn:** mức độ nhóm = MAX (không trộn tầng) · chuỗi phân rã tự sinh trên tiêu đề · Zero-Miss Check dừng ngay nếu `SUM(Crit/High trong nhóm) ≠ tổng gốc`.

**Exposure & Rủi ro thực tế:**

| Điều kiện | Exposure |
|---|---|
| `AV:L` / `AV:P` | Thấp |
| Vùng DMZ / Public / Internet | Cao |
| Vùng LAN / Nội bộ | Trung bình |
| Vùng MGMT / Cô lập | Thấp |
| Chưa khai báo vùng | lấy `--zone-default` (mặc định `LAN` → Trung bình) |

`Rủi ro thực tế = MATRIX[Mức CVSS][Exposure]` · thiếu CVSS → `⚠ nhập tay`.

**Nguồn vùng mạng** (ưu tiên giảm dần): `--zones` → `--assets` (`vlan`/`zone`) → cột K `2. Danh mục tài sản` của `<HeThong>_Master.xlsx` → `Assets/Master.xlsx` → `--zone-default` (`LAN`).

**Cấu hình ngoài script** — `Assets/config/ncs_config.json`: `risk` (fallback zone, `cvss_version`, ngưỡng CVSS, `zone_map`, ma trận, ánh xạ ưu tiên), `labels`, `style`, `impact`, `va`, **`overrides`** (`cpe_brand`, `product_alias`, `by_plugin_id`, `svc_alias` — bổ sung 1 dòng JSON là xong, không sửa Python). Thiếu file hoặc thiếu khoá → dùng mặc định trong `ncs/config.py` + `[WARN]`, **vẫn chạy**.

**Báo cáo DOCX** — mức độ + ưu tiên lấy theo **cột W/X đã review trong `_VA.xlsx`** (`report_level`), fallback severity gốc khi Excel trống → DOCX và Excel luôn đồng bộ. Nhãn `CVSS vX.Y` tự nhận theo vector thực tế. `Ảnh hưởng` và `CVSS cao nhất` lấy từ Excel.

**Font/màu báo cáo** — mọi run chèn vào bảng/đoạn đều kế thừa `rPr` của ô/đoạn mẫu trong `SAMPLE.docx`; script **không hardcode cỡ chữ**. Màu `Ưu tiên` (P1 `C00000` · P2 `FFC000` · P3 `FFFF00` · P4 `92D050`) và `Kết quả` (`Đạt` `E2EFDA`/`375623` · `Không đạt` `FBE2D5`/`C00000` · `Cần kiểm tra thủ công` `FFF2CC`/`9C6500` · `Lỗi thực thi` `F8CBAD`/`833C00`) theo SAMPLE.

**Audit** — map `Mã kiểm tra` (WIN-*/LNX-*) ↔ `compliance-check-name` trong `.nessus`; nhiều sub-control cùng mã → roll-up theo mức xấu nhất (`ERROR > FAILED > WARNING > PASSED`), bằng chứng gắn tiền tố `[tên check]`. Mã không có trong kết quả quét → **để trống**, chỉ báo ở sheet `Đối soát mã` và QA.

**Master (file xuất)** — `2. Danh mục tài sản` là nguồn chuẩn, khoá chính `Asset_ID`; đối soát `Asset_ID → IP → Hostname`; chỉ ghi vùng kết quả, không sửa sheet khảo sát 0–5; tự backup `Master_backup_<timestamp>.xlsx`.

## Cấu trúc

```text
scripts/
├── parse_nessus.py          # Bước 1: .nessus → VA/Audit/Master xlsx
├── generate_report.py       # Bước 2: _VA.xlsx đã review → DOCX/PDF + Master
├── ncs/
│   ├── pipeline.py          # Lõi dùng chung: discover, load_system, QA, write_*
│   ├── menu.py              # Menu CLI đánh số (1,3 / 1-4 / all)
│   ├── cvss_excel.py        # Sheet _CVSS + công thức Excel thuần
│   ├── va_read.py           # Đọc ngược _VA.xlsx (cached value / fallback Python)
│   ├── nessus.py            # Parser streaming .nessus (Vuln + Audit)
│   ├── grouping.py          # Gom nhóm + Zero-Miss
│   ├── risk.py              # Exposure / Rủi ro / Ưu tiên
│   ├── cvss.py              # Tách vector CVSS v3 + Base Score
│   ├── config.py            # Nạp Assets/config/ncs_config.json
│   ├── checklist.py         # Đọc checklist gốc
│   ├── master_input.py      # Đọc metadata + danh mục tài sản từ Master
│   ├── build_va.py          # Xuất <HeThong>_VA.xlsx (4 sheet)
│   ├── build_audit.py       # Xuất <HeThong>_Audit.xlsx
│   ├── build_master.py      # Xuất <HeThong>_Master.xlsx
│   ├── report.py            # Sinh DOCX từ SAMPLE.docx + xuất PDF
│   ├── xlsx_util.py         # Helper định dạng Excel (wrap + auto row height)
│   └── theme.py             # Màu, font, hằng số
├── Assets/
│   ├── Checklists/Checklist_Danh_gia_Goc.xlsx
│   ├── Master.xlsx
│   ├── SAMPLE.docx
│   ├── config/ncs_config.json
│   └── _Reference/
├── Docs/                    # Đặc tả nghiệp vụ
├── inputs/                  # Dữ liệu quét đầu vào (.nessus)
├── outputs/                 # Sản phẩm
└── tests/test_smoke.py
```

## Test

```bash
python tests/test_smoke.py
```

Smoke test chạy **offline** trên `tests/fixtures/fixture_small.nessus` (2 host · 6 lỗ hổng · 3 compliance item), không cần dữ liệu dự án thật.
