# NCS Report Toolkit

`.nessus` + Checklist Excel → **VA / Audit / Master (xlsx)** → review trên Excel → **DOCX + PDF**.

```text
inputs/ ──① parse_nessus.py──▶ outputs/<HT>/xlsx/<Host>-<IP>/<Host>-<IP>_{VA,Audit}.xlsx
                               outputs/<HT>/xlsx/<HT>_Master.xlsx
                                        │  (Excel: dropdown + cột Ảnh hưởng + Ctrl+S)
                                 ──② generate_report.py──▶ outputs/<HT>/<HT>_Report.docx|pdf
```

Hai bước tách rời để **không ghi đè** phần đã review tay.

Nhiều đời OS / nhiều phiên bản CIS → thêm bước ⓿ map checklist một lần (xem [Map CIS đa phiên bản](#map-cis-đa-phiên-bản)).

## Cài đặt

```bash
pip install python-docx openpyxl pywin32
```

Python 3.10+ · Windows + Word (xuất PDF; không có Word dùng `--no-pdf`) · Excel 2019+.

## Bước 1 — Sinh Excel

```bash
python parse_nessus.py                                # menu chọn hệ thống
python parse_nessus.py --all                          # tất cả, không hỏi
python parse_nessus.py --system 1.DEMO_SYSTEM   # 1 hệ thống
python parse_nessus.py --nessus "D:\scan\abc.nessus" --name DEMO
python parse_nessus.py --all --qa-only                # chỉ in đối soát, không ghi file
```

Kết quả — **mỗi máy một thư mục**, mã nhóm `MC-xx` đánh **một lần trên toàn hệ thống** nên giống nhau ở mọi file:

```text
outputs/1.DEMO_SYSTEM/
├── xlsx/
│   ├── WEB-01-192.0.2.10/
│   │   ├── WEB-01-192.0.2.10_VA.xlsx
│   │   └── WEB-01-192.0.2.10_Audit.xlsx
│   ├── APP-01-192.0.2.20/ ...
│   └── 1.DEMO_SYSTEM_Master.xlsx
└── (bước 2 ghi Report.docx / .pdf tại đây)
```

Tên thư mục = `<Hostname>-<IP>`; thiếu hostname → chỉ `IP`; ký tự `\/:*?"<>|` → `_`.
Thư mục đã có → tự tạo `_v2`, `_v3`… (`--overwrite` để ghi đè).

## Bước 2 — Sinh báo cáo

Mở từng `<Host>-<IP>_VA.xlsx` → chỉnh dropdown CVSS/Exposure, nhập cột **Ảnh hưởng** → **Ctrl+S**.
Mở `<Host>-<IP>_Audit.xlsx` → chọn kết quả cột **J** (`Đạt` / `Không đạt` / …) → **Ctrl+S**. Rồi:

```bash
python generate_report.py                             # menu
python generate_report.py --system 1.DEMO_SYSTEM
python generate_report.py --va "outputs/X/xlsx/H-IP/H-IP_VA.xlsx" --no-pdf
```

Ra `outputs/<HT>/<HT>_Report.docx` + `.pdf`, đồng thời đồng bộ lại `Master.xlsx`.

Nhiều máy → bước 2 gộp lại theo **mức xấu nhất** (điểm max / Exposure xấu nhất / rủi ro xấu nhất / ưu tiên xấu nhất); `Ảnh hưởng` khác nhau giữa các máy sẽ được ghép tiền tố `[Hostname]`.

Chưa mở Excel/Ctrl+S → script in `[WARN]` rồi **tự tính lại bằng Python** từ 8 cột vector, vẫn xuất báo cáo.

## Map CIS đa phiên bản

Giữ **một** Checklist tiếng Việt cho mỗi họ HĐH; mỗi đời OS / phiên bản CIS chỉ cần map lại, không viết lại checklist.

```bash
# ⓿.1 một lần: gắn 2 cột ẩn Tech_Key / Policy_Key vào checklist gốc
python map_cis_checklist.py --seed

# ⓿.2 mỗi dự án: map sang đúng bộ CIS ID của đời OS đó
python map_cis_checklist.py --source Assets/portal_audits/Windows/CIS_..._L2_MS.audit

# ⓿.3 duyệt các dòng vàng trong <Checklist>_Mapped.xlsx rồi lưu cache
python map_cis_checklist.py --learn Assets/Checklists/Checklist_Danh_gia_Goc_Mapped.xlsx
```

Dùng cho bước 1: `python parse_nessus.py --checklist Assets/Checklists/Checklist_Danh_gia_Goc_Mapped.xlsx`.

| Tầng | Cách khớp | Màu |
|---|---|---|
| T0 | Cache `Assets/config/cis_mapping_cache.json` (đã duyệt lần trước) | xanh `E2EFDA` |
| T1 | CIS ID có sẵn **hoặc** `Tech_Key` (`reg_item`, `audit_policy_subcategory`, `right_type`, tham số sshd/pam…) | xanh `E2EFDA` |
| T2 | `Policy_Key` (cụm `'…'` trong tiêu đề CIS) | xanh `E2EFDA` |
| T3 | Fuzzy ≥ 0.82 | vàng nhạt `FFF2CC` — cần duyệt |
| T4 | Không khớp | vàng đậm `FFE699`, `Hình thức = Manual`, **không bịa mã** |

`Tech_Key` là **dấu vân tay kỹ thuật bất biến** nên `18.9.x` → `18.10.x` (đổi số mục) vẫn khớp. File Mapped có thêm sheet `_CIS_Catalog` (toàn bộ CIS ID + đã map hay chưa). Không ghi đè file nguồn.

## Thiếu dữ liệu = để trống + tô vàng

Script **không bịa** nội dung. Thiếu input → token `[Cần điền <nhãn>]` + **highlight vàng** (Excel `FFFFF2CC`, Word `w:highlight=yellow`).

| Thiếu | Kết quả |
|---|---|
| Metadata Master (khách hàng, hợp đồng, nhân sự…) | `[Cần điền …]` + vàng trong DOCX |
| `Ảnh hưởng` chưa nhập | ô trống + vàng, card MC-xx không có đoạn Ảnh hưởng |
| `Khuyến nghị` Nessus rỗng | ô trống + vàng (không có câu khuyến nghị mặc định) |
| Vùng mạng chưa khai báo | Exposure/Rủi ro trống + vàng, không mặc định `LAN` |
| Tiêu chuẩn đánh giá chưa khai báo | `[Cần điền Tiêu chuẩn đánh giá]` + vàng |

## `_VA.xlsx` — 4 sheet

| Sheet | Nội dung |
|---|---|
| `Thông tin chung` | Trạng thái quét từng máy; đếm theo **nguyên token IP** + cột **W**, fallback cột C |
| `Tổng hợp theo nhóm` | 1 dòng / nhóm `MC-xx`; cột 20–24 công thức; cột 25 `Ảnh hưởng` **người dùng nhập** |
| `Chi tiết lỗ hổng` | 1 dòng / (host, plugin): A–U gốc (khoá) · V–AC 8 metric CVSS (dropdown) · AD–AE điểm/mức (công thức, khoá) · AF Exposure (dropdown) · AG–AI rủi ro / mức báo cáo / ưu tiên |
| `_CVSS` | `veryHidden` — hệ số, ngưỡng, ma trận `Mức CVSS × Exposure`, bảng ưu tiên |

**Công thức Excel thuần** (không VBA) — đổi dropdown là điểm/mức/ưu tiên nhảy ngay:

```text
AD Điểm CVSS       = ROUNDUP(ROUND(Base,5),1)     Base dựng từ V..AC qua _CVSS
AE Mức CVSS        ngưỡng 9.0 / 7.0 / 4.0
AG Rủi ro thực tế  INDEX/MATCH [Mức CVSS × Exposure]
AH Mức độ báo cáo  = AG
AI Ưu tiên         INDEX/MATCH P1..P4
```

Impact tự chọn v3.0 / v3.1 theo tiền tố vector cột M → khớp `cvss.version_of()`.
Khoá sheet (không mật khẩu): mở `V7:AC<last>` + `AF7:AF<last>`; AD/AE luôn khoá. Tắt: `"va": {"protect": false}`.

## `_Audit.xlsx` — 4 sheet

| Sheet | Nội dung |
|---|---|
| `Summary` | Bảng **ngang** 1 dòng / máy: `STT · Hostname · IP · MAC · HĐH & phiên bản · Tiêu chuẩn · Pass · Failed · N/A · Chưa đánh giá`; số liệu là `COUNTIFS` trên `Checklist` (không phải số tĩnh) |
| `Checklist` | Cột **J** dropdown kết quả; cột **P** ẩn `GroupIdx` tự đánh số nhóm mới |
| `Tổng hợp nhóm` | `INDEX/MATCH` theo `GroupIdx` + `COUNTIFS` → **thêm nhóm mới là tự hiện**, không cần sửa công thức |
| `Đối soát mã` | Mã checklist có / không có trong `.nessus` |

Thêm dòng vào `Checklist` (cột P đã kéo sẵn tới `max(last_row+100, 300)`) → chạy lại bước 2, `Summary` và `Tổng hợp nhóm` tự cập nhật. Tắt đọc ngược: `--no-audit-read`.

## Nhập tay ở đâu

| File | Vị trí | Dùng cho |
|---|---|---|
| `Assets/Master.xlsx` | `1. Thông tin khách hàng` cột B từ dòng 4 | Khách hàng, hệ thống, hợp đồng, nhân sự |
| `Assets/Master.xlsx` | `2. Danh mục tài sản` dòng 7+, cột A–O | IP, hostname, vai trò, vùng mạng (cột K), owner |
| `<Host>-<IP>_VA.xlsx` | `Tổng hợp theo nhóm` cột `Ảnh hưởng` | Nội dung mục "Ảnh hưởng" của card MC-xx |
| `<Host>-<IP>_VA.xlsx` | `Chi tiết lỗ hổng` V–AC + AF | Chỉnh metric CVSS + Exposure theo bối cảnh |
| `<Host>-<IP>_Audit.xlsx` | `Checklist` cột J | Kết quả từng tiêu chí |

`Assets/Master.xlsx` **chỉ đọc**. Thiếu input → `[WARN]`, vẫn chạy, ô để trống + vàng.

## Tham số

### `parse_nessus.py`

| Tham số | Ý nghĩa |
|---|---|
| `--inputs DIR` | Thư mục vào (mặc định `inputs/`, fallback `Evidence/.nessus/`) |
| `--out DIR` | Thư mục xuất (mặc định `outputs/`) |
| `--nessus PATH` | File/thư mục `.nessus` cụ thể (lặp lại được) |
| `--name NAME` | Tên hệ thống khi dùng `--nessus` |
| `--system NAME` / `--all` | Chọn theo tên / toàn bộ, bỏ qua menu |
| `--checklist` / `--master` / `--config` | Tài nguyên (mặc định trong `Assets/`) |
| `--assets XLSX` / `--zones JSON` / `--zone-default ZONE` | Bổ sung tài sản, vùng mạng |
| `--customer / --system-name / --period / --staff / --date` | Ghi đè metadata (mặc định đọc Master) |
| `--qa-only` / `--overwrite` | Chỉ in đối soát / ghi đè thư mục đã có |

### `generate_report.py`

| Tham số | Ý nghĩa |
|---|---|
| `--out DIR` | Thư mục chứa kết quả parse (mặc định `outputs/`) |
| `--va XLSX` | File `_VA.xlsx` cụ thể (lặp lại được, bỏ qua menu) |
| `--nessus PATH` | Nguồn `.nessus` ngoài `inputs/`/`Evidence/.nessus/` |
| `--system NAME` / `--all` | Chọn theo tên / toàn bộ |
| `--template DOCX` | Mẫu báo cáo (mặc định `Assets/SAMPLE.docx`) |
| `--no-pdf` / `--no-master` / `--no-audit-read` | Không xuất PDF / không đồng bộ Master / không đọc ngược `_Audit.xlsx` |

## Quy tắc nghiệp vụ

**Gom nhóm** — `Group_Key = [Sản phẩm/HĐH] + [Loại xử lý]`; 3 loại: Nâng cấp/Vá · Chỉnh cấu hình · Lỗ hổng đặc thù.
Sản phẩm bóc từ **metadata có cấu trúc** của Nessus: CPE `cpe:/a:` trước (rank theo `plugin_name`), fallback `cpe:/o:`; ngoài bảng thương hiệu → tự ghép `vendor + product`. Loại xử lý: `patch_publication` / `fixed_pkg` / EoL / `mskb` / `usn` / xref advisory / family `… Local Security Checks` / solution *Upgrade-Update-Apply the patch* → **Patch**; solution *Configure/Disable/Enable/Restrict* → **Config**; còn lại → **Specific**.

**3 chốt an toàn:** mức nhóm = MAX · chuỗi phân rã tự sinh trên tiêu đề · Zero-Miss dừng ngay nếu `SUM(Crit/High trong nhóm) ≠ tổng gốc`.

**Exposure & Rủi ro:**

| Điều kiện | Exposure |
|---|---|
| `AV:L` / `AV:P` | Thấp |
| Vùng DMZ / Public / Internet | Cao |
| Vùng LAN / Nội bộ | Trung bình |
| Vùng MGMT / Cô lập | Thấp |
| Chưa khai báo | **trống + vàng** (không đoán) |

`Rủi ro thực tế = MATRIX[Mức CVSS][Exposure]` · thiếu CVSS → `⚠ nhập tay`.

**Nguồn vùng mạng** (giảm dần): `--zones` → `--assets` (`vlan`/`zone`) → cột K `2. Danh mục tài sản` của `<HT>_Master.xlsx` → `Assets/Master.xlsx` → `--zone-default` (mặc định rỗng).

**Cấu hình ngoài script** — `Assets/config/ncs_config.json`: `risk` (fallback zone, `cvss_version`, ngưỡng, `zone_map`, ma trận, ưu tiên), `labels`, `style`, `impact`, `va`, **`overrides`**. Thiếu file/khoá → mặc định trong `src/config.py` + `[WARN]`, **vẫn chạy**.

Khi QA báo plugin rơi vào `Khác`, thêm 1 dòng JSON là xong:

```json
"overrides": {
  "by_plugin_id": { "12345": { "product": "Oracle HTTP Server", "action": "Patch" } },
  "product_alias": { "http_server": "HTTP Server" }
}
```

**DOCX** — mức độ + ưu tiên lấy theo **cột W/X đã review** (`report_level`), fallback severity gốc khi Excel trống → DOCX và Excel luôn đồng bộ. Nhãn `CVSS vX.Y` tự nhận theo vector thực tế. Mọi run chèn vào đều kế thừa `rPr` của ô/đoạn mẫu trong `SAMPLE.docx` — script **không hardcode cỡ chữ**.

**Audit** — khớp `Mã kiểm tra` **hoặc bất kỳ CIS ID** của tiêu chí (1 tiêu chí ↔ nhiều CIS ID); nhiều sub-control cùng mã → roll-up mức xấu nhất (`ERROR > FAILED > WARNING > PASSED`). `Hình thức = Manual` → `Cần kiểm tra thủ công` + vàng, không tính là lỗi. Mã không có trong kết quả quét → để trống, chỉ báo ở sheet `Đối soát mã` + QA.

**Master (file xuất)** — `2. Danh mục tài sản` là nguồn chuẩn, khoá `Asset_ID`; đối soát `Asset_ID → IP → Hostname`; chỉ ghi **ô trống**, không sửa dữ liệu người dùng:

| Ô được tự điền từ `.nessus` | Nền |
|---|---|
| Hostname, IP, Loại thiết bị, HĐH, MAC, HĐH ảo hoá, Tiêu chuẩn đánh giá + ngày quét | xanh nhạt `E8F4FD` |
| Vai trò, Owner, Vùng mạng, Mức độ quan trọng (dữ liệu nghiệp vụ) | vàng `FFF2CC` — nhập tay |

Dòng mẫu `VD`, dòng đã có Hostname/IP không bị động tới; tự backup `Master_backup_<timestamp>.xlsx`.

**DOCX** — phụ lục kết quả chi tiết **tự sinh A–F** theo `(họ HĐH, OS, tiêu chuẩn)` thực tế của từng dự án (WIN / LNX / NET / ESXI / UNIX / OTHER); không còn cố định A=Windows, B=Linux. Mục 5.3 trỏ đúng `A.1` / `B.1`…

## Cấu trúc

```text
scripts/
├── parse_nessus.py          # Bước 1: .nessus → VA/Audit/Master xlsx
├── generate_report.py       # Bước 2: _VA.xlsx đã review → DOCX/PDF + Master
├── map_cis_checklist.py     # Bước ⓿: seed / map / learn CIS ID đa phiên bản
├── src/
│   ├── pipeline.py          # Lõi dùng chung: discover, load_system, QA, write_*
│   ├── naming.py            # <Hostname>-<IP> + sanitize tên thư mục/file
│   ├── menu.py              # Menu CLI (1,3 / 1-4 / all)
│   ├── nessus.py            # Parser streaming .nessus (Vuln + Audit, chuẩn CIS/TCVN/STIG)
│   ├── grouping.py          # Gom nhóm + Zero-Miss + project_groups theo máy
│   ├── cvss.py              # Tách vector + Base Score (3.0/3.1)
│   ├── cvss_excel.py        # Sheet _CVSS + công thức Excel thuần
│   ├── risk.py              # Exposure / Rủi ro / Ưu tiên
│   ├── config.py            # Nạp ncs_config.json
│   ├── checklist.py         # Đọc checklist gốc (mọi sheet, mọi họ HĐH)
│   ├── audit_src.py         # Catalog CIS từ .audit / .nessus / CIS .xlsx
│   ├── cis_map.py           # 4 tầng khớp + Tech_Key/Policy_Key + cache
│   ├── cis_workbook.py      # Đọc/ghi checklist, sheet _CIS_Catalog
│   ├── master_input.py      # Metadata + danh mục tài sản từ Master
│   ├── build_va.py          # <Host>-<IP>_VA.xlsx (4 sheet)
│   ├── build_audit.py       # <Host>-<IP>_Audit.xlsx (Summary ngang + GroupIdx)
│   ├── build_master.py      # <HT>_Master.xlsx
│   ├── va_read.py           # Đọc ngược _VA.xlsx
│   ├── audit_read.py        # Đọc ngược _Audit.xlsx (Checklist → kết quả)
│   ├── report.py            # DOCX từ SAMPLE.docx + PDF
│   ├── xlsx_util.py         # Wrap + auto row height
│   └── theme.py             # Màu, font, hằng số, token [Cần điền …]
├── Assets/                  # Checklists, Master.xlsx, SAMPLE.docx, config/
├── Docs/                    # Đặc tả nghiệp vụ
├── inputs/ · outputs/       # Vào / ra
└── tests/
    ├── test_smoke.py        # fixture TCVN (2 host · 6 lỗ hổng · 3 compliance)
    ├── test_cis.py          # seed / map chéo phiên bản / cache / join CIS
    └── fixtures/            # *.nessus · cis_v1.audit · cis_v2.audit · checklist_cis.xlsx
```

## Test

```bash
python tests/test_smoke.py
python tests/test_cis.py
```

Chạy **offline** trên fixture nhỏ trong `tests/fixtures/`, không cần dữ liệu thật.
