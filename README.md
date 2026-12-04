# NCS Report Toolkit

Chuyển `.nessus` + Checklist Excel → **VA / Audit / Master (xlsx)** → **Báo cáo DOCX + PDF**, chỉ với **một lệnh**.

## Cài đặt

```bash
pip install python-docx openpyxl pywin32
```

- Python 3.10+
- Windows + Microsoft Word (cập nhật Mục lục + xuất PDF). Dùng `--no-pdf` nếu không có Word.

## Chạy

```bash
# Toàn bộ pipeline (mặc định --stage all)
python ncs_report.py --nessus "Evidence/.nessus/1.DEMO_SYSTEM" --project 1.DEMO_SYSTEM

# Nhiều nguồn / nhiều file
python ncs_report.py --nessus a.nessus --nessus b.nessus --project XYZ

# Chỉ một bước
python ncs_report.py --nessus DIR --stage va
python ncs_report.py --nessus DIR --stage audit
python ncs_report.py --nessus DIR --stage master
python ncs_report.py --nessus DIR --stage report --no-pdf

# Kiểm tra dữ liệu, không ghi file
python ncs_report.py --nessus DIR --qa-only

# Khai báo vùng mạng (tùy chọn) + thông tin khách hàng
python ncs_report.py --nessus DIR --zones zones.json --customer "Công ty ABC" --date 04/12/2026

# Đổi cấu hình (ma trận rủi ro / nhãn / màu) mà không sửa code
python ncs_report.py --nessus DIR --config Assets/config/ncs_config.json

# Đã sửa dropdown vector trong file _VA.xlsx → tính lại điểm/mức, không chạy lại pipeline
python ncs_report.py --recalc-va Outputs/XYZ/XYZ_VA.xlsx
```

## Tham số

| Tham số | Ý nghĩa |
|---|---|
| `--nessus PATH` | File hoặc thư mục `.nessus` (lặp lại được) |
| `--project NAME` | Tên dự án (mặc định = tên thư mục `.nessus`) |
| `--out DIR` | Thư mục xuất (mặc định `Outputs/`) |
| `--stage {va,audit,master,report,all}` | Dừng sau bước chỉ định |
| `--checklist XLSX` | Checklist gốc (mặc định `Assets/Checklists/Checklist_Danh_gia_Goc.xlsx`) |
| `--master XLSX` | Master template (mặc định `Assets/Master.xlsx`) |
| `--template DOCX` | Mẫu báo cáo (mặc định `Assets/SAMPLE.docx`) |
| `--config JSON` | Cấu hình ma trận rủi ro / nhãn / màu (mặc định `Assets/config/ncs_config.json`) |
| `--recalc-va XLSX` | Tính lại điểm/mức trong `_VA.xlsx` sau khi sửa dropdown vector |
| `--assets XLSX` | Bổ sung thông tin tài sản (hostname, vai trò, vùng mạng…) |
| `--zones JSON` | `{"10.0.0.1": "DMZ"}` — vùng mạng theo IP |
| `--zone-default ZONE` | `DMZ` / `LAN` / `MGMT` — vùng mạng mặc định cho host chưa khai báo (mặc định `LAN`) |
| `--customer / --system / --period / --staff` | Metadata báo cáo — **mặc định đọc từ Master** (sheet `1. Thông tin khách hàng`), CLI chỉ để ghi đè |
| `--date DD/MM/YYYY` | Ngày báo cáo (mặc định hôm nay) |
| `--no-pdf` | Chỉ xuất DOCX |
| `--qa-only` | Chỉ in đối soát + QA, không ghi file |
| `--force` | Ghi đè kể cả khi file đang mở |

## Nhập tay ở đâu

Toàn bộ input khảo sát nằm trong `Assets/Master.xlsx` — script **chỉ đọc**, không sửa:

| Sheet | Cột / dòng | Dùng cho |
|---|---|---|
| `1. Thông tin khách hàng` | Cột B từ dòng 4 | Khách hàng, hệ thống, hợp đồng, thời gian, nhân sự, người lập/soát xét/phê duyệt… |
| `2. Danh mục tài sản` | Dòng 7+, cột A–O | IP, hostname, vai trò, vùng mạng (cột K), owner… |
| `2. Danh mục tài sản` | Cột P `Asset_ID` | Để trống → script tự sinh `M01`, `M02`… |

Thiếu input → script in `[WARN]` và **vẫn chạy**; ô tương ứng trong báo cáo để trống.

## Sản phẩm

```
Outputs/<project>/
├── <project>_VA.xlsx       # Thông tin chung · Tổng hợp theo nguyên nhân · Chi tiết · Dữ liệu gốc Nessus · Đối soát
├── <project>_Audit.xlsx    # Summary · Checklist · Tổng hợp nhóm · Đối soát mã
├── <project>_Master.xlsx   # Master tổng hợp (VA + Audit + Audit_Failed_Detail + VA_Grouped)
├── <project>_BaoCao.docx
└── <project>_BaoCao.pdf
```

## Quy tắc nghiệp vụ

**Gom nhóm VA** — `Group_Key = [Sản phẩm/HĐH] + [Loại xử lý]`, 3 loại: Nâng cấp/Vá · Chỉnh cấu hình · Lỗ hổng đặc thù.
Bóc sản phẩm theo thứ tự: CPE → giao thức (nếu là lỗi cấu hình) → tiền tố `plugin_name` → giao thức → `Khác`.

**3 chốt an toàn:** mức độ nhóm = MAX (không trộn tầng) · chuỗi phân rã tự sinh trên tiêu đề · Zero-Miss Check dừng ngay nếu `SUM(Crit/High trong nhóm) ≠ tổng gốc`.

**Exposure & Rủi ro thực tế:**

| Điều kiện | Exposure |
|---|---|
| `AV:L` / `AV:P` | Thấp |
| Vùng DMZ / Public / Internet | Cao |
| Vùng LAN / Nội bộ | Trung bình |
| Vùng MGMT / Cô lập | Thấp |
| Chưa khai báo vùng | lấy `--zone-default` (mặc định `LAN` → Trung bình) và ghi lý do ở cột `Ghi chú` |

`Rủi ro thực tế = MATRIX[Mức CVSS][Exposure]` · `Mức độ (báo cáo) = Rủi ro thực tế` · thiếu CVSS → `⚠ nhập tay`.

**Nguồn vùng mạng** (ưu tiên giảm dần): `--zones` → `--assets` (`vlan`/`zone`) → cột K `2. Danh mục tài sản` của `<project>_Master.xlsx` lần trước → `Assets/Master.xlsx` → `--zone-default` (`LAN`).

**Cấu hình ngoài script** — `Assets/config/ncs_config.json` chứa `risk` (fallback zone, ngưỡng CVSS, `zone_map`, ma trận `Mức CVSS × Exposure`, ánh xạ ưu tiên), `labels` (nhãn mức độ / ưu tiên / kết quả / trạng thái lộ trình) và `style` (màu nền/chữ mức độ, màu nền/chữ ưu tiên P1–P4, màu chữ trạng thái lộ trình, màu cột Kết quả, giới hạn ô Excel). Thiếu file hoặc thiếu khoá → dùng mặc định trong `ncs/config.py` và in `[WARN]`, **vẫn chạy**.

**Vector CVSS trong `_VA.xlsx`** — sheet `Chi tiết lỗ hổng` có 8 cột `AV/AC/PR/UI/S/C/I/A` (dropdown, tự fill từ `.nessus`), kèm 6 cột tính lại: `Điểm CVSS`, `Mức CVSS`, `Exposure`, `Rủi ro thực tế`, `Mức độ (báo cáo)`, `Ưu tiên`. Điểm + mức gốc của Nessus vẫn được giữ nguyên ở các cột bên trái. Excel không giữ được công thức CVSS an toàn trong một ô, nên script ghi **giá trị tĩnh**; sau khi đổi dropdown, chạy `--recalc-va` để tính lại (công thức đã đối soát khớp 85/85 dòng với Nessus).

**Font/màu báo cáo** — mọi run chèn vào bảng hoặc đoạn đều kế thừa `rPr` của ô/đoạn mẫu trong `SAMPLE.docx`; script **không hardcode cỡ chữ**. Màu `Ưu tiên` (P1 `C00000` · P2 `FFC000` · P3 `FFFF00` · P4 `92D050`) và `Kết quả` (`Đạt` `E2EFDA`/`375623` · `Không đạt` `FBE2D5`/`C00000` · `Cần kiểm tra thủ công` `FFF2CC`/`9C6500` · `Lỗi thực thi` `F8CBAD`/`833C00`) lấy đúng theo SAMPLE.

**Dữ liệu gốc Nessus** — sheet thứ 4 của file VA, 41 trường gốc (`Plugin Name/ID`, `Severity`, `VPR`, `EPSS`, `CVSS v3/v2 base + temporal + vector`, `Exploit *`, `Threat *`, `CISA-KNOWN-EXPLOITED`, `USN`, `Installed/Fixed package`, `Hosts`...). 1 dòng / plugin, gộp mọi host; `Output` nhiều host → gắn nhãn `[IP]`.

**Audit** — map `Mã kiểm tra` (WIN-*/LNX-*) ↔ `compliance-check-name` trong `.nessus`; nhiều sub-control cùng mã → roll-up theo mức xấu nhất (`ERROR > FAILED > WARNING > PASSED`), bằng chứng gắn tiền tố `[tên check]`. Mã không có trong kết quả quét → **để trống** (không ghi "Không áp dụng"), chỉ báo ở sheet `Đối soát mã` và cảnh báo QA.

**Master = nguồn chuẩn (chỉ đọc)** — `1. Thông tin khách hàng` cung cấp metadata báo cáo; `2. Danh mục tài sản` cung cấp IP / hostname / vai trò / vùng mạng / owner / Asset_ID. Input tay còn thiếu → in `[WARN]` và **vẫn chạy**, ô tương ứng để trống.

**Master (file xuất)** — `2. Danh mục tài sản` là nguồn chuẩn, khóa chính `Asset_ID`; đối soát `Asset_ID → IP → Hostname`; chỉ ghi vùng kết quả, không sửa sheet khảo sát 0–5; tự backup `Master_backup_<timestamp>.xlsx`.

## Cấu trúc

```text
scripts/
├── ncs_report.py            # CLI duy nhất
├── ncs/
│   ├── nessus.py            # Parser streaming .nessus (Vuln + Audit)
│   ├── grouping.py          # Gom nhóm + Zero-Miss
│   ├── risk.py              # Exposure / Rủi ro / Ưu tiên
│   ├── cvss.py              # Tách vector CVSS v3 + tính lại Base Score
│   ├── config.py            # Nạp Assets/config/ncs_config.json
│   ├── recalc.py            # --recalc-va: tính lại điểm/mức sau khi sửa dropdown
│   ├── checklist.py         # Đọc checklist gốc
│   ├── master_input.py      # Đọc metadata + danh mục tài sản từ Master
│   ├── build_va.py          # Xuất <project>_VA.xlsx
│   ├── build_audit.py       # Xuất <project>_Audit.xlsx
│   ├── build_master.py      # Xuất <project>_Master.xlsx
│   ├── report.py            # Sinh DOCX từ SAMPLE.docx + xuất PDF
│   ├── xlsx_util.py         # Helper định dạng Excel
│   └── theme.py             # Màu, font, hằng số
├── Assets/
│   ├── Checklists/Checklist_Danh_gia_Goc.xlsx
│   ├── Master.xlsx
│   ├── SAMPLE.docx
│   ├── config/ncs_config.json   # Cấu hình người dùng chỉnh (ma trận, nhãn, màu)
│   └── _Reference/          # Mẫu tham chiếu định dạng (không dùng khi chạy)
├── Docs/                    # Đặc tả nghiệp vụ (VA_Grouped.txt, Master_guide.txt)
├── Evidence/.nessus/        # Dữ liệu quét đầu vào
└── Outputs/                 # Sản phẩm
```
