# NCS Report Toolkit

Chuyển đổi dữ liệu quét **Nessus (`.nessus`)** + **Checklist (`.xlsx`)** + **Master (`.xlsx`)** thành bộ hồ sơ **VA / Audit / Master Excel** để review, sau đó tự động xuất báo cáo **Word (`.docx`)** và **PDF (`.pdf`)** chuẩn mẫu NCS.

## Luồng hoạt động

```mermaid
flowchart LR
    A["inputs/&lt;DuAn&gt;/<br/>*.nessus (+ Master/Checklist)"] --> B["1. parse_nessus.py"]
    B --> C["outputs/&lt;DuAn&gt;/xlsx/<br/>_VA.xlsx · _Audit.xlsx · _Master.xlsx"]
    C --> D["Review trên Excel<br/>(Dropdown · Ảnh hưởng · Ctrl+S)"]
    D --> E["2. generate_report.py"]
    E --> F["outputs/&lt;DuAn&gt;/<br/>_Report.docx &amp; _Report.pdf"]

    S0["Tuỳ chọn: map_cis_checklist.py<br/>hoặc Skill ncs-checklist-builder"] -.-> A
    S1["Tuỳ chọn: Skill ncs-va-grouper<br/>(Việt hoá VA)"] -.-> D
    S2["Tuỳ chọn: sanitize.py<br/>(Ẩn danh trước khi đưa AI)"] -.-> D
```

- **Tách 2 bước độc lập**: Bước 1 tạo Excel, Bước 2 đọc lại kết quả đã review tay để xuất Word/PDF — chạy lại Bước 2 **không ghi đè** chỉnh sửa của bạn.
- **Tự nhớ cấu hình dự án**: `manifest.json` lưu đường dẫn `.nessus`, `Checklist`, `Master` đã dùng → Bước 2 chỉ cần chọn dự án, không phải gõ lại tham số.

## Cài đặt & Bắt đầu nhanh

**Yêu cầu:** Python `3.10+` · Excel `2019+` · Windows + Microsoft Word *(nếu xuất PDF; máy không có Word dùng `--no-pdf`)*.

```bash
pip install -r requirements.txt
```

**Chạy trong 3 bước:**

```bash
# 0. Tạo sẵn thư mục inputs/ và outputs/ (chỉ cần chạy lần đầu)
python parse_nessus.py --init

# -> Copy các file .nessus vào thư mục: inputs/<TenDuAn>/

# 1. Sinh các file Excel VA / Audit / Master để review
python parse_nessus.py

# 2. Xuất báo cáo Word + PDF sau khi đã review Excel
python generate_report.py
```

## Cấu trúc thư mục

```text
ncs-report-toolkit/
├── Assets/                          # Mẫu gốc dùng chung (KHÔNG sửa trực tiếp cho từng dự án)
│   ├── Master.xlsx                  # Mẫu Master mặc định
│   ├── SAMPLE.docx                  # Mẫu báo cáo Word
│   ├── Checklist_Danh_gia_Goc.xlsx  # Bộ Checklist gốc mặc định
│   └── config/ncs_config.json       # Cấu hình nhóm VA, overrides, quy tắc
│
├── inputs/                          # Dữ liệu đầu vào (mỗi dự án 1 thư mục con)
│   ├── Master.xlsx                  # [Tuỳ chọn] Master dùng chung cho nhiều dự án
│   ├── Checklist*.xlsx              # [Tuỳ chọn] Checklist dùng chung cho nhiều dự án
│   └── <TenDuAn>/
│       ├── *.nessus                 # [BẮT BUỘC] Các file quét Nessus
│       ├── Master*.xlsx             # [Tuỳ chọn] Ưu tiên cao hơn Master dùng chung
│       └── Checklist*.xlsx          # [Tuỳ chọn] Ưu tiên *_Mapped.xlsx -> không có lấy gốc
│
├── outputs/                         # Kết quả đầu ra (tự sinh, tự tăng _v2, _v3 khi chạy lại)
│   └── <TenDuAn>/
│       ├── manifest.json            # Metadata kết nối giữa Bước 1 và Bước 2
│       ├── xlsx/
│       │   ├── <Hostname>-<IP>/
│       │   │   ├── <Hostname>-<IP>_VA.xlsx
│       │   │   └── <Hostname>-<IP>_Audit.xlsx
│       │   └── <TenDuAn>_Master.xlsx
│       ├── <TenDuAn>_Audit_Review.xlsx  # [Tuỳ chọn] File review nhanh từ export_audit_review.py
│       ├── <TenDuAn>_Master.xlsx    # Bản Master đã đồng bộ sau Bước 2
│       ├── <TenDuAn>_Report.docx
│       └── <TenDuAn>_Report.pdf
│
└── Masked/                          # [Tạo khi dùng sanitize.py] Bản ẩn danh sạch để đưa AI
    ├── <TenDuAn>/                   # Dữ liệu đã mask (an toàn cho Agent CLI / Web AI)
    └── .maps/                       # Bảng đối chiếu bí mật (bị chặn khỏi Git & Agent CLI)
```

> **Thứ tự ưu tiên file đầu vào:** Tham số CLI (`--master` / `--checklist`) > Cùng thư mục dự án (`inputs/<TenDuAn>/`) > Thư mục `inputs/` dùng chung > Mặc định trong `Assets/`.

## Các lệnh thường dùng

| Mục đích | Lệnh |
| --- | --- |
| Chạy theo menu chọn dự án | `python parse_nessus.py` / `python generate_report.py` |
| Chạy đích danh 1 dự án | `python parse_nessus.py --system DEMO` |
| Chạy tất cả dự án, không hỏi | `python parse_nessus.py --all` / `python generate_report.py --all` |
| Ghi đè thư mục output cũ | `python parse_nessus.py --system DEMO --overwrite` |
| Chỉ kiểm tra QA, không xuất file | `python parse_nessus.py --system DEMO --qa-only` |
| Chỉ đồng bộ Master từ VA/Audit | `python generate_report.py --system DEMO --master-only` |
| Xuất Word/PDF không đọc lại `_Audit.xlsx` | `python generate_report.py --system DEMO --no-audit-read` |
| Xuất Word/PDF không đồng bộ lại Master | `python generate_report.py --system DEMO --no-master` |
| Chỉ xuất Word, bỏ qua PDF | `python generate_report.py --system DEMO --no-pdf` |
| Hiện thêm cột Cảnh báo trong bảng tổng kết Audit | `python generate_report.py --system DEMO --show-warning` |

## Quy trình Review trên Excel (giữa Bước 1 và Bước 2)

| File | Sheet | Việc cần làm |
| --- | --- | --- |
| `<TenDuAn>_Master.xlsx` | `1. Thông tin khách hàng` | Điền các ô còn trống (tô đỏ nhạt): Khách hàng, Hợp đồng, Nhân sự, **Kết luận**… |
| `<TenDuAn>_Master.xlsx` | `2. Danh mục tài sản` | Bổ sung `Vai trò`, `Môi trường`, `Vùng mạng/VLAN`, `Owner` (có sẵn dropdown); `Ghi chú` để trống mặc định để tự ghi. |
| `<Host>_VA.xlsx` | `Tổng hợp theo nhóm` | Kiểm tra `Mức độ (Nessus)` (`C`), `Mức độ sau review` (`T`), `Ưu tiên khắc phục` (`U`), điền **`Ảnh hưởng` (`V`)**. |
| `<Host>_VA.xlsx` | `Chi tiết lỗ hổng` | Điều chỉnh 8 metric CVSS (`R–Y`) và **`Khả năng khai thác thực tế` (`AB`)** *(tra cứu trên sheet `_CVSS` hiển thị, khoá chỉ đọc)* — `Điểm CVSS sau review` (`Z`), `Mức độ sau review` (`AC`), `Ưu tiên khắc phục` (`AD`) tự tính lại; `Ghi chú` (`Q`) chỉ nhắc khi thiếu CVSS / vùng mạng. |
| `<Host>_Audit.xlsx` | `Checklist` | Cập nhật cột **`Kết quả` (H)** (`Đạt` / `Không đạt` / `Cảnh báo` / `N/A` / `Cần kiểm tra thủ công` / `Lỗi thực thi` / `Chưa đánh giá`) — nền tự đổi màu theo dropdown; sửa riêng `Khuyến nghị khắc phục` (`K`) cho từng máy nếu cần; `Ghi chú` (`J`) để trống mặc định trừ lỗi thực thi. |

Sau khi chỉnh xong, nhấn **`Ctrl+S`** lưu file rồi chạy `python generate_report.py`. *(Nếu quên mở Excel bấm `Ctrl+S`, Bước 2 vẫn tự tính lại điểm CVSS, CVSS Vector và mức độ bằng Python.)*

### Review nhanh các mục Audit thủ công (`export_audit_review.py`)

Trích lọc toàn bộ tiêu chí cần rà soát (`Cảnh báo`, `Cần kiểm tra thủ công`, `Lỗi thực thi`, `Chưa đánh giá`, ô trống; thêm `--include-failed` để gồm cả `Không đạt`) ra 1 file `<TenDuAn>_Audit_Review.xlsx` (3 sheet: `Tổng hợp`, `Gộp theo tiêu chí`, `Chi tiết từng máy`), sau khi điền xong thì nhập ngược về từng `*_Audit.xlsx`:

```bash
python export_audit_review.py --system DEMO
python export_audit_review.py --system DEMO --include-failed
python export_audit_review.py --apply outputs/DEMO/DEMO_Audit_Review.xlsx
```

Khi `--apply`, kết quả ở `Chi tiết từng máy` được ưu tiên ghi đè `Gộp theo tiêu chí` (cho phép chỉnh ngoại lệ từng máy); xong chạy `python generate_report.py --system DEMO` để cập nhật Master và Word.

## Ẩn danh dữ liệu trước khi đưa AI (`sanitize.py`)

Công cụ ẩn danh 2 chiều chạy hoàn toàn offline cho `.nessus`, `.xlsx`, `.docx`, `.txt`, `.json`, `.xml`, `.audit` (bảo toàn công thức Excel, format Word, tên file và danh sách trắng `CVE`/`KB`/`CVSS`/số phiên bản):

```bash
# 0. Chạy chế độ menu tương tác (tự dò dự án trong inputs/ / outputs/ / Masked/, hỗ trợ chọn nhiều: 1 / 1,3 / 1-4 / all)
python sanitize.py

# 1. Ẩn danh bản sạch vào Masked/<ten>/ + bảng map vào Masked/.maps/
python sanitize.py mask inputs/<DuAn> --keywords "TenCongTy,TenDuAn,SoHD"
# hoặc chọn nhanh theo tên dự án (ưu tiên outputs/<DuAn> rồi inputs/<DuAn>):
python sanitize.py mask --system <DuAn>

# 2. Quét xác nhận 0 rò rỉ trước khi gửi lên Web AI hoặc Agent CLI
python sanitize.py check Masked/<DuAn> --map Masked/.maps/<DuAn>_secret_map.json

# 3. Khôi phục dữ liệu thật sau khi AI xử lý xong
python sanitize.py restore Masked/<DuAn> --map Masked/.maps/<DuAn>_secret_map.json
```

Thư mục `Masked/` và mọi `*secret_map*.json` đã được chặn khỏi Git (`.gitignore`), đồng thời `Masked/.maps/` bị chặn khỏi Agent CLI (`.claudeignore`, `.geminiignore`, `.cursorignore`) để Agent làm việc trên dữ liệu sạch trong `Masked/<DuAn>/` mà không bao giờ đọc nhầm bảng đối chiếu bí mật.

## Tuỳ chọn mở rộng (Skills & CIS Mapping)

### 1. Map Checklist sang bộ CIS đa phiên bản (`.audit`)

Giữ một bản Checklist tiếng Việt duy nhất, map tự động sang CIS ID của từng đời OS (Windows 2016/2019/2022, Ubuntu 20.04/22.04/24.04…):

```bash
python map_cis_checklist.py --seed                                          # Gắn dấu vân tay Tech_Key/Policy_Key (1 lần)
python map_cis_checklist.py --source Assets/portal_audits/.../CIS.audit     # Map sang đời OS mới
python map_cis_checklist.py --learn Assets/..._Mapped.xlsx                  # Lưu các dòng đã duyệt vào cache
```

- **Màu xanh**: Tự khớp chính xác (`Cache` / `CIS ID` / `Tech_Key` / `Policy_Key`).
- **Màu vàng**: Khớp mờ hoặc `Manual` — cần rà tay, script không tự bịa mã.

### 2. Việt hoá & chuẩn hoá nội dung VA (`Skills/ncs-va-grouper/`)

Tự động Việt hoá tiêu đề, mô tả, ảnh hưởng và khuyến nghị cho các nhóm `MC-xx` (tận dụng cache thuật ngữ, sinh `va_groups_vi.json` cho Bước 2):

```bash
python Skills/ncs-va-grouper/scripts/extract_va_groups.py --system-dir outputs/DEMO/xlsx
python Skills/ncs-va-grouper/scripts/apply_va_cache.py --in catalog/va_extracted.json
python Skills/ncs-va-grouper/scripts/apply_va_edits.py --system-dir outputs/DEMO/xlsx
python Skills/ncs-va-grouper/scripts/validate_va_enrichment.py --system-dir outputs/DEMO/xlsx
```

## Nguyên tắc dữ liệu & Quy tắc sửa Excel

- **Chống bịa dữ liệu (Anti-hardcode)**: Mọi trường thông tin còn thiếu sẽ để trống hoặc hiện `[Cần điền ...]` **tô nền vàng** trong Word để người review thấy ngay.
- **Không đổi tên cột tiêu đề** trong `Checklist*.xlsx`, `_VA.xlsx`, `_Audit.xlsx` (script định vị cột theo tên tiêu đề; có thể đổi thứ tự cột nhưng đổi tên sẽ không đọc được).
- **Sheet `2. Danh mục tài sản` trong `Master.xlsx`**: nhận diện theo tên tiêu đề dòng 5 và fallback về vị trí cột mặc định `A..P` nếu tiêu đề bị đổi nhẹ.
- **Kiểm thử tự động**: Chạy đủ 5 bộ test sau mỗi lần sửa code:

```bash
python tests/test_audit_review.py
python tests/test_sanitizer.py
python tests/test_smoke.py
python tests/test_cis.py
python tests/test_skills_contract.py
```
