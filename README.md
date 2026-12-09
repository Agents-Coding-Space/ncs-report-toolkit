# NCS Report Toolkit

Chuyển đổi dữ liệu quét **Nessus (`.nessus`)** + **Checklist (`.xlsx`)** + **Master (`.xlsx`)** thành bộ hồ sơ **VA / Audit / Master Excel** để review, tự động giải mã token ẩn danh (nếu dùng `sanitize.py` với AI) và xuất báo cáo **Word (`.docx`)** / **PDF (`.pdf`)** chuẩn mẫu NCS.

## Luồng hoạt động

```mermaid
flowchart LR
    A["inputs/&lt;DuAn&gt;/<br/>*.nessus (+ Master/Checklist)"] --> B["1. parse_nessus.py"]
    B --> C["outputs/&lt;DuAn&gt;/xlsx/<br/>_VA.xlsx · _Audit.xlsx · _Master.xlsx"]
    C --> D["Review trên Excel<br/>(Dropdown · Ảnh hưởng · Ctrl+S)"]
    D --> E["2. generate_report.py<br/>(Tự giải mã token ẩn danh + Đồng bộ Master)"]
    E --> F["outputs/&lt;DuAn&gt;/<br/>_Report.docx &amp; _Report.pdf"]

    S0["Tuỳ chọn: map_cis_checklist.py<br/>hoặc Skill ncs-checklist-builder"] -.-> A
    S1["Tuỳ chọn: Skill ncs-va-grouper<br/>(Việt hoá VA)"] -.-> D
    S2["Tuỳ chọn: sanitize.py (Masked/)<br/>&amp; export_audit_review.py"] -.-> D
```

- **Tách 2 bước độc lập**: Bước 1 tạo Excel, Bước 2 đọc lại kết quả đã review tay để xuất Word/PDF — chạy lại Bước 2 **không ghi đè** chỉnh sửa của bạn.
- **Tự nhớ cấu hình dự án**: `manifest.json` lưu đường dẫn `.nessus`, `Checklist`, `Master` đã dùng → Bước 2 chỉ cần chọn dự án, không phải gõ lại tham số.
- **An toàn khi kết hợp AI**: Chỉ cần dán khuyến nghị AI trả về (chứa `192.0.2.x`, `HOST-03`…) vào file trong `outputs/<DuAn>/`, `export_audit_review.py --apply` và `generate_report.py` tự động dò `Masked/.maps/<DuAn>_secret_map.json` để giải mã về IP/hostname thật trước khi xuất báo cáo.

## Cài đặt & Bắt đầu nhanh

**Yêu cầu:** Python `3.10+` · Excel `2019+` · Windows + Microsoft Word *(cập nhật sẵn số trang Mục lục trong `.docx` và xuất `.pdf` khi truyền `--pdf`; tự động fallback LibreOffice `soffice` nếu thiếu Word COM)*.

```bash
pip install -r requirements.txt
```

```bash
# 0. Tạo sẵn thư mục inputs/, outputs/, Masked/, Restored/ (chỉ cần chạy lần đầu)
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
├── Masked/                          # [Tạo khi dùng sanitize.py] Bản ẩn danh sạch để đưa AI
│   ├── <TenDuAn>/                   # Dữ liệu đã mask (an toàn cho Agent CLI / Web AI)
│   └── .maps/                       # Bảng đối chiếu bí mật (bị chặn khỏi Git & Agent CLI)
│
└── Restored/                        # Bản khôi phục dữ liệu thật từ sanitize.py restore
    └── <TenDuAn>/                   # Tách riêng khỏi Masked/, bị chặn khỏi Git & Agent CLI
```

> **Thứ tự ưu tiên file đầu vào:** Tham số CLI (`--master` / `--checklist`) > Cùng thư mục dự án (`inputs/<TenDuAn>/`) > Thư mục `inputs/` dùng chung > Mặc định trong `Assets/`.

## Lệnh chạy nhanh theo tình huống

| Tình huống hằng ngày | Lệnh thực thi |
| --- | --- |
| Chạy tương tác (menu chọn số / nhiều dự án) | `python parse_nessus.py` · `python generate_report.py` · `python sanitize.py` |
| Parse & xuất báo cáo 1 dự án cụ thể | `python parse_nessus.py --system DEMO` → `python generate_report.py --system DEMO` |
| Chỉ đồng bộ lại Master sau khi sửa VA/Audit | `python generate_report.py --system DEMO --master-only` |
| Xuất thêm báo cáo PDF cùng Word | `python generate_report.py --system DEMO --pdf` |
| Hiện thêm cột `Cảnh báo` ở bảng 2.1, 2.2, 5.2.x | `python generate_report.py --system DEMO --show-warning` |
| Xuất file tổng hợp review thủ công Audit rồi áp ngược | `python export_audit_review.py --system DEMO` → `python export_audit_review.py --apply outputs/DEMO/DEMO_Audit_Review.xlsx` |
| Ẩn danh nhanh 1 dự án trước khi đưa AI phân tích | `python sanitize.py mask --system DEMO --keywords "TenCongTy,TenDuAn"` |
| Chạy thử kiểm tra/giải mã token giả còn sót ở `outputs/` | `python sanitize.py unmask --system DEMO --dry-run` |

## Bảng tổng hợp đầy đủ flag theo từng script

### 1. `parse_nessus.py` — Đọc `.nessus`, sinh Excel VA / Audit / Master

| Flag / Lệnh | Mặc định | Giải thích |
| --- | --- | --- |
| `--init` | `False` | Tạo sẵn `inputs/`, `outputs/`, `Masked/`, `Restored/` kèm hướng dẫn rồi thoát |
| `--system NAME` | `None` | Tên dự án trong `inputs/` cần xử lý (bỏ qua menu) |
| `--all` | `False` | Xử lý toàn bộ dự án có trong `inputs/` |
| `--inputs DIR` | `inputs/` | Thư mục gốc chứa dữ liệu vào |
| `--out DIR` | `outputs/` | Thư mục gốc xuất kết quả Excel |
| `--nessus PATH` | `None` | Truyền file hoặc thư mục `.nessus` cụ thể (cho phép truyền nhiều lần) |
| `--name NAME` | `None` | Tên hệ thống khi dùng kèm `--nessus` |
| `--checklist XLSX` | `None` | File Checklist cụ thể (mặc định tự dò theo thứ tự ưu tiên) |
| `--master XLSX` | `None` | File Master cụ thể (mặc định tự dò theo thứ tự ưu tiên) |
| `--config JSON` | `Assets/config/ncs_config.json` | File cấu hình nhóm VA, màu sắc và overrides |
| `--assets XLSX` | `None` | File Excel/JSON phụ trợ thông tin tài sản |
| `--zones JSON` | `None` | Map IP sang vùng mạng dạng JSON (vd `'{"192.0.2.10": "DMZ"}'`) |
| `--zone-default ZONE` | `""` | Vùng mạng mặc định cho các IP chưa được khai báo |
| `--date DD/MM/YYYY` | `None` | Ngày lập báo cáo hiển thị trong Excel |
| `--customer TEXT` | `None` | Tên khách hàng |
| `--system-name TEXT` | `None` | Tên hệ thống thông tin hiển thị trong báo cáo |
| `--period TEXT` | `None` | Đợt đánh giá / kỳ kiểm tra |
| `--staff TEXT` | `None` | Nhân sự thực hiện |
| `--qa-only` | `False` | Chỉ chạy kiểm tra đối soát QA và in thống kê, không ghi file Excel |
| `--overwrite` | `False` | Ghi đè thẳng vào `outputs/<name>` thay vì tự tăng hậu tố `_v2`, `_v3` |

### 2. `generate_report.py` — Đồng bộ Master & xuất Word / PDF

| Flag / Lệnh | Mặc định | Giải thích |
| --- | --- | --- |
| `--system NAME` | `None` | Tên hệ thống trong `outputs/` cần xuất báo cáo (bỏ qua menu) |
| `--all` | `False` | Xuất báo cáo cho mọi hệ thống có trong `outputs/` |
| `--out DIR` | `outputs/` | Thư mục chứa kết quả từ Bước 1 |
| `--va XLSX` | `None` | Truyền trực tiếp từng file `*_VA.xlsx` (cho phép truyền nhiều lần) |
| `--nessus PATH` | `None` | Nguồn `.nessus` bổ sung khi không có trong `manifest.json` hoặc `inputs/` |
| `--checklist XLSX` | `None` | File Checklist cụ thể (mặc định đọc từ `manifest.json` / tự dò) |
| `--master XLSX` | `None` | File Master cụ thể (mặc định đọc từ `manifest.json` / tự dò) |
| `--template DOCX` | `Assets/SAMPLE.docx` | File mẫu Word dùng làm khung báo cáo |
| `--config JSON` | `Assets/config/ncs_config.json` | File cấu hình nhóm VA, overrides và tuỳ chọn báo cáo |
| `--assets XLSX` | `None` | File Excel/JSON phụ trợ thông tin tài sản |
| `--zones JSON` | `None` | Map IP sang vùng mạng dạng JSON |
| `--zone-default ZONE` | `""` | Vùng mạng mặc định nếu IP chưa có trong Master/zones |
| `--date DD/MM/YYYY` | `None` | Ghi đè ngày báo cáo |
| `--customer TEXT` | `None` | Ghi đè tên khách hàng |
| `--system-name TEXT` | `None` | Ghi đè tên hệ thống trong báo cáo |
| `--period TEXT` | `None` | Ghi đè đợt đánh giá |
| `--staff TEXT` | `None` | Ghi đè danh sách nhân sự thực hiện |
| `--show-warning` | `False` *(hoặc `ncs_config.json`)* | Chèn thêm cột `Cảnh báo` vào các bảng tổng kết Audit `2.1`, `2.2` và `5.2.x` |
| `--pdf` | `False` | Xuất thêm file `<TenDuAn>_Report.pdf` (mặc định chỉ sinh `_Report.docx` và cập nhật Mục lục qua Word COM) |
| `--no-pdf` | `False` | Tương thích ngược (mặc định hiện đã không xuất PDF nếu không truyền `--pdf`) |
| `--no-master` | `False` | Không đồng bộ lại file `<TenDuAn>_Master.xlsx` |
| `--master-only` | `False` | Chỉ đọc lại `*_VA.xlsx` / `*_Audit.xlsx` để đồng bộ Master, không sinh DOCX/PDF |
| `--no-audit-read` | `False` | Không đọc lại chỉnh sửa từ `*_Audit.xlsx` (giữ nguyên kết quả từ `.nessus`) |
| `--no-unmask` | `False` | Tắt tự động giải mã token ẩn danh trên Excel trước khi đọc VA/Audit (vẫn cảnh báo nếu thấy token giả) |
| `--map JSON` | `None` | Đường dẫn `secret_map.json` thủ công để giải mã tại chỗ (mặc định tự dò `Masked/.maps/`) |

### 3. `export_audit_review.py` — Trích lọc & đồng bộ review Audit thủ công

| Flag / Lệnh | Mặc định | Giải thích |
| --- | --- | --- |
| `--system NAME` | `None` | Tên dự án trong `outputs/` cần trích xuất hoặc làm ngữ cảnh khi `--apply` |
| `--all` | `False` | Xuất file `<TenDuAn>_Audit_Review.xlsx` cho mọi dự án có `*_Audit.xlsx` |
| `--dir DIR` | `outputs/` | Thư mục gốc chứa dữ liệu dự án |
| `--out XLSX` | `outputs/<DuAn>/<DuAn>_Audit_Review.xlsx` | Đường dẫn file Review xuất ra (áp dụng khi xuất 1 dự án) |
| `--include-failed` | `False` | Trích thêm cả các tiêu chí `Không đạt` ngoài `Cảnh báo` / `Cần kiểm tra thủ công` / `Lỗi thực thi` / `Chưa đánh giá` |
| `--apply REVIEW_XLSX` | `None` | Đọc file Review đã điền (`Gộp theo tiêu chí` + ưu tiên `Chi tiết từng máy`) để ghi ngược về từng `*_Audit.xlsx` |
| `--no-unmask` | `False` | Tắt tự động giải mã token ẩn danh trên `REVIEW_XLSX` trước khi `--apply` |
| `--map JSON` | `None` | Đường dẫn `secret_map.json` thủ công khi `--apply` (mặc định tự dò `Masked/.maps/`) |

### 4. `sanitize.py` — Ẩn danh 2 chiều & giải mã tại chỗ cho AI

Chạy không tham số (`python sanitize.py`) để mở menu tương tác tự dò `inputs/` / `outputs/` / `Masked/`, hỗ trợ chọn 1 hoặc nhiều dự án (`1` / `1,3` / `1-4` / `all`) cho cả 4 chế độ `mask`, `restore`, `check`, `unmask`.

| Lệnh con / Flag | Mặc định | Giải thích |
| --- | --- | --- |
| `mask [target]` | — | Ẩn danh file/thư mục nguồn sang bản sạch và sinh `secret_map.json` *(mặc định loại trừ `.nessus`)* |
| `unmask [target]` | — | Giải mã tại chỗ các token giả khớp `secret_map.json` ngay trên Excel trong `outputs/` *(mặc định loại trừ `.nessus`)* |
| `restore <target>` | — | Khôi phục toàn bộ file/thư mục từ bản đã mask sang `Restored/` (kèm `--map`; *mặc định loại trừ `.nessus`*) |
| `check <target>` | — | Quét chống rò rỉ dữ liệu thật (IP nội bộ, MAC, email, tên khách hàng theo `--map`) |
| `--system NAME` | `None` | Dùng với `mask` / `unmask`: tự chọn `outputs/<NAME>` (ưu tiên) hoặc `inputs/<NAME>` |
| `--out PATH` | `Masked/<ten>` *(mask)* / `Restored/<ten>` *(restore)* | File/thư mục đích khi `mask` hoặc `restore` |
| `--map JSON` | `Masked/.maps/<ten>_secret_map.json` | File bảng ánh xạ 2 chiều (bắt buộc truyền khi `restore`) |
| `--master XLSX` | Tự dò 3 tầng | Dùng với `mask`: seed trước tên khách hàng, hợp đồng, nhân sự, tài sản từ Master |
| `--keywords TEXT` | `""` | Dùng với `mask`: các từ khoá nhạy cảm cần ẩn danh bổ sung, phân tách bằng dấu phẩy |
| `--dry-run` | `False` | Dùng với `unmask`: chỉ liệt kê các token giả phát hiện được (`fake -> real`), không ghi đè file |
| `--include-nessus` | `False` | Dùng với `mask` / `unmask` / `restore`: xử lý cả file `.nessus` *(mặc định luôn loại trừ)* |

### 5. `map_cis_checklist.py` — Map Checklist sang bộ CIS đa phiên bản

| Flag / Lệnh | Mặc định | Giải thích |
| --- | --- | --- |
| `--checklist XLSX` | `Assets/Checklist_Danh_gia_Goc.xlsx` | File Checklist tiếng Việt nguồn |
| `--source PATH` | `None` | File hoặc thư mục benchmark chuẩn (`.audit` / `.nessus` / CIS `.xlsx`) dùng khi map |
| `--out XLSX` | `<tên>_Seeded.xlsx` / `<tên>_Mapped.xlsx` | Đường dẫn file xuất ra (không trùng với file nguồn) |
| `--cache JSON` | `Assets/config/cis_mapping_cache.json` | Kho cache tri thức map tiêu chí |
| `--seed` | `False` | Chỉ gắn 2 cột ẩn `Policy_Key` + `Tech_Key` vào Checklist gốc |
| `--learn MAPPED_XLSX` | `None` | Học các dòng đã duyệt (`✓` / `⚠`) từ file Mapped để cập nhật cache |

## Quy trình Review trên Excel (giữa Bước 1 và Bước 2)

| File | Sheet | Việc cần làm |
| --- | --- | --- |
| `<TenDuAn>_Master.xlsx` | `1. Thông tin khách hàng` | Điền các ô còn trống (tô vàng): Khách hàng, Hợp đồng, Nhân sự, **Kết luận**… |
| `<TenDuAn>_Master.xlsx` | `2. Danh mục tài sản` | Bổ sung `Vai trò`, `Môi trường`, `Vùng mạng/VLAN`, `Owner` (có sẵn dropdown); `Ghi chú` để trống mặc định để tự ghi. |
| `<Host>_VA.xlsx` | `Tổng hợp theo nhóm` | Kiểm tra `Mức độ (Nessus)` (`C`), `Mức độ sau review` (`T`), `Ưu tiên khắc phục` (`U`), điền **`Ảnh hưởng` (`V`)**. |
| `<Host>_VA.xlsx` | `Chi tiết lỗ hổng` | Điều chỉnh 8 metric CVSS (`R–Y`) và **`Khả năng khai thác thực tế` (`AB`)** *(tra cứu trên sheet `_CVSS` hiển thị, khoá chỉ đọc)* — `Điểm CVSS sau review` (`Z`), `Mức độ sau review` (`AC`), `Ưu tiên khắc phục` (`AD`) tự tính lại; `Ghi chú` (`Q`) chỉ nhắc khi thiếu CVSS / vùng mạng. |
| `<Host>_Audit.xlsx` | `Checklist` | Cập nhật cột **`Kết quả` (H)** (`Đạt` / `Không đạt` / `Cảnh báo` / `N/A` / `Cần kiểm tra thủ công` / `Lỗi thực thi` / `Chưa đánh giá`) — nền tự đổi màu theo dropdown; sửa riêng `Khuyến nghị khắc phục` (`K`) cho từng máy nếu cần; `Ghi chú` (`J`) để trống mặc định trừ lỗi thực thi. |

Sau khi chỉnh xong, nhấn **`Ctrl+S`** lưu file rồi chạy `python generate_report.py`. *(Nếu quên mở Excel bấm `Ctrl+S`, Bước 2 vẫn tự tính lại điểm CVSS, CVSS Vector và mức độ bằng Python; nếu có copy nội dung chứa token giả từ AI vào Excel, Bước 2 tự giải mã về giá trị thật trước khi đọc.)*

## Bảo vệ dữ liệu khi làm việc với AI (`sanitize.py`, `Masked/` & `Restored/`)

- **Tách riêng vùng sạch & vùng dữ liệu thật**: `Masked/` chỉ chứa bản ẩn danh sạch để đưa cho AI; mọi đầu ra của `sanitize.py restore` tự động tách sang `Restored/` riêng biệt (không bao giờ ghi vào bên trong `Masked/` trừ khi truyền `--out` tường minh).
- **Phân quyền tự động**: `.gitignore` chặn `Masked/`, `Restored/`, `inputs/`, `outputs/` và `*secret_map*.json`; các file `.claudeignore`, `.geminiignore`, `.cursorignore` chặn tuyệt đối Agent CLI đọc `inputs/`, `outputs/`, `Restored/`, `Masked/.maps/`, `*.nessus` và `*secret_map*.json`, chỉ **cho phép đọc** dữ liệu sạch trong `Masked/<TenDuAn>/`.
- **Chiến lược giải mã tại chỗ (`unmask`)**: Không cần sửa trên `Masked/` rồi `restore` đè toàn bộ thư mục — cứ dán khuyến nghị/ghi chú do AI trả về (dù còn `192.0.2.x` hay `HOST-03`) thẳng vào `_Audit.xlsx`, `_Audit_Review.xlsx`, `_VA.xlsx` trong `outputs/<TenDuAn>/`, sau đó chạy `export_audit_review.py --apply` hoặc `generate_report.py` để tự động giải mã về đúng IP/hostname thật.

## Skills mở rộng (`Skills/ncs-va-grouper/`)

Tự động Việt hoá tiêu đề, mô tả, ảnh hưởng và khuyến nghị cho các nhóm `MC-xx` (tận dụng cache thuật ngữ, sinh `va_groups_vi.json` cho Bước 2):

```bash
python Skills/ncs-va-grouper/scripts/extract_va_groups.py --system-dir outputs/DEMO/xlsx
python Skills/ncs-va-grouper/scripts/apply_va_cache.py --in catalog/va_extracted.json
python Skills/ncs-va-grouper/scripts/apply_va_edits.py --system-dir outputs/DEMO/xlsx
python Skills/ncs-va-grouper/scripts/validate_va_enrichment.py --system-dir outputs/DEMO/xlsx
```

## Nguyên tắc dữ liệu & Kiểm thử tự động

- **Chống bịa dữ liệu (Anti-hardcode)**: Mọi trường thông tin còn thiếu sẽ để trống hoặc hiện `[Cần điền ...]` **tô nền vàng** trong Word để người review thấy ngay.
- **Không đổi tên cột tiêu đề** trong `Checklist*.xlsx`, `_VA.xlsx`, `_Audit.xlsx` (script định vị cột theo tên tiêu đề; có thể đổi thứ tự cột nhưng đổi tên sẽ không đọc được).
- **Sheet `2. Danh mục tài sản` trong `Master.xlsx`**: nhận diện theo tên tiêu đề dòng 5 và fallback về vị trí cột mặc định `A..P` nếu tiêu đề bị đổi nhẹ.
- **Kiểm thử tự động**: Chạy đủ 5 bộ test sau mỗi lần sửa code:

```bash
python tests/test_sanitizer.py
python tests/test_audit_review.py
python tests/test_smoke.py
python tests/test_cis.py
python tests/test_skills_contract.py
```
