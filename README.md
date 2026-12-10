# NCS Report Toolkit

Chuyển đổi dữ liệu quét **Nessus (`.nessus`)** + **Checklist (`.xlsx`)** + **Master (`.xlsx`)** thành bộ hồ sơ **VA / Audit / Master Excel** để review, ẩn danh an toàn cho AI qua `ai_workspace/` và xuất báo cáo **Word (`.docx`)** / **PDF (`.pdf`)** chuẩn mẫu NCS.

## Luồng hoạt động (v2 — `ncs.py`)

```mermaid
flowchart LR
    A["projects/&lt;DuAn&gt;/input/<br/>*.nessus · project.json · Master/Checklist"] --> B["python ncs.py parse &lt;DuAn&gt;"]
    B --> C["projects/&lt;DuAn&gt;/work/xlsx/<br/>_VA.xlsx · &lt;DuAn&gt;_Audit.xlsx · _Master.xlsx"]
    C --> D["Review Excel hoặc ncs.py review<br/>(Dropdown · Ảnh hưởng · Ctrl+S)"]
    D --> E["python ncs.py report &lt;DuAn&gt;<br/>(Đọc Master tại work/xlsx · Xuất DOCX)"]
    E --> F["projects/&lt;DuAn&gt;/report/<br/>_Report.docx (--pdf / --pdf-only nếu cần PDF)"]

    C -. "ncs.py mask &lt;DuAn&gt;" .-> M["ai_workspace/&lt;DuAn&gt;/<br/>(Vùng sạch duy nhất cho AI)"]
    M -. "ncs.py unmask &lt;DuAn&gt;" .-> C
    S0["ncs.py cis &lt;seed|map|learn&gt;<br/>hoặc Skill ncs-checklist-builder"] -.-> A
    S1["Tuỳ chọn: Skill ncs-va-grouper"] -.-> D
```

- **1 cổng CLI duy nhất (`ncs.py`)**: Không còn phải nhớ 5 script riêng hay lặp lại `--system`, `--dir`, `--map`.
- **Tách rạch ròi 2 vùng**: Vùng dữ liệu thật (`projects/`, bị chặn bởi Git & Agent CLI) và vùng sạch cho AI (`ai_workspace/`).
- **Tự động hoá có chọn lọc**: Incremental mask giữ nguyên ánh xạ IP/hostname cũ, tự kiểm tra rò rỉ ngay sau khi `mask`, tự giải mã tại chỗ khi `review --apply` / `report`, cảnh báo khi có `Audit_Review.xlsx` mới hoặc file mới ở `ai_workspace/`, nhưng **không bao giờ tự kéo đè** từ `ai_workspace/` khi chưa gọi `unmask`.

## Cài đặt & Bắt đầu nhanh

**Yêu cầu:** Python `3.10+` · Excel `2019+` · Windows + Microsoft Word *(tự động fallback LibreOffice `soffice` nếu thiếu Word COM)*.

```bash
pip install -r requirements.txt
```

```bash
# 0. Khởi tạo dự án mới (tạo projects/<DuAn>/{input,work,report} + project.json)
python ncs.py init DEMO

# -> Chép *.nessus (và Master/Checklist nếu có) vào: projects/DEMO/input/

# 1. Parse .nessus -> Excel VA / Audit / Master (thêm --mask nếu muốn đẩy sang ai_workspace/)
python ncs.py parse DEMO --mask

# 2. Xuất file review Audit (tuỳ chọn) -> sửa -> áp ngược về *_Audit.xlsx
python ncs.py review DEMO --mask
# ... chỉnh sửa hoặc nhờ AI xử lý trong ai_workspace/DEMO/ ...
python ncs.py unmask DEMO
python ncs.py review DEMO --apply

# 3. Xuất báo cáo cuối (mặc định chỉ xuất .docx và giữ nguyên work/xlsx/<DuAn>_Master.xlsx)
#    Thêm --update-master nếu muốn cập nhật số liệu + CVE vào Master; thêm --pdf nếu cần PDF
python ncs.py report DEMO

# (Tuỳ chọn) Luồng AI Sandbox khép kín 100% trong ai_workspace/ + giải mã cả .xlsx & .docx:
python ncs.py mask DEMO --nessus-only
python ncs.py parse DEMO --masked
python ncs.py review DEMO --masked
python ncs.py report DEMO --masked
python ncs.py unmask DEMO

# (Tuỳ chọn) Chỉ trích xuất Danh mục tài sản (sheet 2) từ *.nessus:
python ncs.py assets DEMO
python ncs.py assets --nessus ./scans --base Master_cu.xlsx --out DanhSachMayChu.xlsx
```

Chạy `python ncs.py` không tham số để mở **menu tương tác tổng**.

## Cấu trúc thư mục

```text
ncs-report-toolkit/
├── ncs.py                           # Cổng CLI duy nhất
├── Assets/                          # Mẫu gốc dùng chung (KHÔNG sửa trực tiếp cho từng dự án)
│   ├── Master.xlsx
│   ├── SAMPLE.docx
│   ├── Checklist_Danh_gia_Goc.xlsx
│   └── config/ncs_config.json
│
├── projects/                        # [VÙNG THẬT — chặn tuyệt đối với AI & Git]
│   ├── _shared/                     # Master.xlsx / Checklist*.xlsx dùng chung nhiều dự án
│   └── <DuAn>/
│       ├── input/                   # *.nessus, Master*.xlsx, Checklist*.xlsx, project.json
│       ├── work/                    # manifest.json, <DuAn>_Audit_Review.xlsx, va_groups_vi.json
│       │   └── xlsx/                # <DuAn>_Audit.xlsx (gộp 1 sheet), <DuAn>_Master.xlsx, <Hostname>-<IP>/*_VA.xlsx
│       ├── report/                  # Thành phẩm cuối: <DuAn>_Report.docx (thêm .pdf khi dùng --pdf/--pdf-only)
│       └── .secret_map.json         # Bảng ánh xạ 2 chiều nằm ngay trong vùng thật
│
└── ai_workspace/                    # [VÙNG SẠCH DUY NHẤT AI ĐƯỢC ĐỌC]
    └── <DuAn>/                      # Có thể chạy khép kín --masked: input/, xlsx/, manifest.json, report/*_Report.docx
```

> **Thứ tự ưu tiên dò file đầu vào:** Cờ CLI → `projects/<DuAn>/input/project.json` → `projects/<DuAn>/input/` *(ưu tiên `*_Mapped.xlsx`)* → `projects/_shared/` → mặc định `Assets/`.

## Cấu hình dự án (`projects/<DuAn>/input/project.json`)

Thay vì truyền lặp lại nhiều cờ ở mỗi lệnh, điền 1 lần vào `project.json` (mọi trường đều tuỳ chọn):

```json
{
  "customer": "",
  "system_name": "",
  "period": "",
  "staff": "",
  "date": "",
  "zone_default": "",
  "zones": {},
  "checklist": "",
  "master": "",
  "assets": "",
  "keywords": []
}
```

## Bảng lệnh `ncs.py`

Cú pháp chung: `python ncs.py <lệnh> [TenDuAn] [flags]` (bỏ trống `TenDuAn` để chọn qua menu, hoặc truyền `--all` để chạy hàng loạt).

| Lệnh | Chức năng | Cờ chính |
| --- | --- | --- |
| `init [DuAn]` | Tạo `projects/_shared/` + `ai_workspace/`, hoặc khung `projects/<DuAn>/` + `project.json` | `--force` |
| `parse [DuAn]` | Đọc `.nessus` → Excel VA/Audit/Master trong `work/xlsx/` (hoặc `ai_workspace/<DuAn>/` khi có `--masked`) | `--all`, `--masked`, `--dry-run`, `--force`, `--mask`, `--va-only`, `--audit-only`, `--master-only`, `--nessus PATH` |
| `review [DuAn]` | Xuất `<DuAn>_Audit_Review.xlsx` hoặc áp ngược về `*_Audit.xlsx` | `--all`, `--masked`, `--include-failed`, `--apply [XLSX]`, `--mask`, `--no-unmask` |
| `mask [DuAn]` | Ẩn danh `work/` (hoặc chỉ `input/*.nessus` với `--nessus-only`) → `ai_workspace/<DuAn>/`, giữ map cũ, tự kiểm tra chống rò rỉ | `--all`, `--keywords "A,B"`, `--force`, `--include-nessus`, `--nessus-only`, `--review-only`, `--master-only`, `--va-only`, `--audit-only` |
| `unmask [DuAn]` | Đồng bộ & giải mã `.xlsx` về `work/` + `.docx` về `report/` (kèm cập nhật Mục lục) + giải mã tại chỗ `work/` | `--all`, `--dry-run`, `--from-ai`, `--in-place`, `--include-nessus` |
| `report [DuAn]` | Đọc Master + review → xuất `.docx` vào `report/` (hoặc `ai_workspace/<DuAn>/report/` khi có `--masked`) | `--all`, `--masked`, `--update-master`, `--master-only`, `--docx-only`, `--pdf`, `--pdf-only`, `--no-master`, `--no-audit-read`, `--show-warning`, `--no-unmask` |
| `assets [DuAn]` | Chỉ đọc `.nessus` → xuất file `.xlsx` duy nhất 1 sheet `2. Danh mục tài sản` chuẩn `Master.xlsx` | `--all`, `--nessus PATH`, `--base XLSX`, `--out XLSX` |
| `status [DuAn]` | Bảng trạng thái: số `.nessus`, stages, mask, file AI mới, Review chưa `--apply`, token giả sót | `--all` |
| `cis <seed\|map\|learn>` | Map Checklist tiếng Việt sang CIS ID đa phiên bản | `seed --checklist ...`, `map --source ...`, `learn <MAPPED_XLSX>` |

*(Các cờ ghi đè `project.json` như `--checklist`, `--master`, `--template`, `--config`, `--assets`, `--zones`, `--zone-default`, `--date`, `--customer`, `--system-name`, `--period`, `--staff` nằm trong nhóm tuỳ chọn nâng cao của `parse` và `report`.)*

## Tương thích ngược (Wrapper cũ)

5 script cũ ở thư mục gốc (`parse_nessus.py`, `generate_report.py`, `export_audit_review.py`, `sanitize.py`, `map_cis_checklist.py`) vẫn được giữ lại làm wrapper tương thích ngược với cấu trúc `inputs/` / `outputs/` cũ và toàn bộ bộ test trước đó.

## Quy tắc an toàn & Kiểm thử tự động

- **Chống bịa dữ liệu (Anti-hardcode)**: Thiếu thông tin → để trống hoặc `[Cần điền ...]` tô vàng `FFFFF2CC` (Excel) / `w:highlight yellow` (Word).
- **An toàn Excel đang mở**: Không kill `EXCEL.EXE`; nếu file bị khoá khi ghi/unmask, báo cảnh báo rõ ràng và giữ nguyên file gốc.
- **Mặc định loại trừ `.nessus`** khỏi `mask` / `unmask` (chỉ xử lý khi truyền tường minh `--include-nessus`).
- **Kiểm thử tự động**: Chạy đủ 6 bộ test sau mỗi lần sửa code:

```bash
python tests/test_sanitizer.py
python tests/test_audit_review.py
python tests/test_smoke.py
python tests/test_cis.py
python tests/test_skills_contract.py
python tests/test_cli_unified.py
```
