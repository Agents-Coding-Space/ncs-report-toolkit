# Prompt Refactor Hệ Thống CLI, Cấu Trúc Thư Mục & Luồng Mask/Unmask cho `ncs-report-toolkit`

> **Lưu ý trước khi giao Agent:** Prompt này mặc định giữ lại 5 file script cũ ở thư mục gốc dưới dạng **wrapper chuyển tiếp (tương thích ngược)** và dùng bố cục gom dự án vào `projects/<DuAn>/` + `ai_workspace/<DuAn>/`. Nếu muốn đổi 1 trong 2 tuỳ chọn này (ví dụ: xoá hẳn 5 script cũ, hoặc giữ `inputs/` và `outputs/` tách riêng), chỉ cần sửa trực tiếp dòng tương ứng ở **Mục 2** hoặc **Mục 5** trước khi chạy.

---

## Vai trò & Mục tiêu

Bạn là Senior Python Engineer phụ trách refactor dự án `ncs-report-toolkit`.

Hiện tại dự án gặp 3 vấn đề lớn về trải nghiệm sử dụng:
1. **Phân tán entrypoint**: Có 5 file CLI rời rạc ở root (`parse_nessus.py`, `generate_report.py`, `export_audit_review.py`, `sanitize.py`, `map_cis_checklist.py`), mỗi file có phong cách truyền tham số khác nhau.
2. **Hệ thống cờ (flags) rườm rà và thiếu đồng nhất**: Trùng lặp ~10 cờ metadata giữa các script, tên cờ lệch nghĩa (`--out` vừa là thư mục đọc ở `generate_report.py`, vừa là file xuất ở `export_audit_review.py`; `--dir` chỉ tồn tại ở `export_audit_review.py`; `sanitize.py restore/check` không hỗ trợ `--system`).
3. **Cấu trúc thư mục và luồng Mask/Unmask rườm rà**: Một dự án bị tách ra 4–5 thư mục (`inputs/`, `outputs/`, `Masked/`, `Masked/.maps/`, `Restored/`). Người dùng phải thao tác tay lặp lại khi mask, check rò rỉ, truyền `--map`, và giải mã/khôi phục file từ AI.

**Mục tiêu refactor:**
- Gom toàn bộ thao tác về **1 cổng CLI duy nhất: `ncs.py`** với bộ cờ đồng nhất, dễ nhớ.
- Thu gọn cấu trúc dữ liệu về đúng **2 vùng rõ ràng**: vùng dữ liệu thật (`projects/`) và vùng sạch cho AI (`ai_workspace/`), loại bỏ `Restored/` và `Masked/.maps/`.
- Tự động hoá **có chọn lọc** các bước lặp lại (đặc biệt là mask tăng dần, tự check rò rỉ, tự quản lý `secret_map`, tự unmask), nhưng **giữ nguyên quyền kiểm soát của người dùng** với các thao tác ghi đè hoặc xuất bản cuối.
- **Không làm hỏng** logic lõi xử lý Nessus, CVSS v3.1, Audit, Master, DOCX/PDF và các luật cứng trong `AGENTS.md`.

---

## 1. Luật cứng bắt buộc tuân thủ

1. **Không sửa template gốc**: Chỉ đọc `Assets/SAMPLE.docx`, `Assets/Master.xlsx`, `Assets/Checklist_Danh_gia_Goc.xlsx`.
2. **Chống bịa dữ liệu (Anti-hardcode)**: Giữ nguyên cơ chế để trống hoặc `[Cần điền ...]` tô vàng khi thiếu dữ liệu.
3. **An toàn dữ liệu khách hàng**: Tuyệt đối không commit dữ liệu thật. Cập nhật đầy đủ `.gitignore`, `.claudeignore`, `.geminiignore`, `.cursorignore` để chặn tuyệt đối vùng dữ liệu thật khỏi Git và mọi Agent CLI.
4. **An toàn với file Excel đang mở**: Không kill `EXCEL.EXE`; nếu file đang bị khoá khi ghi/unmask, báo cảnh báo rõ ràng và không làm hỏng file.
5. **Mặc định loại trừ `.nessus`** khỏi mọi thao tác `mask` / `unmask` (chỉ xử lý khi người dùng truyền tường minh `--include-nessus`).
6. **Không phá vỡ hợp đồng với Skills**: Kiểm tra và cập nhật tương thích với `Skills/ncs-va-grouper/` (`va_groups_vi.json`, `manifest.json`) và `Skills/ncs-checklist-builder/`.

---

## 2. Cấu trúc thư mục mới & Quy tắc Ignore

### 2.1. Cây thư mục chuẩn

```text
ncs-report-toolkit/
├── ncs.py                         # Cổng CLI duy nhất
├── Assets/                        # Mẫu gốc + ncs_config.json (giữ nguyên)
├── src/                           # Mã nguồn lõi
│   ├── workspace.py               # [MỚI] Quản lý layout projects/, ai_workspace/, project.json
│   ├── cli.py                     # [MỚI] Parser, subcommands, menu tương tác tổng
│   └── ...                        # Các module hiện có
│
├── projects/                      # [VÙNG THẬT — chặn tuyệt đối với AI & Git]
│   ├── _shared/                   # Master.xlsx / Checklist*.xlsx dùng chung nhiều dự án
│   └── <DuAn>/
│       ├── input/                 # *.nessus, Master*.xlsx, Checklist*.xlsx, project.json
│       ├── work/                  # manifest.json, <DuAn>_Audit_Review.xlsx, va_groups_vi.json
│       │   └── xlsx/              # <Hostname>-<IP>/*_{VA,Audit}.xlsx, <DuAn>_Master.xlsx
│       ├── report/                # Thành phẩm cuối: <DuAn>_Master.xlsx, _Report.docx, _Report.pdf
│       └── .secret_map.json       # Bảng ánh xạ 2 chiều nằm ngay trong vùng thật
│
└── ai_workspace/                  # [VÙNG SẠCH DUY NHẤT AI ĐƯỢC ĐỌC]
    └── <DuAn>/                    # Chỉ chứa bản đã mask sạch (Excel/Review/JSON)
```

### 2.2. Thứ tự ưu tiên tự dò file đầu vào
1. Cờ CLI tường minh (nếu có).
2. Khai báo trong `projects/<DuAn>/input/project.json`.
3. File trong `projects/<DuAn>/input/` (ưu tiên `*_Mapped.xlsx` cho Checklist).
4. File dùng chung trong `projects/_shared/`.
5. Mặc định trong `Assets/`.

### 2.3. Cấu hình dự án `projects/<DuAn>/input/project.json`
Thay vì lặp lại 10+ cờ ở mỗi lần chạy, tạo schema `project.json` (mọi trường đều tuỳ chọn):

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

### 2.4. Cập nhật Ignore files
- `.claudeignore`, `.geminiignore`, `.cursorignore`: Chặn `projects/`, `inputs/`, `outputs/`, `Masked/.maps/`, `Restored/`, `*secret_map*.json`, `*.nessus`. **Chỉ cho phép Agent CLI đọc `ai_workspace/`** (và `Masked/` nếu còn tồn dư cũ).
- `.gitignore`: Bổ sung chặn `projects/*` (trừ `projects/README.md` nếu có), `ai_workspace/`, giữ nguyên các rule chặn `inputs/`, `outputs/`, `Masked/`, `Restored/`, `*secret_map*.json`, `*.nessus` (trừ `tests/fixtures/*.nessus`), `*.pdf`.

---

## 3. Đặc tả CLI thống nhất (`ncs.py`) & Bộ cờ chuẩn

### 3.1. Cú pháp chung
```bash
python ncs.py                              # Mở menu tương tác tổng (chọn dự án -> chọn thao tác)
python ncs.py <lệnh> [TenDuAn] [flags]     # Chạy trực tiếp 1 dự án (bỏ trống TenDuAn -> mở menu chọn số)
python ncs.py <lệnh> --all [flags]         # Chạy hàng loạt toàn bộ dự án hợp lệ
```

### 3.2. Danh sách 8 lệnh con (Subcommands)

| Lệnh | Chức năng | Cờ riêng (nếu có) |
| --- | --- | --- |
| `init [DuAn]` | Không truyền `DuAn`: tạo `projects/_shared/` + `ai_workspace/`. Có truyền `DuAn`: tạo sẵn `projects/<DuAn>/{input,work,report}` + file mẫu `input/project.json`. | `--force` |
| `parse [DuAn]` | Đọc `.nessus` trong `input/` → sinh Excel VA/Audit/Master vào `work/xlsx/` và ghi `work/manifest.json`. | `--all`, `--dry-run` *(chỉ QA đối soát)*, `--force` *(ghi đè không tạo `_v2`)*, `--mask` *(tự mask ngay sau khi parse)*, `--nessus PATH` *(tuỳ chọn nhập lẻ ngoài `projects/`)* |
| `review [DuAn]` | Xuất `work/<DuAn>_Audit_Review.xlsx`. Khi truyền `--apply` thì đọc lại file review (tự unmask) và ghi ngược về từng `*_Audit.xlsx`. | `--all`, `--include-failed`, `--apply [XLSX]` *(mặc định tự lấy `work/<DuAn>_Audit_Review.xlsx`)*, `--mask`, `--no-unmask` |
| `mask [DuAn]` | Ẩn danh dữ liệu làm việc của `DuAn` sang `ai_workspace/<DuAn>/`, lưu/tái sử dụng `projects/<DuAn>/.secret_map.json`, và **tự chạy kiểm tra chống rò rỉ** ngay sau khi mask. | `--all`, `--keywords "A,B"` *(bổ sung ngoài `project.json` và `Master.xlsx`)*, `--force` *(mask lại toàn bộ thay vì incremental)*, `--include-nessus` |
| `unmask [DuAn]` | Hợp nhất chức năng giải mã: (1) đồng bộ & giải mã các file đã sửa từ `ai_workspace/<DuAn>/` về `projects/<DuAn>/work/` và (2) quét giải mã tại chỗ mọi token giả còn sót trong `projects/<DuAn>/work/`. | `--all`, `--dry-run`, `--from-ai` *(chỉ đồng bộ từ `ai_workspace/`)*, `--in-place` *(chỉ giải mã tại chỗ trên `work/`)*, `--include-nessus` |
| `report [DuAn]` | Tự giải mã token giả trong `work/` (trừ khi `--no-unmask`) → đọc VA/Audit đã review → đồng bộ Master → xuất Word (và PDF nếu có `--pdf`) vào `projects/<DuAn>/report/`. | `--all`, `--pdf`, `--master-only`, `--no-master`, `--no-audit-read`, `--show-warning`, `--no-unmask` |
| `status [DuAn]` | In bảng trạng thái gọn cho 1 hoặc tất cả dự án: số file `.nessus`, trạng thái `parse` / `va_enrich` / `report`, đã `mask` hay chưa, có file mới hơn ở `ai_workspace/` hoặc `Audit_Review.xlsx` chưa `--apply` hay không, có còn token giả trong `work/` không. | `--all` |
| `cis <seed\|map\|learn>` | Nhóm lệnh phụ mapping CIS Benchmark (giữ nguyên logic của `map_cis_checklist.py`). | `seed --checklist ...`, `map --source ...`, `learn <MAPPED_XLSX>` |

### 3.3. Quy tắc đồng nhất cờ
- **Tên dự án luôn là positional argument đầu tiên**, bỏ hẳn `--system`.
- **Không dùng các tên cờ mơ hồ**: Bỏ hẳn `--dir`, `--qa-only`, `--overwrite`, `--no-pdf` ở CLI mới; thay bằng `--dry-run`, `--force`, `--pdf`.
- Các cờ nâng cao ít dùng (`--config`, `--template`, `--checklist`, `--master`, `--date`, `--customer`, `--system-name`, `--period`, `--staff`, `--zones`, `--zone-default`) vẫn hỗ trợ ở nhóm *Advanced* (ẩn gọn trong help hoặc gom nhóm riêng) để ghi đè `project.json` khi cần.

---

## 4. Cơ chế Tự động hoá có chọn lọc (Selective Automation)

### 4.1. Luôn tự động (An toàn, không làm mất dữ liệu)
1. **Quản lý `secret_map` tập trung theo dự án**: Luôn lưu tại `projects/<DuAn>/.secret_map.json`. Không bao giờ bắt người dùng truyền `--map` cho dự án trong `projects/`.
2. **Incremental Mask & Bảo toàn ánh xạ**:
   - Khi chạy `mask` lần 2 trở đi (ví dụ sau khi chạy thêm `review`), nạp lại `.secret_map.json` hiện có để **giữ nguyên toàn bộ ánh xạ cũ** (IP thật, hostname thật luôn map về đúng token giả cũ).
   - Lưu metadata mtime/hash của các file đã mask (trong `.secret_map.json` hoặc file state nhỏ trong `projects/<DuAn>/`) để **chỉ mask những file mới hoặc vừa thay đổi** (trừ khi truyền `--force`).
3. **Tự kiểm tra chống rò rỉ sau khi `mask`**: Chạy `sanitizer.check_path()` ngay trên `ai_workspace/<DuAn>/`. Nếu phát hiện bất kỳ rò rỉ nào, in rõ file + vị trí + giá trị và trả về exit code khác `0`.
4. **Tự động gom `keywords` nhạy cảm**: Tự seed từ `Master.xlsx` (sheet Thông tin khách hàng + Danh mục tài sản) kết hợp với mảng `keywords` trong `project.json` và cờ `--keywords` (nếu có).
5. **Tự giải mã tại chỗ khi `review --apply` và `report`**: Tự đọc `projects/<DuAn>/.secret_map.json` để giải mã mọi token giả người dùng dán vào Excel thật trước khi đọc dữ liệu (trừ khi truyền `--no-unmask`, lúc này vẫn cảnh báo nếu phát hiện token giả).
6. **Cảnh báo thông minh trước khi `report`**:
   - Nếu `work/<DuAn>_Audit_Review.xlsx` có thời gian sửa đổi (`mtime`) mới hơn các file `work/xlsx/*/*_Audit.xlsx`, in cảnh báo `[WARN] Phát hiện Audit_Review.xlsx mới sửa nhưng chưa --apply` (ở chế độ tương tác hỏi `Áp dụng ngay trước khi xuất báo cáo? [y/N]`).
   - Nếu `ai_workspace/<DuAn>/` có file mới hơn `work/`, in thông báo nhắc người dùng chạy `ncs.py unmask <DuAn>` nếu muốn lấy kết quả AI chỉnh sửa.

### 4.2. Chỉ tự động khi bật cờ (Opt-in)
- `ncs.py parse <DuAn> --mask`: Parse xong tự gọi luôn `mask <DuAn>`.
- `ncs.py review <DuAn> --mask`: Xuất `Audit_Review.xlsx` xong tự đẩy bản sạch sang `ai_workspace/<DuAn>/` (dùng lại `.secret_map.json` cũ).
- `ncs.py report <DuAn> --pdf`: Chỉ xuất PDF khi yêu cầu.

### 4.3. Tuyệt đối KHÔNG tự động
- **Không tự kéo file từ `ai_workspace/` ghi đè về `projects/<DuAn>/work/`** trong lúc chạy `report`. Thao tác đồng bộ từ vùng AI về vùng thật chỉ diễn ra khi người dùng gọi tường minh `ncs.py unmask <DuAn>`.
- **Không tự ghi đè dữ liệu đã review tay** khi chạy lại `parse` (mặc định tạo `<DuAn>_v2` trừ khi có `--force`).
- **Không tự mask/unmask file `.nessus`**.

### 4.4. Chi tiết hành vi `ncs.py unmask <DuAn>`
Khi chạy `ncs.py unmask <DuAn>` (mặc định không kèm `--from-ai` hay `--in-place`):
1. Nạp `projects/<DuAn>/.secret_map.json`. Nếu không có, báo lỗi rõ ràng và thoát.
2. **Bước A (Đồng bộ từ AI về nếu có thay đổi)**: Quét `ai_workspace/<DuAn>/`. Với mỗi file đã mask có tồn tại trong `ai_workspace/` và có thay đổi so với lần mask gần nhất (hoặc mới hơn bản gốc trong `work/`):
   - Giải mã tên đường dẫn + nội dung file bằng `.secret_map.json`.
   - Nếu `--dry-run`: chỉ liệt kê file sẽ được đồng bộ + danh sách `fake -> real`.
   - Nếu chạy thật: ghi an toàn (atomic write / kiểm tra lock Excel) về đúng vị trí tương ứng trong `projects/<DuAn>/work/`.
3. **Bước B (Giải mã tại chỗ trong `work/`)**: Quét các file `.xlsx` trong `projects/<DuAn>/work/` để giải mã các token giả còn sót (trường hợp người dùng copy-paste text từ Web AI trực tiếp vào Excel thật).
4. In báo cáo tổng kết ngắn gọn: số file đồng bộ từ `ai_workspace/`, số token giải mã tại chỗ, danh sách file bị khoá (nếu có), và danh sách token dạng giả chưa có trong map (`UNRESOLVED`, nếu có).

---

## 5. Tương thích ngược (Backward Compatibility)

Giữ lại 5 script cũ ở thư mục gốc (`parse_nessus.py`, `generate_report.py`, `export_audit_review.py`, `sanitize.py`, `map_cis_checklist.py`) ở dạng **wrapper tương thích ngược**:
- Tiếp tục hoạt động bình thường với các bộ test hiện có (`tests/test_smoke.py`, `tests/test_cis.py`, `tests/test_audit_review.py`, `tests/test_sanitizer.py`, `tests/test_skills_contract.py`) để đảm bảo 0 regression.
- In 1 dòng gợi ý nhẹ khi chạy thủ công (ví dụ: `[TIP] Có thể dùng lệnh gọn mới: python ncs.py parse <DuAn>`).
- Cập nhật `README.md` và `AGENTS.md` lấy `ncs.py` và cấu trúc `projects/` + `ai_workspace/` làm chuẩn chính.

---

## 6. Kế hoạch triển khai đề xuất

Thực hiện tuần tự theo 5 bước, kiểm tra sạch lỗi sau mỗi bước:

1. **Bước 1 — Module `src/workspace.py`**:
   - Định nghĩa hằng số đường dẫn `PROJECTS = ROOT / "projects"`, `SHARED = PROJECTS / "_shared"`, `AI_WORKSPACE = ROOT / "ai_workspace"`.
   - Viết helper `ProjectPaths(name)` trả về đầy đủ `root`, `input_dir`, `work_dir`, `xlsx_dir`, `report_dir`, `manifest_path`, `secret_map_path`, `project_json_path`, `ai_dir`.
   - Viết hàm đọc/ghi `project.json`, tự dò danh sách dự án, và hỗ trợ fallback đọc dự án legacy từ `inputs/`/`outputs/` khi được gọi qua wrapper cũ.
2. **Bước 2 — Nâng cấp `src/sanitizer.py`**:
   - Hỗ trợ tái sử dụng `SecretMap` có sẵn khi mask lại (`mask_path` nạp map cũ nếu tồn tại, không ghi đè ánh xạ cũ).
   - Bổ sung cơ chế incremental mask (lưu hash/mtime file đã mask) và cờ `force=False`.
   - Viết hàm `sync_unmask_project(project_paths, *, dry_run=False, from_ai=True, in_place=True, include_nessus=False)` thực hiện đúng đặc tả Mục 4.4.
3. **Bước 3 — Xây dựng `src/cli.py` và `ncs.py`**:
   - Triển khai đủ 8 subcommand (`init`, `parse`, `review`, `mask`, `unmask`, `report`, `status`, `cis`).
   - Triển khai menu tương tác tổng khi chạy `python ncs.py` không tham số.
   - Tích hợp cảnh báo thông minh trước khi `report` và cờ `--mask` ở `parse` / `review`.
4. **Bước 4 — Cập nhật Ignore files, Wrapper & Tài liệu**:
   - Cập nhật `.gitignore`, `.claudeignore`, `.geminiignore`, `.cursorignore`.
   - Kiểm tra tương thích của 5 script wrapper cũ và 2 Skill trong `Skills/`.
   - Viết lại `README.md` và cập nhật `AGENTS.md` theo luồng mới ngắn gọn, rõ ràng.
5. **Bước 5 — Kiểm thử tự động**:
   - Viết thêm bộ test mới `tests/test_cli_unified.py` kiểm tra toàn bộ vòng đời qua `ncs.py`:
     - `init DEMO` tạo đúng cây thư mục + `project.json`.
     - `parse DEMO --mask` sinh Excel trong `projects/DEMO/work/xlsx/`, mask sang `ai_workspace/DEMO/`, lưu `projects/DEMO/.secret_map.json`, và pass check 0 rò rỉ.
     - `review DEMO --mask` tái sử dụng `.secret_map.json` cũ (giữ nguyên ánh xạ IP/hostname), chỉ mask file mới (incremental).
     - Sửa 1 file trong `ai_workspace/DEMO/` + dán 1 token giả vào Excel trong `projects/DEMO/work/` → chạy `unmask DEMO --dry-run` (không sửa file) → chạy `unmask DEMO` (đồng bộ đúng dữ liệu thật về `work/`, không tạo `Restored/`).
     - `status DEMO` hiển thị đúng trạng thái các bước và cảnh báo khi `Audit_Review.xlsx` mới hơn `*_Audit.xlsx`.
     - `report DEMO` xuất `_Report.docx` vào `projects/DEMO/report/` không còn sót token giả.
   - Chạy toàn bộ 6 bộ test và đảm bảo **PASS 100%**:
     ```bash
     python tests/test_sanitizer.py
     python tests/test_audit_review.py
     python tests/test_smoke.py
     python tests/test_cis.py
     python tests/test_skills_contract.py
     python tests/test_cli_unified.py
     ```

---

## 7. Tiêu chí nghiệm thu (Definition of Done)

- [ ] Chỉ cần dùng `python ncs.py` cho toàn bộ vòng đời 1 dự án (từ `init` → `parse` → `review` → `mask` → `unmask` → `report` + `status` + `cis`).
- [ ] Không còn phải truyền `--map`, `--dir`, `--system` ở luồng chuẩn.
- [ ] Không tạo thư mục `Restored/` hay `Masked/.maps/` trong luồng mới.
- [ ] `mask` lại dự án không làm đổi IP/hostname giả đã ánh xạ trước đó, và tự động kiểm tra chống rò rỉ.
- [ ] `.gitignore`, `.claudeignore`, `.geminiignore`, `.cursorignore` chặn tuyệt đối `projects/` và `*secret_map*.json`.
- [ ] Toàn bộ 5 bộ test cũ + `tests/test_cli_unified.py` chạy PASS 100% không lỗi.
