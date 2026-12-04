# Checklist Schema — Quy chuẩn cứng

Mọi file `Checklist_<DuAn>.xlsx` do skill này sinh ra **phải** khớp 100% tài liệu này.
Đây là hợp đồng giữa `ncs-checklist-builder` và `ncs-report-toolkit`
(`src/checklist.py`, `src/build_audit.py`, `src/report.py`).

---

## 1. Cấu trúc workbook

| Thứ tự | Sheet | Bắt buộc | Nội dung |
|---|---|---|---|
| 1 | `Thông tin chung` | Có | Metadata dự án (cột B = tên trường, cột C = giá trị) |
| 2..n | `Checklist_<OS>[_<VaiTro>]` | Có (≥1) | Bảng tiêu chí, mỗi sheet một nhóm OS/vai trò |
| cuối | `_CIS_Catalog` | Tuỳ chọn | Tra cứu CIS ID gốc, không tham gia tính điểm |

### 1.1. Quy tắc đặt tên sheet tiêu chí

- Bắt buộc bắt đầu bằng `Checklist_`.
- Tên phải chứa từ khoá nhận diện họ HĐH để `src/checklist.py::detect_family()` phân loại đúng:

| Họ | Từ khoá hợp lệ trong tên sheet | Ví dụ |
|---|---|---|
| `WIN` | `windows`, `windowsserver`, `win server`, `win-` | `Checklist_Win2022_DC` |
| `LNX` | `linux`, `ubuntu`, `centos`, `redhat`, `rocky`, `alma`, `debian`, `suse` | `Checklist_Ubuntu24` |
| `NET` | `cisco`, `ios`, `fortigate`, `fortinet`, `palo`, `juniper`, `f5`, `switch`, `router`, `firewall` | `Checklist_Fortigate` |
| `ESXI` | `esxi`, `vsphere` | `Checklist_ESXi8` |
| `UNIX` | `aix`, `solaris`, `hpux`, `freebsd` | `Checklist_AIX` |

> Sheet không khớp từ khoá nào → rơi vào họ `OTHER`, **không** được ghép với host nào
> trong `.nessus` ⇒ tiêu chí biến mất khỏi báo cáo. Đây là lỗi im lặng, phải chặn ở
> `validate_checklist.py`.

- Tên sheet tối đa **31 ký tự** (giới hạn Excel), không chứa `\ / ? * [ ] :`.

### 1.2. Sheet `Thông tin chung`

- Cột **B** = tên trường, cột **C** = giá trị. Bắt đầu từ dòng 4 (dòng 1–3 là tiêu đề).
- `src/checklist.py` đọc **mọi** cặp B/C có giá trị → không đặt dữ liệu khác vào 2 cột này.
- Các trường bắt buộc:

| Tên trường (cột B) | Ví dụ |
|---|---|
| `Dự án / Khách hàng` | Ngân hàng ABC — Hệ thống Core Banking |
| `Hệ thống thông tin` | Core Banking |
| `Tiêu chuẩn áp dụng` | CIS Benchmark |
| `Phiên bản chuẩn` | CIS Microsoft Windows Server 2022 Benchmark v5.1.0 |
| `Hệ điều hành / Thiết bị` | Windows Server 2022 Standard |
| `Cấp độ áp dụng` | Level 1 (L1) |
| `Ngày lập` | 04/12/2026 |
| `Người lập` | … |

- `Phiên bản chuẩn` là khoá `--learn` của `map_cis_checklist.py` đọc lại → **không đổi tên**.

---

## 2. Bảng tiêu chí — 30 cột cố định

**26 cột hiển thị + 3 cột ẩn** (`Policy_Key`, `Tech_Key`, `Trạng thái Mapping`) + 1 cột
`STT`. Thứ tự dưới đây là **bắt buộc**, `_common.py::COLUMNS` là nguồn duy nhất.

### 2.1. Nhóm nhận dạng (1–7)

| # | Header (chính xác, không đổi) | Kiểu | Bắt buộc | Ghi chú |
|---|---|---|---|---|
| 1 | `STT` | int | Có | 1..n, đánh lại liên tục trong từng sheet |
| 2 | `Mã kiểm tra` | text | Có | Khớp `^[A-Z]{2,6}-[A-Z0-9]+-\d+$` |
| 3 | `CIS ID` | text | Không | Rỗng ⇒ **tô vàng đậm**, tuyệt đối không bịa |
| 4 | `Cấp độ CIS` | text | Không | `L1` / `L2` / `L1,L2` / `NG` / `BL` / `CAT I`; TCVN: `Cấp độ 1`…`5` |
| 5 | `Cấp độ từ` | text | Không | Nguồn `CAP-DO\|<n>` (TCVN) — tách riêng khỏi `Cấp độ CIS` |
| 6 | `Hình thức` | text | Có | Chỉ `Automated` / `Manual` (dropdown) |
| 7 | `Nhóm` | text | Có | Không bao giờ rỗng; nhất quán 100% chính tả |

### 2.2. Nhóm nội dung tiêu chí (8–17)

| # | Header | Kiểu | Bắt buộc | Nguồn dữ liệu |
|---|---|---|---|---|
| 8 | `Hạng mục kiểm tra` | text | Có | Tiêu đề ngắn, tiếng Việt/song ngữ |
| 9 | `Mô tả / Cơ sở` | text | Không | Khối `info` của `.audit` (đã bỏ câu "recommended state…") |
| 10 | `Tác động tiềm ẩn` | text | Không | Khối `Impact:` trong `solution` |
| 11 | `Mức độ rủi ro` | text | Không | `Nghiêm trọng`/`Cao`/`Trung bình`/`Thấp`; rỗng ⇒ **tô vàng đậm** |
| 12 | `Tiêu chí đạt (khuyến nghị)` | text | Có | Giá trị mong đợi, dạng khẳng định |
| 13 | `Kết quả mong đợi` | text | Không | `value_data` / `expect` đã bỏ neo regex |
| 14 | `Giá trị theo CS KH` | text | Không | Ngưỡng riêng của khách hàng (ghi đè CIS/TCVN) |
| 15 | `Lệnh / phương pháp kiểm tra` | text | Có | Lệnh CLI / GPO / bước kiểm tra |
| 16 | `Kiểu kiểm tra` | text | Không | `type` của `.audit` → nhãn Việt (`Chính sách mật khẩu`, `Registry`…) |
| 17 | `Khuyến nghị khắc phục` | text | Có | Hành động sửa, không lặp đường dẫn đã có ở cột 15 |

### 2.3. Nhóm tham chiếu & phạm vi (18–23)

| # | Header | Kiểu | Bắt buộc | Nguồn dữ liệu |
|---|---|---|---|---|
| 18 | `Tham chiếu` | text | Không | `CIS 5.1.20 (L1) …` / `TCVN 11930:2017 – 5.2.2.1 (Cấp độ 1)` |
| 19 | `Căn cứ TCVN 11930:2017` | text | Không | Điều khoản `TCVN-11930\|<điều>` |
| 20 | `Tham chiếu CIS` | text | Không | `CIS <id> (<level>)` |
| 21 | `CIS Controls v8` | text | Không | `CSCv8\|<số>` |
| 22 | `Tham chiếu chéo` | text | Không | NIST 800-53/171, ISO 27001, CSF 2.0, PCI DSS… |
| 23 | `Phạm vi` | text | Không | `DMZ` / `LAN` / `MGMT` — lấy từ `--scope` hoặc Master |

### 2.4. Nhóm auditor điền tay (24–27) — LUÔN để trắng, KHÔNG tô vàng

| # | Header | Kiểu | Giá trị hợp lệ |
|---|---|---|---|
| 24 | `Kết quả thực tế / hiện trạng` | text | Output lệnh / trạng thái quan sát |
| 25 | `Đánh giá` | text | `Đạt` / `Không đạt` / `Đạt một phần` / `Không áp dụng` (dropdown) |
| 26 | `Bằng chứng` | text | Ảnh chụp, log, đường dẫn evidence |
| 27 | `Ghi chú` | text | Ghi chú tự do |

> Bốn cột này **không** phải "thiếu nguồn": validator bỏ qua khi đếm ô vàng, và
> **FAIL** nếu bị tô màu (gây hiểu nhầm). Xem `_common.py::AUDITOR_FIELDS`.

### 2.5. Nhóm kỹ thuật ẩn (28–30)

| # | Header | Kiểu | Ghi chú |
|---|---|---|---|
| 28 | `Policy_Key` | text | **Ẩn**. Cụm chính sách chuẩn hoá, `cis_map` tầng T2 |
| 29 | `Tech_Key` | text | **Ẩn**. Token kỹ thuật bất biến, `cis_map` tầng T1 |
| 30 | `Trạng thái Mapping` | text | **Ẩn**. `map_cis_checklist.py` ghi lại trạng thái ghép |

### 2.6. Vị trí hình học (bắt buộc)

```text
Dòng 1–3 : tiêu đề khối (merge được, KHÔNG chứa header cột)
Dòng 4   : dòng trống phân cách
Dòng 5   : HEADER 30 cột (nền navy, chữ trắng, wrap, cao 40)
Dòng 6+  : dữ liệu, KHÔNG merge, KHÔNG dòng nhóm chèn giữa
```

`src/checklist.py::_find_header()` quét 30 dòng đầu để tìm dòng có `Mã kiểm tra`
hoặc `CIS ID` ⇒ header phải nằm trong 30 dòng đầu và **không** có chữ `Mã kiểm tra`
ở bất kỳ dòng nào phía trên (tránh nhận nhầm dòng tiêu đề).

### 2.7. Định dạng ô

- Font `Times New Roman`; header 10pt bold trắng; dữ liệu 9pt.
- Wrap text bật toàn bộ; border thin `FF808080`.
- Freeze panes `C6`; AutoFilter `A5:AD<last>` (tự tính theo số cột thực tế).
- Độ rộng cột: xem `scripts/_common.py::COLUMNS`.
- Chiều cao dòng: auto theo nội dung **các cột rộng ≥ 40** (18..120).
- In: A4 landscape, fit to width 1 trang, lặp dòng tiêu đề 1–5.

---

## 3. Năm quy tắc cấm

| # | Quy tắc | Cách `validate_checklist.py` phát hiện |
|---|---|---|
| **C1** | Không merge ô trong vùng dữ liệu (dưới dòng header) | `ws.merged_cells.ranges` ∩ `row > hdr_row` |
| **C2** | Không để trống `Nhóm`; tên nhóm nhất quán 100% | ô rỗng, khoảng trắng thừa, hoặc biến thể khác case/Unicode |
| **C3** | Không trùng `Mã kiểm tra` trong cùng 1 sheet | `Counter(code)` > 1 |
| **C4** | Không bịa `CIS ID` / `Mức độ rủi ro` — thiếu thì `None` + nền `FFFFEB9C` | ô rỗng nhưng **không** vàng, hoặc có giá trị sai định dạng |
| **C5** | Không điền `"N/A"`, `"..."`, `"—"`, `"-"`, `"unknown"` vào ô trống của `CIS ID` / `Mức độ rủi ro` | so khớp danh sách đen |

> Chuẩn không dùng CIS ID (TCVN 11930, STIG…) ⇒ để trống cả cột + tô `FFFFEB9C`;
> validator gộp thành 1 thông báo `C4-cis_id-none`. Mã bộ chuẩn (`LNX-AUTH-01`) nằm ở
> cột `Mã kiểm tra`, không nhét vào `CIS ID`.

Ngoài 5 quy tắc trên, validator còn chặn:

- `Mã kiểm tra` không khớp `CODE_RE` (toolkit sẽ **bỏ qua** dòng đó khi load).
- `Hình thức` ngoài `{Automated, Manual}`; `Mức độ rủi ro` ngoài 4 mức chuẩn.
- `Đánh giá` ngoài `{Đạt, Không đạt, Đạt một phần, Không áp dụng}` (WARN).
- Sheet `Checklist_*` không suy ra được họ HĐH (rơi vào `OTHER`).
- Thiếu dropdown `Hình thức` / `Mức độ rủi ro` / `Đánh giá`.
- Cột của auditor bị tô vàng (`A-yellow`).
- `Policy_Key` / `Tech_Key` rỗng (làm `cis_map` rơi xuống tầng fuzzy).

---

## 4. Màu sắc quy ước

| Màu | Mã | Ý nghĩa |
|---|---|---|
| Vàng "cần auditor" | `FFFFEB9C` | Ô **bắt buộc** do script không có nguồn ⇒ người phải điền |
| Vàng nhạt | `FFFFF2CC` | Cột phụ chưa có nguồn **nhưng cột đó có dữ liệu ở dòng khác** — cần rà |
| Xanh lá | `FFC6EFCE` | Dòng khớp tuyệt đối từ `.audit` / cache |
| Navy header | `FF1F3864` | Dòng tiêu đề |
| Xám cột ẩn | `FF7F7F7F` | Header `Policy_Key` / `Tech_Key` / `Trạng thái Mapping` |

Quy tắc tô:

- **Vàng đậm** chỉ cho `HARD_FIELDS` = `CIS ID`, `Mức độ rủi ro`, `Tiêu chí đạt`,
  `Lệnh / phương pháp kiểm tra`, `Khuyến nghị khắc phục`.
- **Vàng nhạt** chỉ cho `SOFT_FIELDS`, và **chỉ khi cột đó có ≥1 giá trị trong sheet**
  (cột không áp dụng cho bộ chuẩn này thì để trắng — tránh biển vàng giả tạo).
- **Cột auditor** (`Phạm vi`, `Kết quả thực tế`, `Đánh giá`, `Bằng chứng`, `Ghi chú`)
  **không bao giờ** tô màu.

`FFFFEB9C` là màu **duy nhất** mà `validate_checklist.py` coi là "chưa có dữ liệu".

---

## 5. Hợp đồng với `ncs-report-toolkit`

| Điểm nối | Yêu cầu |
|---|---|
| `src/checklist.py::load()` | Header trong 30 dòng đầu; `Mã kiểm tra` khớp `CODE_RE`; `Nhóm` non-empty; `Hình thức` bắt đầu bằng `Manual` để nhận diện thủ công |
| `src/checklist.py::detect_family()` | Tên sheet hoặc tiêu đề chứa từ khoá họ HĐH |
| `src/checklist.py::cis_ids` | `CIS ID` tách được bằng `[\n;,\s]+`, mỗi token khớp `\d+(\.\d+)+` |
| `src/build_audit.py` | Đọc `Mã kiểm tra`, `Nhóm`, `Hạng mục`, `Mức độ rủi ro`, `Tiêu chí đạt`, `Lệnh/phương pháp`, `Khuyến nghị`, `CIS ID`, `Hình thức` |
| `src/report.py` | Thứ tự nhóm theo lần xuất hiện đầu tiên ⇒ sắp dòng đúng thứ tự nhóm mong muốn |
| `map_cis_checklist.py --seed/--learn` | `Policy_Key`, `Tech_Key`, `Phiên bản chuẩn` |

Các cột mở rộng (`Mô tả / Cơ sở`, `Tác động tiềm ẩn`, `Kết quả mong đợi`,
`Kiểu kiểm tra`, `CIS Controls v8`, `Tham chiếu chéo`) **không có** trong `HEADER_MAP`
của toolkit ⇒ toolkit bỏ qua, hoàn toàn vô hại. Các cột mở rộng **có** trong
`HEADER_MAP` (`Căn cứ TCVN 11930:2017`, `Tham chiếu CIS`, `Cấp độ từ`, `Phạm vi`,
`Kết quả thực tế / hiện trạng`, `Đánh giá`, `Bằng chứng`, `Ghi chú`, `Trạng thái Mapping`)
phải dùng **đúng chuỗi header** ở bảng §2.

### 5.1. Vì sao `_CIS_Catalog` dùng header `CIS ID (gốc)`

`src/checklist.py::_find_header()` nhận diện sheet tiêu chí bằng cách tìm **chính xác**
chuỗi `CIS ID`. Nếu sheet catalog dùng header `CIS ID`, nó sẽ bị nạp như một checklist
và sinh ra họ HĐH rác `OTHER` trong báo cáo.

⇒ Sheet `_CIS_Catalog` dùng header `CIS ID (gốc)` để **không** bị toolkit nhận nhầm.
Đây là chủ ý, không phải lỗi chính tả.
