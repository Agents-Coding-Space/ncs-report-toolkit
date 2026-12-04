# Checklist Schema — Quy chuẩn cứng

Mọi file `Checklist_<DuAn>.xlsx` do skill này sinh ra **phải** khớp 100% tài liệu này.
File chuẩn này là hợp đồng giữa `ncs-checklist-builder` và `ncs-report-toolkit`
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

## 2. Bảng tiêu chí — 15 cột cố định

> **Ghi chú lệch spec:** yêu cầu gốc ghi "14 cột" nhưng liệt kê 15 tên.
> Bản triển khai dùng đúng **15 cột** theo danh sách liệt kê (13 hiển thị + 2 ẩn),
> vì `Policy_Key` và `Tech_Key` là 2 cột riêng biệt mà `map_cis_checklist.py` bắt buộc phải có.

| # | Header (chính xác, không đổi) | Kiểu | Bắt buộc | Ghi chú |
|---|---|---|---|---|
| 1 | `STT` | int | Có | 1..n, đánh lại liên tục trong từng sheet |
| 2 | `Mã kiểm tra` | text | Có | Khớp `^[A-Z]{2,6}-[A-Z0-9]+-\d+$` |
| 3 | `CIS ID` | text | Không | Rỗng ⇒ **tô vàng**, tuyệt đối không bịa |
| 4 | `Cấp độ CIS` | text | Không | `L1` / `L2` / `L1,L2` / `NG` / `BL` / `CAT I`… Với TCVN: `Cấp độ 1`…`Cấp độ 5` |
| 5 | `Hình thức` | text | Có | Chỉ `Automated` hoặc `Manual` (dropdown) |
| 6 | `Nhóm` | text | Có | Không bao giờ rỗng; nhất quán 100% chính tả |
| 7 | `Hạng mục kiểm tra` | text | Có | Tiêu đề ngắn, tiếng Việt (hoặc song ngữ) |
| 8 | `Mức độ rủi ro` | text | Không | `Nghiêm trọng` / `Cao` / `Trung bình` / `Thấp`; rỗng ⇒ **tô vàng** |
| 9 | `Tiêu chí đạt (khuyến nghị)` | text | Có | Giá trị mong đợi, viết dạng khẳng định |
| 10 | `Giá trị theo CS KH` | text | Không | Ngưỡng riêng của khách hàng (ghi đè CIS/TCVN) |
| 11 | `Lệnh / phương pháp kiểm tra` | text | Có | Lệnh CLI / đường dẫn GPO / bước kiểm tra |
| 12 | `Khuyến nghị khắc phục` | text | Có | Hành động sửa, không lặp lại đường dẫn đã có ở cột 11 |
| 13 | `Tham chiếu` | text | Không | `CIS 5.1.20 (L1) …` / `TCVN 11930:2017 – 5.2.2.1 a)` |
| 14 | `Policy_Key` | text | Có | **Ẩn**. Cụm chính sách chuẩn hoá, dùng cho `cis_map` tầng T2 |
| 15 | `Tech_Key` | text | Có | **Ẩn**. Token kỹ thuật bất biến, dùng cho `cis_map` tầng T1 |

### 2.1. Vị trí hình học (bắt buộc)

```text
Dòng 1–3 : tiêu đề khối (merge được, KHÔNG chứa header cột)
Dòng 4   : dòng trống phân cách
Dòng 5   : HEADER 15 cột (nền navy, chữ trắng, wrap, cao 42)
Dòng 6+  : dữ liệu, KHÔNG merge, KHÔNG dòng nhóm chèn giữa
```

`src/checklist.py::_find_header()` quét 30 dòng đầu để tìm dòng có `Mã kiểm tra`
hoặc `CIS ID` ⇒ header phải nằm trong 30 dòng đầu và **không** có chữ `Mã kiểm tra`
ở bất kỳ dòng nào phía trên (tránh nhận nhầm dòng tiêu đề).

> Khuyến nghị an toàn: đặt header đúng **dòng 5**, dữ liệu từ **dòng 6**.

### 2.2. Định dạng ô

- Font `Times New Roman`; header 11pt bold trắng; dữ liệu 9–10pt.
- Wrap text bật toàn bộ; border thin `FF808080`.
- Freeze panes tại `C6` (khoá 5 dòng tiêu đề + 2 cột `STT`/`Mã kiểm tra`); AutoFilter `A5:O<last>`.
- Độ rộng cột (ký tự): xem `scripts/_common.py::COLUMNS`.
- Chiều cao dòng: auto theo nội dung (tối thiểu 18, tối đa 120).
- In: A4 landscape, fit to width 1 trang, lặp dòng tiêu đề 1–5.

---

## 3. Năm quy tắc cấm

| # | Quy tắc | Cách `validate_checklist.py` phát hiện |
|---|---|---|
| **C1** | Không merge ô trong vùng dữ liệu (dưới dòng header) | `ws.merged_cells.ranges` ∩ `row > hdr_row` |
| **C2** | Không để trống `Nhóm` trên bất kỳ dòng tiêu chí nào; tên nhóm nhất quán 100% | ô rỗng, hoặc khoảng trắng thừa, hoặc biến thể khác case/Unicode của cùng nhóm |
| **C3** | Không trùng `Mã kiểm tra` trong cùng 1 sheet | `Counter(code)` > 1 |
| **C4** | Không bịa `CIS ID` / `Mức độ rủi ro` — thiếu thì để `None` + nền `FFFFEB9C` | ô rỗng nhưng **không** vàng, hoặc có giá trị nhưng sai định dạng |
| **C5** | Không điền `"N/A"`, `"..."`, `"—"`, `"-"`, `"unknown"` vào ô trống của `CIS ID` / `Mức độ rủi ro` | so khớp danh sách đen |

> Chuẩn không dùng CIS ID (TCVN 11930, STIG…) ⇒ để trống cả cột + tô `FFFFEB9C`;
> validator gộp thành 1 thông báo `C4-cis_id-none` thay vì N dòng nhiễu. Mã bộ chuẩn
> (`LNX-AUTH-01`) nằm ở cột `Mã kiểm tra`, không nhét vào `CIS ID`.

Ngoài 5 quy tắc trên, validator còn chặn:

- `Mã kiểm tra` không khớp `CODE_RE` (toolkit sẽ **bỏ qua** dòng đó khi load).
- `Hình thức` ngoài `{Automated, Manual}`.
- `Mức độ rủi ro` ngoài 4 mức chuẩn.
- Sheet `Checklist_*` không suy ra được họ HĐH (rơi vào `OTHER`).
- Thiếu dropdown `Hình thức` / `Mức độ rủi ro`.
- `Policy_Key` / `Tech_Key` rỗng (làm `cis_map` rơi xuống tầng fuzzy, giảm độ chính xác).

---

## 4. Màu sắc quy ước

| Màu | Mã | Ý nghĩa |
|---|---|---|
| Vàng "cần auditor" | `FFFFEB9C` | Ô do script **không có nguồn** ⇒ người phải điền. Validator đếm và liệt kê |
| Xanh lá | `FFC6EFCE` | Dòng khớp tuyệt đối từ `.audit` / cache |
| Vàng nhạt | `FFFFF2CC` | Ô phụ chưa có nguồn (`Cấp độ CIS`, `Giá trị theo CS KH`, `Tech_Key`) — không bắt buộc, cần rà |
| Navy header | `FF1F3864` | Dòng tiêu đề |
| Xám cột ẩn | `FF7F7F7F` | Header `Policy_Key` / `Tech_Key` |

`FFFFEB9C` là màu **duy nhất** mà `validate_checklist.py` coi là "chưa có dữ liệu".
Không dùng màu này cho mục đích khác.

---

## 5. Hợp đồng với `ncs-report-toolkit`

| Điểm nối | Yêu cầu |
|---|---|
| `src/checklist.py::load()` | Header trong 30 dòng đầu; `Mã kiểm tra` khớp `CODE_RE`; `Nhóm` non-empty; `Hình thức` bắt đầu bằng `Manual` để nhận diện thủ công |
| `src/checklist.py::detect_family()` | Tên sheet hoặc tiêu đề chứa từ khoá họ HĐH |
| `src/checklist.py::cis_ids` | `CIS ID` tách được bằng `[\n;,\s]+`, mỗi token khớp `\d+(\.\d+)+` |
| `src/build_audit.py` | Đọc `Mã kiểm tra`, `Nhóm`, `Hạng mục`, `Mức độ rủi ro`, `Tiêu chí đạt`, `Lệnh/phương pháp`, `Khuyến nghị`, `CIS ID`, `Hình thức` |
| `src/report.py` | Thứ tự nhóm lấy theo lần xuất hiện đầu tiên trong sheet ⇒ **sắp xếp dòng theo đúng thứ tự nhóm mong muốn trong báo cáo** |
| `map_cis_checklist.py --seed/--learn` | `Policy_Key`, `Tech_Key`, `Phiên bản chuẩn` |

### 5.1. Vì sao `_CIS_Catalog` dùng header `CIS ID (gốc)`

`src/checklist.py::_find_header()` nhận diện sheet tiêu chí bằng cách tìm **chính xác**
chuỗi `CIS ID`. Nếu sheet catalog dùng header `CIS ID`, nó sẽ bị nạp như một checklist
và sinh ra họ HĐH rác `OTHER` trong báo cáo.

⇒ Sheet `_CIS_Catalog` dùng header `CIS ID (gốc)` để **không** bị toolkit nhận nhầm.
Đây là chủ ý, không phải lỗi chính tả.
