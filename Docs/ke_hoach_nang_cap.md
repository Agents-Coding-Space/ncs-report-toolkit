# Yêu cầu kỹ thuật nâng cấp luồng tính toán CVSS và sinh báo cáo VA

## 1. Tính lại điểm CVSS v3.1 bằng công thức Excel thuần

* **Phương án:** Sử dụng công thức Excel thuần trong file `.xlsx` (không dùng VBA/Macro, không dùng `.xlsm`/`.vbs`). Đổi dropdown trên Excel phải tự động nhảy điểm, mức độ rủi ro và độ ưu tiên ngay lập tức.
* **Chuẩn áp dụng:** **CVSS v3.1** (Base Score + Environmental Score).
* **Xử lý sai số làm tròn:** Bọc hàm làm tròn 5 chữ số thập phân trước khi `ROUNDUP` để tránh lỗi dấu phẩy động của Excel và đảm bảo khớp 100% (85/85 dòng) với kết quả tính từ Python:
  ```excel
  =ROUNDUP(ROUND(giá_trị, 5), 1)
  ```
* **Khóa bảo vệ:** Khóa (Protect) các cột chứa công thức, các cột dữ liệu gốc và đặt trạng thái ẩn (`veryHidden`) cho sheet `_CVSS` trước khi xuất file.

## 2. Cấu trúc 4 sheet trong file `{TenHeThong}_VA.xlsx`

Tối giản còn đúng 4 sheet, các sheet liên kết động với nhau bằng công thức Excel nội bộ (`SUMIFS`, `COUNTIFS`, `MAXIFS` cho Excel 2019+):

1. **`Thông tin chung`:** Thống kê tổng quan hệ thống (tự động nhảy theo dữ liệu từ sheet chi tiết).
2. **`Tổng hợp theo nhóm`:** Gom nhóm theo nguyên nhân/lỗ hổng, tự động cập nhật điểm cao nhất (`MAXIFS`) và số lượng khi đổi dropdown.
3. **`Chi tiết lỗ hổng`:**
   * Bên trái: Giữ nguyên các cột dữ liệu gốc từ Nessus (tô màu phân biệt/khóa chỉnh sửa).
   * Bên phải: Các cột dropdown điều chỉnh bối cảnh môi trường + các cột công thức tính lại điểm/mức độ/ưu tiên (có thể thêm các cột helper ẩn nếu cần).
4. **`_CVSS` (Sheet ẩn):** Chứa bảng tra hệ số CVSS v3.1, ngưỡng phân loại mức độ rủi ro và danh sách nguồn cho dropdown.

## 3. Quy tắc liên kết dữ liệu giữa các file Excel

* **Không dùng công thức Excel liên kết ngoài** giữa `Master.xlsx` với các file con (`_VA.xlsx`, `_Audit.xlsx`) để tránh lỗi `#REF!`, `#VALUE!` khi đóng file con hoặc đổi đường dẫn.
* Mọi công thức Excel chỉ chạy **trong nội bộ từng file**. Việc tổng hợp dữ liệu từ các file con vào `Master.xlsx` sẽ do Python đảm nhiệm.

## 4. Kiến trúc tách 2 script CLI độc lập

Tách quy trình thành 2 file Python riêng biệt để tránh ghi đè dữ liệu đã chỉnh sửa và đảm bảo báo cáo Word/PDF lấy đúng điểm sau khi review trên Excel.

### Script 1: `parse_nessus.py` (Đọc dữ liệu thô & khởi tạo Excel)
* **Đầu vào:** Thư mục `inputs/` chứa các thư mục hệ thống hoặc file `.nessus` lẻ (cần chỉ định rõ nguồn dữ liệu cho `_Audit.xlsx`: trích từ mục Compliance trong `.nessus` hay file audit rời).
* **Chức năng:**
  * Tự động quét `inputs/`, hiển thị menu CLI đánh số để chọn hệ thống cần xử lý (hỗ trợ nhập `1,2,3...` hoặc `all`).
  * Tạo thư mục đầu ra tương ứng trong `outputs/<TenHeThong>/xlsx/`. Nếu đầu vào là file `.nessus` lẻ thì tự tạo thư mục theo tên file. Nếu thư mục đã tồn tại, tự động thêm hậu tố `_v2`, `_v3`,... tăng dần.
  * Parse dữ liệu từ `.nessus`, sinh file `<TenHeThong>_VA.xlsx` (đủ 4 sheet, công thức CVSS v3.1 thuần, dropdown) và `<TenHeThong>_Audit.xlsx`.
  * Khởi tạo hoặc cập nhật `Master.xlsx` dựa trên dữ liệu vừa parse.
* **Đầu ra:** Các file `.xlsx` sẵn sàng để mở bằng Excel, review và chỉnh sửa dropdown đánh giá rủi ro.

### Script 2: `generate_report.py` (Đồng bộ Master & xuất báo cáo Word/PDF)
* **Đầu vào:** Thư mục `outputs/` chứa các thư mục hệ thống đã được mở bằng Excel, chỉnh dropdown và bấm **Save (Ctrl+S)** để lưu giá trị cached.
* **Chức năng:**
  * Tự động quét `outputs/`, hiển thị menu CLI đánh số để chọn hệ thống cần xuất báo cáo (`1,2,3...` hoặc `all`).
  * Đọc các giá trị đã được Excel tính toán lại (cached values) từ `<TenHeThong>_VA.xlsx` và `<TenHeThong>_Audit.xlsx`.
  * **Kiểm tra an toàn:** Nếu phát hiện ô công thức bị rỗng (`None` do chưa mở Excel lưu lại), báo lỗi rõ ràng và dừng tiến trình để tránh xuất báo cáo trắng.
  * Tự động đồng bộ/cập nhật lại `Master.xlsx` một lần nữa theo số liệu đã chỉnh sửa để đảm bảo `Master.xlsx` khớp 100% với báo cáo cuối cùng.
  * Điền dữ liệu vào template để sinh báo cáo `.docx` và chuyển đổi sang `.pdf`.
* **Đầu ra:** Các file `.docx` và `.pdf` lưu trực tiếp tại `outputs/<TenHeThong>/` (bên ngoài thư mục `xlsx/`).

## 5. Cấu trúc thư mục `outputs/`

Lưu các file Excel vào thư mục `xlsx` (không đặt dấu chấm ở đầu tên thư mục) và gắn tiền tố tên hệ thống vào tên file để tránh nhầm lẫn khi mở nhiều file cùng lúc:

```text
outputs/
└── SCAN-01/                    (hoặc SCAN-01_v2 nếu đã tồn tại)
    ├── xlsx/
    │   ├── SCAN-01_VA.xlsx
    │   ├── SCAN-01_Audit.xlsx
    │   └── SCAN-01_Master.xlsx
    ├── SCAN-01_Report.docx
    └── SCAN-01_Report.pdf
```