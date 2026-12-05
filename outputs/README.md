# outputs/ — sản phẩm sinh ra (tự động)

Không cần tạo tay. `parse_nessus.py` sinh ra ở đây, mỗi dự án một thư mục:

```text
outputs/<DuAn>/
├── manifest.json               # dấu vết dự án: .nessus, checklist, master, hosts
├── xlsx/
│   ├── <Host>-<IP>/
│   │   ├── <Host>-<IP>_VA.xlsx     # review: dropdown CVSS/Exposure + cột Ảnh hưởng
│   │   └── <Host>-<IP>_Audit.xlsx  # review: cột J kết quả từng tiêu chí
│   └── <DuAn>_Master.xlsx
├── <DuAn>_Master.xlsx          # Master đã đồng bộ (sau bước 2)
└── <DuAn>_Report.docx / .pdf   # báo cáo cuối
```

Chạy lại cùng tên → tự tạo `_v2`, `_v3`… (`--overwrite` để ghi đè).

> Thư mục này bị `.gitignore` — không commit sản phẩm/dữ liệu khách hàng.
