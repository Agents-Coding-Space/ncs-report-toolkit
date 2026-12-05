# inputs/ — dữ liệu vào của từng dự án

Mỗi dự án là **một thư mục con**, tên thư mục = tên dự án (cũng là tên hệ thống
xuất hiện trong báo cáo).

```text
inputs/
└── <DuAn>/
    ├── *.nessus                  # BẮT BUỘC — file quét Nessus
    ├── Checklist_<DuAn>.xlsx     # tuỳ chọn — không có thì dùng checklist mặc định
    └── Master.xlsx               # tuỳ chọn — không có thì dùng Assets/Master.xlsx
```

Chạy: `python parse_nessus.py` → tự dò thư mục con, tự nhận checklist/master
của đúng dự án đó.

Ghi đè khi cần: `python parse_nessus.py --checklist <file> --master <file>`.

> Thư mục này bị `.gitignore` — không commit dữ liệu khách hàng.
