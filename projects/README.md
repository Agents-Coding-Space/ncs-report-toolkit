# projects/ — VÙNG DỮ LIỆU THẬT (CHẶN TUYỆT ĐỐI VỚI AI & GIT)

```text
projects/
├── _shared/                      # Master.xlsx / Checklist*.xlsx dùng chung nhiều dự án
└── <DuAn>/
    ├── input/                    # *.nessus, Master*.xlsx, Checklist*.xlsx, project.json
    ├── work/                     # manifest.json, <DuAn>_Audit_Review.xlsx, va_groups_vi.json
    │   └── xlsx/                 # <Hostname>-<IP>/*_{VA,Audit}.xlsx, <DuAn>_Master.xlsx
    ├── report/                   # Thành phẩm cuối: <DuAn>_Master.xlsx, _Report.docx, _Report.pdf
    └── .secret_map.json          # Bảng ánh xạ 2 chiều nằm ngay trong vùng thật
```

Chạy: `python ncs.py init <DuAn>` → chép `.nessus` vào `projects/<DuAn>/input/` → `python ncs.py parse <DuAn>`.
