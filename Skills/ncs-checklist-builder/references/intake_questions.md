# Intake Questions — Bộ câu hỏi phỏng vấn bắt buộc

Quy tắc sử dụng:

1. **Đọc `Master.xlsx` trước** (`scripts/inspect_master.py`). Câu nào đã có dữ liệu chắc chắn
   trong Master thì **không hỏi lại** — chỉ tóm tắt để người dùng xác nhận.
2. Hỏi **một lượt**, đánh số liên tục 1..N, nhóm theo A–F. Không hỏi rải rác nhiều vòng.
3. Câu nào người dùng trả lời "không có / không biết" ⇒ ghi nhận là **thiếu nguồn**,
   ô tương ứng trong checklist để trống + tô `FFFFEB9C`. Không suy đoán.
4. Đánh dấu mỗi câu bằng nhãn nguồn: `[Master]` = đã có, chỉ xác nhận; `[HỎI]` = phải hỏi.

---

## Nhóm A — Tiêu chuẩn & Profile áp dụng

| # | Câu hỏi | Nguồn |
|---|---|---|
| A1 | Dự án áp dụng bộ tiêu chuẩn nào: `TCVN 11930:2017`, `CIS Benchmark`, `DISA STIG`, `ISO 27001 / Quy chuẩn nội bộ`, hay kết hợp nhiều chuẩn? | `[Master]` cột `Tiêu chuẩn` / `Benchmark áp dụng` (sheet 1) và cột `Tiêu chuẩn đánh giá` (sheet 2) — nếu trống thì `[HỎI]` |
| A2 | Phiên bản chính xác của từng bộ tiêu chuẩn? Ví dụ `CIS Windows Server 2022 v5.1.0`, `CIS Ubuntu 24.04 v2.0.0`, `TCVN 11930:2017`. | `[HỎI]` — suy ra từ tên file `.audit`/PDF nếu có, nhưng phải xác nhận |
| A3 | Mức độ / Profile áp dụng cho từng loại máy:<br>• CIS: chỉ `Level 1 (L1)` hay `L1 + L2`? Có thêm `NG` (Next Generation Windows Security) / `BL` (BitLocker) không?<br>• TCVN: Cấp độ HTTT `1`–`5`? | `[HỎI]` — TCVN có thể có ở `Thông tin chung` của checklist cũ |
| A4 | Có yêu cầu ánh xạ (cross-map) giữa 2 chuẩn không? Ví dụ báo cáo theo khung TCVN nhưng kiểm tra kỹ thuật bằng `.audit` của CIS. | `[HỎI]` |

## Nhóm B — Tài liệu & Dữ liệu đầu vào sẵn có

| # | Câu hỏi | Nguồn |
|---|---|---|
| B1 | Có sẵn file **PDF CIS Benchmark** của các đời OS trong danh mục tài sản không? Cho đường dẫn. | `[HỎI]` — tự dò `skills/pdf_CIS/` trước, nếu có thì chỉ xác nhận |
| B2 | Có file **Excel xuất từ CIS Workbench** (`.xlsx`) không? | `[HỎI]` |
| B3 | Có sẵn các file **`.audit` của Tenable/Nessus** sẽ dùng để quét không? (`L1_MS.audit`, `L2_MS.audit`, `L1_DC.audit`, `TCVN_*.audit`…) | `[HỎI]` — tự dò `Assets/portal_audits/`, `Assets/TCVN_audits/` trước |
| B4 | Đã có file **`.nessus`** quét thử hoặc quét thật chưa? | `[HỎI]` — dò `inputs/`, `Evidence/` |
| B5 | Có file **`Checklist.xlsx` cũ / chuẩn nội bộ** từ dự án trước muốn kế thừa cấu trúc, văn phong hoặc mức độ rủi ro không? | `[HỎI]` — dò `Assets/Checklists/` |

## Nhóm C — Vai trò máy & Thành phần kỹ thuật đặc thù

| # | Câu hỏi | Nguồn |
|---|---|---|
| C1 | Xác nhận vai trò chính xác của từng máy còn trống ở Master:<br>• Windows: **Domain Controller (DC)** / **Member Server (MS)** / **Standalone Server**? (CIS tách riêng bộ `DC` và `MS` — chọn sai là sai cả bộ tiêu chí)<br>• Linux/Unix: **Server** hay **Workstation**? Vật lý, VMware/KVM hay Cloud (AWS/Azure/GCP)?<br>• Thiết bị khác: Firewall, Router, Switch, Load Balancer, ESXi, Database, Web Server, Container? | `[Master]` cột `Vai trò`, `Loại thiết bị`, `Vật lý/Ảo hóa` — chỉ hỏi dòng trống |
| C2 | Có dịch vụ/ứng dụng đặc thù nào cần bổ sung nhóm tiêu chí riêng không (Active Directory, IIS, SQL Server, Docker, Kubernetes, SAP…)? | `[HỎI]` |
| C3 | Có máy nào thuộc diện legacy/EoL (Windows Server 2012 R2, Ubuntu 18.04, CentOS 7) cần bộ tiêu chí riêng hoặc ghi chú ngoại lệ không? | `[HỎI]` — đối chiếu cột `Hệ điều hành & phiên bản` |

## Nhóm D — Chính sách riêng của Khách hàng (CS KH) & Hạ tầng vận hành

| # | Câu hỏi | Nguồn |
|---|---|---|
| D1 | Khách hàng có văn bản **Chính sách ATTT nội bộ** quy định ngưỡng riêng khác mặc định CIS/TCVN không? Cần chốt cụ thể: độ dài mật khẩu tối thiểu (8/12/14), thời hạn đổi mật khẩu (90/180/365 ngày), số lần đăng nhập sai trước khi khóa (5/10), session timeout (15/30 phút), thời gian lưu log (90/180/365 ngày). | `[HỎI]` |
| D2 | Hạ tầng có giải pháp bảo mật/quản trị tập trung không? (Nếu có, nhiều tiêu chí host-level sẽ được đánh giá theo cơ chế tập trung, không phải theo mặc định CIS):<br>• SIEM / Syslog tập trung?<br>• EDR / AV tập trung (hãng nào)?<br>• PAM / Jump Host / Bastion, MFA, LAPS?<br>• WSUS / Local Repo cập nhật bản vá? | `[HỎI]` |
| D3 | Hệ thống có bị cô lập mạng (air-gapped / chặn Internet outbound) hoặc phân vùng đặc thù (`DMZ` công khai vs `LAN` nội bộ vs `MGMT`) làm thay đổi mức độ rủi ro của tiêu chí không? | `[Master]` cột `Vùng mạng / VLAN` + `[HỎI]` xác nhận |

## Nhóm E — Hình thức Checklist, Ngôn ngữ & Đánh giá thủ công

| # | Câu hỏi | Nguồn |
|---|---|---|
| E1 | Nội dung `Hạng mục kiểm tra`, `Tiêu chí đạt`, `Khuyến nghị` viết bằng **tiếng Việt**, **tiếng Anh**, hay **song ngữ (Việt + EN gốc)**? | `[HỎI]` — mặc định tiếng Việt nếu kế thừa checklist cũ |
| E2 | Checklist cần **đủ cả `Automated` + `Manual`** hay chỉ nhóm `Automated`? | `[HỎI]` |
| E3 | Cột `Mức độ rủi ro`: có quy tắc chấm sẵn (lấy từ checklist cũ / TCVN) hay **để trống + tô vàng** cho auditor tự chấm? | `[HỎI]` |
| E4 | Có tiêu chí hoặc nhóm tiêu chí nào **out-of-scope** cần loại bỏ ngay từ đầu không? | `[HỎI]` |

## Nhóm F — Đầu ra & Tích hợp với `ncs-report-toolkit`

| # | Câu hỏi | Nguồn |
|---|---|---|
| F1 | Tên file và đường dẫn lưu `Checklist.xlsx` mong muốn? | `[HỎI]` — gợi ý `Outputs/<DuAn>/Checklist_<DuAn>.xlsx` |
| F2 | Gộp tất cả loại OS vào **1 file nhiều sheet** (`Checklist_Win2022_DC`, `Checklist_Ubuntu24`…) hay tách riêng từng file theo OS? | `[HỎI]` — mặc định gộp 1 file |
| F3 | Có cần gắn sẵn 2 cột ẩn `Policy_Key` + `Tech_Key` và sheet `_CIS_Catalog` để chạy thẳng `map_cis_checklist.py` / `parse_nessus.py` không? | `[HỎI]` — mặc định **CÓ** |

---

## Mẫu trình bày khi hỏi

```text
Đã đọc Master.xlsx — tóm tắt:
  • Khách hàng: <...>   • Hệ thống: <...>
  • Tài sản: <n> dòng — <mô tả nhóm OS/vai trò>
  • Ô còn trống ở Master: <danh sách cột thiếu>

Cần xác nhận thêm:

A. Tiêu chuẩn & Profile
  A2. Phiên bản CIS chính xác cho từng nhóm máy?
  A3. Áp dụng L1 hay L1+L2? TCVN cấp độ mấy?

B. Tài liệu đầu vào
  B1. Đường dẫn PDF CIS? (đã thấy sẵn: ...)
  B3. Đường dẫn các file .audit?

... (chỉ hỏi nhóm chưa có dữ liệu)
```

Không hỏi lại bất kỳ mục nào đã trả lời được từ Master hoặc từ file đã dò thấy.
