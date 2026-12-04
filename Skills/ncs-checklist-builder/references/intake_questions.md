# Intake Questions — Bộ câu hỏi phỏng vấn bắt buộc

## 0. Cơ chế hỏi — dùng UI hỏi native của harness (BẮT BUỘC)

Mục tiêu: người dùng **chỉ bấm chọn**, không phải gõ. Agent phải tự dò công cụ hỏi
tương tác mà harness/IDE/CLI đang chạy cung cấp, rồi dùng nó thay vì đổ một khối
text dài.

### 0.1. Tự dò (làm trước khi hỏi)

1. Liệt kê tool đang có, tìm tool khớp một trong các mẫu tên sau (không phân biệt hoa thường):
   `ask_question`, `ask_user`, `askuserquestion`, `request_user_input`,
   `request_user_input_from_user`, `elicit`, `elicit_input`, `prompt_user`,
   `user_question`, `questionnaire`, `confirm_action`.
2. Ưu tiên tool **có tham số dạng danh sách câu hỏi + danh sách lựa chọn**
   (multiple-choice) hơn tool chỉ xác nhận yes/no.
3. Nếu harness có sẵn slash command/UI form riêng (ví dụ chế độ phỏng vấn của IDE),
   dùng nó.
4. Nếu **không** có tool nào như vậy (agent chạy headless, CI, cron, subagent
   read-only): dùng **fallback text** ở §0.4. Không bịa ra tool không tồn tại.

> Với Antigravity: tool là `ask_question` (mảng `questions[]`, mỗi câu có
> `options[]`, `is_multi_select`). Với Claude Code: `AskUserQuestion`. Các harness
> khác tên có thể khác — cứ dò theo mẫu tên ở trên, **không đoán bừa**.

### 0.2. Quy tắc gọi tool hỏi

| Quy tắc | Chi tiết |
|---|---|
| Số câu / lượt | Tối đa **4 câu** mỗi lần gọi (giới hạn UI phổ biến). Nhiều hơn ⇒ chia nhiều lượt theo nhóm A→F |
| Số lựa chọn | **2–4 lựa chọn** mỗi câu. Không tự thêm option `Other`/`Khác` — UI tự thêm |
| Thứ tự | Đặt phương án **khuyến nghị lên đầu**, nhãn bắt đầu bằng `(Khuyến nghị)` |
| Câu hỏi | Ngắn, 1 dòng, không nhồi 5 ý. Phần giải thích dài để trong `description`/text trước khi gọi |
| Nhiều đáp án | Bật `is_multi_select` cho câu chọn nhiều (B1–B5 tài liệu, D2 hạ tầng, E4 out-of-scope) |
| Không hỏi lại | Câu đã có dữ liệu chắc chắn từ `Master.xlsx` ⇒ **không** đưa vào tool; chỉ tóm tắt 1 dòng "đã có: … – xác nhận giúp em nếu sai" |
| Không hỏi vu vơ | Không hỏi những gì script tự dò được (đường dẫn `.audit`, PDF, checklist cũ) — dò trước, chỉ hỏi khi mơ hồ |
| Câu trả lời | Lưu ngay vào `catalog/intake.json` (`{"A1": "...", "A3": "...", "_unanswered": [...]}`) |

### 0.3. Trình tự 3 lượt (chuẩn)

```text
Lượt 1 (chặn cứng — GATE 2): A1 chuẩn, A2 phiên bản, A3 profile, C1 vai trò DC/MS
Lượt 2 (dữ liệu & phạm vi):  B1–B3 tài liệu nguồn, C2 dịch vụ đặc thù, E2 Automated/Manual, E4 out-of-scope
Lượt 3 (chính sách & đầu ra): D1 ngưỡng CS KH, D2 hạ tầng tập trung, E1 ngôn ngữ, F2 gộp/tách file
```

Trước lượt 1, in **bảng tóm tắt Master** (khách hàng, hệ thống, tài sản, ô trống) để
người dùng thấy agent đã đọc gì — không hỏi lại các mục đó.

### 0.4. Fallback text (khi không có tool hỏi)

In **một** khối duy nhất, đánh số liên tục, mỗi câu kèm lựa chọn dạng `[1] … [2] …`,
và nói rõ "trả lời `1,2,1,3` theo thứ tự". Không rải nhiều tin nhắn.

```text
Cần xác nhận (trả lời theo thứ tự, vd: 1b 2a 3b):
 1. Chuẩn áp dụng?      a) CIS   b) TCVN 11930   c) Cả hai (cross-map)
 2. Profile?            a) L1    b) L1+L2        c) L1+L2+NG
 3. Vai trò Win2022-01? a) DC    b) Member Server c) Standalone
```

Câu người dùng bỏ trống ⇒ ghi `_unanswered`, coi là **thiếu nguồn**: ô tương ứng để
trống + `FFFFEB9C`, và nêu lại trong báo cáo bàn giao. Không tự chọn thay.

---

## 1. Ngân hàng câu hỏi (6 nhóm A–F)

Quy ước nhãn nguồn: `[Master]` = đã có trong `Master.xlsx`, chỉ xác nhận;
`[DÒ]` = script tự dò được; `[HỎI]` = phải hỏi người dùng.

### Nhóm A — Tiêu chuẩn & Profile áp dụng

| # | Câu hỏi | Lựa chọn (option cho tool hỏi) | Nguồn |
|---|---|---|---|
| A1 | Dự án áp dụng bộ tiêu chuẩn nào? | `(Khuyến nghị) CIS Benchmark` · `TCVN 11930:2017` · `CIS + TCVN (cross-map)` · `DISA STIG / chuẩn nội bộ` | `[Master]` cột `Tiêu chuẩn` / `Benchmark áp dụng`; trống ⇒ `[HỎI]` |
| A2 | Phiên bản chính xác của từng bộ chuẩn? | `(Khuyến nghị) Đúng như file .audit/PDF đã có` · `Bản mới nhất` · `Do khách hàng chỉ định` | `[DÒ]` từ tên file; vẫn phải xác nhận |
| A3 | Mức độ / Profile áp dụng? | `(Khuyến nghị) Level 1 (L1)` · `L1 + L2` · `L1 + L2 + NG` · `TCVN cấp độ 1–5` | `[HỎI]` |
| A4 | Có yêu cầu cross-map giữa 2 chuẩn? | `(Khuyến nghị) Không` · `Báo cáo TCVN + kiểm tra bằng .audit CIS` · `Báo cáo CIS + đối chiếu TCVN` | `[HỎI]`, chỉ khi A1 = cả hai |

### Nhóm B — Tài liệu & Dữ liệu đầu vào sẵn có

| # | Câu hỏi | Lựa chọn | Nguồn |
|---|---|---|---|
| B1 | Có PDF CIS Benchmark của các đời OS trong danh mục? | `(Khuyến nghị) Có — dùng bộ trong skills/pdf_CIS/` · `Có — đường dẫn khác (bổ sung sau)` · `Không có` | `[DÒ]` `skills/pdf_CIS/` trước |
| B2 | Có Excel xuất từ CIS Workbench? | `(Khuyến nghị) Không` · `Có (bổ sung đường dẫn)` | `[HỎI]` |
| B3 | Có file `.audit` Tenable/Nessus để quét? | `(Khuyến nghị) Có — dùng assets/audits/` · `Có — đường dẫn khác` · `Không, chỉ cần checklist chay` | `[DÒ]` `assets/audits/`, `Assets/portal_audits/` |
| B4 | Đã có file `.nessus` quét thử/thật? | `(Khuyến nghị) Chưa` · `Có — quét thử` · `Có — quét thật` | `[DÒ]` `inputs/`, `Evidence/` |
| B5 | Kế thừa checklist cũ? | `(Khuyến nghị) Có — Assets/Checklists/Checklist_Danh_gia_Goc.xlsx` · `Có — file khác` · `Không` | `[DÒ]` `Assets/Checklists/` |

### Nhóm C — Vai trò máy & Thành phần kỹ thuật đặc thù

| # | Câu hỏi | Lựa chọn | Nguồn |
|---|---|---|---|
| C1 | Vai trò từng máy Windows còn trống? | `(Khuyến nghị) Member Server (MS)` · `Domain Controller (DC)` · `Standalone Server` | `[Master]` cột `Vai trò`; chỉ hỏi dòng trống. **CIS tách bộ DC/MS — sai là sai cả bộ tiêu chí** |
| C1b | Linux/Unix là Server hay Workstation, chạy ở đâu? | `(Khuyến nghị) Server — VMware/KVM` · `Server — Cloud (AWS/Azure/GCP)` · `Workstation` · `Vật lý` | `[Master]` + `[HỎI]` |
| C2 | Dịch vụ đặc thù cần bộ tiêu chí riêng? | `(Khuyến nghị) Không` · `Active Directory` · `IIS / SQL Server` · `Docker / Kubernetes` (multi-select) | `[HỎI]` |
| C3 | Có máy legacy/EoL cần ngoại lệ? | `(Khuyến nghị) Không` · `Có — Win 2012 R2` · `Có — Ubuntu 18.04 / CentOS 7` · `Có — khác` | `[DÒ]` đối chiếu cột OS & phiên bản |

### Nhóm D — Chính sách riêng của Khách hàng & Hạ tầng vận hành

| # | Câu hỏi | Lựa chọn | Nguồn |
|---|---|---|---|
| D1 | Có chính sách ATTT nội bộ quy định ngưỡng riêng? | `(Khuyến nghị) Không — dùng mặc định CIS/TCVN` · `Có — em sẽ gửi văn bản/ngưỡng` · `Có — chỉ khác vài ngưỡng (ghi rõ)` | `[HỎI]`. Cần chốt: độ dài mật khẩu (8/12/14), tuổi mật khẩu (90/180/365), ngưỡng khoá (5/10), session timeout (15/30'), lưu log (90/180/365) |
| D2 | Hạ tầng có giải pháp tập trung? | `(Khuyến nghị) Không có` · `SIEM/Syslog` · `EDR/AV` · `PAM/Bastion + MFA + LAPS` · `WSUS/Local repo` (multi-select) | `[HỎI]` — có thì nhiều tiêu chí host-level đánh giá theo cơ chế tập trung |
| D3 | Vùng mạng / cô lập ảnh hưởng mức rủi ro? | `(Khuyến nghị) Theo Master` · `Có DMZ công khai` · `Air-gapped / chặn Internet outbound` | `[Master]` cột `Vùng mạng / VLAN` + xác nhận |

### Nhóm E — Hình thức Checklist, Ngôn ngữ & Đánh giá thủ công

| # | Câu hỏi | Lựa chọn | Nguồn |
|---|---|---|---|
| E1 | Ngôn ngữ nội dung tiêu chí? | `(Khuyến nghị) Tiếng Việt` · `Song ngữ Việt + EN gốc` · `Tiếng Anh` | `[HỎI]` |
| E2 | Lấy cả Automated + Manual? | `(Khuyến nghị) Cả hai` · `Chỉ Automated` | `[HỎI]` — Manual phải bóc từ PDF |
| E3 | Cách chấm `Mức độ rủi ro`? | `(Khuyến nghị) Để trống + tô vàng cho auditor` · `Lấy từ checklist cũ/TCVN` · `Chấm theo quy tắc nội bộ` | `[HỎI]` |
| E4 | Nhóm tiêu chí out-of-scope? | `(Khuyến nghị) Không loại bỏ` · `Bỏ nhóm liên quan phần cứng/BIOS` · `Bỏ nhóm mạng/remote access` · `Danh sách riêng` (multi-select) | `[HỎI]` |

### Nhóm F — Đầu ra & Tích hợp `ncs-report-toolkit`

| # | Câu hỏi | Lựa chọn | Nguồn |
|---|---|---|---|
| F1 | Tên file & nơi lưu? | `(Khuyến nghị) Outputs/<DuAn>/Checklist_<DuAn>.xlsx` · `Đường dẫn khác` | `[HỎI]` |
| F2 | Gộp hay tách file? | `(Khuyến nghị) 1 file nhiều sheet theo OS/vai trò` · `Tách riêng từng OS` | `[HỎI]` |
| F3 | Gắn `Policy_Key`/`Tech_Key` + `_CIS_Catalog`? | `(Khuyến nghị) Có — chạy thẳng map_cis_checklist.py` · `Không cần` | `[HỎI]`, mặc định **CÓ** |

---

## 2. Mẫu gọi tool hỏi (native)

```text
ask_question(questions=[
  {
    question: "Dự án áp dụng bộ tiêu chuẩn nào?",
    options: ["(Khuyến nghị) CIS Benchmark", "TCVN 11930:2017",
              "CIS + TCVN (cross-map)", "DISA STIG / chuẩn nội bộ"]
  },
  {
    question: "Áp dụng profile nào cho máy Windows?",
    options: ["(Khuyến nghị) Level 1 (L1)", "L1 + L2", "L1 + L2 + NG"]
  },
  {
    question: "Máy WIN-SRV-01 (Windows Server 2022) có vai trò gì?",
    options: ["(Khuyến nghị) Member Server (MS)", "Domain Controller (DC)",
              "Standalone Server"]
  },
  {
    question: "Checklist cần lấy cả tiêu chí Manual (bóc từ PDF) không?",
    options: ["(Khuyến nghị) Có — đủ Automated + Manual", "Chỉ Automated"]
  }
])
```

Sau khi có đáp án: ghi `catalog/intake.json`, in lại **bảng chốt** 1 lần để người dùng
soát, rồi mới sang Bước 3. Không hỏi lại lần 2 cùng một mục.
