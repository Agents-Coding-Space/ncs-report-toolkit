# Intake Questions — Bộ câu hỏi phỏng vấn ngắn (tối đa 4 câu)

Mục tiêu: chỉ hỏi những gì **Python không tự suy ra được** và **ảnh hưởng trực tiếp tới văn phong**
của 4 trường `title` / `description` / `impact` / `solutions`. Mọi thứ đếm được (số nhóm, số máy,
nhóm `Khác`/`Specific`, nhóm nghi tách lẻ) đã có trong `catalog/va_extracted.json` — **không hỏi lại**.

## 0. Cơ chế hỏi — dùng UI native của harness (BẮT BUỘC)

### 0.1. Tự dò (làm trước khi hỏi)

1. Liệt kê tool đang có, tìm tool khớp một trong các mẫu tên (không phân biệt hoa thường):
   `ask_question`, `ask_user`, `askuserquestion`, `request_user_input`, `elicit`,
   `elicit_input`, `prompt_user`, `user_question`, `questionnaire`.
2. Ưu tiên tool có tham số **danh sách câu hỏi + danh sách lựa chọn** (multiple-choice).
3. Nếu harness có slash command/UI form riêng → dùng nó.
4. Nếu **không** có tool nào như vậy (headless, CI, cron, subagent read-only) → dùng fallback text §0.4.
   **Không bịa ra tool không tồn tại.**

> Antigravity: `ask_question` (`questions[]`, mỗi câu có `options[]`, `is_multi_select`).
> Claude Code: `AskUserQuestion`. Harness khác: dò theo mẫu tên ở trên.

### 0.2. Quy tắc gọi tool hỏi

| Quy tắc | Chi tiết |
|---|---|
| Số câu / lượt | Tối đa **4 câu** — đủ cho toàn bộ intake của skill này, chỉ 1 lượt |
| Số lựa chọn | **2–4** mỗi câu; không tự thêm `Other`/`Khác` (UI tự thêm) |
| Thứ tự | Phương án **khuyến nghị lên đầu**, nhãn bắt đầu bằng `(Khuyến nghị)` |
| Câu hỏi | Ngắn, 1 dòng; giải thích dài để trong text trước khi gọi |
| Không hỏi lại | Đã có trong `va_extracted.json` ⇒ chỉ tóm tắt 1 dòng "đã có: … – xác nhận giúp nếu sai" |
| Câu trả lời | Lưu ngay vào `catalog/intake.json` |

### 0.3. Trình tự chuẩn

```text
Trước lượt hỏi: in bảng tóm tắt B1 (số file, số nhóm, top sản phẩm, nhóm Khác/Specific, nghi tách lẻ)
Lượt duy nhất:  Q1 mức chi tiết · Q2 vùng mạng · Q3 giọng văn · Q4 gộp nhóm tách lẻ
Sau lượt hỏi:   ghi catalog/intake.json → chạy apply_va_cache.py --profile catalog/intake.json
```

### 0.4. Fallback text (khi không có tool hỏi)

In **một** khối duy nhất, đánh số liên tục, mỗi câu kèm lựa chọn `[1] … [2] …`, và nói rõ
"trả lời `1a 2b 3a 4a` theo thứ tự".

```text
Cần xác nhận (trả lời theo thứ tự, vd: 1a 2b 3a 4a):
 1. Mức chi tiết nội dung?   a) Kỹ thuật (2–4 câu)   b) Lãnh đạo (1–2 câu)
 2. Vùng mạng chính?         a) Không nêu   b) DMZ   c) LAN nội bộ   d) MGMT
 3. Giọng văn?               a) Tư vấn trung tính   b) Nhấn rủi ro   c) Nhấn tuân thủ
 4. Gộp nhóm nghi tách lẻ?   a) Có, đề xuất overrides   b) Không, giữ nguyên
```

---

## Q1 — Mức chi tiết nội dung

**Hỏi:** `Mức chi tiết cho Mô tả / Ảnh hưởng?`

| # | Lựa chọn | Tác động |
|---|---|---|
| 1 | `(Khuyến nghị) Kỹ thuật — 2–4 câu, nêu rõ điều kiện khai thác` | `detail_level = technical`, `length = "2–4 câu"` |
| 2 | `Lãnh đạo — 1–2 câu, tập trung rủi ro kinh doanh` | `detail_level = executive`, `length = "1–2 câu"` |

Ghi `catalog/intake.json`: `{"detail_level": "technical", "length": "2–4 câu"}`

---

## Q2 — Vùng mạng chính của hệ thống

**Hỏi:** `Hệ thống chủ yếu nằm ở vùng mạng nào?`

| # | Lựa chọn | Tác động tới `impact` |
|---|---|---|
| 1 | `(Khuyến nghị) Không nêu cụ thể trong nội dung` | `zone = ""` — impact trung tính |
| 2 | `DMZ / hướng Internet` | Thêm ý "có thể bị khai thác từ Internet" |
| 3 | `LAN nội bộ` | Thêm ý "cần chỗ đứng nội bộ trước" |
| 4 | `Vùng quản trị (MGMT)` | Thêm ý "ảnh hưởng mặt phẳng quản trị" |

Ghi: `{"zone": "DMZ"}`

> Chỉ chọn 1. Nếu hệ thống trải nhiều vùng, chọn vùng **rủi ro nhất** — nội dung vẫn đúng cho các
> vùng còn lại vì đây chỉ là một câu bổ trợ trong `impact`.

---

## Q3 — Giọng văn báo cáo

**Hỏi:** `Giọng văn mong muốn?`

| # | Lựa chọn | Cách viết |
|---|---|---|
| 1 | `(Khuyến nghị) Tư vấn trung tính` | Nêu hiện trạng + tác động, không giật tít |
| 2 | `Nhấn mạnh rủi ro` | Câu `impact` mạnh hơn, nêu khả năng leo thang |
| 3 | `Nhấn mạnh tuân thủ` | Viện dẫn CIS/vendor baseline, yêu cầu hardening |

Ghi: `{"report_tone": "tu-van"}` (`tu-van` | `rui-ro` | `tuan-thu`)

> Giọng văn **không** làm thay đổi cache đã có (cache là bản trung tính). Chỉ ảnh hưởng nhóm do LLM
> viết trong `va_enriched.json` ở B3.

---

## Q4 — Gộp nhóm nghi bị tách lẻ

**Hỏi:** `Có N nhóm nghi bị tách lẻ cùng nguyên nhân gốc — xử lý thế nào?`

| # | Lựa chọn | Tác động |
|---|---|---|
| 1 | `(Khuyến nghị) Đề xuất overrides, không tự gộp` | LLM điền `overrides[]` cho plugin bị xếp sai; xuất `catalog/suggested_overrides.json` để người dùng duyệt |
| 2 | `Giữ nguyên, chỉ Việt hoá` | Bỏ qua `split_suspect`, không sinh `overrides` |
| 3 | `Gộp ngay trong báo cáo` | **Không hỗ trợ** — sẽ làm lệch `MC-xx` giữa Excel và DOCX; chỉ thực hiện được bằng cách sửa `ncs_config.json` rồi chạy lại `parse_nessus.py` |

Ghi: `{"merge_split_groups": true}`

> Vì sao không gộp trực tiếp: `MC-xx` là khoá liên kết giữa `Tổng hợp theo nhóm`, `Chi tiết lỗ hổng`
> và `va_groups_vi.json`. Gộp ở bước này sẽ tạo nhóm mồ côi. Cách đúng là sửa `overrides` trong
> `Assets/config/ncs_config.json` rồi parse lại.

---

## Mẫu `catalog/intake.json`

```json
{
  "detail_level": "technical",
  "length": "2–4 câu",
  "zone": "DMZ",
  "report_tone": "tu-van",
  "merge_split_groups": true,
  "_answered_at": "2026-12-05T19:00:00",
  "_unanswered": []
}
```

Không có file này ⇒ `apply_va_cache.py` dùng mặc định
(`technical`, `zone=""`, `report_tone=""`, `merge_split_groups=true`) và vẫn chạy bình thường.
