---
name: "ncs-va-grouper"
description: "Hậu xử lý kết quả VA của ncs-report-toolkit giữa Bước 1 (parse_nessus.py) và Bước 2 (generate_report.py): rà soát/gộp nhóm theo nguyên nhân gốc, chuẩn hoá tên nhóm, Mô tả, Ảnh hưởng và Khuyến nghị khắc phục sang tiếng Việt chuyên ngành ATTT, rồi ghi ngược vào mọi file *_VA.xlsx và sinh va_groups_vi.json cho bước sinh báo cáo. Dùng khi vừa parse xong Nessus, khi báo cáo còn nhóm 'Khác'/'Specific', khi nội dung VA còn tiếng Anh thô, hoặc khi cần đồng bộ tên nhóm giữa Excel và DOCX."
---

# NCS VA Grouper

Chuẩn hoá nội dung VA (nhóm lỗ hổng) **trước khi sinh báo cáo**, với chi phí token gần bằng 0
cho các lỗ hổng phổ biến.

- Quy chuẩn đặt tên & văn phong: [`references/va_style_guide.md`](references/va_style_guide.md)
- Bộ câu hỏi phỏng vấn: [`references/intake_questions.md`](references/intake_questions.md)
- Kho mẫu tái sử dụng: [`assets/va_glossary_cache.json`](assets/va_glossary_cache.json)

## Nguyên tắc bất di bất dịch

1. **Agent TUYỆT ĐỐI không đọc `.nessus` và không đọc `.xlsx` thô.** Chỉ đọc `catalog/todo_for_llm.json`
   (đã cắt gọn) và ghi `catalog/va_enriched.json`. Mọi việc đọc/ghi Excel do Python làm.
2. **80–90% nhóm phải khớp cache** (`assets/va_glossary_cache.json`). Nhóm khớp cache = 0 token.
   Nếu `todo_for_llm.json` rỗng ⇒ **bỏ qua hoàn toàn bước LLM**.
3. **Không bịa.** Không thêm CVE, KB, USN, số phiên bản, tên gói, lệnh khắc phục không có trong
   dữ liệu gốc của chính nhóm đó. Validator sẽ chặn ở cổng B5.
4. **Không phá file Excel.** Chỉ ghi 4 ô văn bản (D/O/V sheet nhóm — Nguyên nhân gốc, Khuyến nghị khắc phục, Ảnh hưởng; C sheet chi tiết). Công thức,
   dropdown, `_CVSS`, protection, trạng thái khoá ô phải giữ nguyên 100%.
5. **Học một lần, dùng mãi.** Nhóm mới sau khi PASS được `--learn` vào cache (đã khử IP/hostname/
   CVE/KB/tên khách hàng) để dự án sau không tốn token nữa.
6. **Bàn giao chỉ khi `validate_va_enrichment.py` trả 0 FAIL.**

## Cấu trúc skill

```text
Skills/ncs-va-grouper/
├── SKILL.md
├── references/
│   ├── va_style_guide.md        # công thức đặt tên + văn phong 4 trường
│   └── intake_questions.md      # 4 câu hỏi native + fallback text
├── assets/
│   └── va_glossary_cache.json   # ~100 mục Việt hoá + alias sản phẩm
└── scripts/
    ├── _common.py               # schema cột, đọc workbook 1 lần, alias, template
    ├── extract_va_groups.py     # B1
    ├── apply_va_cache.py        # B2
    ├── apply_va_edits.py        # B4
    └── validate_va_enrichment.py# B5
```

Chạy mọi lệnh **từ thư mục skill**:

```powershell
cd Skills\ncs-va-grouper
```

`catalog/` là thư mục làm việc tạm (JSON trung gian) — **không commit**, dọn sau khi bàn giao.

`--system-dir` là thư mục **chứa các thư mục máy** (nơi `ncs.py parse` đổ ra), ví dụ
`projects/<DuAn>/work/xlsx` (hoặc legacy `outputs/<DuAn>/xlsx`). Script tự quét `*/*_VA.xlsx` bên trong.

> **Hợp đồng với toolkit:** `projects/<DuAn>/work/manifest.json` do `ncs.py parse` sinh.
> `apply_va_edits.py` tự bật `va_groups_vi = true` + thêm stage `va_enrich` vào manifest.

---

# Bước 1 — Trích xuất & gộp nhóm (0 token)

```powershell
python scripts/extract_va_groups.py --system-dir <system-dir> --out catalog/va_extracted.json
```

Script quét toàn bộ `*/*_VA.xlsx`, gộp trùng theo `MC-xx` trên mọi máy, và chỉ giữ phần tối thiểu
đủ để dịch: `raw_description`/`raw_solution` ≤ 350 ký tự, ≤ 3 plugin, ≤ 5 CVE, ≤ 12 host, ≤ 4 port,
cờ `is_eol` / `has_esm`, `cvss_max`, `severity`, `n_hosts`, `n_vulns`.

Đầu ra in ra:

```text
[OK] <n> file · <m> nhóm · catalog/va_extracted.json
     Khác/Specific: a/b · thiếu Ảnh hưởng: c · tên thô: d · nghi tách lẻ: e
```

Đọc thêm `counts` + `anomalies` + `split_suspect` trong JSON để quyết định bước 2.

**GATE 1** — `groups = 0` ⇒ dừng, báo người dùng chưa có `*_VA.xlsx` (chạy `parse_nessus.py` trước).
`product_khac` / `action_specific` > 0 ⇒ nêu rõ mã nào; đây là các nhóm sẽ phải xử lý tay ở B3.

---

# Bước 2 — Phỏng vấn ngắn (≤ 4 câu, UI native)

Theo [`references/intake_questions.md`](references/intake_questions.md). Tóm tắt bảng kết quả B1
(số nhóm, số máy, nhóm `Khác`/`Specific`, nhóm nghi tách lẻ) **trước khi hỏi**, rồi hỏi đúng 4 câu:
mức chi tiết, vùng mạng, giọng văn, gộp nhóm tách lẻ.

Lưu câu trả lời vào `catalog/intake.json`:

```json
{"detail_level": "technical", "zone": "DMZ", "report_tone": "tu-van",
 "merge_split_groups": true, "length": "2–4 câu"}
```

**GATE 2** — không có `catalog/intake.json` thì dùng mặc định `technical` / `merge_split_groups=true`
và ghi rõ "đang dùng mặc định" trong báo cáo cuối. Không chặn cứng.

---

# Bước 3 — Tra cache, tách phần cần LLM (0 token)

```powershell
python scripts/apply_va_cache.py --in catalog/va_extracted.json --profile catalog/intake.json `
  --cache assets/va_glossary_cache.json `
  --out-cached catalog/va_cached.json --out-todo catalog/todo_for_llm.json
```

Script khớp `product` (qua `product_aliases`) + `action` + biến thể (`sweet32`, `cert`, `hsts`,
`trace`, `listing`, `smbv1`, `anon`, `relay`, `eol`, `esm`), render template với số liệu động
(`{product} {n_hosts} {n_vulns} {kb} {usn}`), rồi in:

```text
[OK] 28 nhóm → 22 khớp cache (0 token, 78.6%) · 6 nhóm cần LLM → catalog/todo_for_llm.json
     Kích thước todo: 3,610 / 27,041 ký tự (≈ 902 token) — tiết kiệm 86.7% so với dữ liệu gốc.
```

**GATE 3** — `todo_for_llm.json` có `groups: []` ⇒ **in "ZERO-TOKEN" và nhảy thẳng B4**, không gọi LLM.

Nếu có nhóm cần xử lý: đọc **duy nhất** `catalog/todo_for_llm.json`, viết `catalog/va_enriched.json`
đúng `output_schema` trong file đó, theo `references/va_style_guide.md`:

```json
{"groups": [
  {"code": "MC-12", "title": "...", "description": "...", "impact": "...", "solutions": "...",
   "overrides": [{"plugin_id": "12345", "product": "Tên sản phẩm", "action": "Patch"}]}
]}
```

Quy tắc khi viết:

| Trường | Độ dài | Nội dung |
|---|---|---|
| `title` | ≤ 90 ký tự | `[Sản phẩm / Giao thức] – [Vấn đề kỹ thuật cốt lõi]` |
| `description` | 2–4 câu | Bản chất + điều kiện phát sinh, giữ thuật ngữ RCE/DoS/MITM/TLS/SMB Signing/EoL/CVE/KB |
| `impact` | 1–3 câu | Tác động thực tế tới hệ thống/dữ liệu, có xét vùng mạng |
| `solutions` | 1–3 ý | Hành động cụ thể; version/KB/USN **chỉ lấy từ dữ liệu nhóm**; `+esm` ⇒ nhắc Ubuntu Pro/ESM |

`overrides` chỉ điền khi plugin bị xếp sai sản phẩm/loại xử lý — đây là đề xuất cho
`Assets/config/ncs_config.json`, **không tự sửa config**.

**GATE 3b** — số `code` trong `va_enriched.json` phải bằng đúng danh sách `groups[].code` của todo.
Thiếu mã nào ⇒ B5 báo `Zero-Miss`, không được bỏ qua.

---

# Bước 4 — Ghi ngược Excel + sinh JSON cho Bước 2

```powershell
python scripts/apply_va_edits.py --system-dir <system-dir> `
  --cached catalog/va_cached.json --enriched catalog/va_enriched.json `
  --out-json <system-dir>/va_groups_vi.json `
  --overrides-out catalog/suggested_overrides.json --learn
```

Ghi đồng bộ vào **mọi** `<Hostname>-<IP>_VA.xlsx`:

| Sheet | Cột ghi | Nội dung |
|---|---|---|
| `Tổng hợp theo nhóm` | `D` | `Nguyên nhân gốc` |
| `Tổng hợp theo nhóm` | `O` | `Khuyến nghị khắc phục` |
| `Tổng hợp theo nhóm` | `V` | `Ảnh hưởng` |
| `Chi tiết lỗ hổng` | `C` | `Nguyên nhân gốc` |

Cơ chế an toàn: chụp `snapshot()` trước khi ghi (số công thức `R..U` sheet nhóm, `Z..AA`/`AC..AD` + cột phụ ẩn `AE..AO` sheet chi tiết, `F..K` sheet 1, số
dropdown, `protection`, trạng thái khoá ô, `_CVSS`), ghi ra `.tmp` rồi `os.replace`, mở lại đối
soát — lệch bất kỳ mục nào ⇒ **khôi phục bản gốc** và báo lỗi. `fullCalcOnLoad=True` luôn được bật.

`--learn` chỉ lưu nhóm do LLM sinh, đã qua bộ lọc: chứa CVE/KB/USN/IP/hostname/`xlsx`/tên khách
hàng ⇒ **bỏ qua**. `--dry-run` để xem trước.

File `va_groups_vi.json` lưu kèm `product` + `action` của từng `MC-xx`. Nhờ đó **chạy lại B1 trên
Excel đã Việt hoá vẫn khớp cache 100%** (không phụ thuộc nhãn `— Thiếu bản vá…` đã bị thay).

**GATE 4** — phải thấy `[OK] <n> file · <m> nhóm · …` và **không** có `[WARN] MC-xx: thiếu …`.
Có WARN ⇒ bổ sung `va_enriched.json` rồi chạy lại (idempotent).

> `va_groups_vi.json` là hợp đồng với Bước 2. `generate_report.py` tự nạp file này qua
> `pipeline.apply_va_groups_vi()` và **ghi đè** `title`/`description`/`impact`/`solutions`
> trong `ctx["groups"]`, nên DOCX luôn khớp Excel.

---

# Bước 5 — Kiểm định (bắt buộc)

```powershell
python scripts/validate_va_enrichment.py --system-dir <system-dir> `
  --catalog catalog/va_extracted.json
```

Sáu cổng:

1. **Zero-Miss** — mọi `MC-xx` trong Excel và trong `va_extracted.json` phải có trong `va_groups_vi.json`.
2. **Toàn vẹn Excel** — đủ sheet, `_CVSS` `visible` (khoá chỉ đọc), `fullCalcOnLoad`, 11+ dropdown, cột phụ ẩn,
   protection, công thức còn đủ, trạng thái khoá ô không đổi.
3. **Không còn tiếng Anh thô / placeholder** — chặn `[Ảnh hưởng tới máy chủ....]`, hậu tố
   `— Thiếu bản vá…`, `— Chỉnh cấu hình`, `— Lỗ hổng đặc thù`.
4. **Chống bịa** — CVE/KB/USN xuất hiện trong output phải tồn tại trong dữ liệu gốc của nhóm.
5. **Rò rỉ cache** — cache không được chứa IP nội bộ, hostname, placeholder lạ.
6. **Exit code** — 0 = PASS, 1 = FAIL.

**GATE 5** — chỉ bàn giao khi:

```text
KẾT LUẬN: PASS — 0 FAIL, sẵn sàng chạy generate_report.py.
```

FAIL ⇒ sửa `va_enriched.json` (hoặc cache nếu lỗi cache) rồi chạy lại B4 → B5. **Không sửa tay Excel.**

---

# Bước 6 — Chuyển sang sinh báo cáo

```powershell
cd ..\..
python ncs.py report <TenHeThong>
# không cần --nessus/--checklist/--master: ncs.py report tự đọc work/manifest.json
```

Phải thấy `[OK] nạp <n> nhóm tiếng Việt từ va_groups_vi.json`. Nếu số này = 0 ⇒ kiểm tra lại
vị trí file: `generate_report.py` tìm `va_groups_vi.json` ở `<system-dir>/` rồi `<system-dir>/xlsx/`.

---

# Tiết kiệm token — bảng đối chiếu

| Việc | Ai làm | Token |
|---|---|---|
| Đọc `*_VA.xlsx`, gộp `MC-xx`, cắt gọn | Python | 0 |
| Tra cache + render số liệu động | Python | 0 |
| Ghi Excel + kiểm tra toàn vẹn | Python | 0 |
| Kiểm định 6 cổng | Python | 0 |
| Chỉ nhóm chưa có cache / `Khác` / `Specific` | LLM | ~0.5–1k |

Đo thực tế trên bộ dữ liệu 16 nhóm: **14/16 khớp cache (87.5%)**, todo còn **2 nhóm**.

---

# Lỗi thường gặp

| Hiện tượng | Nguyên nhân | Xử lý |
|---|---|---|
| `[ERR] không thấy *_VA.xlsx` | Sai `--system-dir` (trỏ vào thư mục máy thay vì thư mục hệ thống) | Trỏ lên 1 cấp |
| `Permission denied` khi ghi | File đang mở trong Excel | Đóng file (hoặc đóng riêng workbook qua COM, **không kill EXCEL.EXE**) |
| `[WARN] MC-xx: thiếu impact` | Nhóm không có trong cache và không có trong `va_enriched.json` | Bổ sung rồi chạy lại B4 |
| `FAIL [4] … KB không có trong dữ liệu gốc` | Bịa KB hoặc sai tiền tố `KB` | Lấy đúng số KB từ `kb[]` của nhóm |
| `FAIL [3] … còn tiếng Anh thô` | Title giữ nguyên `— Thiếu bản vá…` | Viết lại theo style guide |
| `FAIL [2] … công thức` | File bị sửa bởi công cụ khác | Script đã tự khôi phục bản gốc; chạy lại từ file sạch |
| Số nhóm tiếng Việt = 0 khi sinh báo cáo | `va_groups_vi.json` sai vị trí | Đặt cạnh các thư mục máy |
