---
name: "ncs-checklist-builder"
description: "Dựng Checklist đánh giá cấu hình an toàn (NCS) cho một dự án mới: đọc Master.xlsx để lấy danh mục tài sản, phỏng vấn 6 nhóm thông tin còn thiếu, bóc tiêu chí từ file .audit (CIS/TCVN), PDF CIS Benchmark và checklist cũ, rồi sinh Checklist_<DuAn>.xlsx khớp 100% schema để cắm thẳng vào ncs-report-toolkit (parse_nessus.py, generate_report.py, map_cis_checklist.py). Dùng khi bắt đầu dự án audit/VA mới, khi cần tạo/sinh chuẩn hoá file checklist từ CIS Benchmark hoặc TCVN 11930, hoặc khi checklist hiện tại bị lệch cột / toolkit đọc không ra."
---

# NCS Checklist Builder

Sinh `Checklist_<DuAn>.xlsx` **đúng schema, đúng nguồn, không bịa dữ liệu** để
`ncs-report-toolkit` đọc được ngay mà không cần sửa tay.

> **Vị trí lưu chuẩn:** `projects/<DuAn>/input/Checklist_<DuAn>.xlsx` (cùng chỗ với `*.nessus`,
> `Master.xlsx` và `project.json` của dự án; hoặc legacy `inputs/<DuAn>/`). `ncs.py parse <DuAn>`
> tự dò file này mà không cần truyền `--checklist`.

- Quy chuẩn cứng về file đầu ra: [`references/checklist_schema.md`](references/checklist_schema.md)
- Bộ câu hỏi phỏng vấn bắt buộc: [`references/intake_questions.md`](references/intake_questions.md)

## Nguyên tắc bất di bất dịch

1. **Đọc `Master.xlsx` trước, hỏi sau.** Thông tin đã có trong Master thì chỉ tóm tắt
   để người dùng xác nhận — không hỏi lại.
2. **Không đoán, không bịa.** Thiếu nguồn ⇒ để trống + tô `FFFFEB9C`. Tuyệt đối không
   tự chế `CIS ID`, `Mức độ rủi ro`, phiên bản benchmark, hay tên nhóm.
3. **Không nhảy cóc 5 bước.** Mỗi bước có cổng chặn (gate) — chưa qua cổng thì không đi tiếp.
4. **Bàn giao chỉ khi `validate_checklist.py` trả về 0 FAIL.**

## Cấu trúc skill

```text
skills/ncs-checklist-builder/
├── SKILL.md
├── references/
│   ├── checklist_schema.md        # hợp đồng 30 cột + 5 quy tắc cấm
│   └── intake_questions.md        # 6 nhóm A–F + cơ chế hỏi native của harness
├── assets/audits/                 # nguồn .audit đóng gói sẵn
│   ├── CIS_Windows/               # Win Server 2022 v5.1.0 (L1/L2/NG × DC/MS)
│   ├── CIS_Ubuntu/                # Ubuntu 18.04 / 20.04 / 24.04 (L1/L2 Server)
│   └── TCVN_11930/                # TCVN 11930:2017 (Win, Ubuntu, CentOS, Oracle)
└── scripts/
    ├── _common.py                 # schema, màu, regex, helper dùng chung
    ├── inspect_master.py          # B1
    ├── extract_audit.py           # B3
    ├── extract_cis_pdf.py         # B3
    ├── build_checklist_xlsx.py    # B4
    └── validate_checklist.py      # B5
```

Chạy mọi lệnh **từ thư mục skill** (`cd skills/ncs-checklist-builder`) để đường dẫn
`assets/`, `scripts/` và `../pdf_CIS/` đều đúng. Thư mục làm việc tạm: `catalog/`
(JSON trung gian), dọn sạch sau khi bàn giao.

> `assets/audits/` và `../pdf_CIS/` là nguồn **tham khảo cục bộ** (dung lượng lớn, không
> commit). Nếu máy khác không có, hỏi người dùng đường dẫn `.audit` / PDF CIS thật rồi
> truyền thẳng vào `--audit` / `extract_cis_pdf.py` — mọi tham số đường dẫn đều tự do.

---

# Bước 1 — Đọc & phân tích `Master.xlsx` (BẮT BUỘC CHẠY ĐẦU TIÊN)

```powershell
cd skills/ncs-checklist-builder
python scripts/inspect_master.py ../../Assets/Master.xlsx --json catalog/master_summary.json
```

Script đọc:

| Sheet | Lấy gì |
|---|---|
| `1. Thông tin khách hàng` | Khách hàng, hệ thống, tiêu chuẩn/benchmark đã khai báo, phạm vi, nhân sự, công cụ |
| `2. Danh mục tài sản` | Hostname, IP, Loại thiết bị, Hệ điều hành **& phiên bản**, Vai trò, Môi trường, Mức độ quan trọng, Vùng mạng/VLAN, Ảo hóa/Vật lý |

Đầu ra: danh sách tài sản đã gom nhóm + `targets` gợi ý (`suggested_sheet`), danh sách
`info_missing` (ô trống ở sheet 1) và `asset_gaps` (cột trống ở từng dòng tài sản).

**Từ kết quả này, tự chốt ma trận checklist cần dựng.** Ví dụ:

```text
2 × Windows Server 2016 Member  → Checklist_Win2016_MS   (CIS L1+L2)
1 × Windows Server 2022 DC      → Checklist_Win2022_DC   (CIS L1+L2)
3 × Ubuntu 24.04 Server         → Checklist_Ubuntu24     (CIS L1 Server)
```

Quy tắc gom nhóm: **cùng họ HĐH + cùng phiên bản + cùng vai trò** ⇒ cùng 1 sheet.
Khác vai trò DC/MS của Windows ⇒ **bắt buộc tách sheet** (CIS tách 2 bộ tiêu chí).

> **GATE 1.** Nếu không có `Master.xlsx`, hoặc sheet `2. Danh mục tài sản` không có dòng
> nào có IP (exit code 4) ⇒ **DỪNG**, yêu cầu người dùng cung cấp tối thiểu:
> danh sách máy + IP/hostname + hệ điều hành kèm phiên bản + vai trò. Không tự suy ra
> từ tên file, không tự thêm máy.

---

# Bước 2 — Phỏng vấn làm giàu ngữ cảnh (6 nhóm A–F)

Mở [`references/intake_questions.md`](references/intake_questions.md), hỏi **đủ 6 nhóm**,
**một lượt**, đánh số liên tục, bỏ qua câu đã có dữ liệu chắc chắn trong Master.

## 2.1. Dùng UI hỏi native của harness — KHÔNG đổ text dài

Người dùng chỉ nên **bấm chọn**. Trước khi hỏi, tự dò tool hỏi tương tác đang có:

| Mẫu tên tool | Harness tiêu biểu |
|---|---|
| `ask_question` | Antigravity, Gemini-family |
| `AskUserQuestion`, `ask_user` | Claude Code, các CLI tương thích |
| `request_user_input`, `elicit`, `prompt_user` | IDE/agent khác |
| Chế độ phỏng vấn/UI form riêng của IDE | dùng theo UI đó |

Quy tắc: **≤ 4 câu mỗi lượt**, **2–4 lựa chọn** mỗi câu, phương án khuyến nghị đặt
đầu và gắn nhãn `(Khuyến nghị)`, bật multi-select cho câu chọn nhiều (tài liệu nguồn,
hạ tầng tập trung, out-of-scope). Không tự thêm option `Khác` — UI tự thêm.

Chia **3 lượt** theo thứ tự trong `intake_questions.md` §0.3:

```text
Lượt 1 (chặn cứng): chuẩn (A1) · phiên bản (A2) · profile (A3) · vai trò DC/MS (C1)
Lượt 2 (nguồn & phạm vi): PDF/.audit/checklist cũ (B1–B3) · dịch vụ đặc thù (C2) · Manual (E2) · out-of-scope (E4)
Lượt 3 (chính sách & đầu ra): ngưỡng CS KH (D1) · hạ tầng tập trung (D2) · ngôn ngữ (E1) · gộp/tách file (F2)
```

Trước lượt 1, in **bảng tóm tắt Master** (khách hàng, hệ thống, tài sản, ô trống) để
người dùng thấy đã đọc gì — câu nào đã có dữ liệu chắc chắn thì **không** đưa vào tool.

Nếu harness **không** có tool hỏi (headless/CI/subagent read-only): dùng fallback text
1 khối duy nhất, đánh số, mỗi câu kèm `a) b) c)`, yêu cầu trả lời kiểu `1b 2a 3b`.
Không bịa tool không tồn tại.

Lưu mọi đáp án vào `catalog/intake.json`; câu bỏ trống ghi vào `_unanswered` và coi là
**thiếu nguồn** (ô trống + `FFFFEB9C`).

| Nhóm | Nội dung | Số câu |
|---|---|---|
| A | Tiêu chuẩn & Profile (CIS L1/L2/NG/BL, TCVN cấp độ 1–5, cross-map) | A1–A4 |
| B | Tài liệu đầu vào (PDF CIS, Excel Workbench, `.audit`, `.nessus`, checklist cũ) | B1–B5 |
| C | Vai trò máy & thành phần đặc thù (DC/MS, Server/Workstation, DB/Web/Container, legacy/EoL) | C1–C3 |
| D | Chính sách riêng của KH & hạ tầng (ngưỡng mật khẩu, SIEM/EDR/PAM/WSUS, DMZ/air-gap) | D1–D3 |
| E | Hình thức & ngôn ngữ (Việt/Anh/song ngữ, Automated+Manual, quy tắc chấm rủi ro, out-of-scope) | E1–E4 |
| F | Đầu ra & tích hợp (tên file, gộp 1 file nhiều sheet, `Policy_Key`/`Tech_Key`/`_CIS_Catalog`) | F1–F3 |

### Đáp án → tham số CLI

| Đáp án | Tham số |
|---|---|
| A1 chuẩn | `--standard` + chọn file `.audit` tương ứng |
| A2 phiên bản | `--version` (metadata) + tên file `.audit` |
| A3 profile | `--profile` + chọn bộ `.audit` L1/L2/NG |
| B1–B3 tài liệu | `--audit`, `--sections`, `--from-checklist`, `--merge-catalog` |
| C1 vai trò | `--role` + tên sheet (`_DC` / `_MS`) |
| D1 ngưỡng CS KH | `--customer-policy catalog/customer_policy.json` |
| D3 vùng mạng | `--scope` |
| E1 ngôn ngữ | `--set "Ngôn ngữ=..."` (ghi chú metadata) |
| E4 out-of-scope | `--exclude-group` |
| F1 tên file | `--out` |
| F2 gộp/tách | `--target` (tách) hoặc bỏ trống (gộp) |
Mẫu trình bày câu hỏi có trong `intake_questions.md` §“Mẫu trình bày khi hỏi”.

Câu trả lời "không có / không biết" ⇒ ghi vào `catalog/intake.json` là **thiếu nguồn**;
ô tương ứng trong checklist sẽ để trống + `FFFFEB9C`, và validator sẽ liệt kê lại để
auditor điền.

> **GATE 2.** Chưa chốt A1–A3 (chuẩn + phiên bản + profile) và C1 (vai trò từng máy)
> thì **không** được chạy Bước 3 — chọn sai profile/vai trò là sai toàn bộ bộ tiêu chí.

---

# Bước 3 — Trích xuất & tổng hợp dữ liệu

## 3.1. Bóc mục lục PDF CIS (để đặt tên nhóm + lấy tiêu chí Manual)

File `.audit` của CIS **chỉ có tiêu chí Automated**; muốn đủ `Manual` phải lấy từ PDF.

```powershell
python scripts/extract_cis_pdf.py "../pdf_CIS/CIS_Microsoft_Windows_Server_2022_Benchmark_v5.1.0 (1).pdf" `
    --toc --out catalog/sections_win2022.json
```

Kết quả: `sections` (mã mục → tiêu đề, dùng để gán `Nhóm`) và `items`
(Automated/Manual kèm số trang).

## 3.2. Bóc tiêu chí từ `.audit` → catalog

Nguồn mặc định đã đóng gói trong `assets/audits/`. Mỗi target = 1 sheet.

```powershell
# Windows Server 2022 Member Server, L1+L2, tên nhóm theo mục lục PDF
python scripts/extract_audit.py `
    --audit assets/audits/CIS_Windows/CIS_Microsoft_Windows_Server_2022_v5.1.0_L1_MS.audit `
    --audit assets/audits/CIS_Windows/CIS_Microsoft_Windows_Server_2022_v5.1.0_L2_MS.audit `
    --sheet Checklist_Win2022_MS --os "Windows Server 2022" --role MS --profile "L1+L2" `
    --sections catalog/sections_win2022.json `
    --out catalog/catalog.json

# Domain Controller — bộ DC riêng, thêm vào cùng catalog
python scripts/extract_audit.py `
    --audit assets/audits/CIS_Windows/CIS_Microsoft_Windows_Server_2022_v5.1.0_L1_DC.audit `
    --audit assets/audits/CIS_Windows/CIS_Microsoft_Windows_Server_2022_v5.1.0_L2_DC.audit `
    --sheet Checklist_Win2022_DC --os "Windows Server 2022" --role DC --profile "L1+L2" `
    --sections catalog/sections_win2022.json `
    --out catalog/catalog.json --merge

# TCVN 11930:2017 — học tên nhóm tiếng Việt + mức rủi ro từ checklist cũ
python scripts/extract_audit.py `
    --audit assets/audits/TCVN_11930/TCVN_11930_2017_Ubuntu_Server_v1.0.audit `
    --sheet Checklist_Ubuntu_TCVN --standard TCVN --os "Ubuntu Server" --role Server `
    --from-checklist ../../Assets/Checklist_Danh_gia_Goc.xlsx `
    --out catalog/catalog.json --merge
```

Script tự lọc preamble/UUID/block điều kiện, gộp trùng L1+L2 theo `CIS ID`, bỏ item
nhiễu, và **không dịch** `title_en` / `info` / `solution`.

- **CIS**: mã nguồn (`5.1.1`) vào cột `CIS ID`; `Mã kiểm tra` sinh tự động (`WIN-S1-001`).
- **TCVN/STIG**: mã nguồn (`LNX-AUTH-01`) vào cột `Mã kiểm tra` (giữ đúng mã bộ chuẩn);
  `CIS ID` để trống + tô `FFFFEB9C` vì chuẩn này không có CIS ID — không được bịa.
  `Cấp độ CIS` lấy `CAP-DO|<n>` → `Cấp độ n`; `Mức độ rủi ro` lấy `RUI-RO|<mức>`;
  `Tham chiếu` chuẩn hoá thành `TCVN 11930:2017 – 5.2.2.1 (Cấp độ 1)`.

## 3.3. Bù tiêu chí Manual từ PDF (khi cần đủ Automated + Manual)

```powershell
python scripts/extract_cis_pdf.py "../pdf_CIS/CIS_Ubuntu_Linux_24.04_LTS_Benchmark_v2.0.0 (1).pdf" `
    --items --manual-only --catalog-target `
    --sheet Checklist_Ubuntu24 --os "Ubuntu 24.04 LTS" --role Server `
    --out catalog/manual_ubuntu24.json
```

Sau đó truyền file này cho builder bằng `--merge-catalog` ở Bước 4: script gộp theo
`CIS ID` vào đúng sheet — dòng `.audit` đã có thì **giữ nguyên**, chỉ bù dòng thiếu
(và đánh dấu `Hình thức = Manual`).

## 3.4. Kế thừa checklist cũ

`--from-checklist` học **mã → tên nhóm** từ checklist cũ (`LNX-AUTH-01` →
`Xác thực & tài khoản`), nhờ đó checklist mới giữ đúng văn phong nhóm tiếng Việt
thay vì rơi về `Khác` hoặc tên mục lục tiếng Anh.

Với TCVN, `Cấp độ CIS` và `Mức độ rủi ro` lấy trực tiếp từ `CAP-DO|<n>` và
`RUI-RO|<mức>` trong `reference` của file `.audit` — không suy đoán.

> **GATE 3.** Catalog phải có **≥1 target**, mỗi target có `sheet`, `os_family` khác
> `OTHER`, và **0 tiêu chí thiếu `Nhóm`**. Nếu script cảnh báo `họ OTHER` ⇒ sửa tên
> sheet cho khớp từ khoá họ HĐH (xem `checklist_schema.md` §1.1) rồi chạy lại.

---

# Bước 4 — Sinh `Checklist_<DuAn>.xlsx`

```powershell
python scripts/build_checklist_xlsx.py `
    --catalog catalog/catalog.json `
    --merge-catalog catalog/manual_ubuntu24.json `
    --out ../../inputs/<DuAn>/Checklist_<DuAn>.xlsx `
    --master ../../Assets/Master.xlsx `
    --project "<Khách hàng> — <Hệ thống>" `
    --system "<Hệ thống thông tin>" `
    --standard "CIS Benchmark" `
    --version "CIS Microsoft Windows Server 2022 Benchmark v5.1.0" `
    --profile "Level 1 + Level 2 (L1+L2)" `
    --date 04/12/2026 --author "<Người lập>" `
    --set "Phạm vi đánh giá=<danh sách máy/thiết bị>" `
    --scope "LAN" `
    --customer-policy catalog/customer_policy.json
```

- `--set "Nhãn=Giá trị"` ghi đè bất kỳ trường nào ở `Thông tin chung`
  (12 nhãn: xem `_common.py::INFO_FIELDS`).
- `--target Checklist_Win2022_DC` chỉ build 1 sheet trong catalog nhiều target.
- `--scope "DMZ"` điền cột `Phạm vi` cho mọi dòng (lấy từ đáp án D3 / cột `Vùng mạng`).
- `--exclude-group "Cấu hình mạng"` loại bỏ nhóm out-of-scope (lặp lại được, lấy từ E4).
- `--customer-policy` là JSON `{"<tên thiết lập>": "<ngưỡng CS KH>"}` → điền vào cột
  `Giá trị theo CS KH`. Khoá được so khớp **tuyệt đối** với `Policy_Key` hoặc với tên
  thiết lập trong ngoặc kép của tiêu đề (`Ensure 'Maximum password age' is set to …`
  ⇔ khoá `maximum password age`), nên `minimum password length` **không** khớp nhầm
  `relax minimum password length limits`. Không khớp gì thì để trống, **không suy diễn**.
- `--master` tự lấy metadata từ sheet `1. Thông tin khách hàng` (không bắt buộc).

File sinh ra tuân thủ tuyệt đối [`references/checklist_schema.md`](references/checklist_schema.md):

- Sheet `Thông tin chung` (cột B = nhãn, C = giá trị).
- Các sheet `Checklist_*`, header **dòng 5**, dữ liệu từ **dòng 6**, **30 cột**
  (26 hiển thị + `Policy_Key`, `Tech_Key`, `Trạng thái Mapping` ẩn).
- Dropdown `Hình thức` ∈ {Automated, Manual}; `Mức độ rủi ro` ∈ {Nghiêm trọng, Cao,
  Trung bình, Thấp}; `Đánh giá` ∈ {Đạt, Không đạt, Đạt một phần, Không áp dụng}.
- Freeze `C6`, AutoFilter `A5:AD<last>`, A4 landscape, lặp dòng tiêu đề 1–5.
- Sheet `_CIS_Catalog` (header `CIS ID (gốc)` — **cố ý** khác `CIS ID` để toolkit không
  nhận nhầm thành sheet tiêu chí).

Bộ cột mở rộng lấy **nguyên văn từ nguồn**, không suy diễn:

| Cột | Nguồn |
|---|---|
| `Mô tả / Cơ sở` | khối `info` của `.audit` (bỏ câu "recommended state…") |
| `Tác động tiềm ẩn` | khối `Impact:` nằm trong `solution` |
| `Kết quả mong đợi` | `value_data` / `expect` đã bỏ neo regex |
| `Kiểu kiểm tra` | `type` của `.audit` → nhãn Việt (`PASSWORD_POLICY` → `Chính sách mật khẩu`) |
| `Căn cứ TCVN 11930:2017` | `TCVN-11930\|<điều>` |
| `Tham chiếu CIS` | `CIS <id> (<level>)` |
| `CIS Controls v8` | `CSCv8\|<số>` |
| `Tham chiếu chéo` | các khung khác trong `reference` (NIST 800-53, ISO 27001, CSF…) |
| `Phạm vi` | `--scope` hoặc cột `Vùng mạng` của Master |
| `Kết quả thực tế` / `Đánh giá` / `Bằng chứng` / `Ghi chú` | **để trắng** cho auditor — không tô vàng, không tính là thiếu nguồn |

> **GATE 4.** Script phải in ra đủ số sheet/số tiêu chí và **không** có cảnh báo
> `họ OTHER` hay `không có Nhóm`. Nếu có ⇒ quay lại Bước 3.

---

# Bước 5 — Kiểm định trước khi bàn giao

```powershell
python scripts/validate_checklist.py ../../inputs/<DuAn>/Checklist_<DuAn>.xlsx `
    --toolkit ../.. `
    --json ../../inputs/<DuAn>/validate_report.json
```

`--toolkit ../..` trỏ về gốc `ncs-report-toolkit` để validator **import thật**
`src/checklist.py` và xác nhận toolkit đọc được file (số họ HĐH, số nhóm, số mã, và
`_CIS_Catalog` không bị nhận nhầm).

Validator chặn:

| Nhóm | Nội dung |
|---|---|
| C1 | Merge ô trong vùng dữ liệu |
| C2 | `Nhóm` rỗng / sai chính tả / biến thể Unicode |
| C3 | Trùng `Mã kiểm tra` trong cùng sheet |
| C4 | Ô `CIS ID` / `Mức độ rủi ro` rỗng mà **không** tô `FFFFEB9C` |
| C5 | Placeholder cấm: `N/A`, `...`, `—`, `-`, `unknown` |
| + | `Mã kiểm tra` sai `CODE_RE`, `Hình thức`/`Mức độ rủi ro` ngoài danh mục, sheet rơi vào họ `OTHER`, thiếu dropdown, `Policy_Key`/`Tech_Key` rỗng, thiếu trường `Thông tin chung` |

Mã thoát: `0` = PASS (0 FAIL), `1` = có FAIL, `2` = không đọc được file.

> **GATE 5 (cổng bàn giao).** Chỉ bàn giao khi **0 FAIL**.
> WARN được phép, nhưng phải nêu rõ trong báo cáo bàn giao (ví dụ thiếu
> `Hệ thống thông tin` / `Phạm vi đánh giá` khi người dùng chưa cung cấp).

## Báo cáo bàn giao (mẫu)

```text
Checklist_<DuAn>.xlsx — PASS (0 FAIL, n WARN)
  · <k> sheet: Checklist_Win2022_DC (359), Checklist_Ubuntu24 (329), …
  · Tổng <N> tiêu chí — Automated <a> / Manual <m>
  · <x> ô để trống + tô vàng chờ auditor xác nhận:
      - Mức độ rủi ro: <x1> dòng
      - CIS ID: <x2> dòng
      - Giá trị theo CS KH: <x3> dòng
  · Toolkit đọc được: họ WIN <n1> tiêu chí / LNX <n2> tiêu chí, _CIS_Catalog không bị nhận nhầm
```

---

## Xử lý sự cố

| Hiện tượng | Nguyên nhân | Cách sửa |
|---|---|---|
| `inspect_master.py` exit 1/4 | Master trống hoặc không có dòng nào có IP | Bổ sung danh mục tài sản, không tự bịa |
| `extract_audit.py` cảnh báo `họ OTHER` | Tên sheet không chứa từ khoá họ HĐH | Đổi tên theo `checklist_schema.md` §1.1 |
| `extract_audit.py` ra 0 tiêu chí | Sai file `.audit` / file rỗng | Kiểm tra `--audit` trỏ đúng file, xem `stats.skipped` |
| Nhóm bị đặt tên `Khác` | Thiếu `--sections` hoặc `--from-checklist` | Bóc PDF `--toc` rồi truyền `--sections` |
| `extract_cis_pdf.py` ra 0 mục | PDF scan ảnh (không có text layer) | Cần OCR trước; hoặc dùng `--items` |
| Toolkit báo thiếu tiêu chí | Sheet rơi họ `OTHER`, hoặc `Mã kiểm tra` sai regex | Chạy `validate_checklist.py` để chỉ đúng dòng |
| `build` báo `không có target nào khớp --target` | Sai tên sheet ở `--target` | Dùng đúng tên trong `catalog.json` |
| `Errno 13` khi ghi `.xlsx` | File đang mở trong Excel | Đóng đúng workbook đó (không kill `EXCEL.EXE`) rồi chạy lại |

## Không được làm

- Không sửa tay file `.xlsx` sau khi build rồi bỏ qua Bước 5.
- Không đổi tên 30 header, không chèn dòng nhóm vào giữa vùng dữ liệu, không merge ô
  trong vùng dữ liệu — toolkit sẽ lệch cột hoặc bỏ qua dòng.
- Không điền `N/A` / `...` / `—` vào ô thiếu; để trống + `FFFFEB9C`.
- Không đổi tên trường `Phiên bản chuẩn` (là khoá cache của `map_cis_checklist.py --learn`).
- Không để lại `catalog/`, `scratch/`, `__pycache__/` trong thư mục skill sau khi xong.
- Không đổ một khối text câu hỏi dài khi harness đã có tool hỏi native — người dùng
  phải bấm chọn, không phải gõ.
