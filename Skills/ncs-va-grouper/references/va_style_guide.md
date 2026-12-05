# VA Style Guide — Quy chuẩn đặt tên & Việt hoá nội dung VA

Áp dụng cho 4 trường được ghi vào Excel và `va_groups_vi.json`:

| Trường JSON | Cột Excel | Ý nghĩa |
|---|---|---|
| `title` | `Nguyên nhân gốc` (E — sheet nhóm, C — sheet chi tiết) | Tên nhóm |
| `description` | `Mô tả` | Bản chất lỗ hổng |
| `impact` | `Ảnh hưởng` (Y) | Tác động thực tế |
| `solutions` | `Khuyến nghị khắc phục` (P) | Hành động sửa |

---

## 1. Công thức đặt tên nhóm (`title`)

```text
[Sản phẩm / Giao thức] – [Vấn đề kỹ thuật cốt lõi]
```

- Dấu nối: **en-dash `–`** (U+2013), hai bên có 1 dấu cách. Không dùng `—` (em-dash) của bản gốc,
  không dùng `-`.
- Độ dài **≤ 90 ký tự**.
- Vế trái: tên sản phẩm/giao thức **giữ nguyên tên riêng Latin** (`Windows Server`, `Ubuntu`,
  `OpenSSH`, `PHP`, `Apache Tomcat`, `TLS/SSL`, `SMB`). Không dịch thành "Hệ điều hành cửa sổ".
- Vế phải: **vấn đề cụ thể**, không lặp lại nhãn hành động của công cụ quét.
- Cấm dùng tiêu đề chung chung kiểu `X — Chỉnh cấu hình`, `X — Thiếu bản vá / phiên bản lỗi thời`,
  `X — Lỗ hổng đặc thù`, `X — Nâng cấp / Vá phiên bản`.

### 1.1. Năm ví dụ chuẩn (bắt buộc thuộc)

| Tên thô từ Nessus | Tên chuẩn |
|---|---|
| `TLS/SSL — Chỉnh cấu hình` | `Giao thức TLS/SSL – Hỗ trợ phiên bản cũ (TLS 1.0/1.1) và thuật toán mã hóa yếu` |
| `SMB — Chỉnh cấu hình` | `Dịch vụ SMB – Chưa bật ký xác thực gói tin (SMB Signing)` |
| `Microsoft Windows Server — Thiếu bản vá / phiên bản lỗi thời` | `Hệ điều hành Windows Server – Thiếu các bản vá bảo mật định kỳ` |
| `PHP — Thiếu bản vá / phiên bản lỗi thời` (có cờ EoL) | `PHP – Phiên bản đã hết vòng đời hỗ trợ (EoL) và tồn tại nhiều lỗ hổng` |
| `OpenSSH — Thiếu bản vá / phiên bản lỗi thời` | `OpenSSH – Phiên bản lỗi thời chứa nhiều lỗ hổng bảo mật` |

### 1.2. Biến thể theo ngữ cảnh

| Ngữ cảnh | Mẫu tên |
|---|---|
| Sản phẩm còn được hỗ trợ, chỉ chậm vá | `<SP> – Phiên bản lỗi thời chứa nhiều lỗ hổng bảo mật` |
| Sản phẩm đã EoL (`is_eol = true`) | `<SP> – Phiên bản đã hết vòng đời hỗ trợ (EoL) và tồn tại nhiều lỗ hổng` |
| Bản vá chỉ có qua ESM (`has_esm = true`) | `<SP> – Thiếu bản vá bảo mật (chỉ có qua Ubuntu Pro/ESM)` |
| Cấu hình sai, không phải vá | `<Giao thức> – <Tham số cụ thể chưa an toàn>` |
| Chứng chỉ | `Chứng chỉ TLS/SSL – Chứng chỉ tự ký, hết hạn hoặc không tin cậy` |

### 1.3. Cấm

- `Nhóm lỗ hổng …`, `Các lỗ hổng …` ở đầu tên.
- Dịch máy: "lỗ hổng bảo mật cao", "vá lỗi thời", "máy chủ bị ảnh hưởng".
- Nhồi CVE/KB vào `title` (đã có cột riêng).
- Tên > 90 ký tự hoặc chứa xuống dòng.

---

## 2. Mô tả (`description`) — 2–4 câu

Cấu trúc khuyến nghị:

1. **Hiện trạng kỹ thuật**: thành phần nào, đang ở trạng thái nào.
2. **Điều kiện phát sinh / khai thác**: cần gì để lỗ hổng có hiệu lực.
3. **Định lượng** (nếu có trong dữ liệu): số phát hiện, số máy, CVE tiêu biểu.

Giữ nguyên thuật ngữ quốc tế: `RCE`, `DoS`, `MITM`, `LPE`, `XSS`, `SSRF`, `TLS`, `SMB Signing`,
`EoL`, `CVE`, `KB`, `USN`, `ESM`, `NTLM`, `LDAP`.

Ví dụ:

> Phần mềm OpenSSH đang dùng phiên bản cũ hơn bản phát hành được nhà sản xuất hỗ trợ. Bộ quét ghi
> nhận 3 phát hiện trên 2 máy chủ, bao gồm các lỗ hổng đã được công bố có thể dẫn tới thực thi mã
> hoặc gây gián đoạn dịch vụ. Điều kiện khai thác phụ thuộc cấu hình dịch vụ và khả năng tiếp cận
> cổng 22/tcp từ vùng mạng tương ứng.

Cấm:
- Câu rỗng nghĩa: "Đây là một lỗ hổng bảo mật quan trọng cần được khắc phục."
- Dịch word-by-word từ `synopsis` của Nessus.
- Lặp lại nguyên `title`.
- Thêm CVE/KB/phiên bản không có trong `cves` / `kb` / `usn` / `raw_solution`.

---

## 3. Ảnh hưởng (`impact`) — 1–3 câu

Tập trung vào **hệ quả thực tế**, không mô tả lại lỗ hổng:

| Nhóm hệ quả | Cách diễn đạt |
|---|---|
| Bí mật | Lộ lọt thông tin xác thực, dữ liệu phiên, cấu hình nội bộ |
| Toàn vẹn | Chỉnh sửa dữ liệu, cài mã độc, chiếm quyền thực thi mã từ xa (RCE) |
| Sẵn sàng | Gián đoạn dịch vụ, treo tiến trình, từ chối dịch vụ (DoS) |
| Tuân thủ | Không đáp ứng yêu cầu hardening theo CIS/vendor baseline |

Có xét vùng mạng khi biết (`context.zone`):

- `DMZ` → "…có thể bị khai thác từ Internet, rủi ro cao nhất trong hệ thống."
- `LAN` → "…cần truy cập nội bộ trước, rủi ro leo thang đặc quyền sau khi có chỗ đứng."
- `MGMT` → "…ảnh hưởng trực tiếp mặt phẳng quản trị, có thể dẫn tới chiếm toàn bộ hạ tầng."

Cấm: `[Ảnh hưởng tới máy chủ....]`, "Ảnh hưởng nghiêm trọng đến hệ thống" (không nói gì),
"Kẻ tấn công có thể làm bất cứ điều gì".

---

## 4. Khuyến nghị khắc phục (`solutions`) — 1–3 ý

Viết theo **hành động cụ thể**, thứ tự thực hiện:

1. Nâng cấp lên phiên bản tối thiểu — **chỉ nêu số phiên bản nếu có trong `raw_solution`/`plugins`**.
2. Cài bản vá — nêu đúng KB/USN lấy từ `kb[]` / `usn[]`.
3. Cấu hình tham số — nêu đúng tên tham số (registry key, directive, CLI flag).
4. Biện pháp giảm thiểu tạm thời nếu chưa thể vá (chặn port, hạn chế nguồn truy cập).

Định dạng: các ý ngăn bằng `; `, không đánh số nhiều cấp, không xuống dòng trong ô.

Ví dụ:

> Cập nhật gói openssh-server lên bản vá mới nhất theo USN-9001-1; khởi động lại dịch vụ ssh sau
> khi cập nhật; hạn chế truy cập cổng 22/tcp chỉ từ dải IP quản trị.

### 4.1. Quy tắc đặc biệt

- `has_esm = true` hoặc bản vá có hậu tố `+esm` ⇒ **bắt buộc** nhắc: "Bản vá này chỉ có qua
  Ubuntu Pro/ESM — cần kích hoạt gói mở rộng trước khi cập nhật."
- `is_eol = true` ⇒ khuyến nghị **nâng cấp lên phiên bản còn được hỗ trợ**, không chỉ vá.
- Không có thông tin phiên bản ⇒ viết "lên phiên bản mới nhất còn được nhà sản xuất hỗ trợ",
  **không tự đặt số phiên bản**.
- Không đưa lệnh shell cụ thể nếu không chắc môi trường (khác biệt RHEL/Debian).

---

## 5. Chống bịa dữ liệu (validator sẽ chặn)

| Được phép xuất hiện | Nguồn hợp lệ |
|---|---|
| `CVE-YYYY-NNNN` | `cves[]` của nhóm |
| `KBxxxxxxx` | `kb[]` của nhóm (Excel lưu không có tiền tố `KB`) |
| `USN-xxxx-x` | `usn[]` hoặc `plugins[]` |
| Số phiên bản | `raw_solution`, `plugins[]`, `os[]` |
| Tên gói | `plugins[]`, `raw_solution` |

Ngoài các nguồn trên ⇒ **không viết**. Nếu cần nhắc mà không có dữ liệu, dùng câu trung tính
("phiên bản mới nhất còn được hỗ trợ").

---

## 6. Placeholder trong cache (0 token)

Cache dùng placeholder, Python render bằng số liệu thật của từng nhóm:

| Placeholder | Giá trị |
|---|---|
| `{product}` | Tên sản phẩm chuẩn hoá qua `product_aliases` |
| `{n_hosts}` | Số máy chủ có phát hiện |
| `{n_vulns}` | Số phát hiện |
| `{n_cve}` | Số CVE |
| `{ports}` | Danh sách port |
| `{cves}` | Tối đa 3 CVE đầu |
| `{kb}` | Danh sách KB (đã thêm tiền tố `KB`) |
| `{usn}` | Danh sách USN |
| `{zone}` | Vùng mạng từ intake |

Khối `[[...]]` chỉ được giữ khi **mọi** placeholder bên trong có giá trị; thiếu ⇒ cả khối bị bỏ.
Vì vậy có thể viết: `... trên {n_hosts} máy chủ[[, ảnh hưởng vùng {zone}]].`

---

## 7. Khoá cache

```text
<Sản phẩm chuẩn>||<Patch|Config|Specific>[||<variant>]
```

`variant` ∈ `sweet32`, `cert`, `hsts`, `trace`, `listing`, `smbv1`, `anon`, `relay`, `eol`, `esm`.

Thứ tự tra: variant cụ thể → `eol`/`esm` → bản base. Không khớp base ⇒ nhóm vào `todo_for_llm.json`.

Mỗi mục cache gồm `title_vi`, `description_vi`, `impact_vi`, `solution_vi`, `verified: true`.
**Cache tuyệt đối không chứa IP, hostname, CVE, KB, tên khách hàng** — chỉ khung tổng quát.
