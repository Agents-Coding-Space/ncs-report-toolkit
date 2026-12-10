---
name: va-audit-conclusion
description: Write clear, scannable executive conclusions (Ket luan chung) for Vulnerability Assessment (VA) and Configuration Audit (TCVN 11930:2017) reports in Vietnamese. Use whenever the user asks to write, rewrite, summarize, or generate a conclusion, executive summary, or Ket_luan_chung .txt/.md file for a VA/Audit system assessment.
---

# va-audit-conclusion

Format VA and Configuration Audit conclusions into a clean, three-part executive structure so both leadership and technical teams can grasp risk posture and next steps in seconds without wading through dense, parenthetical walls of text.

## When to Use

- Writing a `Ket_luan_chung_*.txt` or executive summary after completing VA and Audit analysis for a system.
- Rewriting a dense, paragraph-heavy VA/Audit conclusion into a clearer, scannable format.
- Summarizing Nessus/Master/Checklist findings across multiple hosts for client reporting.

## Steps

1. **Open with a clear title**

   Use a single uppercase header naming the system, for example:
   `KET LUAN CHUNG - HE THONG X (<TEN HE THONG>)` (written in proper Vietnamese with diacritics, using `-` as separator).

2. **Section 1: Đánh giá tổng quan**

   State the assessment scope (standard such as TCVN 11930:2017, number of hosts, OS types, IP range) and overall risk posture in one short sentence, followed by two separate bullets so VA and Audit metrics never collide:

   - **Rà quét lỗ hổng (VA):** State total vulnerability groups, highest CVSS score, raw findings breakdown (Nghiêm trọng, Cao, Trung bình, Thấp), and host-level report severity counts.
   - **Đánh giá cấu hình (Audit):** State overall compliance posture and exact aggregate counts (Không đạt, Đạt, Cảnh báo, and Lỗi thực thi / Không áp dụng if present).

3. **Section 2: Các rủi ro trọng tâm**

   Group the key findings into 3 to 5 thematic bullets rather than listing everything in one run-on sentence. Typical groupings:

   - **Hệ điều hành hết hỗ trợ (EoL):** Count and name EoL/SEoL OSes (e.g., CentOS 8, Ubuntu 18.04, Windows Server 2012 R2).
   - **Lỗ hổng RCE / nghiêm trọng trên ứng dụng & nền tảng:** List affected software/services with hostnames or counts.
   - **Kiểm soát mạng & mã độc:** Note disabled firewalls (UFW/Windows Firewall), missing/stopped AV/EDR agents, or unauthenticated exposed services (e.g., Redis without password).
   - **Quản trị tài khoản, xác thực & nhật ký:** Highlight critical identity/logging gaps (duplicate UID=0, missing SSH MFA, short logrotate retention, auditd/WMI errors).

4. **Section 3: Đề xuất xử lý theo thứ tự ưu tiên**

   Present 3 to 4 numbered, time-phased action items so teams know what to fix first:

   1. **Khẩn cấp (Xử lý ngay):** Patch critical RCE/exposed services, secure unauthenticated databases, and remove dangerous accounts (e.g., duplicate UID=0).
   2. **Ngắn hạn (1-2 tuần):** Enable host firewalls, restrict management/database ports, and deploy or restart missing AV/EDR agents.
   3. **Trung hạn (Theo lộ trình):** Upgrade EoL operating systems and unsupported runtimes/databases, and apply remaining OS/software patches.
   4. **Chuẩn hóa & Kiểm tra lại:** Disable weak SSH/TLS/SMB protocols, extend log retention (e.g., logrotate >= 3 months + SIEM forwarding), enforce MFA, fix WMI/auditd collection issues, and retest.

## Gotchas

- **Avoid nested parentheses:** Never pack raw counts, report counts, hostnames, and sub-clauses into a single parenthetical chain. Split them into clean bullets.
- **Keep every number grounded:** Only cite exact host counts, IPs, CVSS scores, VA breakdowns, and Audit totals verified from the Master and Audit workbooks.
- **Preserve plain-text readability:** When outputting `.txt` deliverables, use simple numbered headings (`1.`, `2.`, `3.`) and hyphens (`-`) without Markdown syntax like `**bold**` or `#` headings so the text reads cleanly in Notepad and any editor.
