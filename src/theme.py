"""Hằng số dùng chung: bảng màu, nhãn, ngưỡng cắt ô Excel.

Các dict dưới đây là GIÁ TRỊ MẶC ĐỊNH và được `ncs.config.apply()` cập nhật
tại chỗ (in-place) từ Assets/config/ncs_config.json → mọi module import cùng
một object, không cần reload.
"""
from __future__ import annotations

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ---------------------------------------------------------------- màu NCS
NAVY = "FF1F3864"
NAVY_2 = "FF2E5496"
BANNER = "FFD9E2F3"
YELLOW = "FFFFF2CC"
AUTOFILL = "FFE8F4FD"      # xanh nhạt: giá trị do script tự phát hiện từ .nessus
BAND = "FFF7F9FC"
GRAY_TXT = "FF595959"
GRAY_AUTO = "FFF2F2F2"
WHITE = "FFFFFFFF"
BLACK = "FF000000"

THIN = Side(style="thin", color="FF808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---------------------------------------------------------------- mức độ
SEV_CRIT = "Nghiêm trọng"
SEV_HIGH = "Cao"
SEV_MED = "Trung bình"
SEV_LOW = "Thấp"
SEV_INFO = "Thông tin"

SEV_ORDER = {SEV_CRIT: 0, SEV_HIGH: 1, SEV_MED: 2, SEV_LOW: 3, SEV_INFO: 4}
SEV_RANK = {SEV_CRIT: 4, SEV_HIGH: 3, SEV_MED: 2, SEV_LOW: 1, SEV_INFO: 0}
SEV_INT = {4: SEV_CRIT, 3: SEV_HIGH, 2: SEV_MED, 1: SEV_LOW, 0: SEV_INFO}

SEV_FILL = {SEV_CRIT: "FFC00000", SEV_HIGH: "FFE26A0A",
            SEV_MED: "FFFFC000", SEV_LOW: "FF70AD47", SEV_INFO: "FF4472C4"}
SEV_FONT = {SEV_CRIT: WHITE, SEV_HIGH: WHITE,
            SEV_MED: BLACK, SEV_LOW: WHITE, SEV_INFO: WHITE}

# ---------------------------------------------------------------- kết quả audit
RESULT_RANK = {"FAILED": 5, "ERROR": 4, "CAUTION": 3, "WARNING": 2, "PASSED": 1, "N/A": 0}
RESULT_VI = {"FAILED": "Không đạt", "PASSED": "Đạt", "CAUTION": "Cảnh báo",
             "WARNING": "Cần kiểm tra thủ công", "ERROR": "Lỗi thực thi",
             "N/A": "Không áp dụng", "UNASSESSED": "Chưa đánh giá"}
RESULT_FILL = {"FAILED": ("FFFFC7CE", "FF9C0006"),
               "CAUTION": ("FFFFE699", "FF833C00"),
               "WARNING": ("FFFFEB9C", "FF9C6500"),
               "ERROR": ("FFF8CBAD", "FF833C00"),
               "PASSED": ("FFC6EFCE", "FF006100"),
               "N/A": ("FFF2F2F2", "FF595959"),
               "UNASSESSED": ("FFF2F2F2", "FF595959")}

# ---------------------------------------------------------------- ưu tiên
PRIO_LABEL = {SEV_CRIT: "P1 – Khẩn cấp", SEV_HIGH: "P2 – Cao",
              SEV_MED: "P3 – Trung bình", SEV_LOW: "P4 – Thấp",
              SEV_INFO: "Theo dõi"}
PRIO_FILL = {"P1": "C00000", "P2": "FFC000", "P3": "FFFF00", "P4": "92D050"}
# Màu chữ nhãn ưu tiên trên nền trắng (card MC-xx): đậm hơn màu nền để đọc được
PRIO_FONT = {"P1": "C00000", "P2": "E26A0A", "P3": "BF8F00", "P4": "548235"}
ROADMAP_STATUS = "☐ Chưa làm"
ROADMAP_STATUS_FONT = "7F7F7F"

# Token cho mọi trường thiếu dữ liệu — KHÔNG đoán, KHÔNG bịa.
# Excel: fill vàng · Word: w:highlight yellow.
MISSING_TMPL = "[Cần điền {label}]"
MISSING_MARK = MISSING_TMPL.split("{")[0]

# Mục "Ảnh hưởng" trong card MC-xx: người dùng nhập trong Excel.
# Chưa nhập → "placeholder" (in token) hoặc "blank" (để trống hoàn toàn).
IMPACT_PLACEHOLDER = MISSING_TMPL.format(label="Ảnh hưởng")
IMPACT_FALLBACK = "placeholder"


def need(label: str) -> str:
    """Token 'thiếu dữ liệu' + nhãn cụ thể (hiển thị vàng ở Excel/Word)."""
    return MISSING_TMPL.format(label=label)


def is_missing(value) -> bool:
    """True nếu ô trống hoặc đang là token thiếu dữ liệu."""
    s = str(value or "").strip()
    return not s or s.startswith(MISSING_MARK)


# Nhãn gốc Nessus (KHÔNG dịch) — dùng cho cột raw, để lần sau script tự detect/fill
SEV_EN = {4: "Critical", 3: "High", 2: "Medium", 1: "Low", 0: "Info"}
SEV_EN_REV = {v.upper(): k for k, v in SEV_EN.items()}

# ---------------------------------------------------------------- giới hạn Excel
MAX_CELL = 32000          # ngưỡng an toàn dưới 32.767
MAX_ROWS_ASSET = 103      # Master template: dữ liệu tài sản bắt đầu dòng 7 → 103
# Chiều cao dòng tối đa (~3 dòng chữ 9–10pt) — giữ bảng gọn, không cuộn sâu.
# Muốn xem toàn văn: click ô (Formula Bar) hoặc tự kéo giãn dòng đó.
ROW_CAP = 50


def sev_levels(include_info: bool = True) -> list[str]:
    """Nhãn mức độ theo thứ tự nặng → nhẹ, lấy từ config (`labels.severity`)."""
    keys = sorted(SEV_INT, reverse=True)
    if not include_info:
        keys = [k for k in keys if k > 0]
    return [SEV_INT[k] for k in keys]

# ---------------------------------------------------------------- style helper
FONT_NAME = "Times New Roman"


def F(sz=10, bold=False, color=BLACK, italic=False):
    return Font(name=FONT_NAME, size=sz, bold=bold, color=color, italic=italic)


def P(color):
    return PatternFill("solid", fgColor=color)


def P_CF(color: str) -> PatternFill:
    """Fill dành riêng cho Conditional Formatting (<dxf>) — Excel đọc `bgColor`."""
    return PatternFill(fill_type="solid", start_color=color, end_color=color, bgColor=color)


def AL(h="left", v="center", wrap=True):
    """Tham số thứ 3 của Alignment là text_rotation → luôn dùng keyword."""
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, text_rotation=0)


def clip(text, limit: int | None = None):
    """Giữ nguyên kiểu số/bool; chuỗi dài cắt kèm marker."""
    if text is None or isinstance(text, (int, float, bool)):
        return text
    limit = MAX_CELL if limit is None else limit
    s = text if isinstance(text, str) else str(text)
    if len(s) <= limit:
        return s
    return s[: limit - 40] + f" …[cắt bớt {len(s) - limit + 40} ký tự]"
