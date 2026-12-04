"""Hằng số dùng chung: bảng màu, font, ngưỡng cắt ô Excel."""
from __future__ import annotations

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ---------------------------------------------------------------- màu NCS
NAVY = "FF1F3864"
NAVY_2 = "FF2E5496"
BANNER = "FFD9E2F3"
YELLOW = "FFFFF2CC"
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
RESULT_RANK = {"FAILED": 4, "ERROR": 3, "WARNING": 2, "PASSED": 1, "N/A": 0}
RESULT_VI = {"FAILED": "Không đạt", "PASSED": "Đạt",
             "WARNING": "Cần kiểm tra thủ công", "ERROR": "Lỗi thực thi",
             "N/A": "Không áp dụng"}
RESULT_FILL = {"FAILED": ("FFFFC7CE", "FF9C0006"),
               "WARNING": ("FFFFEB9C", "FF9C6500"),
               "ERROR": ("FFF8CBAD", "FF833C00"),
               "PASSED": ("FFC6EFCE", "FF006100"),
               "N/A": ("FFF2F2F2", "FF595959")}

# ---------------------------------------------------------------- giới hạn Excel
MAX_CELL = 32000          # ngưỡng an toàn dưới 32.767
MAX_ROWS_ASSET = 103      # Master template: dữ liệu tài sản bắt đầu dòng 7 → 103

# ---------------------------------------------------------------- style helper
FONT_NAME = "Times New Roman"


def F(sz=10, bold=False, color=BLACK, italic=False):
    return Font(name=FONT_NAME, size=sz, bold=bold, color=color, italic=italic)


def P(color):
    return PatternFill("solid", fgColor=color)


def AL(h="left", v="center", wrap=True):
    """Tham số thứ 3 của Alignment là text_rotation → luôn dùng keyword."""
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, text_rotation=0)


def clip(text, limit: int = MAX_CELL):
    """Giữ nguyên kiểu số/bool; chuỗi dài cắt kèm marker."""
    if text is None or isinstance(text, (int, float, bool)):
        return text
    s = text if isinstance(text, str) else str(text)
    if len(s) <= limit:
        return s
    return s[: limit - 40] + f" …[cắt bớt {len(s) - limit + 40} ký tự]"
