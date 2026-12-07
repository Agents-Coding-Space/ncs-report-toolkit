"""Sinh sheet ẩn `_CVSS` + toàn bộ công thức Excel thuần cho điểm/mức/ưu tiên.

Vì sao dùng công thức thay vì ghi giá trị tĩnh:
  · Người dùng đổi dropdown metric ngay trong Excel → điểm/mức/ưu tiên tự nhảy,
    không cần chạy lại script nào.
  · Không dùng VBA/macro (file vẫn là .xlsx, mở được bằng LibreOffice/Sheets).

Sai số dấu phẩy động: bọc `ROUND(x,5)` trước `ROUNDUP(...,1)` để khớp tuyệt đối
với `math.ceil(x*10)/10` của Python (đã đối soát 85/85 dòng).

Phạm vi công thức (`last_row`) do nơi gọi truyền vào = số dòng dữ liệu thật,
KHÔNG dùng hằng số cứng → hệ thống lớn không bị bỏ sót dòng.
"""
from __future__ import annotations

from . import cvss, risk, theme, xlsx_util

SHEET = "_CVSS"

# --- bảng tra hệ số -------------------------------------------------------
KEY_COL, VAL_COL = "A", "B"
KEY_FIRST = 4
WEIGHTS = [
    ("AV:N", 0.85), ("AV:A", 0.62), ("AV:L", 0.55), ("AV:P", 0.20),
    ("AC:L", 0.77), ("AC:H", 0.44),
    ("PRU:N", 0.85), ("PRU:L", 0.62), ("PRU:H", 0.27),
    ("PRC:N", 0.85), ("PRC:L", 0.68), ("PRC:H", 0.50),
    ("UI:N", 0.85), ("UI:R", 0.62),
    ("CIA:H", 0.56), ("CIA:L", 0.22), ("CIA:N", 0.0),
]
KEY_LAST = KEY_FIRST + len(WEIGHTS) - 1          # 20

# --- ngưỡng mức độ --------------------------------------------------------
TH_COL, GRADE_COL = "D", "E"
TH_FIRST = 4                                     # 9.0 / 7.0 / 4.0 / 0
TH_LAST = 7

# --- danh sách Exposure (dropdown) ---------------------------------------
EXP_HDR_ROW = 9
EXP_FIRST = 10
EXPOSURES = ["Cao", "Trung bình", "Thấp"]
EXP_LAST = EXP_FIRST + len(EXPOSURES) - 1        # 12

# --- ma trận Mức CVSS × Exposure ----------------------------------------
MTX_CORNER = "G16"
MTX_FIRST = 17
MTX_GRADES = [theme.SEV_CRIT, theme.SEV_HIGH, theme.SEV_MED, theme.SEV_LOW, theme.SEV_INFO]
MTX_LAST = MTX_FIRST + len(MTX_GRADES) - 1       # 21

# --- ánh xạ ưu tiên -------------------------------------------------------
PRIO_HDR = "L16"
PRIO_FIRST = 17
PRIO_LAST = PRIO_FIRST + len(MTX_GRADES) - 1     # 21

DET = "'Chi tiết lỗ hổng'"
GRP = "'Tổng hợp theo nhóm'"
HDR_ROW = 6


def _style_box(ws, top: int, bottom: int, left: int, right: int,
               hdr_rows: tuple[int, ...] = ()) -> None:
    """Định dạng bảng tra cứu cũ (header navy, viền mỏng, giữ nguyên tọa độ)."""
    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            cell = ws.cell(r, c)
            cell.border = theme.BORDER
            if r in hdr_rows:
                cell.font = theme.F(10, True, theme.WHITE)
                cell.fill = theme.P(theme.NAVY)
                cell.alignment = theme.AL("center", "center")
            else:
                cell.font = theme.F(10)
                cell.alignment = theme.AL("center", "center")


def _paint_sev(cell, sev: str) -> None:
    if sev in theme.SEV_FILL:
        cell.fill = theme.P(theme.SEV_FILL[sev])
        cell.font = theme.F(10, True, theme.SEV_FONT[sev])


_GUIDE_ROWS = (
    ("AV", "Attack Vector\n(Đường tấn công)", "N (Network)",
     "Khai thác qua mạng (dịch vụ đang mở cổng ra mạng)."),
    ("AV", "Attack Vector\n(Đường tấn công)", "A (Adjacent)",
     "Chỉ khai thác được trong cùng mạng nội bộ/VLAN (ví dụ: ARP, Bluetooth, multicast)."),
    ("AV", "Attack Vector\n(Đường tấn công)", "L (Local)",
     "Phải đăng nhập trực tiếp vào máy chủ (SSH/console) mới khai thác được."),
    ("AV", "Attack Vector\n(Đường tấn công)", "P (Physical)",
     "Phải chạm tay vật lý vào phần cứng."),
    ("AC", "Attack Complexity\n(Độ phức tạp khai thác)", "L (Low)",
     "Khai thác trực diện, ổn định, không cần điều kiện đặc biệt."),
    ("AC", "Attack Complexity\n(Độ phức tạp khai thác)", "H (High)",
     "Cần điều kiện ngặt nghèo (race condition, cấu hình đặc thù, tấn công MITM trước…)."),
    ("PR", "Privileges Required\n(Quyền tối thiểu cần có)", "N (None)",
     "Không cần tài khoản/mật khẩu (khai thác trước xác thực)."),
    ("PR", "Privileges Required\n(Quyền tối thiểu cần có)", "L (Low)",
     "Cần tài khoản người dùng thường (user bình thường/guest)."),
    ("PR", "Privileges Required\n(Quyền tối thiểu cần có)", "H (High)",
     "Phải có sẵn quyền quản trị (root / Administrator / sa)."),
    ("UI", "User Interaction\n(Tương tác người dùng)", "N (None)",
     "Tự động khai thác không cần nạn nhân làm gì."),
    ("UI", "User Interaction\n(Tương tác người dùng)", "R (Required)",
     "Cần người dùng bấm link, mở file độc hại…"),
    ("S", "Scope\n(Phạm vi ảnh hưởng)", "U (Unchanged)",
     "Chỉ ảnh hưởng trong phạm vi phần mềm/dịch vụ bị lỗi."),
    ("S", "Scope\n(Phạm vi ảnh hưởng)", "C (Changed)",
     "Lỗi ở dịch vụ này nhưng chiếm/ảnh hưởng sang thành phần khác (ví dụ: thoát khỏi container, lỗi hypervisor, XSS chiếm quyền trên trình duyệt nạn nhân)."),
    ("C / I / A", "Confidentiality / Integrity / Availability\n(Bảo mật / Toàn vẹn / Sẵn sàng)", "H (High)",
     "Mất hoàn toàn (đọc hết DB, sửa/xóa toàn bộ file, sập hoàn toàn dịch vụ)."),
    ("C / I / A", "Confidentiality / Integrity / Availability\n(Bảo mật / Toàn vẹn / Sẵn sàng)", "L (Low)",
     "Mất một phần không kiểm soát được."),
    ("C / I / A", "Confidentiality / Integrity / Availability\n(Bảo mật / Toàn vẹn / Sẵn sàng)", "N (None)",
     "Không ảnh hưởng."),
)


def write_sheet(ws) -> None:
    """Ghi bảng tra CVSS v3.1 (A1:M21 cố định) + hướng dẫn Vector tiếng Việt (từ dòng 24)."""
    widths = {"A": 12, "B": 10, "C": 4, "D": 15, "E": 15, "F": 4,
              "G": 20, "H": 14, "I": 14, "J": 14, "K": 4, "L": 15, "M": 16}
    xlsx_util.set_widths(ws, widths)

    ws.merge_cells("A1:M1")
    ws["A1"] = f"BẢNG TRA & HƯỚNG DẪN ĐÁNH GIÁ CVSS v{cvss.VERSION} (CHỈ ĐỌC — KHÔNG SỬA)"
    ws["A1"].font = theme.F(12, True, theme.WHITE)
    ws["A1"].fill = theme.P(theme.NAVY)
    ws["A1"].alignment = theme.AL("center", "center")
    ws.row_dimensions[1].height = 28

    ws[f"{KEY_COL}3"] = "Khóa metric"
    ws[f"{VAL_COL}3"] = "Hệ số"
    for i, (k, v) in enumerate(WEIGHTS):
        ws[f"{KEY_COL}{KEY_FIRST + i}"] = k
        ws[f"{VAL_COL}{KEY_FIRST + i}"] = v
    _style_box(ws, 3, KEY_LAST, 1, 2, hdr_rows=(3,))

    ws[f"{TH_COL}3"] = "Ngưỡng điểm"
    ws[f"{GRADE_COL}3"] = "Mức độ"
    th = risk.CVSS_TH
    rows = [(th.get("critical", 9.0), theme.SEV_CRIT),
            (th.get("high", 7.0), theme.SEV_HIGH),
            (th.get("medium", 4.0), theme.SEV_MED),
            (0, theme.SEV_LOW)]
    for i, (score, label) in enumerate(rows):
        ws[f"{TH_COL}{TH_FIRST + i}"] = score
        ws[f"{GRADE_COL}{TH_FIRST + i}"] = label
    _style_box(ws, 3, TH_LAST, 4, 5, hdr_rows=(3,))
    for i, (_, label) in enumerate(rows):
        _paint_sev(ws.cell(TH_FIRST + i, 5), label)

    ws[f"{TH_COL}{EXP_HDR_ROW}"] = "Exposure"
    for i, exp in enumerate(EXPOSURES):
        ws[f"{TH_COL}{EXP_FIRST + i}"] = exp
    _style_box(ws, EXP_HDR_ROW, EXP_LAST, 4, 4, hdr_rows=(EXP_HDR_ROW,))

    ws[MTX_CORNER] = "Mức CVSS \\ Exposure"
    for j, exp in enumerate(EXPOSURES):
        ws.cell(MTX_FIRST - 1, 8 + j, exp)
    for i, grade in enumerate(MTX_GRADES):
        ws.cell(MTX_FIRST + i, 7, grade)
        row = risk.RISK_MATRIX.get(grade, {})
        for j, exp in enumerate(EXPOSURES):
            ws.cell(MTX_FIRST + i, 8 + j, row.get(exp, grade))
    _style_box(ws, MTX_FIRST - 1, MTX_LAST, 7, 10, hdr_rows=(MTX_FIRST - 1,))
    for i, grade in enumerate(MTX_GRADES):
        _paint_sev(ws.cell(MTX_FIRST + i, 7), grade)
        for j in range(len(EXPOSURES)):
            val = str(ws.cell(MTX_FIRST + i, 8 + j).value or "")
            _paint_sev(ws.cell(MTX_FIRST + i, 8 + j), val)

    ws[PRIO_HDR] = "Mức độ"
    ws["M16"] = "Ưu tiên"
    for i, grade in enumerate(MTX_GRADES):
        ws.cell(PRIO_FIRST + i, 12, grade)
        ws.cell(PRIO_FIRST + i, 13, risk.PRIO.get(grade, ""))
    _style_box(ws, PRIO_FIRST - 1, PRIO_LAST, 12, 13, hdr_rows=(PRIO_FIRST - 1,))
    for i, grade in enumerate(MTX_GRADES):
        _paint_sev(ws.cell(PRIO_FIRST + i, 12), grade)

    # --- Bảng hướng dẫn đánh giá Vector CVSS v3.1 (dòng 24 trở đi) -----------
    ws.merge_cells("A24:M24")
    ws["A24"] = f"HƯỚNG DẪN ĐÁNH GIÁ LẠI VECTOR CVSS v{cvss.VERSION} THEO MÔI TRƯỜNG THỰC TẾ"
    ws["A24"].font = theme.F(11, True, theme.NAVY)
    ws["A24"].fill = theme.P(theme.BANNER)
    ws["A24"].alignment = theme.AL("left", "center")
    ws.row_dimensions[24].height = 24

    ws.merge_cells("A25:M25")
    ws["A25"] = ("Nếu giữ nguyên điểm của máy quét (như Nessus) thì giữ nguyên các giá trị ở cột V–AC; "
                 "chỉ sửa khi thực tế triển khai làm thay đổi điều kiện tấn công.")
    ws["A25"].font = theme.F(9, False, theme.GRAY_TXT, italic=True)
    ws["A25"].alignment = theme.AL("left", "center")
    ws.row_dimensions[25].height = 20

    spans = ((1, 2, "Nhóm chỉ số"), (3, 5, "Chỉ số"), (6, 7, "Giá trị"),
             (8, 13, "Ý nghĩa & Cách chọn theo môi trường thực tế"))
    for c1, c2, title in spans:
        ws.merge_cells(start_row=26, start_column=c1, end_row=26, end_column=c2)
        for col in range(c1, c2 + 1):
            cell = ws.cell(26, col)
            cell.border = theme.BORDER
            cell.fill = theme.P(theme.NAVY)
        head = ws.cell(26, c1, title)
        head.font = theme.F(10, True, theme.WHITE)
        head.alignment = theme.AL("center", "center")
    ws.row_dimensions[26].height = 26

    for idx, (grp, metric, val, desc) in enumerate(_GUIDE_ROWS):
        r = 27 + idx
        vals_row = ((1, 2, grp, True, "center"),
                    (3, 5, metric, False, "left"),
                    (6, 7, val, True, "center"),
                    (8, 13, desc, False, "left"))
        for c1, c2, text, is_bold, halign in vals_row:
            ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            for col in range(c1, c2 + 1):
                cell = ws.cell(r, col)
                cell.border = theme.BORDER
                if idx % 2 == 1:
                    cell.fill = theme.P(theme.BAND)
            c_main = ws.cell(r, c1, text)
            c_main.font = theme.F(9, is_bold)
            c_main.alignment = theme.AL(halign, "center")
        xlsx_util.fit_height(ws, r, widths, size=9, min_h=20.0, pad=6.0)

    ws.sheet_state = "visible"
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    ws.protection.sheet = True


# ---------------------------------------------------------------- công thức
def _key_range() -> str:
    return f"{SHEET}!${KEY_COL}${KEY_FIRST}:${VAL_COL}${KEY_LAST}"


def _impact_expr(isc: str, r: int) -> str:
    """Công thức Impact cho CẢ 2 phiên bản — chọn theo tiền tố vector ở cột M.

    Khớp đúng `cvss.version_of()`: có `CVSS:3.0` → v3.0; có `CVSS:3.1` → v3.1;
    còn lại (kể cả cột M trống/không có vector) → `cvss.VERSION` đang cấu hình.
    """
    v30 = f"7.52*({isc}-0.029)-3.25*({isc}-0.02)^15"
    v31 = f"7.52*({isc}-0.029)-3.25*({isc}*0.9731-0.02)^13"
    default = v30 if cvss.VERSION == "3.0" else v31
    return (f'IF(ISNUMBER(SEARCH("CVSS:3.0",$M{r})),{v30},'
            f'IF(ISNUMBER(SEARCH("CVSS:3.1",$M{r})),{v31},{default}))')


def detail_formulas(row: int) -> dict[int, str]:
    """Cột 30..46 của sheet 'Chi tiết lỗ hổng' (AD..AT) cho dòng `row`."""
    r = row
    av, ac, pr, ui, s = f"$V{r}", f"$W{r}", f"$X{r}", f"$Y{r}", f"$Z{r}"
    c, i_, a = f"$AA{r}", f"$AB{r}", f"$AC{r}"
    kr = _key_range()
    w_av, w_ac, w_pr, w_ui = f"AJ{r}", f"AK{r}", f"AL{r}", f"AM{r}"
    isc, imp, exp_, base, score = f"AN{r}", f"AO{r}", f"AP{r}", f"AQ{r}", f"AR{r}"

    return {
        36: f'=IFERROR(VLOOKUP("AV:"&{av},{kr},2,FALSE),0)',
        37: f'=IFERROR(VLOOKUP("AC:"&{ac},{kr},2,FALSE),0)',
        38: (f'=IFERROR(VLOOKUP(IF({s}="C","PRC:","PRU:")&{pr},{kr},2,FALSE),0)'),
        39: f'=IFERROR(VLOOKUP("UI:"&{ui},{kr},2,FALSE),0)',
        40: (f'=IFERROR(1-(1-VLOOKUP("CIA:"&{c},{kr},2,FALSE))'
             f'*(1-VLOOKUP("CIA:"&{i_},{kr},2,FALSE))'
             f'*(1-VLOOKUP("CIA:"&{a},{kr},2,FALSE)),0)'),
        41: f'=IF({s}="C",{_impact_expr(isc, r)},6.42*{isc})',
        42: f"=8.22*{w_av}*{w_ac}*{w_pr}*{w_ui}",
        43: f'=IF({imp}<=0,0,IF({s}="C",MIN(1.08*({imp}+{exp_}),10),MIN({imp}+{exp_},10)))',
        44: f'=IF(COUNTA($V{r}:$AC{r})<8,"",ROUNDUP(ROUND({base},5),1))',
        # ---- cột hiển thị
        30: f'=IF({score}="","",{score})',
        31: (f'=IF($AD{r}="","⚠ nhập tay",IF($AD{r}>={SHEET}!$D${TH_FIRST},{SHEET}!$E${TH_FIRST},'
             f'IF($AD{r}>={SHEET}!$D${TH_FIRST + 1},{SHEET}!$E${TH_FIRST + 1},'
             f'IF($AD{r}>={SHEET}!$D${TH_FIRST + 2},{SHEET}!$E${TH_FIRST + 2},'
             f'{SHEET}!$E${TH_FIRST + 3}))))'),
        33: (f'=IF($AD{r}="","⚠ nhập tay",IF($AF{r}="","",'
             f'INDEX({SHEET}!$H${MTX_FIRST}:$J${MTX_LAST},'
             f'MATCH($AE{r},{SHEET}!$G${MTX_FIRST}:$G${MTX_LAST},0),'
             f'MATCH($AF{r},{SHEET}!$H${MTX_FIRST - 1}:$J${MTX_FIRST - 1},0))))'),
        34: f'=IF($AG{r}="","",$AG{r})',
        35: (f'=IF($AH{r}="","",IFERROR(INDEX({SHEET}!$M${PRIO_FIRST}:$M${PRIO_LAST},'
             f'MATCH($AH{r},{SHEET}!$L${PRIO_FIRST}:$L${PRIO_LAST},0)),""))'),
        # ---- xếp hạng Exposure (1 = xấu nhất) để tổng hợp theo nhóm
        45: f'=IF($AF{r}="",9,IF($AF{r}="{EXPOSURES[0]}",1,'
            f'IF($AF{r}="{EXPOSURES[1]}",2,IF($AF{r}="{EXPOSURES[2]}",3,9))))',
        # ---- xếp hạng mức độ báo cáo (1 = Nghiêm trọng … 5 = Thông tin; 99 = trống)
        46: (f'=IF($AH{r}="",99,IFERROR(MATCH($AH{r},'
             f'{SHEET}!$G${MTX_FIRST}:$G${MTX_LAST},0),99))'),
    }


def group_formulas(row: int, last_row: int) -> dict[int, str]:
    """Cột 20..24 của sheet 'Tổng hợp theo nhóm' (T..X).

    `last_row` = dòng cuối thật của sheet 'Chi tiết lỗ hổng' (6 + số dòng).
    """
    r = row
    code = f"$B{r}"
    last = max(int(last_row or 0), HDR_ROW + 1)
    rng = lambda col: f"{DET}!${col}$7:${col}${last}"      # noqa: E731
    return {
        20: f'=IFERROR(_xlfn.MAXIFS({rng("AD")},{rng("B")},{code}),"")',
        21: (f'=IFERROR(INDEX({SHEET}!$D${EXP_FIRST}:$D${EXP_LAST},'
             f'_xlfn.MINIFS({rng("AS")},{rng("B")},{code})),"")'),
        # Rủi ro/Mức độ của nhóm = mức XẤU NHẤT trong các dòng thành viên (khớp sheet chi tiết)
        22: (f'=IFERROR(INDEX({SHEET}!$G${MTX_FIRST}:$G${MTX_LAST},'
             f'_xlfn.MINIFS({rng("AT")},{rng("B")},{code})),"")'),
        23: f'=IF($V{r}="","",$V{r})',
        24: (f'=IF($W{r}="","",IFERROR(INDEX({SHEET}!$M${PRIO_FIRST}:$M${PRIO_LAST},'
             f'MATCH($W{r},{SHEET}!$L${PRIO_FIRST}:$L${PRIO_LAST},0)),""))'),
    }


# ---------------------------------------------------------------- đếm theo host
def host_count_formulas(col_ip: str, row: int, last_row: int,
                        level_col: str = "W") -> dict[int, str]:
    """4 công thức đếm số NHÓM theo từng mức độ cho 1 host (sheet 'Thông tin chung').

    Vì sao không dùng COUNTIFS + wildcard `"*"&IP&"*"`:
      IP `192.0.2.1` sẽ khớp cả `192.0.2.10`, `192.0.2.14`, `192.0.2.145` → đếm sai.
    Cách đúng: bọc cả 2 vế bằng dấu phân cách `", "` rồi SEARCH → so khớp NGUYÊN TOKEN.
    Cột mức độ dùng `level_col` = "W" (Mức độ tính lại) để Sheet 1 tự nhảy khi đổi dropdown.
    """
    last = max(int(last_row or 0), HDR_ROW + 1)
    ips = f"{GRP}!$G$7:$G${last}"
    lvls = f"{GRP}!${level_col}$7:${level_col}${last}"
    raw = f"{GRP}!$C$7:$C${last}"
    needle = f'", "&${col_ip}{row}&","'
    hay = f'", "&{ips}&", "'
    hit = f"--ISNUMBER(SEARCH({needle},{hay}))"
    out = {}
    for k, grade in enumerate((theme.SEV_CRIT, theme.SEV_HIGH, theme.SEV_MED, theme.SEV_LOW)):
        # ưu tiên cột tính lại; ô trống (thiếu CVSS) → fallback mức gốc để không mất nhóm
        cond = f'--((({lvls}="{grade}")+(({lvls}="")*({raw}="{grade}")))>0)'
        out[7 + k] = f"=SUMPRODUCT({hit},{cond})"
    out[11] = f"=SUMPRODUCT({hit})"
    return out
