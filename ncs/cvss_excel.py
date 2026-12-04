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

from . import cvss, risk, theme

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


def write_sheet(ws) -> None:
    """Ghi toàn bộ bảng tra. Mọi nhãn lấy từ config → đổi JSON là đổi cả file."""
    ws["A1"] = f"BẢNG TRA CVSS v{cvss.VERSION} — KHÔNG SỬA (script tự sinh)"
    ws["A1"].font = theme.F(11, True, theme.NAVY)

    ws[f"{KEY_COL}3"] = "Khóa metric"
    ws[f"{VAL_COL}3"] = "Hệ số"
    for i, (k, v) in enumerate(WEIGHTS):
        ws[f"{KEY_COL}{KEY_FIRST + i}"] = k
        ws[f"{VAL_COL}{KEY_FIRST + i}"] = v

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

    ws[f"{TH_COL}{EXP_HDR_ROW}"] = "Exposure"
    for i, exp in enumerate(EXPOSURES):
        ws[f"{TH_COL}{EXP_FIRST + i}"] = exp

    ws[MTX_CORNER] = "Mức CVSS \\ Exposure"
    for j, exp in enumerate(EXPOSURES):
        ws.cell(MTX_FIRST - 1, 8 + j, exp)
    for i, grade in enumerate(MTX_GRADES):
        ws.cell(MTX_FIRST + i, 7, grade)
        row = risk.RISK_MATRIX.get(grade, {})
        for j, exp in enumerate(EXPOSURES):
            ws.cell(MTX_FIRST + i, 8 + j, row.get(exp, grade))

    ws[PRIO_HDR] = "Mức độ"
    ws["M16"] = "Ưu tiên"
    for i, grade in enumerate(MTX_GRADES):
        ws.cell(PRIO_FIRST + i, 12, grade)
        ws.cell(PRIO_FIRST + i, 13, risk.PRIO.get(grade, ""))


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
