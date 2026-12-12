"""Cấu hình ngoài script — Assets/config/ncs_config.json.

Người dùng chỉnh JSON thay vì sửa code. Thiếu file / thiếu khoá → dùng DEFAULTS,
in [WARN] một lần, vẫn chạy bình thường (không hardcode trong code nữa).

Cấu trúc:
  risk   : fallback_zone · cvss_thresholds · zone_map · matrix · priority
  labels : severity · priority · result · roadmap_status
  style  : severity_fill · severity_font · priority_fill · result_fill · max_cell
"""
from __future__ import annotations

import json
from copy import deepcopy
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_PATH = ROOT / "Assets" / "config" / "ncs_config.json"

DEFAULTS: dict = {
    "risk": {
        "fallback_zone": "",
        # "3.1" (mặc định, công thức Impact v3.1) hoặc "3.0" (khớp điểm Nessus cũ)
        "cvss_version": "3.1",
        "cvss_thresholds": {"critical": 9.0, "high": 7.0, "medium": 4.0},
        "zone_map": {
            "dmz": "Cao", "public": "Cao", "internet": "Cao", "external": "Cao",
            "ngoài": "Cao", "công cộng": "Cao",
            "lan": "Trung bình", "nội bộ": "Trung bình", "noi bo": "Trung bình",
            "internal": "Trung bình", "intranet": "Trung bình", "server": "Trung bình",
            "mgmt": "Thấp", "management": "Thấp", "quản trị": "Thấp",
            "cô lập": "Thấp", "co lap": "Thấp", "isolated": "Thấp", "offline": "Thấp",
        },
        "matrix": {
            "Nghiêm trọng": {"Cao": "Nghiêm trọng", "Trung bình": "Cao", "Thấp": "Cao"},
            "Cao": {"Cao": "Cao", "Trung bình": "Cao", "Thấp": "Trung bình"},
            "Trung bình": {"Cao": "Trung bình", "Trung bình": "Trung bình", "Thấp": "Thấp"},
            "Thấp": {"Cao": "Thấp", "Trung bình": "Thấp", "Thấp": "Thấp"},
            "Thông tin": {"Cao": "Thấp", "Trung bình": "Thấp", "Thấp": "Thấp"},
        },
        "priority": {"Nghiêm trọng": "P1", "Cao": "P2", "Trung bình": "P3",
                     "Thấp": "P4", "Thông tin": "Theo dõi"},
    },
    "labels": {
        "severity": {"4": "Nghiêm trọng", "3": "Cao", "2": "Trung bình",
                     "1": "Thấp", "0": "Thông tin"},
        "priority": {"Nghiêm trọng": "P1 – Khẩn cấp", "Cao": "P2 – Cao",
                     "Trung bình": "P3 – Trung bình", "Thấp": "P4 – Thấp",
                     "Thông tin": "Theo dõi"},
        "result": {"FAILED": "Không đạt", "PASSED": "Đạt", "CAUTION": "Cảnh báo",
                   "WARNING": "Cần kiểm tra thủ công", "ERROR": "Lỗi thực thi",
                   "N/A": "Không áp dụng", "UNASSESSED": "Chưa đánh giá"},
        "roadmap_status": "☐ Chưa làm",
    },
    "style": {
        "severity_fill": {"Nghiêm trọng": "FFC00000", "Cao": "FFE26A0A",
                          "Trung bình": "FFFFC000", "Thấp": "FF70AD47",
                          "Thông tin": "FF4472C4"},
        "severity_font": {"Nghiêm trọng": "FFFFFFFF", "Cao": "FFFFFFFF",
                          "Trung bình": "FF000000", "Thấp": "FFFFFFFF",
                          "Thông tin": "FFFFFFFF"},
        "priority_fill": {"P1": "C00000", "P2": "FFC000", "P3": "FFFF00", "P4": "92D050"},
        "priority_font": {"P1": "C00000", "P2": "E26A0A", "P3": "BF8F00", "P4": "548235"},
        "roadmap_status_font": "7F7F7F",
        "result_fill": {"FAILED": ["FFFFC7CE", "FF9C0006"],
                        "CAUTION": ["FFFFE699", "FF833C00"],
                        "WARNING": ["FFFFEB9C", "FF9C6500"],
                        "ERROR": ["FFF8CBAD", "FF833C00"],
                        "PASSED": ["FFC6EFCE", "FF006100"],
                        "N/A": ["FFF2F2F2", "FF595959"],
                        "UNASSESSED": ["FFF2F2F2", "FF595959"]},
        "max_cell": 32000,
    },
    # Mục "Ảnh hưởng" của card MC-xx — người dùng điền trong Excel (cột cuối
    # sheet "Tổng hợp theo nhóm"). Không điền → theo `fallback`.
    "impact": {
        "placeholder": "[Ảnh hưởng tới máy chủ....]",
        "fallback": "placeholder",
    },
    "va": {
        # 4 sheet theo chuẩn mới; bật True để giữ thêm "Dữ liệu gốc Nessus"
        # và "Đối soát dữ liệu" (5–6 sheet).
        "extra_sheets": False,
        "protect": True,
    },
    # File Master.xlsx tổng hợp
    "master": {
        # Audit_Failed_Detail đã có đầy đủ trong từng <Host>-<IP>_Audit.xlsx
        # → mặc định không tạo (bật True nếu vẫn muốn sheet tổng hợp này).
        "include_failed_detail": False,
    },
    # Schema trạng thái Audit động (v2.0.3): cột kết quả trong các bảng tổng kết
    # sinh theo `summary_columns`; thêm trạng thái mới chỉ cần khai báo ở đây.
    # Tỉ lệ Đạt thống nhất = Đạt / (Tổng - Không áp dụng) (xem audit_metrics).
    "audit": {
        "statuses": [
            {"key": "PASSED", "label": "Đạt",
             "aliases": ["Đạt", "Pass", "Passed", "PASSED"],
             "exclude_from_denom": False,
             "fill": "FFC6EFCE", "font": "FF006100"},
            {"key": "FAILED", "label": "Không đạt",
             "aliases": ["Không đạt", "Fail", "Failed", "FAILED"],
             "exclude_from_denom": False,
             "fill": "FFFFC7CE", "font": "FF9C0006"},
            {"key": "CAUTION", "label": "Cảnh báo",
             "aliases": ["Cảnh báo", "Caution", "CAUTION"],
             "exclude_from_denom": False,
             "fill": "FFFFE699", "font": "FF833C00"},
            {"key": "WARNING", "label": "Cần kiểm tra thủ công",
             "aliases": ["Cần kiểm tra thủ công", "Warning", "WARNING", "Manual"],
             "exclude_from_denom": False,
             "fill": "FFFFEB9C", "font": "FF9C6500"},
            {"key": "ERROR", "label": "Lỗi thực thi",
             "aliases": ["Lỗi thực thi", "Error", "ERROR"],
             "exclude_from_denom": False, "merge_into": "FAILED",
             "fill": "FFF8CBAD", "font": "FF833C00"},
            {"key": "N/A", "label": "Không áp dụng",
             "aliases": ["Không áp dụng", "N/A", "NA"],
             "exclude_from_denom": True,
             "fill": "FFF2F2F2", "font": "FF595959"},
            {"key": "UNASSESSED", "label": "Chưa đánh giá",
             "aliases": ["Chưa đánh giá", "Unassessed", "UNASSESSED", "Chưa có kết luận"],
             "exclude_from_denom": False,
             "fill": "FFF2F2F2", "font": "FF595959"},
        ],
        "summary_columns": ["PASSED", "FAILED"],
    },
    # Báo cáo Word / PDF
    "report": {
        "show_warning": False,
    },
    # Ghi đè nhận diện sản phẩm / loại xử lý / giao thức khi heuristic sai.
    # Khoá là chuỗi; rỗng = dùng thuật toán tự động trong src/grouping.py.
    "overrides": {
        # "vendor|product" → tên hiển thị đẹp (chỉ làm đẹp, KHÔNG dùng để detect)
        "cpe_brand": {},
        # "vendor:product" → tên sản phẩm chuẩn hoá (gom các biến thể về 1 nhóm)
        "product_alias": {},
        # plugin_id → {"product": "...", "action": "Patch|Config|Specific"}
        "by_plugin_id": {},
        # svc_name của Nessus → nhãn giao thức
        "svc_alias": {},
    },
}

CFG: dict = deepcopy(DEFAULTS)
PATH: Path | None = None
WARNED: list[str] = []


def _merge(base: dict, over: dict, where: str = "") -> dict:
    """Deep-merge `over` lên `base`, cảnh báo khoá lạ (giúp phát hiện typo)."""
    for k, v in (over or {}).items():
        if k.startswith("_"):          # khoá ghi chú (_comment, _doc…) → bỏ qua
            continue
        if k not in base:
            WARNED.append(f"{where}{k}: khoá không có trong cấu hình mặc định")
            base[k] = v
        elif isinstance(base[k], dict) and isinstance(v, dict):
            _merge(base[k], v, f"{where}{k}.")
        else:
            base[k] = v
    return base


def load(path: str | Path | None = None) -> dict:
    """Nạp + merge JSON vào DEFAULTS. Không có file → vẫn chạy với mặc định."""
    global CFG, PATH
    CFG = deepcopy(DEFAULTS)
    WARNED.clear()
    p = Path(path) if path else DEFAULT_PATH
    PATH = p
    if not p.exists():
        WARNED.append(f"không thấy {p} — dùng cấu hình mặc định")
        return CFG
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception as exc:                      # JSON hỏng → không chặn chạy
        WARNED.append(f"{p.name} lỗi JSON ({exc}) — dùng cấu hình mặc định")
        return CFG
    if not isinstance(data, dict):
        WARNED.append(f"{p.name} phải là object JSON — dùng cấu hình mặc định")
        return CFG
    _merge(CFG, data)
    return CFG


def get(section: str, key: str, default=None):
    return (CFG.get(section) or {}).get(key, default)


def apply() -> None:
    """Đẩy cấu hình vào các dict dùng chung (mutate in-place để giữ reference)."""
    from . import cvss, grouping, risk, theme

    r = CFG["risk"]
    cvss.VERSION = str(r.get("cvss_version") or "3.1")
    risk.ZONE_MAP.clear()
    risk.ZONE_MAP.update(r["zone_map"])
    risk.RISK_MATRIX.clear()
    risk.RISK_MATRIX.update(r["matrix"])
    risk.PRIO.clear()
    risk.PRIO.update(r["priority"])
    risk.CVSS_TH.clear()
    risk.CVSS_TH.update(r["cvss_thresholds"])

    lab = CFG["labels"]
    theme.SEV_INT.clear()
    theme.SEV_INT.update({int(k): v for k, v in lab["severity"].items()})
    theme.SEV_ORDER.clear()
    theme.SEV_ORDER.update({v: 4 - k for k, v in theme.SEV_INT.items()})
    theme.SEV_RANK.clear()
    theme.SEV_RANK.update({v: k for k, v in theme.SEV_INT.items()})
    theme.PRIO_LABEL.clear()
    theme.PRIO_LABEL.update(lab["priority"])
    theme.RESULT_VI.clear()
    theme.RESULT_VI.update(lab["result"])
    theme.RESULT_VI.setdefault("CAUTION", "Cảnh báo")
    theme.RESULT_VI.setdefault("UNASSESSED", "Chưa đánh giá")
    theme.ROADMAP_STATUS = lab.get("roadmap_status") or "\u2610 Ch\u01b0a l\u00e0m"
    imp = CFG.get("impact") or {}
    theme.IMPACT_PLACEHOLDER = (imp.get("placeholder")
                                or "[\u1ea2nh h\u01b0\u1edfng t\u1edbi m\u00e1y ch\u1ee7....]")
    theme.IMPACT_FALLBACK = (imp.get("fallback") or "placeholder").strip().lower()

    st = CFG["style"]
    theme.SEV_FILL.clear()
    theme.SEV_FILL.update(st["severity_fill"])
    theme.SEV_FONT.clear()
    theme.SEV_FONT.update(st["severity_font"])
    theme.PRIO_FILL.clear()
    theme.PRIO_FILL.update(st["priority_fill"])
    theme.PRIO_FONT.clear()
    theme.PRIO_FONT.update(st.get("priority_font") or {})
    theme.ROADMAP_STATUS_FONT = st.get("roadmap_status_font") or "7F7F7F"
    theme.RESULT_FILL.clear()
    theme.RESULT_FILL.update({k: tuple(v) for k, v in st["result_fill"].items()})
    theme.RESULT_FILL.setdefault("CAUTION", ("FFFFE699", "FF833C00"))
    theme.RESULT_FILL.setdefault("UNASSESSED", ("FFF2F2F2", "FF595959"))
    # Schema Audit động ghi đè nhãn/màu theo từng trạng thái (kể cả key tự thêm)
    for _st in (CFG.get("audit") or {}).get("statuses") or []:
        if not isinstance(_st, dict):
            continue
        _k = str(_st.get("key") or "").strip()
        if not _k:
            continue
        if _st.get("label"):
            theme.RESULT_VI[_k] = str(_st["label"])
        if _st.get("fill") or _st.get("font"):
            _old = theme.RESULT_FILL.get(_k, ("FFFFFFFF", "FF000000"))
            theme.RESULT_FILL[_k] = (str(_st.get("fill") or _old[0]),
                                     str(_st.get("font") or _old[1]))
    theme.MAX_CELL = int(st["max_cell"])

    ov = CFG.get("overrides") or {}
    grouping.CPE_BRAND.clear()
    grouping.CPE_BRAND.update({tuple(k.split("|", 1)): v
                               for k, v in (ov.get("cpe_brand") or {}).items()
                               if "|" in k})
    grouping.PRODUCT_ALIAS.clear()
    grouping.PRODUCT_ALIAS.update({k.lower(): v
                                   for k, v in (ov.get("product_alias") or {}).items()})
    grouping.PLUGIN_OVERRIDE.clear()
    grouping.PLUGIN_OVERRIDE.update({str(k): v
                                     for k, v in (ov.get("by_plugin_id") or {}).items()})
    grouping.SVC_ALIAS.clear()
    grouping.SVC_ALIAS.update(grouping.SVC_ALIAS_DEFAULT)
    grouping.SVC_ALIAS.update({k.lower(): v
                               for k, v in (ov.get("svc_alias") or {}).items()})
