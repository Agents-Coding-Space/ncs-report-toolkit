"""Schema trạng thái Audit động + công thức Tỉ lệ Đạt thống nhất (v2.0.3).

Quy chuẩn bắt buộc toàn hệ thống:

    Tỉ lệ Đạt = Đạt / (Tổng - Không áp dụng)

Mẫu số gồm mọi trạng thái CÓ áp dụng (Đạt, Không đạt, Cảnh báo, Lỗi thực thi,
Cần kiểm tra thủ công, Chưa đánh giá…), chỉ loại trừ các trạng thái khai báo
`exclude_from_denom=true` trong config (mặc định chỉ `N/A`).

Định nghĩa trạng thái (key/label/aliases/exclude_from_denom/merge_into/fill/font)
và danh sách cột hiển thị (`summary_columns`) nằm ở block ``audit`` trong
``Assets/config/ncs_config.json`` — thêm trạng thái mới chỉ cần sửa JSON.
"""
from __future__ import annotations

import re
import unicodedata
from typing import Mapping

from . import config

# Header Excel truyền thống cho các cột lõi (giữ tương thích format cũ)
_EXCEL_HEADERS = {"PASSED": "Pass", "FAILED": "Failed", "N/A": "N/A",
                  "UNASSESSED": "Chưa đánh giá"}


def _norm_text(s: str) -> str:
    """Bỏ dấu + thường hoá để so khớp aliases (nhận cả Đ/đ)."""
    t = str(s or "").replace("đ", "d").replace("Đ", "D")
    t = "".join(c for c in unicodedata.normalize("NFD", t)
                if unicodedata.category(c) != "Mn")
    t = re.sub(r"\s+", " ", t.lower()).strip().strip(" .;:")
    return t


def get_statuses() -> list[dict]:
    """Danh sách định nghĩa trạng thái từ config (fallback DEFAULTS trong config.py)."""
    audit = (config.CFG.get("audit") or {}) if isinstance(config.CFG, dict) else {}
    raw = audit.get("statuses") or []
    out: list[dict] = []
    seen: set[str] = set()
    for st in raw:
        if not isinstance(st, dict):
            continue
        key = str(st.get("key") or "").strip()
        if not key or key.casefold() in seen:
            continue
        seen.add(key.casefold())
        aliases = [str(a) for a in (st.get("aliases") or []) if str(a).strip()]
        label = str(st.get("label") or key)
        out.append({
            "key": key,
            "label": label,
            "aliases": aliases,
            "exclude_from_denom": bool(st.get("exclude_from_denom", False)),
            "merge_into": (str(st["merge_into"]).strip() if st.get("merge_into") else None),
            "fill": st.get("fill"),
            "font": st.get("font"),
        })
    if not out:
        for st in (config.DEFAULTS.get("audit") or {}).get("statuses") or []:
            out.append(dict(st))
    return out


def status_by_key(key: str | None, statuses: list[dict] | None = None) -> dict | None:
    if not key:
        return None
    want = str(key).strip()
    for st in (statuses or get_statuses()):
        if st["key"].casefold() == want.casefold():
            return st
    return None


def normalize_status_key(raw: str | None, statuses: list[dict] | None = None) -> str | None:
    """Chuẩn hoá 1 chuỗi trạng thái bất kỳ về `key` chuẩn trong schema.

    So khớp không dấu trên cả key, label và mọi alias; chuỗi dài chứa alias
    (vd ``"Đạt một phần"``) không khớp chính xác → None (người gọi tự quyết:
    đếm vào Khác/Chưa đánh giá tuỳ ngữ cảnh).
    """
    t = _norm_text(raw or "")
    if not t:
        return None
    sts = statuses or get_statuses()
    for st in sts:
        cands = {st["key"], st["label"], *(st.get("aliases") or [])}
        if t in {_norm_text(c) for c in cands}:
            return st["key"]
    # Biến thể có tiền tố/hậu tố ngắn gọn thường gặp trong Excel dropdown
    for st in sts:
        for alias in (st.get("aliases") or []):
            na = _norm_text(alias)
            if na and len(na) >= 4 and (t.startswith(na + " ") or t.endswith(" " + na)):
                if na in ("dat", "pass", "passed", "khong dat", "fail", "failed"):
                    # "Không đạt" phải thắng "Đạt" khi chuỗi chứa cả hai
                    if na in ("dat", "pass", "passed") and "khong dat" in t:
                        continue
                    return st["key"]
    return None


def _normalized_counts(counts: Mapping[str, int] | None,
                       statuses: list[dict]) -> dict[str, int]:
    out: dict[str, int] = {}
    for k, v in (counts or {}).items():
        try:
            n = int(v)
        except (TypeError, ValueError):
            continue
        if n == 0:
            continue
        canon = normalize_status_key(str(k), statuses) or str(k)
        out[canon] = out.get(canon, 0) + n
    return out


def calc_audit_metrics(counts: Mapping[str, int] | None,
                       statuses: list[dict] | None = None) -> dict:
    """Tính thống kê Audit theo công thức thống nhất ``Đạt / (Tổng - Không áp dụng)``.

    Trả về ``{total, na, applicable, pass_count, pass_rate, pass_rate_str, counts}``
    với ``counts`` đã chuẩn hoá về key trong schema (key lạ giữ nguyên).
    """
    sts = statuses or get_statuses()
    norm = _normalized_counts(counts, sts)
    total = sum(norm.values())
    excluded = {st["key"] for st in sts if st.get("exclude_from_denom")}
    if not excluded:
        excluded = {"N/A"}
    na = sum(v for k, v in norm.items() if k in excluded)
    applicable = max(total - na, 0)
    pass_count = norm.get("PASSED", 0)
    pass_rate = round(pass_count / applicable * 100, 1) if applicable > 0 else None
    return {
        "total": total,
        "na": na,
        "applicable": applicable,
        "pass_count": pass_count,
        "pass_rate": pass_rate,
        "pass_rate_str": f"{pass_rate:.1f}%" if pass_rate is not None else "—",
        "counts": norm,
    }


def _merge_target(key: str, sts: list[dict]) -> str | None:
    st = status_by_key(key, sts)
    return st.get("merge_into") if st else None


def display_counts(counts: Mapping[str, int] | None, columns: list[str],
                   statuses: list[dict] | None = None) -> dict[str, int]:
    """Đếm hiển thị theo các cột `columns`: trạng thái không hiện cột riêng được
    gộp vào cột đích theo `merge_into` (chuỗibdẫn gộp được theo tiếp tối đa 5 bậc)."""
    sts = statuses or get_statuses()
    norm = _normalized_counts(counts, sts)
    disp = {c: 0 for c in columns}
    by_key = {st["key"].casefold(): st["key"] for st in sts}
    for k, v in norm.items():
        target: str | None = None
        cur = by_key.get(str(k).casefold(), str(k))
        for _ in range(5):
            if cur in disp:
                target = cur
                break
            nxt = _merge_target(cur, sts)
            if not nxt:
                break
            cur = by_key.get(str(nxt).casefold(), str(nxt))
        if target is not None:
            disp[target] += v
    return disp


def resolve_summary_columns(cli_value: str | list[str] | None = None,
                            show_warning: bool = False,
                            statuses: list[dict] | None = None) -> list[str]:
    """Danh sách key cột tổng kết: CLI > config; ``show_warning`` tự thêm CAUTION."""
    sts = statuses or get_statuses()

    def _map_tokens(tokens) -> list[str]:
        out: list[str] = []
        for tok in tokens:
            key = normalize_status_key(str(tok), sts)
            if key is None:
                # Cho phép truyền thẳng key hoa thường khác (vd "passed", "n/a")
                st = status_by_key(str(tok), sts)
                key = st["key"] if st else None
            if key and key not in out:
                out.append(key)
        return out

    cols: list[str] = []
    if cli_value:
        toks = re.split(r"[,;]", cli_value) if isinstance(cli_value, str) else list(cli_value)
        cols = _map_tokens(toks)
    if not cols:
        audit_cfg = (config.CFG.get("audit") or {}) if isinstance(config.CFG, dict) else {}
        cfg_cols = audit_cfg.get("summary_columns") or \
            (config.DEFAULTS.get("audit") or {}).get("summary_columns") or []
        cols = _map_tokens(cfg_cols if isinstance(cfg_cols, (list, tuple)) else [cfg_cols])
    if not cols:
        cols = ["PASSED", "FAILED"]
    if show_warning and "CAUTION" not in cols:
        if "FAILED" in cols:
            cols.insert(cols.index("FAILED") + 1, "CAUTION")
        else:
            cols.append("CAUTION")
    return cols


def column_label(key: str, statuses: list[dict] | None = None) -> str:
    st = status_by_key(key, statuses)
    return st["label"] if st else str(key)


def excel_header(key: str, statuses: list[dict] | None = None) -> str:
    """Nhãn cột Excel: giữ header truyền thống cho cột lõi, còn lại dùng label."""
    if key in _EXCEL_HEADERS:
        return _EXCEL_HEADERS[key]
    return column_label(key, statuses)


def labels_for_display_key(key: str, columns: list[str],
                           statuses: list[dict] | None = None) -> list[str]:
    """Nhãn thật trong Excel của cột hiển thị `key` gồm cả các trạng thái gộp vào
    (theo `merge_into`) khi chúng không có cột riêng — dùng cho COUNTIFS."""
    sts = statuses or get_statuses()
    st = status_by_key(key, sts)
    labels = [st["label"]] if st else [str(key)]
    disp = set(columns)
    for other in sts:
        if other["key"] in disp:
            continue
        # B lần theo chuỗi merge_into xem có về đúng cột này không
        cur = other["key"]
        for _ in range(5):
            nxt = _merge_target(cur, sts)
            if not nxt:
                break
            if nxt.casefold() == str(key).casefold():
                if other["label"] not in labels:
                    labels.append(other["label"])
                break
            cur = nxt
    return labels


def residual_labels(columns: list[str], statuses: list[dict] | None = None) -> list[str]:
    """Nhãn của các trạng thái KHÔNG có cột riêng và không gộp vào cột nào —
    dùng cho cột dư ``Chưa đánh giá`` trong Excel (vd WARNING khi không bật cột)."""
    sts = statuses or get_statuses()
    disp = set(columns)
    out: list[str] = []
    for st in sts:
        if st["key"] in disp:
            continue
        # Đã gộp vào 1 cột hiển thị nào đó thì không tính vào dư
        cur = st["key"]
        merged = False
        for _ in range(5):
            nxt = _merge_target(cur, sts)
            if not nxt:
                break
            if nxt in disp:
                merged = True
                break
            cur = nxt
        if not merged and st["label"] not in out:
            out.append(st["label"])
    return out


def excel_columns_for_summary(summary_columns: list[str],
                              statuses: list[dict] | None = None) -> list[str]:
    """Cột hiển thị trong Excel: summary_columns + luôn giữ N/A và UNASSESSED ở cuối
    (giữ nguyên hình dạng bảng cũ), bỏ trùng, giữ thứ tự khai báo."""
    cols: list[str] = []
    for k in list(summary_columns or []) + ["N/A", "UNASSESSED"]:
        if k not in cols:
            cols.append(k)
    return cols
