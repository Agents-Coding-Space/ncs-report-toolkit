#!/usr/bin/env python3
"""Cổng CLI duy nhất cho ncs-report-toolkit (v2.0.2).

Cách dùng:
    python ncs.py                          # Menu tương tác tổng
    python ncs.py init [TenDuAn]           # Tạo khung dự án mới
    python ncs.py parse [TenDuAn]          # Đọc .nessus -> Excel VA/Audit/Master
    python ncs.py review [TenDuAn]         # Xuất / --apply Audit_Review.xlsx
    python ncs.py mask [TenDuAn]           # Ẩn danh -> ai_workspace/ + check rò rỉ
    python ncs.py unmask [TenDuAn]         # Đồng bộ ai_workspace/ + giải mã tại chỗ
    python ncs.py report [TenDuAn]         # Đồng bộ Master + xuất DOCX / PDF
    python ncs.py status [TenDuAn]         # Xem trạng thái dự án
    python ncs.py cis <seed|map|learn>     # Map Checklist <-> CIS Benchmark
"""
from __future__ import annotations

import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.cli import main  # noqa: E402


if __name__ == "__main__":
    raise SystemExit(main())
