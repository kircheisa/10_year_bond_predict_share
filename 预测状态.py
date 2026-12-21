# -*- coding: utf-8 -*-
"""供 Wind 监听脚本调用：判断今天是否还需要跑预测记录。

输出一行：
  NEED   原始表数据日期 > 台账最新发出日（有新数据，需要跑预测）
  OK     台账已追上原始表（无需跑）
  ERR    读取失败
"""
from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
XLSX = BASE / "data_ori" / "2026_ori_data_new.xlsx"
LEDGER = BASE / "data_new" / "out" / "逐日预测实况对照.csv"


def raw_latest() -> str:
    wb = load_workbook(XLSX, read_only=True, data_only=True)
    ws = wb["滚动稳健标准化日频"]
    dates = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        d, v = row[0], row[1]
        if d is None or v in (None, ""):
            continue
        try:
            if float(v) <= 0:
                continue
        except (TypeError, ValueError):
            continue
        dates.append(d.date().isoformat() if hasattr(d, "date") else str(d)[:10])
    wb.close()
    # 数据表是倒序排列（最新在顶部），取全部有效日期的最大值，兼容任意排序
    return max(dates) if dates else ""


def ledger_latest() -> str:
    if not LEDGER.exists():
        return ""
    with LEDGER.open("r", encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.DictReader(f) if r.get("发出日")]
    return max((r["发出日"][:10] for r in rows), default="")


def main() -> None:
    try:
        raw = raw_latest()
        led = ledger_latest()
        print("NEED" if raw and raw > led else "OK")
    except Exception:
        print("ERR")


if __name__ == "__main__":
    main()
