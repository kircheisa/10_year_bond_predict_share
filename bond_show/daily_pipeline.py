# -*- coding: utf-8 -*-
"""
每日9点数据更新编排器（由 Windows 计划任务 BondForecast_Daily9_Update 调用）。

调用完整的「一键更新并预测.bat」——保留 Excel 自动刷新 Wind 数据那步（新数据来源），
通过环境变量 SCHEDULED=1 让 bat 结尾不 pause。全过程写入 server_logs/daily_update.log。

刷新前后各读一次原始表的 10Y 最新有效日期：周末跳过；工作日若日期未前进，
返回非 0，避免把旧数据继续发布。发布由 09:15 的 WorkBuddy 自动化单独完成。

用法：python daily_pipeline.py
退出：0 成功；2 刷新后无法读取日期；3 数据日期未前进；其他为 bat 失败码。
"""
from __future__ import annotations

import os
import subprocess
import sys
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
BAT = ROOT / "一键更新并预测.bat"
XLSX = ROOT / "data_ori" / "2026_ori_data_new.xlsx"
LOG = ROOT / "server_logs" / "daily_update.log"


def log(msg: str) -> None:
    LOG.parent.mkdir(parents=True, exist_ok=True)
    with LOG.open("a", encoding="utf-8") as f:
        f.write(msg + "\n")


def latest_valid_date() -> str:
    """读原始 Wind 工作簿，返回 10Y 收益率最近一条非零有效日期（YYYY-MM-DD）。"""
    try:
        from openpyxl import load_workbook
    except ImportError:
        return ""
    try:
        wb = load_workbook(XLSX, read_only=True, data_only=True)
        ws = wb["滚动稳健标准化日频"]
        header = None
        for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
            if row and str(row[0]).strip() == "指标名称":
                header = row
                break
        col = None
        if header:
            col = next((i for i, v in enumerate(header)
                        if v and "10年" in str(v)), None)
        result = ""
        if col is not None:
            for row in ws.iter_rows(min_row=3, values_only=True):
                raw_d, raw_v = row[0], row[col]
                if raw_d is None or raw_v in (None, ""):
                    continue
                try:
                    if float(raw_v) <= 0:
                        continue
                except (TypeError, ValueError):
                    continue
                if hasattr(raw_d, "date"):
                    result = raw_d.date().isoformat()
                else:
                    result = str(raw_d)[:10]
                break
        wb.close()
        return result
    except Exception:
        return ""


def main() -> int:
    if not BAT.exists():
        log("ERROR bat not found: " + str(BAT))
        print("ERROR bat not found: " + str(BAT))
        return 1

    env = os.environ.copy()
    env["SCHEDULED"] = "1"          # 让 bat 结尾跳过 pause
    env["PYTHONIOENCODING"] = "utf-8"

    before = latest_valid_date()
    log("=== Daily pipeline start (raw latest before refresh: %s) ===" % (before or "未知"))
    if date.today().weekday() >= 5:
        log("WEEKEND_SKIP 周末不刷新 Excel，跳过预测链")
        print("[INFO] weekend, skip Excel refresh and prediction chain", flush=True)
        return 0

    print("[INFO] running full bat (with Excel refresh): " + str(BAT), flush=True)

    # 显式用 Windows cmd.exe /c 调用 bat（不用 shell=True，避免 timeout /t 被 GNU timeout 解析）
    comspec = os.environ.get("COMSPEC", r"C:\Windows\System32\cmd.exe")
    with LOG.open("a", encoding="utf-8", errors="replace") as f:
        f.write("--- bat output ---\n")
        proc = subprocess.run([comspec, "/c", str(BAT)], cwd=str(ROOT), env=env,
                              stdout=f, stderr=subprocess.STDOUT)
    rc = proc.returncode
    log("bat exit code = %d" % rc)
    if rc != 0:
        log("=== Daily pipeline end (FAILED) ===")
        print("[INFO] bat exit code = %d" % rc, flush=True)
        return rc

    after = latest_valid_date()
    if not after:
        log("ERROR 刷新后无法读取原始表有效日期，停止发布")
        print("[ERROR] cannot read latest valid date after refresh", flush=True)
        return 2
    if before and after <= before:
        log("NO_NEW_DATA Excel 刷新后最新有效日期未前进（%s -> %s），停止发布" % (before, after))
        print("[ERROR] Excel refresh did not advance data date: %s -> %s" % (before, after), flush=True)
        return 3
    log("数据日期已前进：%s -> %s" % (before or "未知", after))
    log("=== Daily pipeline end ===")
    print("[INFO] bat exit code = 0, data advanced to %s" % after, flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
