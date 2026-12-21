# -*- coding: utf-8 -*-
"""
逐日预测 vs 未来实况对照台账（干净版，从 START_DATE 起）。

与 44_信号对账.py 的区别：
  - 44 覆盖全部历史台账，口径混杂；本脚本只保留 START_DATE（2026-12-16）起的信号，
    作为领导查看的干净对照样本，逐日积累。
  - 每条记录保存"发出日的预测点位"，到期后回填"到期日真实点位"并计算偏差。
  - 未到期的行标注"未到期"，待后续数据刷新后重跑本脚本会自动回填，无需人工维护。

输出: data_new/out/逐日预测实况对照.csv
字段:
  发出日, 周期, 到期日, 发出日收益率, 预测点位(%), 预测来源,
  状态, 到期真实点位(%), 偏差bp, 方向命中

预测点位取值优先级：LLM修正 > 融合 > XGB（与看板一致）。
偏差bp = (预测点位 - 到期真实点位) * 100，正数=预测高于真实。
方向命中：预测下行(概率>=0.5) 且 实际收益率下降 → 命中。
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parent.parent
DATA = BASE / "data_new"
OUT = DATA / "out"
LEDGER = DATA / "预测记录.csv"
FIXES = OUT / "大模型修正.csv"
XLSX = BASE / "data_ori" / "2026_ori_data_new.xlsx"
OUT_CSV = OUT / "逐日预测实况对照.csv"
START_DATE = "2026-12-16"   # 干净对照的起始发出日


def load_yields() -> pd.Series:
    raw = pd.read_excel(XLSX, sheet_name="滚动稳健标准化日频", header=None)
    hi = raw.index[raw[0] == "指标名称"][0]
    d = raw.iloc[hi + 1:].copy()
    d.columns = ["date"] + list(raw.iloc[hi, 1:])
    y = pd.to_numeric(d.set_index(pd.to_datetime(d["date"]))[
        "中国:国债到期收益率:10年"], errors="coerce").replace(0, np.nan).dropna()
    return y.sort_index()


def fnum(v):
    try:
        f = float(v)
        return f if np.isfinite(f) else None
    except (TypeError, ValueError):
        return None


def main() -> None:
    led = pd.read_csv(LEDGER, dtype={"发出日": str}).drop_duplicates(
        subset=["发出日", "周期"], keep="last")
    led = led[led["发出日"] >= START_DATE].copy()

    fix_map = {}
    if FIXES.exists():
        for _, r in pd.read_csv(FIXES, dtype={"发出日": str}).iterrows():
            if r.get("发出日"):
                fix_map[(str(r["发出日"])[:10], str(r.get("周期", "")))] = r

    y = load_yields()
    pos = {t: i for i, t in enumerate(y.index)}

    rows = []
    for _, r in led.iterrows():
        issue = str(r["发出日"])[:10]
        hz = str(r["周期"])
        mat = str(r["到期日"])[:10]
        a = pd.Timestamp(issue)
        m = pd.Timestamp(mat)

        # 预测点位：LLM修正 > 融合 > XGB
        fix = fix_map.get((issue, hz))
        pred, src = None, ""
        if fix is not None:
            v = fnum(fix.get("修正隐含点位(%)"))
            if v is not None:
                pred, src = v, "LLM修正"
        if pred is None:
            v = fnum(r.get("融合隐含点位(%)"))
            if v is not None:
                pred, src = v, "融合"
        if pred is None:
            v = fnum(r.get("隐含点位估算(%)"))
            if v is not None:
                pred, src = v, "XGB"

        # 概率：优先修正概率，否则融合，否则XGB（用于方向命中）
        prob = None
        if fix is not None:
            prob = fnum(fix.get("修正概率"))
        if prob is None:
            prob = fnum(r.get("融合概率"))
        if prob is None:
            prob = fnum(r.get("下行概率"))

        matured = (a in pos) and (m in pos) and (pos[m] > pos[a])
        real, dev, hit = None, None, None
        if matured:
            real = round(float(y.iloc[pos[m]]), 4)
            if pred is not None:
                dev = round((pred - real) * 100, 1)
            ya = float(y.iloc[pos[a]])
            actual_down = 1 if y.iloc[pos[m]] < ya else 0
            if prob is not None:
                hit = "命中" if (int(prob >= 0.5) == actual_down) else "未命中"

        rows.append({
            "发出日": issue,
            "周期": hz,
            "到期日": mat,
            "发出日收益率": fnum(r.get("当日收益率")),
            "预测点位(%)": round(pred, 4) if pred is not None else None,
            "预测来源": src,
            "状态": "已到期" if matured else "未到期",
            "到期真实点位(%)": real,
            "偏差bp": dev,
            "方向命中": hit if matured else "未到期",
        })

    det = pd.DataFrame(rows, columns=["发出日", "周期", "到期日", "发出日收益率",
                                      "预测点位(%)", "预测来源", "状态",
                                      "到期真实点位(%)", "偏差bp", "方向命中"])
    det = det.sort_values(["发出日", "周期"]).reset_index(drop=True)
    det.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")

    matured = det[det["状态"] == "已到期"]
    print(f"[OK] 逐日预测实况对照: {OUT_CSV}")
    print(f"     起始 {START_DATE}，共 {len(det)} 条；已到期 {len(matured)}，未到期 {len(det)-len(matured)}")
    if len(matured):
        devs = matured["偏差bp"].dropna()
        if len(devs):
            print(f"     已到期偏差 平均 {devs.mean():+.1f}bp，最大偏离 {devs.abs().max():.1f}bp")


if __name__ == "__main__":
    main()
