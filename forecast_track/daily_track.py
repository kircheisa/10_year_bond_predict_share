# -*- coding: utf-8 -*-
"""每日预测跟踪台账：只记录 2026-12-09 起真实向前发生的预测，不再做历史回测。

每行 = 一个发出日：
  - 记录当天模型对 h5/h10/h15/h20 的到期日与预测收益率
  - 实际值、偏差(bp) 列留空，等真实数据出来后回填（偏差列已内置公式）
同一天重复执行只覆盖该行，不会重复追加。

用法：
  python forecast_track/daily_track.py                # 先跑现有预测流程(40)，再写入/更新当天一行
  python forecast_track/daily_track.py --skip-predict # 不跑模型，仅把台账最新发出日同步进 Excel
  python forecast_track/daily_track.py --no-nn        # 预测时跳过 NN 支路
  python forecast_track/daily_track.py --force        # 忽略新鲜度检查（数据确实没更新时手动强跑）

数据未更新时（原始 Excel 今天没保存，或 10Y 收益率未更新到最近交易日）脚本会提示并跳过，
不会运行预测、也不会写入跟踪表。
"""
from __future__ import annotations

import argparse
import csv
import os
import subprocess
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
XLSX = HERE / "预测跟踪.xlsx"
LEDGER = ROOT / "data_new" / "预测记录.csv"
FIXES = ROOT / "data_new" / "out" / "大模型修正.csv"
PREDICT_SCRIPT = ROOT / "model_new" / "40_最新时点预测.py"
DATA_XLSX = ROOT / "data_ori" / "2026_ori_data_new.xlsx"
SHEET_D = "滚动稳健标准化日频"
YCOL = "中国:国债到期收益率:10年"

START_DATE = "2026-12-09"          # 只跟踪此日期之后的真实向前预测
SHEET = "预测跟踪"
NOTE_SHEET = "说明"
HORIZONS = ("h5", "h10", "h15", "h20")

HEADERS = ["发出日", "当日收益率(%)"]
for _h in HORIZONS:
    HEADERS += [f"{_h}到期日", f"{_h}预测(%)", f"{_h}实际(%)", f"{_h}偏差(bp)"]
HEADERS += ["特征口径", "预测来源", "更新时间"]
COL = {name: i for i, name in enumerate(HEADERS)}

HEADER_COLORS = {"h5": "1F77B4", "h10": "10B981", "h15": "EF4444", "h20": "9467BD"}
THIN = Side(style="thin", color="D9E2EC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")


def read_csv_rows(path: Path) -> list[dict]:
    if not path.exists():
        return []
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with path.open("r", encoding=enc, newline="") as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    return []


def header_color(name: str) -> str:
    if name == "发出日":
        return "0F172A"
    for h in HORIZONS:
        if name.startswith(h):
            return HEADER_COLORS[h]
    return "334155"


def latest_source_date() -> date | None:
    """与 40 脚本同口径：日频 sheet 里 10Y 收益率最新一个非 0 完整日期。"""
    import pandas as pd

    raw = pd.read_excel(DATA_XLSX, sheet_name=SHEET_D, header=None)
    hi = raw.index[raw[0] == "指标名称"][0]
    names = list(raw.iloc[hi, 1:])
    df = raw.iloc[hi + 1:].copy()
    df.columns = ["date"] + names
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df = df.dropna(subset=["date"]).set_index("date")
    if YCOL not in df.columns:
        return None
    y = pd.to_numeric(df[YCOL], errors="coerce").replace(0, pd.NA).dropna()
    return y.index.max().date() if len(y) else None


def prev_business_day(day: date) -> date:
    d = day - timedelta(days=1)
    while d.weekday() >= 5:
        d -= timedelta(days=1)
    return d


def check_freshness() -> tuple[date | None, str]:
    """返回 (asof, 错误说明)。错误说明非空表示当天数据未就绪，应跳过。"""
    today = date.today()
    if not DATA_XLSX.exists():
        return None, f"原始数据文件不存在：{DATA_XLSX}"
    saved = datetime.fromtimestamp(DATA_XLSX.stat().st_mtime).date()
    if saved < today:
        return None, (f"原始数据文件今天尚未更新（最后保存于 {saved}），"
                      f"请先刷新并保存 {DATA_XLSX.name}")
    asof = latest_source_date()
    if asof is None:
        return None, f"原始数据里没有有效的 10Y 收益率（{SHEET_D} / {YCOL}）"
    expected = prev_business_day(today)
    if asof < expected:
        return None, (f"数据最新只到 {asof}，尚未更新到最近交易日 {expected}，"
                      f"请先刷新 Wind 数据后重跑")
    return asof, ""


def build_record(day: str, rows: list[dict], fixes: list[dict]) -> dict:
    """把某发出日的四周期预测整理成一行记录。点位优先 LLM 修正，否则融合。"""
    base = rows[0]
    fix_map = {(r.get("发出日"), r.get("周期")): r for r in fixes}
    rec = {"发出日": day, "当日收益率(%)": float(base.get("当日收益率") or 0),
           "特征口径": base.get("特征口径", "")}
    llm_count = 0
    for h in HORIZONS:
        row = next((r for r in rows if r.get("周期") == h), None)
        if not row:
            continue
        rec[f"{h}到期日"] = row.get("到期日", "")
        fx = fix_map.get((day, h))
        llm_level = (fx or {}).get("修正隐含点位(%)", "")
        if llm_level not in (None, ""):
            level, src = float(llm_level), "llm"
        else:
            level = float(row.get("融合隐含点位(%)") or row.get("隐含点位估算(%)") or 0)
            src = "fusion"
        rec[f"{h}预测(%)"] = level
        llm_count += 1 if src == "llm" else 0
    rec["预测来源"] = ("LLM修正" if llm_count == len(HORIZONS)
                       else "融合隐含点位" if llm_count == 0
                       else "LLM修正/融合")
    rec["更新时间"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    return rec


def style_header(ws) -> None:
    for ci, name in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=ci, value=name)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", fgColor=header_color(name))
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 32
    widths = {"发出日": 12, "当日收益率(%)": 14, "特征口径": 32, "预测来源": 18, "更新时间": 18}
    for ci, name in enumerate(HEADERS, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(name, 12)
    ws.freeze_panes = "B2"


def ensure_workbook() -> None:
    if XLSX.exists():
        return
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    style_header(ws)
    note = wb.create_sheet(NOTE_SHEET)
    lines = [
        "预测跟踪说明",
        f"起点：{START_DATE}。此前的历史回测误差过大，不再纳入本表。",
        "每行=一个发出日；h5/h10/h15/h20 各列记录该日预测的到期日与到期收益率。",
        "预测(%)：优先取当日 LLM 修正隐含点位，否则取融合隐含点位，再否则取 XGB 隐含点位。",
        "实际(%)：到期日真实的 10 年期国债收益率，等真实数据出来后手动/脚本回填。",
        "偏差(bp) =（预测 − 实际）×100；正=预测高于实际，负=预测低于实际；两列都有值时自动计算。",
        "生成/更新脚本：forecast_track/daily_track.py（同一天重复执行只覆盖当天行）。",
    ]
    for i, text in enumerate(lines, start=1):
        c = note.cell(row=i, column=1, value=text)
        c.alignment = LEFT
        if i == 1:
            c.font = Font(bold=True, size=12)
    note.column_dimensions["A"].width = 100
    wb.save(XLSX)


def upsert(rec: dict) -> None:
    ensure_workbook()
    wb = load_workbook(XLSX)
    ws = wb[SHEET]

    data: dict[str, dict] = {}
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
        if not row or not row[0]:
            continue
        day = str(row[0])[:10]
        data[day] = {HEADERS[i]: (row[i] if i < len(row) else None)
                     for i in range(len(HEADERS))}

    # 合并：预测列以本次为准，已回填的实际值/偏差保持不动（偏差会重写为公式）
    merged = dict(data.get(rec["发出日"], {}))
    merged.update(rec)
    data[rec["发出日"]] = merged

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for ri, day in enumerate(sorted(data), start=2):
        vals = data[day]
        for ci, name in enumerate(HEADERS, start=1):
            cell = ws.cell(row=ri, column=ci)
            if name.endswith("偏差(bp)"):
                head = name[:-len("偏差(bp)")]
                pred = get_column_letter(COL[f"{head}预测(%)"] + 1)
                act = get_column_letter(COL[f"{head}实际(%)"] + 1)
                cell.value = (f'=IF(AND(ISNUMBER({pred}{ri}),ISNUMBER({act}{ri})),'
                              f'ROUND(({pred}{ri}-{act}{ri})*100,1),"")')
            else:
                cell.value = vals.get(name)
            cell.border = BORDER
            cell.font = Font(size=10)
            if name in ("特征口径", "预测来源", "更新时间"):
                cell.alignment = LEFT
            else:
                cell.alignment = CENTER
            if name == "当日收益率(%)" or name.endswith("预测(%)") or name.endswith("实际(%)"):
                cell.number_format = "0.0000"
            elif name.endswith("偏差(bp)"):
                cell.number_format = "0.0"

    wb.save(XLSX)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-predict", action="store_true", help="不运行 40 预测，仅同步台账")
    ap.add_argument("--no-nn", action="store_true", help="预测时跳过 NN 支路")
    ap.add_argument("--force", action="store_true", help="忽略数据新鲜度检查，强制运行")
    args = ap.parse_args()

    if not args.force:
        asof, warn = check_freshness()
        if warn:
            print(f"[SKIP] {warn}", flush=True)
            print("       未运行预测，也未写入跟踪表；更新原始数据后重跑即可。", flush=True)
            return 3
        print(f"[0/2] 数据已更新：原始数据最新 10Y 日期 {asof}", flush=True)

    if not args.skip_predict:
        cmd = [sys.executable, "-X", "utf8", str(PREDICT_SCRIPT)]
        if args.no_nn:
            cmd.append("--no-nn")
        print("[1/2] 运行现有预测流程:", " ".join(cmd), flush=True)
        env = dict(os.environ)
        overlay = ROOT / "_torch_gpu"
        if (overlay / "torch").is_dir():
            env["PYTHONPATH"] = str(overlay) + (
                os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
        rc = subprocess.run(cmd, cwd=str(ROOT), env=env).returncode
        if rc != 0:
            print(f"[ERROR] 预测流程失败 rc={rc}，未写入跟踪表", flush=True)
            return rc
    else:
        print("[1/2] 跳过预测，直接读取现有台账", flush=True)

    ledger = read_csv_rows(LEDGER)
    if not ledger:
        print("[ERROR] 未找到预测台账 data_new/预测记录.csv", flush=True)
        return 2
    days = sorted({r.get("发出日", "") for r in ledger
                   if r.get("发出日", "") >= START_DATE})
    if not days:
        print(f"[ERROR] 台账中没有 {START_DATE} 及之后的预测记录", flush=True)
        return 2
    day = days[-1]
    if not args.force and day < prev_business_day(date.today()).isoformat():
        print(f"[SKIP] 台账最新发出日 {day} 早于最近交易日，预测未前进，不写入跟踪表", flush=True)
        return 3
    rows = [r for r in ledger if r.get("发出日") == day]
    fixes = read_csv_rows(FIXES)

    rec = build_record(day, rows, fixes)
    upsert(rec)
    print(f"[2/2] 已写入 {XLSX}：发出日 {day}，共 {len(days)} 个跟踪日", flush=True)
    for h in HORIZONS:
        print(f"      {h}: {rec.get(f'{h}到期日', '-')}  预测 {rec.get(f'{h}预测(%)', '-')}", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
