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
"""
from __future__ import annotations

import argparse
import csv
import subprocess
import sys
from datetime import datetime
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
                pred = get_column_letter(COL[f"{name[:-len('偏差(bp)')]}预测(%)"])
                act = get_column_letter(COL[f"{name[:-len('偏差(bp)')]}实际(%)"])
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
    args = ap.parse_args()

    if not args.skip_predict:
        cmd = [sys.executable, "-X", "utf8", str(PREDICT_SCRIPT)]
        if args.no_nn:
            cmd.append("--no-nn")
        print("[1/2] 运行现有预测流程:", " ".join(cmd), flush=True)
        rc = subprocess.run(cmd, cwd=str(ROOT)).returncode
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
