# -*- coding: utf-8 -*-
"""汇总四个期限的滚动 OOS，生成看板用的「近一年回测准确率.csv」。

输入：
  data_new/out/bt_h{h}_test_predictions.csv      21 脚本 XGB OOS
  model_nn/out/bt_h{h}_nnv2_test_predictions.csv 17 脚本 NN OOS（--tag bt_h{h}）

口径：
  - 窗口取四个期限共同可得的最近 365 天，显式写入 CSV 的 window 列；
  - 融合概率 = (XGB proba_down + NN proba_down) / 2，阈值 0.5 判方向；
  - 准确率按逐日信号 == label 计算，含走平样本（与 21 脚本分年口径一致）；
  - 多数类基线 = max(下行占比, 1 - 下行占比)，用于判断 Acc 是否只是跟涨/跟跌；
  - LLM 修正依赖逐日新闻，无历史回测，统一标「待积累」。

输出：data_new/out/近一年回测准确率.csv（由 build_publish.py / news_proxy.py 读取）
"""
from __future__ import annotations

import csv
from datetime import date, timedelta
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "data_new" / "out"
NN_OUT = BASE / "model_nn" / "out"
HORIZONS = (5, 10, 15, 20)


def read_pred(path: Path):
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return {
            r["date"]: (int(r["y_true"]), float(r["proba_down"]))
            for r in csv.DictReader(f)
        }


def pct(v: float) -> str:
    return f"{v * 100:.1f}%"


def main() -> None:
    data = {}
    for h in HORIZONS:
        xg = OUT / f"bt_h{h}_test_predictions.csv"
        nn = NN_OUT / f"bt_h{h}_nnv2_test_predictions.csv"
        if not xg.exists() or not nn.exists():
            raise SystemExit(f"缺少回测文件：{xg.name} 或 {nn.name}")
        xd, nd = read_pred(xg), read_pred(nn)
        common = sorted(set(xd) & set(nd))
        if not common:
            raise SystemExit(f"h{h} 的 XGB/NN OOS 无重叠日期")
        data[h] = (xd, nd, common)

    end = date.fromisoformat(min(v[2][-1] for v in data.values()))
    start = end - timedelta(days=365)
    window = f"{start.isoformat()}~{end.isoformat()}"

    rows = []
    for h in HORIZONS:
        xd, nd, common = data[h]
        days = [d for d in common if start <= date.fromisoformat(d) <= end]
        n = len(days)
        y = [xd[d][0] for d in days]
        xgb_hit = sum(int((xd[d][1] >= 0.5) == xd[d][0]) for d in days)
        nn_hit = sum(int((nd[d][1] >= 0.5) == xd[d][0]) for d in days)
        fusion_hit = sum(
            int(((xd[d][1] + nd[d][1]) / 2 >= 0.5) == xd[d][0]) for d in days
        )
        down_ratio = sum(y) / n
        baseline = max(down_ratio, 1 - down_ratio)
        rows.append({
            "horizon": f"h{h}", "window": window, "n": str(n),
            "xgb": pct(xgb_hit / n), "nn": pct(nn_hit / n),
            "fusion": pct(fusion_hit / n), "baseline": pct(baseline),
            "llm": "待积累",
        })

    dst = OUT / "近一年回测准确率.csv"
    with dst.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    print(f"[OK] {dst}  窗口 {window}")
    for r in rows:
        print(f"  {r['horizon']}: n={r['n']}  XGB={r['xgb']}  NN={r['nn']}  "
              f"融合={r['fusion']}  基线={r['baseline']}  LLM={r['llm']}")


if __name__ == "__main__":
    main()
