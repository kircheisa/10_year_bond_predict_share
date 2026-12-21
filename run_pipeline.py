# -*- coding: utf-8 -*-
"""一键更新并预测 —— 链路驱动脚本

背景：原 bat 里硬编码了 model_new 下的中文脚本名，一旦 bat 被以错误编码保存，
中文就变成乱码，cmd 找不到文件，每一步都报错。这里改成按"编号前缀"找脚本
（前缀是纯 ASCII），脚本名怎么变、bat 怎么存都不会再坏。

用法（一般由 一键更新并预测.bat 调用）：
    python run_pipeline.py                 # 跑完整链路
    python run_pipeline.py --skip-excel    # 忽略（bat 用，脚本本身不处理 Excel）
    python run_pipeline.py --only 30,40    # 只跑指定步骤
    python run_pipeline.py --keep-going    # 某步失败也继续跑后面的
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
DATA = BASE / "data_new"
MODEL_NEW = BASE / "model_new"
BOND_SHOW = BASE / "bond_show"
XLSX = BASE / "data_ori" / "2026_ori_data_new.xlsx"
LOG_DIR = DATA / "run_logs"


def find_script(folder: Path, prefix: str) -> Path:
    """在 folder 里按编号前缀找脚本，如 prefix='30_'"""
    cands = [p for p in folder.iterdir()
             if p.is_file() and p.suffix.lower() == ".py"
             and p.name.startswith(prefix)]
    if not cands:
        raise FileNotFoundError(f"{folder.name} / {prefix}*.py 未找到")
    return sorted(cands)[0]


def has_llm_key() -> bool:
    if os.environ.get("ZHIPU_API_KEY", "").strip():
        return True
    kf = DATA / "llm_key.txt"
    if kf.exists():
        try:
            return bool(kf.read_text(encoding="utf-8", errors="ignore").strip())
        except OSError:
            return False
    return False


# (key, 描述, 目录, 编号前缀, 参数)
STEPS = [
    ("30", "特征构建 h5", MODEL_NEW, "30_", []),
    ("30h10", "特征构建 h10", MODEL_NEW, "30_", ["--horizon", "10"]),
    ("30h15", "特征构建 h15", MODEL_NEW, "30_", ["--horizon", "15"]),
    ("30h20", "特征构建 h20", MODEL_NEW, "30_", ["--horizon", "20"]),
    ("32", "派生特征增强", MODEL_NEW, "32_", []),
    ("38", "无买卖行为特征", MODEL_NEW, "38_", []),
    ("40", "时点预测(XGB+NN)", MODEL_NEW, "40_", ["--no-nn"]),  # 隔离venv仅CPU torch，NN训练过慢；融合退化为XGB
    ("41", "大模型信息修正", MODEL_NEW, "41_", []),
    ("42", "主要因子与LLM解读", MODEL_NEW, "42_", []),
    ("43", "导出PDF", MODEL_NEW, "43_", []),
    ("44", "信号对账", MODEL_NEW, "44_", []),
    ("45c", "逐日预测实况对照", MODEL_NEW, "45c_", []),
    ("export", "刷新面板数据", BOND_SHOW, "export_", []),
]


def stream_run(cmd: list[str], log) -> int:
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    proc = subprocess.Popen(
        cmd, cwd=str(BASE), env=env,
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, encoding="utf-8", errors="replace", bufsize=1,
    )
    assert proc.stdout is not None
    for line in proc.stdout:
        line = line.rstrip("\n")
        print("   " + line, flush=True)
        log.write(line + "\n")
        log.flush()
    proc.wait()
    return proc.returncode


def main() -> int:
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument("--only", default="", help="只跑指定步骤，逗号分隔，如 30,40,43")
    ap.add_argument("--keep-going", action="store_true", help="某步失败后继续执行后续步骤")
    ap.add_argument("--skip-llm", action="store_true", help="无条件跳过 41")
    ap.add_argument("--skip-excel", action="store_true", help="忽略，供 bat 透传使用")
    args, _unknown = ap.parse_known_args()

    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    if not XLSX.exists():
        print(f"[ERROR] 原始数据不存在: {XLSX}")
        return 2

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_path = LOG_DIR / f"run_{datetime.now():%Y%m%d_%H%M%S}.log"
    log = log_path.open("w", encoding="utf-8")

    only = [x.strip() for x in args.only.split(",") if x.strip()]
    llm_ok = has_llm_key()
    py = sys.executable

    print(f"Python : {py}")
    print(f"数据   : {XLSX}")
    print(f"日志   : {log_path}")
    print(f"LLM key: {'已配置' if llm_ok else '未配置（将跳过 41，42 只用本地因子）'}")
    print()

    results: list[tuple[str, str, str, float]] = []
    failed = False
    t_all = time.time()

    for key, desc, folder, prefix, extra in STEPS:
        if only and key not in only:
            continue
        if key == "41" and (args.skip_llm or not llm_ok):
            print(f"[跳过] 41 {desc}：没有 ZHIPU_API_KEY / data_new/llm_key.txt")
            results.append((key, desc, "跳过", 0.0))
            continue

        try:
            script = find_script(folder, prefix)
        except FileNotFoundError as exc:
            print(f"[ERROR] {exc}")
            results.append((key, desc, "缺失", 0.0))
            failed = True
            if not args.keep_going:
                break
            continue

        print(f"[{key}] {desc} -> {script.name} {' '.join(extra)}")
        t0 = time.time()
        rc = stream_run([py, "-X", "utf8", "-W", "ignore", str(script)] + extra, log)
        dt = time.time() - t0
        ok = rc == 0
        results.append((key, desc, "OK" if ok else f"失败(rc={rc})", dt))
        print(f"   -> {'OK' if ok else '失败 rc=' + str(rc)}  ({dt:.1f}s)\n", flush=True)
        if not ok:
            failed = True
            log.write(f"[FAILED] {key} rc={rc}\n")
            if not args.keep_going:
                print("链路中断：该步骤失败，后续步骤依赖它的输出，已停止。")
                break

    print("=" * 60)
    print("执行汇总")
    for key, desc, status, dt in results:
        print(f"  {key:<7}{desc:<18}{status:<12}{dt:>7.1f}s")
    print(f"  总耗时 {time.time() - t_all:.1f}s")
    print("=" * 60)
    if not failed:
        print("最新产出：")
        for f in ("时点预测曲线.html", "大模型修正.csv"):
            p = DATA / "out" / f
            if p.exists():
                print(f"  {p}  ({p.stat().st_size / 1024:.0f} KB)")
        pdfs = sorted((DATA / "out").glob("时点预测曲线_*.pdf"))
        if pdfs:
            print(f"  {pdfs[-1]}  ({pdfs[-1].stat().st_size / 1024:.0f} KB)")
    log.write("\n".join(f"{k}\t{d}\t{s}\t{dt:.1f}" for k, d, s, dt in results) + "\n")
    log.close()
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
