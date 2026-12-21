# -*- coding: utf-8 -*-
"""Wind 事件驱动检查（由计划任务每15分钟以 pythonw.exe 无窗口调用，替代 watch_wind_predict.ps1）。

逻辑与原 ps1 完全一致：
1) 当天已记（data_new/run_logs/.wind_predict_done = 今天）→ 直接退出
2) Wind 主程序 wmain.exe 未运行 → 直接退出
3) 预测状态.py 返回 NEED → 跑 refresh_excel.py + run_pipeline.py --only 40,41,45c（不碰网页）
4) 跑完状态 OK → 写今日标记；否则不标记，下个周期重试
日志：data_new/run_logs/wind_watch.log

所有子进程均带 CREATE_NO_WINDOW，全程无任何窗口弹出。
"""
import os
import subprocess
import datetime
from pathlib import Path

PROJ = Path(r"D:\Python\10_year_bond_show-main\10_year_bond_show-main")
PY = Path(r"C:\Users\wfzha\.workbuddy\binaries\python\envs\default\Scripts\python.exe")
LOG_DIR = PROJ / "data_new" / "run_logs"
LOG = LOG_DIR / "wind_watch.log"
MARKER = LOG_DIR / ".wind_predict_done"
STATUS = PROJ / "预测状态.py"
REFRESH = PROJ / "bond_show" / "refresh_excel.py"
PIPE = PROJ / "run_pipeline.py"
CREATE_NO_WINDOW = 0x08000000


def log(msg):
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        with open(LOG, "a", encoding="utf-8") as f:
            f.write("[%s] %s\n" % (datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        pass


def _env():
    env = dict(os.environ)
    env["PYTHONHOME"] = ""
    env["PYTHONPATH"] = ""
    env["PYTHONIOENCODING"] = "utf-8"
    return env


def run(args, timeout=3600):
    return subprocess.run(args, cwd=str(PROJ), env=_env(), capture_output=True,
                          creationflags=CREATE_NO_WINDOW, timeout=timeout)


def get_status():
    try:
        p = run([str(PY), "-X", "utf8", str(STATUS)], timeout=300)
        out = (p.stdout or b"").decode("utf-8", "replace").strip().splitlines()
        return out[-1].strip() if out else ""
    except Exception as e:
        return "ERR:%r" % e


def wind_running():
    try:
        p = subprocess.run(["tasklist", "/FI", "IMAGENAME eq wmain.exe", "/FO", "CSV", "/NH"],
                           capture_output=True, creationflags=CREATE_NO_WINDOW, timeout=30)
        return "wmain.exe" in (p.stdout or b"").decode("gbk", "replace")
    except Exception:
        return False


def main():
    today = datetime.date.today().isoformat()
    try:
        done = MARKER.read_text(encoding="ascii").strip()
    except Exception:
        done = ""
    if done == today:
        return  # 今天已记过，直接退出

    if not wind_running():
        return  # Wind 没开，退出

    log("检测到 Wind 已开、今日未记：先刷新原始表（拉 Wind 最新行情），再判断是否记预测")
    env = _env()
    env["BOND_PROJECT_DIR"] = str(PROJ)
    try:
        p = subprocess.run([str(PY), "-X", "utf8", str(REFRESH)], cwd=str(PROJ), env=env,
                           capture_output=True, creationflags=CREATE_NO_WINDOW, timeout=3600)
        out = ((p.stdout or b"") + (p.stderr or b"")).decode("utf-8", "replace")
        for line in out.splitlines()[-60:]:
            log("  refresh: " + line.rstrip())
    except Exception as e:
        log("  refresh 异常: %r" % e)

    st = get_status()
    if st == "OK":
        MARKER.write_text(today, encoding="ascii")
        log("台账已是最新（今日无新数据或周末），标记完成")
        return
    if st != "NEED":
        log("状态检查异常：" + st)
        return

    log("状态 NEED：跑预测记录（不碰网页）")
    try:
        p = subprocess.run([str(PY), "-X", "utf8", str(PIPE), "--only", "40,41,45c"], cwd=str(PROJ), env=env,
                           capture_output=True, creationflags=CREATE_NO_WINDOW, timeout=3600)
        out = ((p.stdout or b"") + (p.stderr or b"")).decode("utf-8", "replace")
        for line in out.splitlines()[-100:]:
            log("  predict: " + line.rstrip())
    except Exception as e:
        log("  predict 异常: %r" % e)

    st2 = get_status()
    if st2 == "OK":
        MARKER.write_text(today, encoding="ascii")
        log("预测记录完成，台账已追上原始数据，标记今日已记")
    else:
        log("跑完状态仍为 %s，不标记，下次重试" % st2)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        log("脚本异常: %r" % e)
