# -*- coding: utf-8 -*-
"""
发布门卫：检测多个发布页 HTML 是否有变化，有变化才覆盖上传到资料库固定节点并重新发布。

由 WorkBuddy 自动化调用；token 从 stdin 首行传入（不落地、不写文件）。

用法（在 WorkBuddy 会话内）：
  printf '%s' "<token>" | python publish_check.py

每个页面独立哈希戳，只有内容变化才重新发布。
stdout 逐页打印：
  KS_PUBLISH_OK   <名称> <url>
  KS_PUBLISH_SKIP <名称> 内容未变化
  KS_PUBLISH_FAIL <名称> <原因>
只要任一页面失败，进程输出里就会出现 KS_PUBLISH_FAIL。
"""
from __future__ import annotations

import hashlib
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL_DIR = Path("C:/Users/wfzha/.workbuddy/plugins/cache/workbuddy-builtin/skill-library/0.5.9")
PY = sys.executable

IMPORT_SCRIPT = SKILL_DIR / "page" / "import_html.py"
PUBLISH_SCRIPT = SKILL_DIR / "page" / "publish_page.py"

# 发布目标：(显示名, HTML 路径, 固定节点ID, 导入文件名, 哈希戳文件)
TARGETS = [
    ("国债收益率看板",
     HERE / "publish" / "bond_dashboard_publish.html",
     "d37k914zuelQXQ8vy0nJsO",
     "10年期国债收益率研究看板.html",
     HERE / "publish" / ".last_published_hash"),
    ("时点预测曲线",
     HERE.parent / "data_new" / "out" / "时点预测曲线.html",
     "hyvcqXKpOM4K2IF0MPDs2m",
     "10年期国债时点预测曲线.html",
     HERE / "publish" / ".last_curve_hash"),
]


def run_script(script: Path, token: str, args: list[str]):
    cmd = [PY, str(script), "--token-stdin", *args]
    proc = subprocess.run(cmd, input=token, text=True, encoding="utf-8",
                          capture_output=True, timeout=300)
    return proc.returncode, proc.stdout or "", proc.stderr or ""


def publish_one(name: str, html: Path, node_id: str, file_name: str, stamp: Path, token: str) -> None:
    if not html.exists():
        print(f"KS_PUBLISH_FAIL {name} HTML 不存在：{html}")
        return

    digest = hashlib.sha256(html.read_bytes()).hexdigest()
    if stamp.exists() and stamp.read_text(encoding="utf-8").strip() == digest:
        print(f"KS_PUBLISH_SKIP {name} 内容未变化")
        return

    # 覆盖导入到固定节点（--node-block-id 沿用同一链接）
    rc, out, err = run_script(
        IMPORT_SCRIPT, token,
        ["--node-block-id", node_id, "--file-name", file_name, str(html)],
    )
    if "KS_IMPORT_OK" not in out:
        print(f"KS_PUBLISH_FAIL {name} 导入失败：" + (out.strip() or err.strip())[:200])
        return

    # 重新发布（对外定格新版本）
    rc, out, err = run_script(PUBLISH_SCRIPT, token, ["--node-id", node_id])
    if "KS_PAGE_PUBLISH" not in out:
        print(f"KS_PUBLISH_FAIL {name} 重新发布失败：" + (out.strip() or err.strip())[:200])
        return

    url = ""
    for line in out.splitlines():
        if line.startswith("KS_PAGE_PUBLISH"):
            url = line.split("\t")[-1].strip()
            break
    stamp.parent.mkdir(parents=True, exist_ok=True)
    stamp.write_text(digest, encoding="utf-8")
    print(f"KS_PUBLISH_OK {name} {url or ('https://workbuddy.link/p/' + node_id)}")


def main() -> None:
    token = sys.stdin.readline().strip()
    if not token:
        print("KS_PUBLISH_FAIL 全部 缺少凭证")
        return
    for name, html, node_id, file_name, stamp in TARGETS:
        publish_one(name, html, node_id, file_name, stamp, token)


if __name__ == "__main__":
    main()
