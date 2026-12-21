# -*- coding: utf-8 -*-
"""
把 bond_yield_dashboard.html 构造成"单文件、可外网访问"的发布版 HTML。

产出：bond_show/publish/bond_dashboard_publish.html

做的事：
1. 内联 vendor/xlsx.full.min.js（替换 <script src="vendor/...">）
2. 内联 marked.min.js（下载不到时用极简 markdown 兜底）
3. 把 data/10_bond_rate_ori.xlsx、data/ori_data_new.xlsx 以 base64 内嵌
4. 从预测项目 CSV 生成"真实模型信号"静态快照内嵌
5. 改写数据加载函数：优先用内嵌数据，彻底不 fetch 本地文件
6. 降级新闻/AI 按钮：外网静态版给出明确提示，不 fetch 本地 8001 代理
7. 注入"静态快照"横幅，标明数据日期与来源

用法：python build_publish.py
"""
from __future__ import annotations

import base64
import csv
import json
import os
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
HTML_SRC = HERE / "html_demo" / "bond_yield_dashboard.html"
XLSX_VENDOR = HERE / "html_demo" / "vendor" / "xlsx.full.min.js"
MAIN_XLSX = HERE / "data" / "10_bond_rate_ori.xlsx"
OTHER_XLSX = HERE / "data" / "ori_data_new.xlsx"
PROJ = Path(os.environ.get("BOND_PROJECT_DIR") or str(HERE.parent))
LEDGER = PROJ / "data_new" / "预测记录.csv"
FIXES = PROJ / "data_new" / "out" / "大模型修正.csv"
BACKTEST = PROJ / "data_new" / "out" / "近一年回测准确率.csv"
OUT_DIR = HERE / "publish"
OUT_HTML = OUT_DIR / "bond_dashboard_publish.html"


def b64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("ascii")


def read_csv_rows(path: Path):
    if not path.exists():
        return []
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with path.open("r", encoding=enc, newline="") as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    return []


def build_sim_history(ledger, fixes):
    """供看板绘制历史模拟走势：各发出日信号在其到期日的隐含点位。"""
    fix_map = {(r.get("发出日"), r.get("周期")): r for r in fixes}
    out = []
    for r in ledger:
        row = {
            "发出日": r.get("发出日", ""),
            "周期": r.get("周期", ""),
            "到期日": r.get("到期日", ""),
            "当日收益率": r.get("当日收益率", ""),
            "隐含点位估算(%)": r.get("隐含点位估算(%)", ""),
            "融合隐含点位(%)": r.get("融合隐含点位(%)", ""),
        }
        fx = fix_map.get((r.get("发出日"), r.get("周期")))
        if fx:
            row["修正隐含点位(%)"] = fx.get("修正隐含点位(%)", "")
        out.append(row)
    return out


def build_signal_snapshot() -> dict:
    """复用 news_proxy.load_signal 的口径，生成静态信号快照。"""
    ledger = read_csv_rows(LEDGER)
    if not ledger:
        return {"ok": False, "error": "未找到预测台账"}
    fixes = read_csv_rows(FIXES)
    asof = max((r.get("发出日", "") for r in ledger), default="")
    rows = sorted([r for r in ledger if r.get("发出日") == asof],
                  key=lambda r: r.get("到期日", ""))
    fix_map = {r.get("周期"): r for r in fixes if r.get("发出日") == asof}

    def fnum(v):
        try:
            return float(v) if v not in (None, "") else None
        except (TypeError, ValueError):
            return None

    signals = []
    for r in rows:
        s = {
            "horizon": r.get("周期"), "maturity": r.get("到期日"),
            "xgb": fnum(r.get("下行概率")), "nn": fnum(r.get("NN概率")),
            "fusion": fnum(r.get("融合概率")),
            "fusionSignal": r.get("融合信号", ""),
            "xgbLevel": r.get("隐含点位估算(%)", ""),
            "fusionLevel": r.get("融合隐含点位(%)", ""),
        }
        fx = fix_map.get(r.get("周期"))
        if fx:
            s.update({
                "llmAdj": fnum(fx.get("LLM修正量")),
                "llmProb": fnum(fx.get("修正概率")),
                "llmSignal": fx.get("修正信号", ""),
                "llmLevel": fx.get("修正隐含点位(%)", ""),
            })
        signals.append(s)
    history = sorted(ledger, key=lambda r: (r.get("发出日", ""), r.get("周期", "")),
                     reverse=True)[:12]
    # 预测台账表：按(发出日,周期)关联 LLM 修正，与 news_proxy.py 保持一致
    fix_by_key = {(r.get("发出日"), r.get("周期")): r for r in fixes}
    for hrow in history:
        fx = fix_by_key.get((hrow.get("发出日"), hrow.get("周期")))
        if fx:
            hrow["修正概率"] = fx.get("修正概率", "")
            hrow["修正分级"] = fx.get("修正分级", "")
            hrow["修正信号"] = fx.get("修正信号", "")
    latest_fix = max(fixes, key=lambda r: r.get("发出日", "")) if fixes else None
    return {
        "ok": True, "asof": asof,
        "yieldNow": rows[0].get("当日收益率", "") if rows else "",
        "mode": rows[0].get("特征口径", "") if rows else "",
        "signals": signals, "history": history,
        "simHistory": build_sim_history(ledger, fixes),
        "llmSentiment": (latest_fix.get("债市情绪", "") if latest_fix else ""),
        "llmSentimentScope": "指修正方向，非最终信号",
        "backtestAccuracy": read_csv_rows(BACKTEST),
        "static": True,
    }


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    html = HTML_SRC.read_text(encoding="utf-8")

    # 1) 内联 xlsx vendor
    xlsx_js = XLSX_VENDOR.read_text(encoding="utf-8")
    html = html.replace(
        '<script src="vendor/xlsx.full.min.js"></script>',
        "<script>\n/* xlsx.full.min.js inlined */\n" + xlsx_js + "\n</script>",
        1,
    )

    # 2) 内联 marked（用 CDN 在线版本兜底；外网可访问 CDN，若不可访问用极简实现）
    marked_js = """
<script>
/* marked 轻量兜底：外网优先用 CDN，失败时用极简 markdown 渲染 */
</script>
<script src="https://cdn.jsdelivr.net/npm/marked/marked.min.js"></script>
<script>
if (typeof window.marked === 'undefined') {
  window.marked = { parse: function(md){
    return String(md==null?'':md)
      .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')
      .replace(/^### (.*)$/gm,'<h3>$1</h3>')
      .replace(/^## (.*)$/gm,'<h2>$1</h2>')
      .replace(/^# (.*)$/gm,'<h1>$1</h1>')
      .replace(/^\\- (.*)$/gm,'<li>$1</li>')
      .replace(/\\*\\*(.+?)\\*\\*/g,'<strong>$1</strong>')
      .replace(/\\n/g,'<br>');
  }};
}
</script>
"""
    html = html.replace(
        '<script src="https://cdn.jsdelivr.net/npm/marked/marked.min.js"></script>',
        marked_js.strip(),
        1,
    )

    # 3) 注入内嵌数据 + 静态快照标记（放在主业务脚本 <script> 之前）
    main_b64 = b64(MAIN_XLSX)
    other_b64 = b64(OTHER_XLSX)
    signal = build_signal_snapshot()
    data_date = ""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(MAIN_XLSX, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
        for r in reversed(rows):
            if r and r[0]:
                data_date = str(r[0])[:10]
                break
        wb.close()
    except Exception:
        pass
    gen_time = datetime.now().strftime("%Y-%m-%d %H:%M")

    embed_block = (
        "<script>\n"
        "/* ===== 发布版内嵌数据（由 build_publish.py 生成） ===== */\n"
        "window.__PUBLISH_MODE__ = true;\n"
        "window.__PUBLISH_META__ = " + json.dumps({
            "dataDate": data_date, "generatedAt": gen_time,
            "signalAsOf": signal.get("asof", ""),
        }, ensure_ascii=False) + ";\n"
        "window.__MAIN_XLSX_B64__ = '" + main_b64 + "';\n"
        "window.__OTHER_XLSX_B64__ = '" + other_b64 + "';\n"
        "window.__SIGNAL_SNAPSHOT__ = " + json.dumps(signal, ensure_ascii=False) + ";\n"
        "</script>\n"
    )
    # 插到主业务脚本(1746行的 <script>)之前：定位到 DEFAULT_EXCEL_PATH 所在 script 的起始
    marker = "\n<script>\nconst DEFAULT_EXCEL_PATH = '../data/10_bond_rate_ori.xlsx';"
    if marker not in html:
        raise RuntimeError("未找到主业务脚本注入锚点，构建中止")
    html = html.replace(marker, "\n" + embed_block + "<script>\nconst DEFAULT_EXCEL_PATH = '../data/10_bond_rate_ori.xlsx';", 1)

    # 4) 改写 loadDefaultExcel：优先用内嵌 base64，彻底不 fetch 本地文件
    old_load = """async function loadDefaultExcel() {
  setStatus('正在尝试读取默认 Excel 文件...');
  if (window.location.protocol === 'file:') {"""
    new_load = """async function loadDefaultExcel() {
  if (window.__PUBLISH_MODE__ && window.__MAIN_XLSX_B64__) {
    try {
      setStatus('正在读取内嵌收益率数据...');
      const bin = atob(window.__MAIN_XLSX_B64__);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      await loadWorkbookFromArrayBuffer(bytes.buffer);
      return;
    } catch (e) {
      throw new Error('内嵌收益率数据读取失败：' + e.message);
    }
  }
  setStatus('正在尝试读取默认 Excel 文件...');
  if (window.location.protocol === 'file:') {"""
    if old_load not in html:
        raise RuntimeError("未找到 loadDefaultExcel，构建中止")
    html = html.replace(old_load, new_load, 1)

    # 5) 改写 loadOtherDataWorkbook：优先用内嵌 base64
    old_other = """async function loadOtherDataWorkbook() {
  setOtherDataStatus('正在尝试读取 ori_data_new.xlsx（2026_ori_data_new 导出）...');
  const targets = [];"""
    new_other = """async function loadOtherDataWorkbook() {
  if (window.__PUBLISH_MODE__ && window.__OTHER_XLSX_B64__) {
    try {
      setOtherDataStatus('正在读取内嵌相关数据...');
      const bin = atob(window.__OTHER_XLSX_B64__);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      state.otherDataWorkbook = XLSX.read(bytes.buffer, { type: 'array', cellDates: true });
      state.otherDataActiveSheet = state.otherDataWorkbook.SheetNames?.[0] || '';
      renderOtherDataModule();
      setOtherDataStatus(`相关数据加载成功（内嵌快照），共 ${state.otherDataWorkbook.SheetNames.length} 个 Sheet。`);
      return;
    } catch (e) {
      setOtherDataStatus('内嵌相关数据读取失败：' + e.message);
      return;
    }
  }
  setOtherDataStatus('正在尝试读取 ori_data_new.xlsx（2026_ori_data_new 导出）...');
  const targets = [];"""
    if old_other not in html:
        raise RuntimeError("未找到 loadOtherDataWorkbook，构建中止")
    html = html.replace(old_other, new_other, 1)

    # 6) 改写 tryLoadApiKey：发布版不读本地 token 文件
    old_key = """async function tryLoadApiKey() {
  try {
    const response = await fetch(DEFAULT_TOKEN_PATH);"""
    new_key = """async function tryLoadApiKey() {
  if (window.__PUBLISH_MODE__) {
    updateApiKeyStatus();
    return state.apiKey;
  }
  try {
    const response = await fetch(DEFAULT_TOKEN_PATH);"""
    if old_key not in html:
        raise RuntimeError("未找到 tryLoadApiKey，构建中止")
    html = html.replace(old_key, new_key, 1)

    # 7) 降级新闻搜索：发布版直接给静态提示，不发本地代理请求
    old_news = """async function fetchBondNewsReference(forceRefresh = false) {
"""
    new_news = """async function fetchBondNewsReference(forceRefresh = false) {
  if (window.__PUBLISH_MODE__) {
    state.newsItems = [];
    state.newsStatus = '外网静态发布版不提供实时新闻检索；如需新闻，请使用本地看板。';
    renderNewsReference();
    return [];
  }
"""
    if old_news not in html:
        raise RuntimeError("未找到 fetchBondNewsReference，构建中止")
    html = html.replace(old_news, new_news, 1)

    # 8) 降级 AI 分析按钮（两处）：发布版提示改用本地看板
    for fn in ("async function generateAiAnalysis() {", "async function generateNewsAiSummary() {"):
        rep = fn + """
  if (window.__PUBLISH_MODE__) {
    setStatus('外网静态发布版不支持在线 AI 分析；请在本地看板使用。');
    return;
  }
"""
        if fn not in html:
            raise RuntimeError("未找到 " + fn + "，构建中止")
        html = html.replace(fn, rep, 1)

    # 9) 信号模块：发布版用内嵌快照，不发 /api/signal 请求
    old_sig = """  async function load() {
    const tbody = document.getElementById('signalTableBody');
    try {
      const res = await fetch(`${PROXY}/api/signal`, { cache: 'no-store' });
      const data = await res.json();
      if (!data.ok) throw new Error(data.error || '接口返回异常');"""
    new_sig = """  async function load() {
    const tbody = document.getElementById('signalTableBody');
    try {
      let data;
      if (window.__PUBLISH_MODE__ && window.__SIGNAL_SNAPSHOT__) {
        data = window.__SIGNAL_SNAPSHOT__;
      } else {
        const res = await fetch(`${PROXY}/api/signal`, { cache: 'no-store' });
        data = await res.json();
      }
      if (!data.ok) throw new Error(data.error || '接口返回异常');"""
    if old_sig not in html:
        raise RuntimeError("未找到信号模块 load，构建中止")
    html = html.replace(old_sig, new_sig, 1)

    # 10) 发布版信号表头加"静态快照"字样
    html = html.replace(
        "document.getElementById('sigMode').textContent = data.mode || '';",
        "document.getElementById('sigMode').textContent = (data.mode || '') + (data.static ? ' · 静态快照' : '');",
        1,
    )

    # 11) 注入顶部横幅（发布版专用）：数据日期、生成时间、静态说明
    banner = """
<script>
(function(){
  if (!window.__PUBLISH_MODE__) return;
  var m = window.__PUBLISH_META__ || {};
  var bar = document.createElement('div');
  bar.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:99999;background:#0f172a;color:#e2e8f0;'
    + 'font:13px/1.6 -apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",sans-serif;'
    + 'padding:7px 16px;text-align:center;box-shadow:0 1px 6px rgba(0,0,0,.18);';
  bar.textContent = '10年期国债收益率研究看板 · 静态发布版 ｜ 数据截至 ' + (m.dataDate || '—')
    + ' ｜ 信号 ' + (m.signalAsOf || '—') + ' ｜ 生成于 ' + (m.generatedAt || '—')
    + ' ｜ 新闻/AI 分析请使用本地看板';
  document.addEventListener('DOMContentLoaded', function(){ document.body.insertBefore(bar, document.body.firstChild); });
})();
</script>
"""
    # 注意：xlsx.min.js 内嵌代码里含字面量 "</body></html>"(导出HTML模板)，
    # 必须用 rfind 定位真正的结尾 </body>，否则会把横幅插进库代码中间导致语法错误。
    close_pos = html.rfind("</body>")
    if close_pos < 0:
        raise RuntimeError("未找到结尾 </body>，构建中止")
    html = html[:close_pos] + banner + "\n" + html[close_pos:]

    OUT_HTML.write_text(html, encoding="utf-8")
    size_mb = OUT_HTML.stat().st_size / 1e6
    print(f"[OK] 发布版已生成: {OUT_HTML}")
    print(f"     大小: {size_mb:.2f} MB")
    print(f"     数据日期: {data_date or '未知'}  信号发出日: {signal.get('asof', '无')}")


if __name__ == "__main__":
    main()
