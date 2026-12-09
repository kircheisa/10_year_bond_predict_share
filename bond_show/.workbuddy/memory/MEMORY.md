# 项目长期记忆（bond_show）

## 发布链路
- 页面模板：`html_demo/bond_yield_dashboard.html`；发布版由 `build_publish.py` 生成到 `publish/bond_dashboard_publish.html`。改页面必须先改模板，再重建发布版。
- 发布固定节点：看板 `d37k914zuelQXQ8vy0nJsO`，曲线 `hyvcqXKpOM4K2IF0MPDs2m`。`publish_check.py` 按哈希变化决定覆盖发布；token 通过 stdin 首行传入，不落文件、不在回复里输出。
- 每日调度（2026-12-07 起）：Windows 计划任务 `BondForecast_Daily9_Update` 09:00 调用完整 `daily_pipeline.py`（anaconda python，含 Excel/Wind 刷新、预测链、重建发布页）；`daily_pipeline.py` 校验刷新后 10Y 最新有效日期必须前进，周末跳过、未前进返回非0。WorkBuddy 自动化改为 09:15 发布专用，只跑 `publish_check.py`；曲线页通常未变化会跳过。

## 前端坑
- JS 里周期字段是 `h5`/`h10` 字符串，`parseInt("h5",10)` 返回 `NaN`。必须写成 `parseInt(String(s.horizon||'').replace(/^h/i,''),10)` 并加 `isFinite` 保护。2026-12-04 前向隐含点位射线画到左边就是这个问题。
- SVG 放进 `align-items:stretch` 的 flex 容器会被拉高，默认 `preserveAspectRatio=xMidYMid meet` 会产生上下留白。图表容器用 `align-items:flex-start` + SVG `width:100%;height:auto;display:block`，不要用 stretch。
- “LLM消息面倾向”的“偏多/偏空”指消息面对四个周期下行概率的**修正方向**，不是某日/某期限的最终信号；h5 基准低时修正后仍可能显示上行(债跌)。页面小字已写“指修正方向，非最终信号”。
- 前向图（2026-12-09 改版）：SVG viewBox 用 `H=540`（原 400）消除右栏等高留白；模拟走势线来自 `window.__sigData.simHistory`（由 `build_publish.py` / `news_proxy.py` 注入全部台账行），按到期日去重、优先 LLM 修正点位，只是历史信号到期点连线，不是逐日模型输出，页面小字已注明。

## 回测准确率口径
- 现成 `24-26分年准确率.csv` / `xgbv4*_test_predictions.csv` 只有 h10/h15/h20 的 XGB OOS；h5、NN、融合、LLM 需补跑。
- 补跑方式：21脚本生成 XGB OOS（`43v4nb_features.csv` + 对应标签，`--purge h`）；17脚本用 GPU（`PYTHONPATH=_torch_gpu`）补跑近5 folds 的 NN OOS，配置对齐40脚本（top30/hidden64/lr5e-4/3 seeds/1260d，新增 `--label-horizon`）；`model_new/46_生成近一年回测准确率.py` 汇总共同可得365天窗口到 `data_new/out/近一年回测准确率.csv`。
- 展示准确率必须同时给出“多数类基线”。当前结果：h5 融合60.9%/基线57.2%，h10 58.0%/66.3%，h15 47.7%/67.1%，h20 51.9%/71.2%；除 h5 外未跑赢基线，不能只报 Acc。
- LLM 修正依赖逐日新闻，无历史回测，看板统一标“待积累”。

## 代码同步（2026-12-08 起）
- 用户要求：每次更新完代码都要同步到 GitHub `https://github.com/kircheisa/10_year_bond_predict_share`。
- 本地镜像仓库：`D:\Python\10_year_bond_show-main\10_year_bond_predict_share`；只上传源码、页面模板、脚本与 README，排除数据、日志、密钥、`.workbuddy`、发布版 HTML 和 `__pycache__`（见该仓库 `.gitignore`）。
- 当前状态：本地提交 `1e00c5c 初始同步：国债预测与看板代码`（31 文件）；2026-12-09 新增 `f966faa 前向隐含点位图：消除空白并新增实际/模拟双线`（3 文件）。`git push` 因 GitHub 无写凭据仍卡住（已终止挂起的 push 进程）；需要用户连接 GitHub Connector 或在本地完成 Git Credential Manager 登录后再推。
