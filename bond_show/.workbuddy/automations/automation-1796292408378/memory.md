# 国债看板每日9点更新与发布 — 执行记录

## 2026-12-04 09:03 (首次记录)
- 数据更新：daily_pipeline.py 后台运行成功，bat exit code = 0，耗时约 6分40秒；日志详见 server_logs/daily_update.log。
- 发布：publish_check.py 检测到两个页面均有变化，两个节点均 KS_PUBLISH_OK（看板 + 时点预测曲线）。
- 结果：无失败、无重试；固定公网链接已提供给用户。

## 2026-12-07 调度调整（用户确认）
- WorkBuddy 自动化改为 09:15 发布专用，不再运行 daily_pipeline.py；名称改为“国债看板每日9点15分发布”。
- Windows 计划任务 `BondForecast_Daily9_Update` 仍 09:00 运行，但脚本 `每日九点_更新预测.ps1` 改为调用完整 `daily_pipeline.py`（anaconda python），取消 `--skip-excel`，会刷新 Excel/Wind 后跑完整预测链。
- `daily_pipeline.py` 增加数据新鲜度校验：周末跳过；工作日若刷新后原始表 10Y 最新有效日期未前进，返回非 0 并停止发布。

## 2026-12-08 执行（发布专用）
- 前置：09:00 Windows 计划任务负责刷新，本自动化未运行 daily_pipeline.py、未重复刷新数据。
- 发布：publish_check.py 检测两个固定页面均有变化，看板与时点预测曲线均 KS_PUBLISH_OK，无失败、无重试。
- 结果：两个固定公网链接已提供给用户。

## 2026-12-09 执行（发布专用）
- 前置：仅执行发布检查，未运行 daily_pipeline.py、未重复刷新数据。
- 发布：publish_check.py 检测两个页面哈希均未变化，看板与时点预测曲线均 KS_PUBLISH_SKIP，无失败、无重试；固定节点沿用上一版本。
- 结果：两个固定公网链接已提供给用户。
