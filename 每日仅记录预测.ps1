# 每日后台静默任务：只记录预测数据，不更新网页
# 与已禁用的「每日九点_更新预测.ps1」区别：
#   - 本脚本刷新 Wind 原始表 + 跑 40/41/45（预测、LLM修正、干净台账）
#   - 不跑 export_ori_data.py / build_publish.py，绝不改 bond_show/data/*.xlsx 与网页文件
#   - 网页更新完全由用户手动发起（见 MEMORY.md）
# 依赖：Wind 终端已登录；隔离 venv python
# 日志：data_new/run_logs/only_predict_*.log

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$Proj   = 'D:\Python\10_year_bond_show-main\10_year_bond_show-main'
$LogDir = Join-Path $Proj 'data_new\run_logs'
if (-not (Test-Path -LiteralPath $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }
$Stamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
$py     = 'C:\Users\wfzha\.workbuddy\binaries\python\envs\default\Scripts\python.exe'
$refresh = Join-Path $Proj 'bond_show\refresh_excel.py'
$pipe   = Join-Path $Proj 'run_pipeline.py'
$outLog = Join-Path $LogDir ("only_predict_{0}.log" -f $Stamp)

function Log($m) { Add-Content -LiteralPath $outLog -Value ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m) -Encoding UTF8 }

Log '=== 仅记录预测 任务启动 ==='

# 1) 刷新原始 Wind 工作簿（需要 Wind 终端已登录）
Log '刷新 Excel/Wind 原始表...'
& $py -X utf8 $refresh *>&1 | ForEach-Object { Log $_ }
if ($LASTEXITCODE -ne 0) {
  Log 'Excel 刷新失败（Wind 可能未登录）；仍继续尝试预测（若数据未前进则发出日不变）'
}

# 2) 只跑 40/41/45：预测 + LLM修正 + 干净对照台账；不碰网页
#    --only 保证不跑 export/build_publish；--no-nn 已在 run_pipeline 的 step40 默认参数里
Log '跑预测链 40/41/45c（不含网页刷新）...'
& $py -X utf8 $pipe --only 40,41,45c *>&1 | ForEach-Object { Log $_ }
$rc = $LASTEXITCODE
Log ("预测链退出码 = " + $rc)
Log '=== 仅记录预测 任务结束 ==='
exit $rc
