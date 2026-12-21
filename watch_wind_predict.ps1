# Wind 事件驱动检查（一次性，由计划任务每15分钟调用）
# 当天用户任意时间打开 Wind，且台账还没记过 → 跑一次"只记预测"（40/41/45c，不碰网页）
# 每天最多记一次；用 .wind_predict_done 标记日期防止重复
# 日志：data_new\run_logs\wind_watch.log

$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$Proj    = 'D:\Python\10_year_bond_show-main\10_year_bond_show-main'
$Py      = 'C:\Users\wfzha\.workbuddy\binaries\python\envs\default\Scripts\python.exe'
$LogDir  = Join-Path $Proj 'data_new\run_logs'
$LogFile = Join-Path $LogDir 'wind_watch.log'
$Marker  = Join-Path $LogDir '.wind_predict_done'
$Status  = Join-Path $Proj '预测状态.py'
$Refresh = Join-Path $Proj 'bond_show\refresh_excel.py'
$Pipe    = Join-Path $Proj 'run_pipeline.py'
if (-not (Test-Path -LiteralPath $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }

function Log($m) { Add-Content -LiteralPath $LogFile -Value ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m) -Encoding UTF8 }
function Get-Status {
  $env:PYTHONHOME=''; $env:PYTHONPATH=''
  (& $Py -X utf8 $Status 2>$null | Select-Object -Last 1)
}

$today = Get-Date -Format 'yyyy-MM-dd'
$done = ''
if (Test-Path -LiteralPath $Marker) { $done = (Get-Content -LiteralPath $Marker -Raw).Trim() }
if ($done -eq $today) { exit 0 }                       # 今天已记过，直接退出

if (@(Get-Process -Name wmain -ErrorAction SilentlyContinue).Count -eq 0) { exit 0 }  # Wind 没开，退出

Log '检测到 Wind 已开、今日未记，检查数据状态'
$st = Get-Status
if ($st -eq 'OK') {
  Set-Content -LiteralPath $Marker -Value $today -Encoding ASCII -NoNewline
  Log '台账已是最新（今日无新数据或周末），标记完成'
  exit 0
}
if ($st -ne 'NEED') { Log ("状态检查异常：" + $st); exit 0 }

Log '状态 NEED：刷新 Wind 并跑预测记录（不碰网页）'
$env:PYTHONHOME=''; $env:PYTHONPATH=''; $env:BOND_PROJECT_DIR=$Proj
& $Py -X utf8 $Refresh 2>&1 | ForEach-Object { Log ('  refresh: ' + $_) }
& $Py -X utf8 $Pipe --only 40,41,45c 2>&1 | ForEach-Object { Log ('  predict: ' + $_) }
$st2 = Get-Status
if ($st2 -eq 'OK') {
  Set-Content -LiteralPath $Marker -Value $today -Encoding ASCII -NoNewline
  Log '预测记录完成，台账已追上原始数据，标记今日已记'
} else {
  Log ("跑完状态仍为 " + $st2 + "，不标记，下次重试")
}
exit 0
