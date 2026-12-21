# 每日 09:00 定时任务：无人值守刷新 Excel/Wind + 跑通预测链路
# 调用 bond_show\daily_pipeline.py：会打开 2026_ori_data_new.xlsx 执行 RefreshAll 并保存，
# 再跑完整 30/32/38/40/41/42/43/44 链路，刷新 bond_show\data 下的面板数据。
# 刷新后若 10Y 最新有效日期没有前进，daily_pipeline.py 会返回非 0，后续不应发布旧快照。
# 日志：data_new\run_logs\bat_stdout_<时间戳>.log 与 server_logs\daily_update.log

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$Proj   = 'D:\Python\10_year_bond_show-main\10_year_bond_show-main'
$LogDir = Join-Path $Proj 'data_new\run_logs'
if (-not (Test-Path -LiteralPath $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }
$Stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$py       = 'C:\Users\wfzha\.workbuddy\binaries\python\envs\default\Scripts\python.exe'
$pipeline = Join-Path $Proj 'bond_show\daily_pipeline.py'
$batOut = Join-Path $LogDir ("bat_stdout_{0}.log" -f $Stamp)
$batErr = Join-Path $LogDir ("bat_stderr_{0}.log" -f $Stamp)
$stub   = Join-Path $env:TEMP ("pause_stub_{0}.txt" -f $Stamp)

Set-Content -LiteralPath $stub -Value '' -Encoding ASCII -NoNewline

$proc = Start-Process -FilePath $py `
  -ArgumentList '-X', 'utf8', ('"{0}"' -f $pipeline) `
  -WorkingDirectory $Proj `
  -RedirectStandardInput $stub `
  -RedirectStandardOutput $batOut `
  -RedirectStandardError $batErr `
  -NoNewWindow -Wait -PassThru

exit $proc.ExitCode
