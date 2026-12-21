# 看板常驻服务守护脚本
# 静态页面服务 :8000（服务目录 bond_show）+ 新闻/真实信号代理 :8001
# 任一端口没有监听时自动拉起，供局域网其他人浏览
# 日志：bond_show\server_logs\service_<日期>.log

$ErrorActionPreference = 'Continue'
$Dir    = 'D:\Python\10_year_bond_show-main\10_year_bond_show-main\bond_show'
$Proj   = 'D:\Python\10_year_bond_show-main\10_year_bond_show-main'
$Py     = 'C:\Users\wfzha\.workbuddy\binaries\python\envs\default\Scripts\python.exe'
$LogDir = Join-Path $Dir 'server_logs'
if (-not (Test-Path -LiteralPath $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }
$LogFile = Join-Path $LogDir ('service_{0}.log' -f (Get-Date -Format 'yyyyMMdd'))

function Write-SvcLog([string]$msg) {
  Add-Content -LiteralPath $LogFile -Value ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg) -Encoding UTF8
}

function Test-PortOpen([int]$port) {
  $c = @(Get-NetTCPConnection -State Listen -LocalPort $port -ErrorAction SilentlyContinue)
  return ($c.Count -gt 0)
}

$env:BOND_PROJECT_DIR = $Proj
[Console]::OutputEncoding = [Text.Encoding]::UTF8

Write-SvcLog '看板守护进程启动'
while ($true) {
  if (-not (Test-PortOpen 8000)) {
    try {
      Start-Process -FilePath $Py -ArgumentList '-m', 'http.server', '8000', '--bind', '0.0.0.0' `
        -WorkingDirectory $Dir -WindowStyle Hidden `
        -RedirectStandardOutput (Join-Path $LogDir 'static_stdout.log') `
        -RedirectStandardError (Join-Path $LogDir 'static_stderr.log')
      Write-SvcLog '静态服务 8000 已拉起'
    } catch { Write-SvcLog ('静态服务拉起失败：' + $_.Exception.Message) }
  }
  if (-not (Test-PortOpen 8001)) {
    try {
      Start-Process -FilePath $Py -ArgumentList 'news_proxy.py' -WorkingDirectory $Dir -WindowStyle Hidden `
        -RedirectStandardOutput (Join-Path $LogDir 'proxy_stdout.log') `
        -RedirectStandardError (Join-Path $LogDir 'proxy_stderr.log')
      Write-SvcLog '信号/新闻代理 8001 已拉起'
    } catch { Write-SvcLog ('代理拉起失败：' + $_.Exception.Message) }
  }
  if (-not (Test-PortOpen 8080)) {
    try {
      Start-Process -FilePath $Py -ArgumentList 'dashboard_gateway.py' -WorkingDirectory $Dir -WindowStyle Hidden `
        -RedirectStandardOutput (Join-Path $LogDir 'gateway_stdout.log') `
        -RedirectStandardError (Join-Path $LogDir 'gateway_stderr.log')
      Write-SvcLog '统一入口网关 8080 已拉起'
    } catch { Write-SvcLog ('网关拉起失败：' + $_.Exception.Message) }
  }
  Start-Sleep -Seconds 15
}
