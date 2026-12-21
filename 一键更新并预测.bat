@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

set "PY=C:\Users\wfzha\.workbuddy\binaries\python\envs\default\Scripts\python.exe"
set "XLSX=%~dp0data_ori\2026_ori_data_new.xlsx"

if not exist "%PY%" (
  echo [ERROR] Python not found: %PY%
  echo         Edit the "set PY=..." line at the top of this .bat, then run again.
  pause
  exit /b 1
)

if /i "%~1"=="--skip-excel" goto chain

echo [1/3] Opening raw data in Excel...
start "" "C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE" "%XLSX%"

echo [2/3] Waiting 30s for Excel to load / paste new data...
rem 用 ping 延时替代 timeout：PATH 里若有 GNU timeout 会劫持 "timeout /t"
ping -n 31 127.0.0.1 >nul

echo [3/3] Saving and closing the workbook via Excel COM...
rem 用 Python/pywin32 按完整路径刷新保存，避免 GetActiveObject 抓错 Excel 实例
"%PY%" -X utf8 "%~dp0bond_show\refresh_excel.py"
ping -n 4 127.0.0.1 >nul

:chain
rem _torch_gpu 下的 GPU torch DLL 加载失败；venv 自带可用 CPU torch，不再注入该路径
rem if exist "%~dp0_torch_gpu\torch" set "PYTHONPATH=%~dp0_torch_gpu"
echo [4/5] Feature rebuild + prediction chain (30/32/38/40/41/42/43/44)...
"%PY%" -X utf8 "%~dp0run_pipeline.py" --keep-going %*
set "RC=%ERRORLEVEL%"

echo [5/7] Refresh dashboard data files (export_ori_data.py)...
if "%RC%"=="0" (
  pushd "%~dp0bond_show"
  "%PY%" -X utf8 export_ori_data.py
  set "ERC=!ERRORLEVEL!"
  popd
  if not "!ERC!"=="0" (
    echo [WARN] export_ori_data.py failed, exit code !ERC! - web publish may use stale data.
  )
) else (
  echo [SKIP] prediction chain failed, skip data refresh.
)

echo [6/7] Rebuild single-file web dashboard (build_publish.py)...
if exist "%~dp0bond_show\build_publish.py" (
  pushd "%~dp0bond_show"
  "%PY%" -X utf8 build_publish.py
  set "BRC=!ERRORLEVEL!"
  popd
  if "!BRC!"=="0" (
    echo [OK] Web dashboard rebuilt: bond_show\publish\bond_dashboard_publish.html
    echo [INFO] WorkBuddy scheduled task will publish changes to the fixed link.
  ) else (
    echo [WARN] build_publish.py failed, exit code !BRC!.
  )
) else (
  echo [WARN] build_publish.py not found, skip web rebuild.
)

echo [7/7] Finished.
if "%RC%"=="0" (
  echo [OK] Latest outputs are in data_new\out ^(curve HTML + dated PDF^).
) else (
  echo [FAILED] exit code %RC% - see the step log in data_new\run_logs
)
if not "%SCHEDULED%"=="1" pause
exit /b %RC%
