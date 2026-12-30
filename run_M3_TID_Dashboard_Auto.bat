@echo off
setlocal
chcp 65001 >nul
pushd "%~dp0"
if errorlevel 1 exit /b 1
call "%~dp0select_python.bat"
if errorlevel 1 (
  echo Python not found. Set DASHBOARD_PYTHON to the full path of python.exe.
  popd
  exit /b 1
)
"%DASH_PY%" "%~dp0m3_tid_dashboard.py" %*
set "DASH_RESULT=%ERRORLEVEL%"
popd
exit /b %DASH_RESULT%
