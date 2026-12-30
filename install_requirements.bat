@echo off
setlocal
chcp 65001 >nul
pushd "%~dp0"
if errorlevel 1 exit /b 1
call "%~dp0select_python.bat"
if errorlevel 1 (
  echo Python not found. Set DASHBOARD_PYTHON to the full path of python.exe.
  popd
  pause
  exit /b 1
)
echo Installing packages for "%DASH_PY%"
"%DASH_PY%" -m pip install -r "%~dp0requirements.txt"
set "DASH_RESULT=%ERRORLEVEL%"
popd
pause
exit /b %DASH_RESULT%
