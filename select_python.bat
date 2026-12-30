@echo off
rem Called by the launcher. Never change HOME or other system variables.
set "DASH_PY="
if defined DASHBOARD_PYTHON if exist "%DASHBOARD_PYTHON%" set "DASH_PY=%DASHBOARD_PYTHON%"
if defined DASH_PY exit /b 0
for %%P in (
  "C:\Program Files\Python313\python.exe"
  "C:\FWTools\WinPython-202103\python-3.9.5.amd64\python.exe"
  "C:\WinPython-202103\python-3.9.5.amd64\python.exe"
  "C:\WPy64-3950\python-3.9.5.amd64\python.exe"
  "C:\WinPython\python-3.9.5.amd64\python.exe"
) do if not defined DASH_PY if exist "%%~P" set "DASH_PY=%%~P"
if defined DASH_PY exit /b 0
for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do if not defined DASH_PY if exist "%%P" set "DASH_PY=%%P"
if defined DASH_PY exit /b 0
for /f "delims=" %%P in ('python -c "import sys; print(sys.executable)" 2^>nul') do if not defined DASH_PY if exist "%%P" set "DASH_PY=%%P"
if not defined DASH_PY exit /b 1
exit /b 0
