@echo off
setlocal
chcp 65001 >nul

set "SCRIPT_DIR=%~dp0"
set "PYTHON_EXE="
set "RUN_LOG=%SCRIPT_DIR%m3_tid_dashboard_run.log"

rem Same Python locations and priority as run_test_adaptor_usages_custom.bat.
rem DASHBOARD_PYTHON can override the automatic selection when needed.
if defined DASHBOARD_PYTHON if exist "%DASHBOARD_PYTHON%" (
    set "PYTHON_EXE=%DASHBOARD_PYTHON%"
)

if not defined PYTHON_EXE if exist "C:\Program Files\Python313\python.exe" (
    set "PYTHON_EXE=C:\Program Files\Python313\python.exe"
)

if not defined PYTHON_EXE if exist "C:\FWTools\WinPython-202103\python-3.9.5.amd64\python.exe" (
    set "PYTHON_EXE=C:\FWTools\WinPython-202103\python-3.9.5.amd64\python.exe"
)

if not defined PYTHON_EXE (
    echo Could not find Python 3.13 or WinPython 3.9.5 at the configured paths.
    echo Python 3.13: C:\Program Files\Python313\python.exe
    echo WinPython:   C:\FWTools\WinPython-202103\python-3.9.5.amd64\python.exe
    echo Or set DASHBOARD_PYTHON to the full path of python.exe.
    exit /b 1
)

if not exist "%SCRIPT_DIR%m3_tid_dashboard.py" (
    echo Missing file: "%SCRIPT_DIR%m3_tid_dashboard.py"
    echo Put this BAT beside m3_tid_dashboard.py and its template files.
    exit /b 1
)

pushd "%SCRIPT_DIR%" >nul 2>&1
if errorlevel 1 (
    echo Could not enter the script folder: "%SCRIPT_DIR%"
    exit /b 1
)

echo Using: "%PYTHON_EXE%"
echo TID history: last 30 days by default
echo MO Status: 60 through 90 by default
echo Auto-open: disabled; export files only
echo Stderr log: "%RUN_LOG%"
echo.
echo Running. Progress is displayed immediately in this window.
echo.

rem Display stdout live; capture stderr and native crash diagnostics.
set "PYTHONUNBUFFERED=1"
set "PYTHONFAULTHANDLER=1"
set "PYTHONIOENCODING=utf-8"
"%PYTHON_EXE%" -u -X faulthandler "%SCRIPT_DIR%m3_tid_dashboard.py" %* 2> "%RUN_LOG%"
set "EXIT_CODE=%ERRORLEVEL%"

echo.
if exist "%RUN_LOG%" type "%RUN_LOG%"
echo.
echo Python exit code: %EXIT_CODE%

if not "%EXIT_CODE%"=="0" (
    echo The dashboard did not finish. See the error and exit code above.
    echo Stderr log: "%RUN_LOG%"
) else (
    echo Dashboard export completed.
)

popd
echo.
exit /b %EXIT_CODE%
