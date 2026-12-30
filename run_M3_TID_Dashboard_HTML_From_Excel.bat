@echo off
setlocal
rem Rebuild HTML/display data from the existing Excel; do not query Oracle.
call "%~dp0run_M3_TID_Dashboard.bat" --html-from-excel %*
set "EXPORT_RESULT=%ERRORLEVEL%"
exit /b %EXPORT_RESULT%
