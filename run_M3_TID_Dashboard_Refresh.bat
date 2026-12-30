@echo off
setlocal
rem Reload all Oracle rows and rebuild the current incremental cache profile.
call "%~dp0run_M3_TID_Dashboard.bat" --refresh %*
set "REFRESH_RESULT=%ERRORLEVEL%"
exit /b %REFRESH_RESULT%
