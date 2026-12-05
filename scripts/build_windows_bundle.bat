@echo off
setlocal
cd /d "%~dp0\.."
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

where py >nul 2>&1
if %ERRORLEVEL%==0 (
    py -3 "scripts\build_windows_bundle.py" %*
    exit /b %ERRORLEVEL%
)

python "scripts\build_windows_bundle.py" %*
exit /b %ERRORLEVEL%
