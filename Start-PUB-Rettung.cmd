@echo off
setlocal
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

REM 1. Standalone EXE in bundle (zero Python required)
if exist "%~dp0app\PUB-Rettung\PUB-Rettung.exe" goto :bundle_app
if exist "%~dp0dist\PUB-Rettung\PUB-Rettung.exe" goto :dist_app
if exist "%~dp0PUB-Rettung.exe" goto :root_app
goto :try_py

:bundle_app
if "%~1"=="" (
    start "" "%~dp0app\PUB-Rettung\PUB-Rettung.exe"
    exit /b 0
)
if exist "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" goto :bundle_cli
"%~dp0app\PUB-Rettung\PUB-Rettung.exe" %*
exit /b %ERRORLEVEL%

:bundle_cli
"%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" %*
exit /b %ERRORLEVEL%

:dist_app
if "%~1"=="" (
    start "" "%~dp0dist\PUB-Rettung\PUB-Rettung.exe"
    exit /b 0
)
if exist "%~dp0dist\PUB-Rettung\PUB-Rettung-CLI.exe" goto :dist_cli
"%~dp0dist\PUB-Rettung\PUB-Rettung.exe" %*
exit /b %ERRORLEVEL%

:dist_cli
"%~dp0dist\PUB-Rettung\PUB-Rettung-CLI.exe" %*
exit /b %ERRORLEVEL%

:root_app
if "%~1"=="" (
    start "" "%~dp0PUB-Rettung.exe"
    exit /b 0
)
if exist "%~dp0PUB-Rettung-CLI.exe" goto :root_cli
"%~dp0PUB-Rettung.exe" %*
exit /b %ERRORLEVEL%

:root_cli
"%~dp0PUB-Rettung-CLI.exe" %*
exit /b %ERRORLEVEL%

REM 2. Python + PySide6 GUI / CLI (if available locally)
:try_py
where py >nul 2>&1
if errorlevel 1 goto :try_python
py -3 -c "import PySide6" >nul 2>&1
if errorlevel 1 goto :try_python
if "%~1"=="" (
    start "" pyw -3 -m pub_rescue
    exit /b 0
)
py -3 -m pub_rescue %*
exit /b %ERRORLEVEL%

:try_python
where python >nul 2>&1
if errorlevel 1 goto :ps_fallback
python -c "import PySide6" >nul 2>&1
if errorlevel 1 goto :ps_fallback
if "%~1"=="" goto :python_gui
python -m pub_rescue %*
exit /b %ERRORLEVEL%

:python_gui
where pythonw >nul 2>&1
if not errorlevel 1 (
    start "" pythonw -m pub_rescue
    exit /b 0
)
python -m pub_rescue
exit /b %ERRORLEVEL%

REM 3. PowerShell WinForms Fallback (zero Python required)
:ps_fallback
if not exist "%~dp0PUB-Rettung.ps1" goto :missing_all
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0PUB-Rettung.ps1"
exit /b %ERRORLEVEL%

:missing_all
echo [ERROR] Weder PUB-Rettung.exe noch Python/PySide6 oder PUB-Rettung.ps1 gefunden.
pause
exit /b 1
