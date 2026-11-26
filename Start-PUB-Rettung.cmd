@echo off
setlocal
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

REM 1. Standalone EXE in bundle (zero Python required)
if exist "%~dp0app\PUB-Rettung\PUB-Rettung.exe" (
    if "%~1"=="" (
        start "" "%~dp0app\PUB-Rettung\PUB-Rettung.exe"
        exit /b 0
    )
    if /I "%~1"=="gui" (
        start "" "%~dp0app\PUB-Rettung\PUB-Rettung.exe" %*
        exit /b 0
    )
    if exist "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" (
        if /I "%~1"=="scan" (
            "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" %*
            exit /b %ERRORLEVEL%
        )
        if /I "%~1"=="detect-lo" (
            "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" %*
            exit /b %ERRORLEVEL%
        )
        if /I "%~1"=="--help" (
            "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" %*
            exit /b %ERRORLEVEL%
        )
        if /I "%~1"=="-h" (
            "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" %*
            exit /b %ERRORLEVEL%
        )
        if /I "%~1"=="--version" (
            "%~dp0app\PUB-Rettung\PUB-Rettung-CLI.exe" %*
            exit /b %ERRORLEVEL%
        )
    )
    start "" "%~dp0app\PUB-Rettung\PUB-Rettung.exe" %*
    exit /b 0
)

if exist "%~dp0dist\PUB-Rettung\PUB-Rettung.exe" (
    start "" "%~dp0dist\PUB-Rettung\PUB-Rettung.exe" %*
    exit /b 0
)

if exist "%~dp0PUB-Rettung.exe" (
    start "" "%~dp0PUB-Rettung.exe" %*
    exit /b 0
)

REM 2. Python + PySide6 GUI (if available locally)
where py >nul 2>&1
if %ERRORLEVEL%==0 (
    py -3 -c "import PySide6" >nul 2>&1
    if not errorlevel 1 (
        if "%~1"=="" (
            start "" pyw -3 -m pub_rescue
            exit /b 0
        )
        py -3 -m pub_rescue %*
        exit /b %ERRORLEVEL%
    )
)

where python >nul 2>&1
if %ERRORLEVEL%==0 (
    python -c "import PySide6" >nul 2>&1
    if not errorlevel 1 (
        if "%~1"=="" (
            where pythonw >nul 2>&1
            if not errorlevel 1 (
                start "" pythonw -m pub_rescue
                exit /b 0
            )
        )
        python -m pub_rescue %*
        exit /b %ERRORLEVEL%
    )
)

REM 3. PowerShell WinForms Fallback (zero Python required)
if exist "%~dp0PUB-Rettung.ps1" (
    powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0PUB-Rettung.ps1"
    exit /b %ERRORLEVEL%
)

echo [ERROR] Weder PUB-Rettung.exe noch Python/PySide6 oder PUB-Rettung.ps1 gefunden.
pause
exit /b 1
