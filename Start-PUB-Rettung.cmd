@echo off
setlocal
cd /d "%~dp0"
if not exist "%~dp0PUB-Rettung.ps1" (
  echo Datei PUB-Rettung.ps1 fehlt. Bitte das gesamte ZIP entpacken.
  pause
  exit /b 1
)
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0PUB-Rettung.ps1"
if errorlevel 1 (
  echo.
  echo Das Programm konnte nicht gestartet werden. Bitte Fehlermeldung beachten.
  pause
)
endlocal
