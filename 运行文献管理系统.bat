@echo off
setlocal
set "APP_SCRIPT=%~dp0LiteratureDesk.ps1"
set "APP_LOG=%~dp0startup.log"
echo Launcher started at %date% %time% > "%APP_LOG%"
where powershell.exe >> "%APP_LOG%" 2>&1
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%APP_SCRIPT%" >> "%APP_LOG%" 2>&1
set "APP_EXIT=%ERRORLEVEL%"
echo PowerShell exit code: %APP_EXIT% >> "%APP_LOG%"
if not "%APP_EXIT%"=="0" (
  type "%APP_LOG%"
  echo.
  echo Startup failed. See startup.log for details.
  pause
)
