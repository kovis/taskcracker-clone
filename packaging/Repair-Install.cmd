@echo off
:: Re-register TaskCracker Clone ignoring PowerShell ExecutionPolicy (common corp default: Restricted)
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-TaskCrackerClone.ps1"
set ERR=%ERRORLEVEL%
if %ERR% neq 0 (
  echo.
  echo FAILED exit=%ERR%
  echo Log: %LOCALAPPDATA%\TaskCrackerClone\install-log.txt
  pause
  exit /b %ERR%
)
echo.
echo OK — open Classic Outlook, tab TASKCRACKER.
pause
exit /b 0
