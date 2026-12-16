@echo off
:: Re-register TaskCracker Clone ignoring PowerShell ExecutionPolicy (common corp default: Restricted)
cd /d "%~dp0"
echo Unblocking downloaded files (Zone.Identifier)...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath $env:LOCALAPPDATA\TaskCrackerClone -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-TaskCrackerClone.ps1"
set ERR=%ERRORLEVEL%
if %ERR% neq 0 (
  echo.
  echo FAILED exit=%ERR%
  echo Log: %LOCALAPPDATA%\TaskCrackerClone\install-log.txt
  echo Also try: Test-DllLoad.ps1 in the same folder
  pause
  exit /b %ERR%
)
echo.
echo OK — close Outlook fully, then start Classic Outlook → tab TASKCRACKER.
echo If COM says runtime error: run Test-DllLoad.ps1 and send output.
pause
exit /b 0
