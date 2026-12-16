@echo off
:: Re-register TaskCracker Clone ignoring PowerShell ExecutionPolicy (common corp default: Restricted)
:: Always use 64-bit PowerShell — add-in DLL is /platform:x64 (32-bit PS → BadImageFormatException)
cd /d "%~dp0"

set "PS64=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS64%" set "PS64=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS64%" set "PS64=powershell.exe"

echo Using: %PS64%
echo Unblocking downloaded files (Zone.Identifier)...
"%PS64%" -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath $env:LOCALAPPDATA\TaskCrackerClone -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue"
"%PS64%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-TaskCrackerClone.ps1"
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
