@echo off
setlocal
set "PS32=%SystemRoot%\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS32%" set "PS32=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
"%PS32%" -NoLogo -NoProfile -File "%~dp0tools\capture_native_once.ps1"
echo.
pause
