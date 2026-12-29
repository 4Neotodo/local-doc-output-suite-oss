@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0维护引导.ps1" -Action uninstall -SelectTarget %*
exit /b %ERRORLEVEL%
