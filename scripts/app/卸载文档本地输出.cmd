@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
set "LDOS_GUIDE=%~dp0维护引导.ps1"
if not exist "%LDOS_GUIDE%" (
  echo MAINTENANCE_BOOTSTRAP_MISSING
  exit /b 2
)
set "LDOS_MAINTENANCE_CALLER_CWD=%CD%"
rem Escape a trailing backslash before the native argument closing quote.
if "%LDOS_MAINTENANCE_CALLER_CWD:~-1%"=="\" set "LDOS_MAINTENANCE_CALLER_CWD=%LDOS_MAINTENANCE_CALLER_CWD%\"
cd /d "%SystemRoot%"
if errorlevel 1 exit /b 2
rem Leave batch context before its file is replaced; the native process owns the exit code.
rem Capture the caller directory before SETLOCAL is unwound, then leave it again.
rem Exiting the batch restores its initial directory; CMD must release that handle.
(goto) 2>nul & cd /d "%SystemRoot%" && "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%LDOS_GUIDE%" -Action uninstall -CallerWorkingDirectory "%LDOS_MAINTENANCE_CALLER_CWD%" %*
