@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
echo 正在启动 AI 数据工具箱，请稍候……
set "LDOS_SUITE=%~dp0"
set "LDOS_PYTHON=%~dp0runtime\python.exe"
if not exist "%LDOS_PYTHON%" (
  echo SOURCE_CHECKOUT_IS_NOT_A_RELEASE: controlled runtime missing.
  pause
  exit /b 2
)
"%LDOS_PYTHON%" -I -B -m local_doc_output_app start %*
set "LDOS_START_RESULT=%ERRORLEVEL%"
if not "%LDOS_START_RESULT%"=="0" (
  echo 启动未完成。请保留上方错误信息，或交给维护人员。
  pause
)
exit /b %LDOS_START_RESULT%
