@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
echo 正在启动 AI 数据工具箱，请稍候……
set "LDOS_SUITE=%~dp0"
set "LDOS_PYTHON=%~dp0runtime\python.exe"
if not exist "%LDOS_PYTHON%" (
  echo SOURCE_CHECKOUT_IS_NOT_A_RELEASE: controlled runtime missing.
  exit /b 2
)
"%LDOS_PYTHON%" -I -B -m local_doc_output_app start %*
exit /b %ERRORLEVEL%
