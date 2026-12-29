@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
set "LDOS_SUITE=%~dp0"
set "LDOS_PYTHON=%~dp0runtime\python.exe"
if not exist "%LDOS_PYTHON%" (echo 安装文件不完整，请重新解压完整安装包。 & pause & exit /b 2)
:retry
"%LDOS_PYTHON%" -I -B -m local_doc_output_app install %*
if not errorlevel 1 (pause & exit /b 0)
echo 安装尚未成功。请根据上方原因处理后重试。
choice /C RQ /N /M "按 R 重试，按 Q 退出："
if errorlevel 2 exit /b 2
goto retry
