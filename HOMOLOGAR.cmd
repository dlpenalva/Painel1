@echo off
setlocal
chcp 65001 >nul
set "PYTHONUTF8=1"
if defined CL8US_PYTHON (
    "%CL8US_PYTHON%" "%~dp0tools\homologacao\homologar.py" %*
) else (
    python "%~dp0tools\homologacao\homologar.py" %*
)
exit /b %errorlevel%
