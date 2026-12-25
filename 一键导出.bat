@echo off
chcp 65001 >nul
title CNKI 一键导出+核对
cd /d "%~dp0"
if exist "%~dp0.venv\Scripts\python.exe" (
    "%~dp0.venv\Scripts\python.exe" "%~dp0cnki_all.py" %*
) else (
    where uv >nul 2>&1
    if errorlevel 1 (
        python "%~dp0cnki_all.py" %*
    ) else (
        uv run --locked python "%~dp0cnki_all.py" %*
    )
)
set "CNKI_EXIT_CODE=%ERRORLEVEL%"
echo.
pause
exit /b %CNKI_EXIT_CODE%
