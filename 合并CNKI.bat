@echo off
chcp 65001 >nul
title 合并 CNKI 题录
cd /d "%~dp0"
if exist "%~dp0.venv\Scripts\python.exe" (
    "%~dp0.venv\Scripts\python.exe" "%~dp0cnki_merge.py" %*
    goto :done
)
where python >nul 2>&1
if not errorlevel 1 (
    python "%~dp0cnki_merge.py" %*
    goto :done
)
if exist "%USERPROFILE%\anaconda3\python.exe" (
    "%USERPROFILE%\anaconda3\python.exe" "%~dp0cnki_merge.py" %*
    goto :done
)
echo 找不到 python，请装 Python 或 uv
:done
echo.
pause
