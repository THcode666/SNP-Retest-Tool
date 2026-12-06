@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title SNP 重测工具 - 源码运行

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" "snp_gui.py"
    goto end
)

where py >nul 2>nul
if errorlevel 1 goto try_python
py -3 "snp_gui.py"
goto end

:try_python
python "snp_gui.py"

:end
if errorlevel 1 (
    echo.
    echo 启动失败。请先运行 build_exe.bat 安装依赖，或手动执行：
    echo     python -m pip install pandas openpyxl
    pause
)
