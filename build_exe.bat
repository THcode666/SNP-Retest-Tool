@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title SNP 重测工具 - Windows EXE 一键打包

echo ============================================================
echo   SNP 重测工具 - Windows EXE 一键打包
echo ============================================================
echo.
echo 当前目录：%CD%
echo 首次运行需要联网安装 pandas、openpyxl 和 PyInstaller。
echo.

if not exist "snp_gui.py" goto missing_files
if not exist "snp_core.py" goto missing_files
if not exist "requirements.txt" goto missing_files

if exist ".venv\Scripts\python.exe" goto venv_ready

echo [1/4] 创建独立 Python 构建环境……
where py >nul 2>nul
if errorlevel 1 goto try_python_command

py -3 -m venv ".venv"
if errorlevel 1 goto build_failed
goto venv_ready

:try_python_command
where python >nul 2>nul
if errorlevel 1 goto python_not_found
python -m venv ".venv"
if errorlevel 1 goto build_failed

:venv_ready
set "PYTHON_EXE=%CD%\.venv\Scripts\python.exe"

echo.
echo [2/4] 安装或确认项目依赖……
"%PYTHON_EXE%" -m pip install -r "requirements.txt"
if errorlevel 1 goto build_failed

echo.
echo [3/4] 使用 PyInstaller 构建单文件、无控制台窗口的 EXE……
"%PYTHON_EXE%" -m PyInstaller --noconfirm --clean --onefile --windowed --name "SNP重测工具" "snp_gui.py"
if errorlevel 1 goto build_failed

echo.
echo [4/4] 检查构建结果……
if not exist "dist\SNP重测工具.exe" goto build_failed

echo.
echo ============================================================
echo 打包成功！
echo EXE 位置：%CD%\dist\SNP重测工具.exe
echo 可将该 EXE 复制到其他 Windows 电脑使用，无需携带源码。
echo ============================================================
echo.
pause
exit /b 0

:missing_files
echo.
echo [错误] 项目文件不完整。请确认 build_exe.bat 与以下文件位于同一目录：
echo        snp_gui.py、snp_core.py、requirements.txt
echo.
pause
exit /b 1

:python_not_found
echo.
echo [错误] 未找到 Python。
echo 请先安装 64 位 Python 3.10 或更高版本，并勾选 Add Python to PATH；
echo 或保留 Windows Python 启动器 py。安装后重新运行本脚本。
echo.
pause
exit /b 1

:build_failed
echo.
echo [错误] 打包失败。请向上查看第一条具体错误信息。
echo 常见原因：Python 未正确安装、网络无法安装依赖、杀毒软件拦截，
echo          或 dist 目录中的旧 EXE 正在运行并被占用。
echo.
pause
exit /b 1
