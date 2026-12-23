@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title SNP 重测工具 增强版 - Windows EXE 一键打包

echo ============================================================
echo   SNP 重测工具 增强版 v2.7 - Windows EXE 一键打包
echo ============================================================
echo.

if not exist "snp_gui_pro.py" goto missing_files
if not exist "snp_core_pro.py" goto missing_files
if not exist "snp_ext_pro.py" goto missing_files
if not exist "snp_reim_pro.py" goto missing_files
if not exist "snp_vfs.py" goto missing_files
if not exist "tools\7z.exe" goto missing_tools
if not exist "app_icon.ico" goto missing_icon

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
echo [3/4] 使用 PyInstaller 构建单文件、无控制台窗口的 EXE（内置 7-Zip 与图标）……
rem 必须清掉 __pycache__，否则 PyInstaller 可能复用旧字节码，改动看似没生效
if exist "__pycache__" rmdir /s /q "__pycache__"
if exist "build" rmdir /s /q "build"
if exist "dist\SNP重测工具_增强版.exe" del /q "dist\SNP重测工具_增强版.exe"

rem 统一走 spec：图标与 7z 资源都在 spec 里声明，避免命令行参数漏项
"%PYTHON_EXE%" -m PyInstaller --noconfirm "SNP重测工具_增强版.spec"
if errorlevel 1 goto build_failed

echo.
echo [4/4] 检查构建结果……
if not exist "dist\SNP重测工具_增强版.exe" goto build_failed

echo.
echo ============================================================
echo 打包成功！
echo EXE 位置：%CD%\dist\SNP重测工具_增强版.exe
echo 已内置 7-Zip，可读取 zip/tar/tar.gz/tgz/7z/rar，无需目标机器安装解压软件。
echo 可将该 EXE 复制到其他 Windows 电脑使用，无需携带源码。
echo ============================================================
echo.
pause
exit /b 0

:missing_files
echo.
echo [错误] 项目文件不完整。请确认本脚本与以下文件位于同一目录：
echo        snp_gui_pro.py、snp_core_pro.py、snp_ext_pro.py、snp_reim_pro.py、snp_vfs.py、requirements.txt
echo.
pause
exit /b 1

:missing_tools
echo.
echo [错误] 缺少 tools\7z.exe。请从 7-Zip 安装目录复制 7z.exe 与 7z.dll 到项目的 tools 目录。
echo.
pause
exit /b 1

:missing_icon
echo.
echo [错误] 缺少 app_icon.ico。请先运行 make_icon.py 生成图标。
echo.
pause
exit /b 1

:python_not_found
echo.
echo [错误] 未找到 Python。请先安装 64 位 Python 3.10+ 并勾选 Add Python to PATH。
echo.
pause
exit /b 1

:build_failed
echo.
echo [错误] 打包失败。请向上查看第一条具体错误信息。
echo 常见原因：网络问题、杀毒软件拦截，或 dist 目录中的旧 EXE 正在运行被占用。
echo.
pause
exit /b 1
