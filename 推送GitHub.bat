@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title SNP 重测工具 - 推送到 GitHub

:: ==========================================================================
::  一键推送到 GitHub
::
::  用法：
::    1) 先在 GitHub 上创建一个空仓库（不要勾选 README/.gitignore/license），
::       例如仓库名 SNP-Retest-Tool；
::    2) 把下面 REPO_NAME 改成你的仓库名；
::    3) 双击本脚本。
::
::  需要环境变量 GITHUB_TOKEN（或在下方粘贴 Personal Access Token）。
::  Token 权限：public_repo（公开仓库）或 repo（私有仓库）。
:: ==========================================================================

set "REPO_NAME=SNP-Retest-Tool"
set "GITHUB_USER=THcode666"

echo ============================================================
echo   推送到 GitHub
echo ============================================================
echo.
echo   仓库：%GITHUB_USER%/%REPO_NAME%
echo.

if "%GITHUB_TOKEN%"=="" (
  set /p "GITHUB_TOKEN=请输入 GitHub Personal Access Token: "
)

if "%GITHUB_TOKEN%"=="" (
  echo.
  echo [错误] 未提供 Token，已取消。
  echo.
  pause
  exit /b 1
)

echo.
echo [1/3] 检查工作区状态……
git status --short
echo.

echo [2/3] 创建远程仓库（若已存在则跳过）……
set "REPO_URL=https://api.github.com/repos/%GITHUB_USER%/%REPO_NAME%"

for /f "usebackq delims=" %%i in (`powershell -NoProfile -Command ^
  "$h=@{ 'User-Agent'='git'; 'Authorization'='token %GITHUB_TOKEN%'; 'Accept'='application/vnd.github+json' }; ^
   try { Invoke-RestMethod -Uri '%REPO_URL%' -Headers $h -ErrorAction Stop | Out-Null; 'EXISTS' } catch { 'MISSING' }"`) do set "REPO_STATE=%%i"

if "%REPO_STATE%"=="MISSING" (
  echo       仓库不存在，正在创建……
  powershell -NoProfile -Command ^
    "$h=@{ 'User-Agent'='git'; 'Authorization'='token %GITHUB_TOKEN%'; 'Accept'='application/vnd.github+json' }; ^
     $b=@{ description='SNP retest data statistics tool for RF/filter production'; private=$false; auto_init=$false } | ConvertTo-Json; ^
     try { Invoke-RestMethod -Uri '%REPO_URL%' -Method Post -Headers $h -Body $b -ContentType 'application/json' -ErrorAction Stop | Out-Null; 'OK' } catch { Write-Host ('创建失败: ' + $_.Exception.Message); exit 1 }"
  if errorlevel 1 goto push_failed
  echo       创建成功。
) else (
  echo       仓库已存在，直接使用。
)

echo.
echo [3/3] 推送到 GitHub……
:: 凭据通过 GIT_ASKPASS 临时传递，不写入 .git/config，
:: 避免 Personal Access Token 以明文残留在 remote URL 里。
set "GIT_ASKPASS=%~dp0.git-askpass.cmd"
> "%GIT_ASKPASS%" echo @echo off
>> "%GIT_ASKPASS%" echo echo %GITHUB_TOKEN%
set "GITHUB_TOKEN=%GITHUB_TOKEN%"
set "GITHUB_USER=%GITHUB_USER%"
git remote remove origin 2>nul
git remote add origin "https://github.com/%GITHUB_USER%/%REPO_NAME%.git"
git push -u origin main
set "PUSH_RESULT=%ERRORLEVEL%"
del "%GIT_ASKPASS%" 2>nul
if not "%PUSH_RESULT%"=="0" goto push_failed

echo.
echo ============================================================
echo 推送成功！
echo https://github.com/%GITHUB_USER%/%REPO_NAME%
echo.
echo 凭据未写入任何配置文件。
echo ============================================================
echo.
pause
exit /b 0

:push_failed
echo.
echo [错误] 推送失败。请检查：
echo   1) Token 是否有效且具备 repo / public_repo 权限；
echo   2) 仓库名 %REPO_NAME% 是否与 GitHub 上实际创建的名称一致；
echo   3) 网络是否能访问 github.com。
echo.
pause
exit /b 1
