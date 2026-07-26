@echo off
chcp 65001 >nul
echo ============================================
echo    GitHub 仓库创建与推送工具
echo ============================================
echo.

set "REPO_NAME=opencode-wps"
set "LOCAL_PATH=E:\python\15_opencode插件"

cd /d %LOCAL_PATH%

echo [1/3] 检查 Git 配置...
git config --global user.name >nul 2>nul
if errorlevel 1 (
    git config --global user.name "opencode-user"
    git config --global user.email "user@opencode.ai"
)
echo     [OK]
echo.

echo [2/3] 创建 GitHub 仓库...
if "%GITHUB_TOKEN%"=="" (
    echo     [WARN] GITHUB_TOKEN 未设置，跳过创建...
) else (
    powershell -Command "try { Invoke-RestMethod -Uri 'https://api.github.com/user/repos' -Method Post -Headers @{Authorization='Bearer %GITHUB_TOKEN%'; Accept='application/vnd.github+json'} -Body '{\"name\":\"%REPO_NAME%\",\"private\":false}' -ContentType 'application/json' | Out-Null; Write-Host '     [OK] 仓库已创建' } catch { Write-Host '     [WARN] 创建失败或已存在，继续推送...' }"
)
echo.

echo [3/3] 推送到 GitHub...
if "%GITHUB_TOKEN%"=="" (
    echo     [ERR] 请先设置 GITHUB_TOKEN 环境变量
    echo     推荐：先在终端执行： set GITHUB_TOKEN=你的token
    pause
    exit /b 1
)

git remote remove origin 2>nul
git remote add origin "https://%GITHUB_TOKEN%@github.com/songlin/opencode-wps.git"
git push -u origin master --force
if errorlevel 1 (
    echo [X] 推送失败
) else (
    echo [OK] 推送成功！
    echo     地址：https://github.com/songlin/opencode-wps
)
pause
