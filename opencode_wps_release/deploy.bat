@echo off
title OpenCode WPS - One-Click Install
setlocal enabledelayedexpansion

echo.
echo ============================================
echo    OpenCode WPS - One-Click Install
echo ============================================
echo.
echo This script will:
echo   1. Check Node.js environment
echo   2. Install WPS plugin (opencode-wps)
echo   3. Build MCP server
echo   4. Install Skills / Agents / Plugins
echo   5. Configure Launcher auto-start
echo.

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

REM ============================================================
REM Step 1: Check Node.js
REM ============================================================
echo [1/5] Checking Node.js...

REM ---- Try to find Node.js from multiple sources ----
set "NODE_FOUND="
set "NODE_VER="

REM 1. Try PATH first (fastest)
for /f "delims=" %%v in ('node --version 2^>nul') do set "NODE_VER=%%v"
if defined NODE_VER (
    echo     [OK] Node.js !NODE_VER! (from PATH)
    goto :NodeJsDone
)

REM 2. Check registry (64-bit and 32-bit)
set "NODE_DIR="
for /f "tokens=2,*" %%A in ('reg query "HKLM\SOFTWARE\Node.js" /v InstallPath 2^>nul') do set "NODE_DIR=%%B"
if not defined NODE_DIR for /f "tokens=2,*" %%A in ('reg query "HKLM\SOFTWARE\WOW6432Node\Node.js" /v InstallPath 2^>nul') do set "NODE_DIR=%%B"
if defined NODE_DIR (
    if exist "!NODE_DIR!\node.exe" (
        set "PATH=!NODE_DIR!;!PATH!"
        for /f "delims=" %%v in ('node --version 2^>nul') do set "NODE_VER=%%v"
        if defined NODE_VER (
            echo     [OK] Node.js !NODE_VER! (from registry: !NODE_DIR!)
            goto :NodeJsDone
        )
    )
)

REM 3. Check common installation paths
set "COMMON_PATHS=%LOCALAPPDATA%\Programs\nodejs;C:\Program Files\nodejs;C:\Program Files (x86)\nodejs;%USERPROFILE%\scoop\shims"
for %%P in (!COMMON_PATHS!) do (
    if exist "%%P\node.exe" (
        set "NODE_DIR=%%P"
        set "PATH=!NODE_DIR!;!PATH!"
        for /f "delims=" %%v in ('node --version 2^>nul') do set "NODE_VER=%%v"
        if defined NODE_VER (
            echo     [OK] Node.js !NODE_VER! (found at: !NODE_DIR!)
            goto :NodeJsDone
        )
    )
)

REM 4. Check nvm-windows
if exist "%USERPROFILE%\.nvm" (
    for /d %%D in ("%USERPROFILE%\.nvm\versions\node\*") do (
        if exist "%%D\node.exe" (
            set "NODE_DIR=%%D"
            set "PATH=!NODE_DIR!;!PATH!"
            for /f "delims=" %%v in ('node --version 2^>nul') do set "NODE_VER=%%v"
            if defined NODE_VER (
                echo     [OK] Node.js !NODE_VER! (from nvm: !NODE_DIR!)
                goto :NodeJsDone
            )
        )
    )
)

REM 5. Node.js not found anywhere - install from MSI
echo     Node.js not found anywhere, checking for bundled installer...
set "NODE_MSI=%ROOT%\docs\node-v24.18.0-x64.msi"
call :EnsureNodeMSI
if errorlevel 1 (
    echo.
    echo     [X] Cannot get Node.js installer. Please install manually:
    echo       1. Open https://nodejs.org in your browser
    echo       2. Download the LTS version for Windows (64-bit)
    echo       3. Run the installer - keep all default options
    echo       4. After installation, double-click deploy.bat again
    echo.
    pause
    exit /b 1
)
echo     Installing Node.js from bundled package...
echo     (UAC prompt may appear, please click Yes)
start "" /wait msiexec /i "!NODE_MSI!" /qb /norestart
set "NODE_DIR="
for /f "tokens=2,*" %%A in ('reg query "HKLM\SOFTWARE\Node.js" /v InstallPath 2^>nul') do set "NODE_DIR=%%B"
if not defined NODE_DIR set "NODE_DIR=C:\Program Files\nodejs"
if not exist "!NODE_DIR!\node.exe" (
    echo     [X] Node.js installation failed.
    echo     Please install manually from https://nodejs.org and re-run.
    echo.
    pause
    exit /b 1
)
set "PATH=!NODE_DIR!;!PATH!"
for /f "delims=" %%v in ('node --version 2^>nul') do set "NODE_VER=%%v"
if not defined NODE_VER (
    echo     [X] Node.js not found after install. Please restart and re-run.
    echo.
    pause
    exit /b 1
)
echo     [OK] Node.js !NODE_VER! (installed)

:NodeJsDone
echo.

REM ============================================================
REM Step 2: Check WPS Office
REM ============================================================
echo [2/5] Checking WPS Office...

if not exist "%APPDATA%\kingsoft\wps" (
    echo     [WARN] WPS Office not detected
    echo     Please install WPS Office first, then re-run this script
) else (
    echo     [OK] WPS Office detected
)
echo.

REM ============================================================
REM Step 3: Install npm dependencies
REM ============================================================
echo [3/5] Installing npm dependencies (requires internet)...

pushd "%ROOT%" 2>nul
if errorlevel 1 (
    echo     [X] Cannot access directory: %ROOT%
    echo     Please move this folder to a local drive and re-run.
    echo.
    pause
    exit /b 1
)

echo     Running npm install --production ...
call npm install --production
if errorlevel 1 (
    echo     [X] npm install failed. Check your network connection.
    echo     Try: npm config set registry https://registry.npmmirror.com
    echo     Then re-run this script.
    echo.
    pause
    exit /b 1
)
echo     [OK] Dependencies installed

REM ============================================================
REM Step 3.5: Check / Install opencode-ai (AI runtime)
REM ============================================================
echo [3.5/5] Checking opencode-ai (AI runtime)...

where /q opencode
if errorlevel 1 (
    echo     Not detected, installing opencode-ai globally...
    echo     (This requires internet and may take a few minutes)
    call npm install -g opencode-ai
    where /q opencode
    if errorlevel 1 (
        echo     [X] opencode-ai auto-install failed.
        echo     Please run manually: npm install -g opencode-ai
        echo     Without it, OpenCode AI cannot chat.
    ) else (
        echo     [OK] opencode-ai installed successfully.
    )
) else (
    echo     [OK] opencode-ai already detected.
)
echo.
echo.

REM ============================================================
REM Step 4: Run install script
REM ============================================================
echo [4/5] Installing WPS plugin and components...

if not exist "install-addons.js" (
    echo     [X] install-addons.js not found.
    echo     The distribution package may be incomplete.
    echo.
    pause
    exit /b 1
)

node install-addons.js
if errorlevel 1 (
    echo     [WARN] Some steps may have failed, check the log above.
) else (
    echo     [OK] Install script completed
)
echo.

REM ============================================================
REM Step 5: Done
REM ============================================================
echo [5/5] Installation complete!
echo.
echo ============================================
echo   Installation successful!
echo.
echo   Next steps:
echo   1. Fully exit WPS Office (including system tray icon)
echo   2. Reopen WPS and create a new document
echo   3. You should see "OpenCode AI" tab in the ribbon
echo.
echo   First-time setup - configure AI model:
echo   - Press Win+R, type cmd, press Enter
echo   - Type opencode, press Enter
echo   - Type /connect to select a model provider and enter API Key
echo ============================================
echo.
pause
popd 2>nul
exit /b 0

REM ============================================================
REM Subroutine: Ensure Node.js MSI exists (download if missing)
REM ============================================================
:EnsureNodeMSI
if exist "!NODE_MSI!" (
    for %%F in ("!NODE_MSI!") do set "MSI_SIZE=%%~zF"
    if !MSI_SIZE! GEQ 30000000 (
        echo     [OK] MSI found (!MSI_SIZE! bytes)
        exit /b 0
    )
    echo     [WARN] MSI too small, re-downloading...
    del "!NODE_MSI!" >nul 2>nul
)
echo     [Info] Downloading Node.js v24.18.0 ...
if not exist "%ROOT%\docs" mkdir "%ROOT%\docs"
powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; try { Invoke-WebRequest -Uri 'https://nodejs.org/dist/v24.18.0/node-v24.18.0-x64.msi' -OutFile '!NODE_MSI!' -UseBasicParsing } catch { exit 1 }"
if not exist "!NODE_MSI!" exit /b 1
for %%F in ("!NODE_MSI!") do set "MSI_SIZE=%%~zF"
if !MSI_SIZE! LSS 30000000 (
    echo     [X] Downloaded file too small
    del "!NODE_MSI!" >nul 2>nul
    exit /b 1
)
echo     [OK] Downloaded (!MSI_SIZE! bytes)
exit /b 0
