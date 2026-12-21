@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "dist\index.html" (
    echo 首次运行，正在构建前端界面...
    call npm run build
    if errorlevel 1 (
        pause
        exit /b 1
    )
)
if not exist "dist-electron\main.js" (
    echo 正在编译 Electron 主进程...
    call npm run build:electron
    if errorlevel 1 (
        pause
        exit /b 1
    )
)
start "" "%~dp0node_modules\.bin\electron.cmd" "%~dp0."
