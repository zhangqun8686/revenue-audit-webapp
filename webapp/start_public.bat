@echo off
chcp 65001 >nul
title 营收审计底稿 - 公网访问模式

echo.
echo ╔══════════════════════════════════════════════════════╗
echo ║     营收审计底稿 Web 应用 - 公网访问启动器          ║
echo ╚══════════════════════════════════════════════════════╝
echo.

set "PYTHON=C:\Users\New\.workbuddy\binaries\python\envs\revenue-audit\Scripts\python.exe"
set "SERVER=%~dp0server.py"
set "PORT=8091"

echo [1/3] 检查 Python 环境...
if not exist "%PYTHON%" (
    echo [错误] Python 环境不存在，请先运行: pip install Flask openpyxl pandas numpy requests
    pause
    exit /b 1
)
echo        Python 就绪: %PYTHON%

echo [2/3] 启动 Flask 服务器 (端口 %PORT%)...
start "RevenueAudit-Flask" /MIN "%PYTHON%" "%SERVER%" --port %PORT%
timeout /t 3 /nobreak >nul

echo [3/3] 启动公网隧道 (pinggy.io)...
echo.
echo ───────────────────────────────────────────────────────
echo   📡 正在获取公网地址，请稍候...
echo ───────────────────────────────────────────────────────
echo.

for /f "tokens=*" %%i in ('ssh -p 443 -o StrictHostKeyChecking=no -o UserKnownHostsFile=NUL -R0:localhost:%PORT% a.pinggy.io 2^>^&1 ^| findstr /i "http"') do (
    echo   公网地址: %%i
)

echo.
echo ───────────────────────────────────────────────────────
echo   ⚠ 首次访问会看到安全提示页，点击进入即可
echo   ⚠ 本机浏览器访问: http://localhost:%PORT%
echo   ⚠ 本隧道有效期为 60 分钟，需要时可重新运行本脚本
echo ───────────────────────────────────────────────────────
echo.
echo 按任意键关闭本窗口（隧道将断开）...
pause >nul
