@echo off
chcp 65001 >nul
echo =====================================
echo   营收审计底稿 Web 服务 v1.0
echo =====================================
echo.

cd /d "%~dp0"

echo [1/3] 检查 Python 环境...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 未找到 Python，请安装 Python 3.8+
    pause
    exit /b 1
)

echo [2/3] 安装依赖...
pip install -r requirements.txt -q

echo [3/3] 启动服务器...
echo.
echo   本地访问: http://localhost:8091
echo   局域网访问: http://YOUR_IP:8091
echo   按 Ctrl+C 停止服务
echo =====================================
echo.

python server.py --port 8091

pause
