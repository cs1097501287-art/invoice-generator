@echo off
chcp 65001 >nul
echo ======================================
echo   万兴集团发票生成系统
echo ======================================
echo.

REM 检查 Python
python --version >nul 2>&1
if errorlevel 1 (
    echo 错误：未找到 Python，请先安装 Python
    pause
    exit /b 1
)

echo 正在启动应用程序...
python "%~dp0invoice_app.py"
pause
