@echo off
chcp 65001 >nul
title 格式转换工具 - 安装和运行

echo ========================================
echo 格式转换工具 - 安装和运行脚本
echo ========================================
echo.

echo 检查Python环境...
python --version >nul 2>&1
if errorlevel 1 (
    echo 错误: 未找到Python环境
    echo 请先安装Python 3.7或更高版本
    pause
    exit /b 1
)

echo Python环境检查通过
echo.

echo 安装依赖包...
pip install -r requirements.txt
if errorlevel 1 (
    echo 警告: 部分依赖包安装失败
    echo 程序可能无法正常运行
    echo.
)

echo.
echo 启动应用程序...
python run_app.py

pause 