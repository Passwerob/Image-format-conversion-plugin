@echo off
chcp 65001 >nul
title 格式转换工具 - 打包脚本

echo ========================================
echo 格式转换工具 - 应用程序打包器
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

echo 安装打包依赖...
pip install pyinstaller
if errorlevel 1 (
    echo 错误: PyInstaller安装失败
    pause
    exit /b 1
)

echo.
echo 开始打包应用程序...
python build_app.py

echo.
echo 打包完成！
echo 可执行文件位置: dist\格式转换工具.exe
echo 安装包位置: 格式转换工具_安装包\
echo.
pause 