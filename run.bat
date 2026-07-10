@echo off
chcp 65001 >nul
title 文件关键字检索工具
echo ============================================
echo    🔍 文件关键字检索工具
echo    Word · PDF · Excel 全盘搜索
echo ============================================
echo.

:: 检查 Python 是否安装
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 未找到 Python，请先安装 Python 3.10+
    echo 下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)

:: 进入脚本所在目录
cd /d "%~dp0"

:: 检查依赖
echo [1/2] 检查依赖...
pip show python-docx >nul 2>&1
if %errorlevel% neq 0 (
    echo     正在安装依赖，请稍候...
    pip install -r requirements.txt -q
    if %errorlevel% neq 0 (
        echo     [错误] 依赖安装失败，请检查网络连接
        pause
        exit /b 1
    )
    echo     依赖安装完成
) else (
    echo     依赖已就绪
)

:: 启动程序
echo [2/2] 启动程序...
echo.
python main.py

pause
