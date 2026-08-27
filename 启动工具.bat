@echo off
chcp 65001 >nul
title 报销单自动填写工具

echo.
echo ============================================
echo    📄 差旅费报销单 - 自动填写工具
echo ============================================
echo.
echo 正在启动，请稍候...
echo 浏览器会自动打开，请不要关闭此窗口。
echo 使用完毕后，按 Ctrl+C 可退出程序。
echo ============================================
echo.

cd /d "%~dp0"

:: 检查 Python 是否安装
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先安装 Python
    echo 下载地址：https://www.python.org/downloads/
    pause
    exit /b 1
)

:: 检查 streamlit 是否安装
python -c "import streamlit" >nul 2>&1
if errorlevel 1 (
    echo [提示] 正在安装 streamlit，请稍候...
    pip install streamlit -q
)

:: 检查 pdfplumber 是否安装
python -c "import pdfplumber" >nul 2>&1
if errorlevel 1 (
    echo [提示] 正在安装 pdfplumber，请稍候...
    pip install pdfplumber -q
)

:: 检查 openpyxl 是否安装
python -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo [提示] 正在安装 openpyxl，请稍候...
    pip install openpyxl -q
)

echo.
echo [就绪] 正在启动网页界面...
echo.

:: 启动 Streamlit 应用
streamlit run app.py

pause
