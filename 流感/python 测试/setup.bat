@echo off
chcp 65001 >nul
title 疫情监测系统 - 安装程序
cls

echo ========================================
echo   疫情监测系统 - 安装程序
echo ========================================
echo.

REM 检查Python是否安装
python --version >nul 2>&1
if errorlevel 1 (
    echo 错误: 未找到Python！
    echo 请从 https://www.python.org/downloads/ 下载并安装Python 3.8+
    echo 安装时务必勾选 "Add Python to PATH"
    pause
    exit /b 1
)

echo 检测到Python已安装
python --version
echo.

REM 升级pip
echo 正在升级pip...
python -m pip install --upgrade pip --quiet
echo.

REM 安装PyInstaller
echo 正在安装打包工具...
pip install pyinstaller --upgrade --quiet
if errorlevel 1 (
    echo 安装PyInstaller失败，请手动运行: pip install pyinstaller
    pause
    exit /b 1
)

echo 正在安装项目依赖...
pip install pandas openpyxl numpy --quiet
if errorlevel 1 (
    echo 安装依赖失败，请手动运行: pip install pandas openpyxl numpy
    pause
)

REM 运行打包脚本
echo.
echo 开始打包应用程序...
python build_exe.py

echo.
echo ========================================
echo   安装完成！
echo ========================================
echo.
echo 生成的应用程序: dist\疫情监测系统.exe
echo.
echo 重要提示：
echo 1. 如果程序无法运行，请以管理员身份运行
echo 2. 确保系统已安装Microsoft Excel
echo 3. 程序输出的Excel文件需要Office 2010+或WPS
echo.
pause