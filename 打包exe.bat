@echo off
chcp 65001 >nul
title OFD转Word工具 - 打包为 exe
echo ============================================================
echo   OFD转Word工具 - PyInstaller 一键打包
echo ============================================================
echo.

cd /d "%~dp0"

echo [1/3] 检查并安装依赖...
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if errorlevel 1 (
    echo 依赖安装失败，请检查网络或 Python 环境。
    pause
    exit /b 1
)

echo.
echo [2/3] 清理旧的打包文件...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist "OFD转Word工具.spec" del /q "OFD转Word工具.spec"

echo.
echo [3/3] 开始打包（单文件 + 无控制台窗口）...
pyinstaller -F -w --name "OFD转Word工具" ofd2word.py
if errorlevel 1 (
    echo 打包失败，请查看上方错误信息。
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   打包完成！
echo   可执行文件位置：dist\OFD转Word工具.exe
echo   将该 exe 拷贝到任意 Windows 电脑即可双击运行，无需 Python。
echo ============================================================
pause
