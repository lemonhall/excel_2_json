@echo off
echo Excel to JSON 转换器 - 快速启动脚本
echo =======================================

echo.
echo 请选择操作:
echo 1. 安装依赖库
echo 2. 启动GUI界面
echo 3. 运行示例
echo 4. 运行测试
echo 5. 查看帮助
echo.

set /p choice=请输入选择 (1-5): 

if "%choice%"=="1" (
    echo 正在安装依赖库...
    pip install -r requirements.txt
    pause
    goto menu
)

if "%choice%"=="2" (
    echo 启动GUI界面...
    python gui.py
    goto end
)

if "%choice%"=="3" (
    echo 运行示例...
    python test_examples.py example
    pause
    goto menu
)

if "%choice%"=="4" (
    echo 运行测试...
    python test_examples.py test
    pause
    goto menu
)

if "%choice%"=="5" (
    echo 查看命令行帮助...
    python cli.py --help
    pause
    goto menu
)

echo 无效选择，请重新选择
pause

:menu
cls
goto start

:end
echo 程序结束