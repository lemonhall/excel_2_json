#!/bin/bash

# Excel to JSON 转换器 - 快速启动脚本 (Linux/Mac)

echo "Excel to JSON 转换器 - 快速启动脚本"
echo "======================================="
echo

while true; do
    echo "请选择操作:"
    echo "1. 安装依赖库"
    echo "2. 启动GUI界面"
    echo "3. 运行示例"
    echo "4. 运行测试"
    echo "5. 查看帮助"
    echo "6. 退出"
    echo

    read -p "请输入选择 (1-6): " choice

    case $choice in
        1)
            echo "正在安装依赖库..."
            pip install -r requirements.txt
            read -p "按任意键继续..."
            ;;
        2)
            echo "启动GUI界面..."
            python gui.py
            break
            ;;
        3)
            echo "运行示例..."
            python test_examples.py example
            read -p "按任意键继续..."
            ;;
        4)
            echo "运行测试..."
            python test_examples.py test
            read -p "按任意键继续..."
            ;;
        5)
            echo "查看命令行帮助..."
            python cli.py --help
            read -p "按任意键继续..."
            ;;
        6)
            echo "退出程序"
            break
            ;;
        *)
            echo "无效选择，请重新选择"
            ;;
    esac
    
    echo
done