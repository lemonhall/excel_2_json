"""
Excel公式重新计算工具
自动重新计算Excel文件中的公式并保存
"""

import os
import sys

def try_win32com_recalculate(file_path):
    """尝试使用win32com重新计算Excel文件"""
    try:
        import win32com.client as win32
        
        print(f"🔄 使用Excel应用重新计算: {file_path}")
        
        # 获取绝对路径
        abs_path = os.path.abspath(file_path)
        
        # 启动Excel应用
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False  # 后台运行
        excel.DisplayAlerts = False  # 不显示警告
        
        try:
            # 打开文件
            workbook = excel.Workbooks.Open(abs_path)
            
            # 强制重新计算所有公式
            excel.CalculateFullRebuild()
            
            # 保存文件
            workbook.Save()
            
            # 关闭文件
            workbook.Close()
            
            print(f"✅ 公式重新计算并保存成功!")
            return True
            
        finally:
            excel.Quit()
            
    except ImportError:
        print("❌ 未安装pywin32，无法使用Excel应用")
        print("   安装命令: uv add pywin32")
        return False
    except Exception as e:
        print(f"❌ Excel重新计算失败: {e}")
        return False

def manual_fix_excel(file_path):
    """手动修复Excel文件的指引"""
    print(f"\n📋 手动修复 {file_path} 的步骤:")
    print("1. 双击打开Excel文件")
    print("2. 按 F9 键重新计算所有公式")
    print("3. 或按 Ctrl+Shift+F9 强制重新计算")
    print("4. 按 Ctrl+S 保存文件")
    print("5. 关闭Excel文件")
    print("6. 重新运行转换命令")

def recalculate_excel_file(file_path):
    """重新计算Excel文件中的公式"""
    if not os.path.exists(file_path):
        print(f"❌ 文件不存在: {file_path}")
        return False
    
    print(f"🎯 开始处理Excel文件: {file_path}")
    
    # 首先尝试自动重新计算
    if try_win32com_recalculate(file_path):
        return True
    
    # 如果自动失败，给出手动指引
    manual_fix_excel(file_path)
    return False

if __name__ == "__main__":
    # 处理test_data.xlsx
    file_to_fix = "test_data.xlsx"
    
    if len(sys.argv) > 1:
        file_to_fix = sys.argv[1]
    
    success = recalculate_excel_file(file_to_fix)
    
    if success:
        print(f"\n🎉 文件修复完成! 现在可以重新转换:")
        print(f"   python cli.py -i {file_to_fix} -o output -f detailed")
    else:
        print(f"\n⚠️  请按照上述步骤手动修复文件")