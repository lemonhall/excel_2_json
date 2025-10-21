"""
测试用例和示例代码
"""

import unittest
import os
import json
import tempfile
from pathlib import Path
from excel_to_json import ExcelToJsonConverter
from openpyxl import Workbook
from openpyxl.utils import get_column_letter


class TestExcelToJsonConverter(unittest.TestCase):
    """Excel转JSON转换器测试"""
    
    def setUp(self):
        """设置测试环境"""
        self.test_dir = tempfile.mkdtemp()
        self.test_excel_file = os.path.join(self.test_dir, "test.xlsx")
        self.create_test_excel()
    
    def tearDown(self):
        """清理测试环境"""
        import shutil
        shutil.rmtree(self.test_dir)
    
    def create_test_excel(self):
        """创建测试用的Excel文件"""
        wb = Workbook()
        
        # 创建第一个工作表 - 基本数据
        ws1 = wb.active
        ws1.title = "基本数据"
        
        # 添加表头
        headers = ["姓名", "年龄", "城市", "薪资"]
        for col, header in enumerate(headers, 1):
            ws1.cell(1, col, header)
        
        # 添加数据
        data = [
            ["张三", 25, "北京", 8000],
            ["李四", 30, "上海", 12000],
            ["王五", 28, "深圳", 15000]
        ]
        
        for row, row_data in enumerate(data, 2):
            for col, value in enumerate(row_data, 1):
                ws1.cell(row, col, value)
        
        # 添加公式
        ws1.cell(5, 1, "平均薪资")
        ws1.cell(5, 4, "=AVERAGE(D2:D4)")
        
        # 创建第二个工作表 - 复杂数据（带合并单元格）
        ws2 = wb.create_sheet("复杂数据")
        
        # 合并单元格标题
        ws2.merge_cells('A1:D1')
        ws2.cell(1, 1, "员工信息汇总表")
        
        # 合并的子标题
        ws2.merge_cells('A2:B2')
        ws2.cell(2, 1, "个人信息")
        ws2.merge_cells('C2:D2')
        ws2.cell(2, 3, "工作信息")
        
        # 列标题
        ws2.cell(3, 1, "姓名")
        ws2.cell(3, 2, "年龄")
        ws2.cell(3, 3, "部门")
        ws2.cell(3, 4, "职位")
        
        # 数据
        data2 = [
            ["张三", 25, "技术部", "工程师"],
            ["李四", 30, "销售部", "经理"],
        ]
        
        for row, row_data in enumerate(data2, 4):
            for col, value in enumerate(row_data, 1):
                ws2.cell(row, col, value)
        
        # 保存文件
        wb.save(self.test_excel_file)
    
    def test_load_excel(self):
        """测试Excel文件加载"""
        converter = ExcelToJsonConverter(self.test_excel_file)
        converter.load_excel()
        
        self.assertIsNotNone(converter.workbook)
        self.assertEqual(len(converter.workbook.sheetnames), 2)
    
    def test_analyze_merged_cells(self):
        """测试合并单元格分析"""
        converter = ExcelToJsonConverter(self.test_excel_file)
        converter.load_excel()
        
        ws = converter.workbook["复杂数据"]
        merged_info = converter.analyze_merged_cells(ws)
        
        self.assertGreater(len(merged_info), 0)
        
        # 检查特定合并单元格
        self.assertIn("1_1", merged_info)  # A1单元格
        self.assertEqual(merged_info["1_1"]["value"], "员工信息汇总表")
    
    def test_convert_simple_format(self):
        """测试简单格式转换"""
        converter = ExcelToJsonConverter(self.test_excel_file)
        result = converter.convert_all_sheets(output_format='simple')
        
        self.assertIn("file_info", result)
        self.assertIn("sheets", result)
        self.assertIn("基本数据", result["sheets"])
        self.assertIn("复杂数据", result["sheets"])
    
    def test_convert_detailed_format(self):
        """测试详细格式转换"""
        converter = ExcelToJsonConverter(self.test_excel_file)
        result = converter.convert_all_sheets(output_format='detailed')
        
        sheet_data = result["sheets"]["基本数据"]
        self.assertIn("merged_cells", sheet_data)
        self.assertIn("metadata", sheet_data)
        self.assertTrue(sheet_data["metadata"]["has_formulas"])
    
    def test_convert_table_format(self):
        """测试表格格式转换"""
        converter = ExcelToJsonConverter(self.test_excel_file)
        result = converter.convert_all_sheets(output_format='table')
        
        basic_data = result["sheets"]["基本数据"]
        self.assertIsInstance(basic_data, list)
        self.assertGreater(len(basic_data), 0)
    
    def test_save_json(self):
        """测试JSON保存"""
        converter = ExcelToJsonConverter(self.test_excel_file)
        data = converter.convert_all_sheets()
        
        output_file = os.path.join(self.test_dir, "output.json")
        converter.save_json(data, output_file)
        
        self.assertTrue(os.path.exists(output_file))
        
        # 验证JSON文件内容
        with open(output_file, 'r', encoding='utf-8') as f:
            loaded_data = json.load(f)
        
        self.assertEqual(loaded_data["file_info"]["total_sheets"], 2)


def create_example_excel():
    """创建示例Excel文件用于演示"""
    wb = Workbook()
    
    # 删除默认工作表
    wb.remove(wb.active)
    
    # 1. 销售数据表
    ws_sales = wb.create_sheet("销售数据")
    
    # 标题（合并单元格）
    ws_sales.merge_cells('A1:F1')
    ws_sales.cell(1, 1, "2024年销售业绩报告")
    
    # 子标题
    ws_sales.merge_cells('A2:C2')
    ws_sales.cell(2, 1, "产品信息")
    ws_sales.merge_cells('D2:F2')
    ws_sales.cell(2, 4, "销售数据")
    
    # 列标题
    headers = ["产品名称", "类别", "单价", "销量", "金额", "增长率"]
    for col, header in enumerate(headers, 1):
        ws_sales.cell(3, col, header)
    
    # 销售数据
    sales_data = [
        ["iPhone 15", "手机", 6999, 1200, "=C4*D4", "=E4/100000"],
        ["MacBook Pro", "电脑", 12999, 800, "=C5*D5", "=E5/100000"],
        ["iPad Air", "平板", 4599, 1500, "=C6*D6", "=E6/100000"],
        ["AirPods Pro", "耳机", 1999, 2000, "=C7*D7", "=E7/100000"]
    ]
    
    for row, row_data in enumerate(sales_data, 4):
        for col, value in enumerate(row_data, 1):
            ws_sales.cell(row, col, value)
    
    # 汇总行（合并单元格）
    ws_sales.merge_cells('A8:D8')
    ws_sales.cell(8, 1, "总计")
    ws_sales.cell(8, 5, "=SUM(E4:E7)")
    ws_sales.cell(8, 6, "=AVERAGE(F4:F7)")
    
    # 2. 员工信息表
    ws_employee = wb.create_sheet("员工信息")
    
    # 部门标题（合并单元格）
    ws_employee.merge_cells('A1:E1')
    ws_employee.cell(1, 1, "公司员工信息统计")
    
    # 分组标题
    ws_employee.merge_cells('A2:B2')
    ws_employee.cell(2, 1, "基本信息")
    ws_employee.merge_cells('C2:D2')
    ws_employee.cell(2, 3, "职位信息")
    ws_employee.cell(2, 5, "薪资")
    
    # 列标题
    emp_headers = ["姓名", "年龄", "部门", "职位", "月薪"]
    for col, header in enumerate(emp_headers, 1):
        ws_employee.cell(3, col, header)
    
    # 员工数据
    emp_data = [
        ["张三", 28, "技术部", "高级工程师", 15000],
        ["李四", 32, "技术部", "架构师", 25000],
        ["王五", 26, "产品部", "产品经理", 18000],
        ["赵六", 30, "销售部", "销售总监", 22000],
        ["钱七", 25, "技术部", "初级工程师", 10000]
    ]
    
    for row, row_data in enumerate(emp_data, 4):
        for col, value in enumerate(row_data, 1):
            ws_employee.cell(row, col, value)
    
    # 统计信息
    ws_employee.cell(10, 1, "平均年龄")
    ws_employee.cell(10, 2, "=AVERAGE(B4:B8)")
    ws_employee.cell(11, 1, "平均薪资")
    ws_employee.cell(11, 2, "=AVERAGE(E4:E8)")
    ws_employee.cell(12, 1, "最高薪资")
    ws_employee.cell(12, 2, "=MAX(E4:E8)")
    
    # 3. 财务报表
    ws_finance = wb.create_sheet("财务报表")
    
    # 报表标题
    ws_finance.merge_cells('A1:D1')
    ws_finance.cell(1, 1, "第三季度财务汇总")
    
    # 月份标题（合并单元格）
    months = ["7月", "8月", "9月", "合计"]
    for col, month in enumerate(months, 2):
        ws_finance.cell(2, col, month)
    
    # 财务项目
    finance_items = [
        ["收入", 1000000, 1200000, 1100000, "=SUM(B3:D3)"],
        ["成本", 600000, 700000, 650000, "=SUM(B4:D4)"],
        ["毛利润", "=B3-B4", "=C3-C4", "=D3-D4", "=SUM(B5:D5)"],
        ["净利润", "=B5*0.8", "=C5*0.8", "=D5*0.8", "=SUM(B6:D6)"]
    ]
    
    for row, row_data in enumerate(finance_items, 3):
        ws_finance.cell(row, 1, row_data[0])  # 项目名称
        for col, value in enumerate(row_data[1:], 2):
            ws_finance.cell(row, col, value)
    
    # 保存示例文件
    example_file = "example_complex.xlsx"
    wb.save(example_file)
    print(f"示例Excel文件已创建: {example_file}")
    
    return example_file


def run_example():
    """运行转换示例"""
    print("=== Excel to JSON 转换器示例 ===\n")
    
    # 创建示例Excel文件
    excel_file = create_example_excel()
    
    try:
        # 创建转换器
        converter = ExcelToJsonConverter(excel_file)
        
        print("1. 分析Excel文件结构...")
        converter.load_excel()
        
        for sheet_name in converter.workbook.sheetnames:
            worksheet = converter.workbook[sheet_name]
            merged_cells = converter.analyze_merged_cells(worksheet)
            
            print(f"\n工作表: {sheet_name}")
            print(f"  尺寸: {worksheet.max_row} 行 x {worksheet.max_column} 列")
            print(f"  合并单元格: {len(merged_cells)} 个")
            
            # 统计公式
            formula_count = 0
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        formula_count += 1
            print(f"  公式数量: {formula_count}")
        
        print("\n2. 转换为不同格式...")
        
        # 详细格式
        print("  转换为详细格式...")
        detailed_data = converter.convert_all_sheets(output_format='detailed')
        converter.save_json(detailed_data, "output_detailed_example.json")
        
        # 表格格式
        print("  转换为表格格式...")
        table_data = converter.convert_all_sheets(output_format='table')
        converter.save_json(table_data, "output_table_example.json")
        
        # 简单格式
        print("  转换为简单格式...")
        simple_data = converter.convert_all_sheets(output_format='simple')
        converter.save_json(simple_data, "output_simple_example.json")
        
        print("\n3. 转换完成！")
        print("生成的文件:")
        print("  - example_complex.xlsx (示例Excel文件)")
        print("  - output_detailed_example.json (详细格式)")
        print("  - output_table_example.json (表格格式)")
        print("  - output_simple_example.json (简单格式)")
        
        # 显示部分结果
        print("\n4. 部分转换结果预览:")
        print("销售数据表格格式（前2行）:")
        sales_table = table_data["sheets"]["销售数据"]
        for i, row in enumerate(sales_table[:2]):
            print(f"  第{i+1}行:")
            for key, value in row.items():
                if isinstance(value, dict) and 'value' in value:
                    print(f"    {key}: {value['value']}")
        
    except Exception as e:
        print(f"示例运行失败: {str(e)}")
    
    finally:
        # 清理示例文件
        if os.path.exists(excel_file):
            try:
                os.remove(excel_file)
                print(f"\n已清理示例文件: {excel_file}")
            except:
                pass


if __name__ == "__main__":
    # 选择运行模式
    import sys
    
    if len(sys.argv) > 1 and sys.argv[1] == "test":
        # 运行测试
        unittest.main(argv=[''], exit=False)
    elif len(sys.argv) > 1 and sys.argv[1] == "example":
        # 运行示例
        run_example()
    else:
        print("使用方法:")
        print("  python test_examples.py test     # 运行测试")
        print("  python test_examples.py example  # 运行示例")