from openpyxl import load_workbook

def diagnose_excel_formulas(file_path):
    """诊断Excel文件中的公式状态"""
    print(f"🔍 诊断文件: {file_path}")
    
    # 读取公式
    wb_formulas = load_workbook(file_path, data_only=False)
    # 读取计算值
    wb_values = load_workbook(file_path, data_only=True)
    
    for sheet_name in wb_formulas.sheetnames:
        print(f"\n📊 工作表: {sheet_name}")
        ws_formulas = wb_formulas[sheet_name]
        ws_values = wb_values[sheet_name]
        
        formula_count = 0
        calculated_count = 0
        
        for row in ws_formulas.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    formula_count += 1
                    
                    # 检查对应位置的计算值
                    value_cell = ws_values.cell(cell.row, cell.column)
                    calculated_value = value_cell.value
                    
                    if calculated_value is not None:
                        calculated_count += 1
                        print(f"  ✅ {cell.coordinate}: {cell.value} = {calculated_value}")
                    else:
                        print(f"  ❌ {cell.coordinate}: {cell.value} = None (未计算)")
        
        print(f"📈 统计: {calculated_count}/{formula_count} 个公式有计算结果")
        
        if formula_count == 0:
            print("  📝 该工作表没有公式")

if __name__ == "__main__":
    diagnose_excel_formulas("test_data.xlsx")