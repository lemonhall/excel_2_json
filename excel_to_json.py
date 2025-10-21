"""
Excel to JSON 转换器
专门处理包含公式和合并单元格的复杂Excel文件

主要功能：
1. 读取Excel文件（支持.xlsx, .xls格式）
2. 处理合并单元格
3. 计算公式结果
4. 转换为结构化JSON
5. 支持多种输出格式
"""

import json
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from typing import Dict, List, Any, Optional, Union
import re
from datetime import datetime
import numpy as np


class ExcelToJsonConverter:
    """Excel到JSON转换器，专门处理复杂的Excel文件"""
    
    def __init__(self, file_path: str):
        """
        初始化转换器
        
        Args:
            file_path: Excel文件路径
        """
        self.file_path = file_path
        self.workbook = None
        self.merged_cells_info = {}
        
    def load_excel(self):
        """加载Excel文件"""
        try:
            self.workbook = load_workbook(self.file_path, data_only=False)
            print(f"成功加载Excel文件: {self.file_path}")
            print(f"工作表列表: {self.workbook.sheetnames}")
        except Exception as e:
            raise Exception(f"加载Excel文件失败: {str(e)}")
    
    def analyze_merged_cells(self, worksheet):
        """分析合并单元格信息"""
        merged_info = {}
        
        for merged_range in worksheet.merged_cells.ranges:
            # 获取合并区域的范围
            min_row, min_col = merged_range.min_row, merged_range.min_col
            max_row, max_col = merged_range.max_row, merged_range.max_col
            
            # 获取主单元格的值
            main_cell = worksheet.cell(min_row, min_col)
            main_value = main_cell.value
            
            # 记录所有被合并的单元格
            for row in range(min_row, max_row + 1):
                for col in range(min_col, max_col + 1):
                    cell_key = f"{row}_{col}"
                    merged_info[cell_key] = {
                        'value': main_value,
                        'is_merged': True,
                        'main_cell': f"{min_row}_{min_col}",
                        'merge_range': f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}",
                        'row_span': max_row - min_row + 1,
                        'col_span': max_col - min_col + 1
                    }
        
        return merged_info
    
    def get_cell_value_with_formula(self, cell):
        """获取单元格值，处理公式"""
        if cell.value is None:
            return None
        
        # 如果是公式，尝试获取计算结果
        if isinstance(cell.value, str) and cell.value.startswith('='):
            try:
                # 加载带有计算值的工作簿
                wb_with_values = load_workbook(self.file_path, data_only=True)
                ws_with_values = wb_with_values[cell.parent.title]
                calculated_value = ws_with_values.cell(cell.row, cell.column).value
                
                return {
                    'formula': cell.value,
                    'calculated_value': calculated_value,
                    'is_formula': True
                }
            except:
                return {
                    'formula': cell.value,
                    'calculated_value': None,
                    'is_formula': True
                }
        
        # 处理日期类型
        if isinstance(cell.value, datetime):
            return cell.value.isoformat()
        
        return cell.value
    
    def worksheet_to_dict(self, worksheet_name: str, include_formulas: bool = True, 
                         include_merged_info: bool = True) -> Dict:
        """
        将工作表转换为字典
        
        Args:
            worksheet_name: 工作表名称
            include_formulas: 是否包含公式信息
            include_merged_info: 是否包含合并单元格信息
        """
        if not self.workbook:
            self.load_excel()
        
        worksheet = self.workbook[worksheet_name]
        merged_cells = self.analyze_merged_cells(worksheet)
        
        # 获取工作表的实际使用范围
        max_row = worksheet.max_row
        max_col = worksheet.max_column
        
        result = {
            'worksheet_name': worksheet_name,
            'dimensions': {
                'max_row': max_row,
                'max_column': max_col
            },
            'data': {},
            'merged_cells': merged_cells if include_merged_info else {},
            'metadata': {
                'has_formulas': False,
                'has_merged_cells': len(merged_cells) > 0,
                'total_cells': max_row * max_col,
                'non_empty_cells': 0
            }
        }
        
        # 遍历所有单元格
        for row in range(1, max_row + 1):
            row_data = {}
            
            for col in range(1, max_col + 1):
                cell = worksheet.cell(row, col)
                cell_key = f"{row}_{col}"
                col_letter = get_column_letter(col)
                
                # 获取单元格值
                if include_formulas:
                    cell_value = self.get_cell_value_with_formula(cell)
                else:
                    cell_value = cell.value
                
                # 检查是否有公式
                if isinstance(cell_value, dict) and cell_value.get('is_formula'):
                    result['metadata']['has_formulas'] = True
                
                # 构建单元格信息
                cell_info = {
                    'value': cell_value,
                    'coordinate': f"{col_letter}{row}",
                    'data_type': str(type(cell.value).__name__) if cell.value is not None else 'NoneType'
                }
                
                # 添加合并单元格信息
                if cell_key in merged_cells:
                    cell_info.update(merged_cells[cell_key])
                
                # 添加格式信息
                if hasattr(cell, 'number_format'):
                    cell_info['number_format'] = cell.number_format
                
                # 只保存非空单元格或合并单元格
                if cell.value is not None or cell_key in merged_cells:
                    row_data[col_letter] = cell_info
                    result['metadata']['non_empty_cells'] += 1
            
            if row_data:  # 只保存非空行
                result['data'][f"row_{row}"] = row_data
        
        return result
    
    def convert_to_table_format(self, worksheet_name: str, header_row: int = 1) -> List[Dict]:
        """
        将工作表转换为表格格式（行列表）
        
        Args:
            worksheet_name: 工作表名称
            header_row: 表头所在行号（从1开始）
        """
        if not self.workbook:
            self.load_excel()
        
        worksheet = self.workbook[worksheet_name]
        merged_cells = self.analyze_merged_cells(worksheet)
        
        # 获取表头
        headers = []
        max_col = worksheet.max_column
        
        for col in range(1, max_col + 1):
            cell_key = f"{header_row}_{col}"
            if cell_key in merged_cells:
                header_value = merged_cells[cell_key]['value']
            else:
                header_value = worksheet.cell(header_row, col).value
            
            headers.append(header_value or f"Column_{col}")
        
        # 转换数据行
        result = []
        max_row = worksheet.max_row
        
        for row in range(header_row + 1, max_row + 1):
            row_data = {}
            has_data = False
            
            for col in range(1, max_col + 1):
                cell_key = f"{row}_{col}"
                header = headers[col - 1]
                
                # 获取单元格值
                if cell_key in merged_cells:
                    cell_value = merged_cells[cell_key]['value']
                    is_merged = True
                else:
                    cell = worksheet.cell(row, col)
                    cell_value = self.get_cell_value_with_formula(cell)
                    is_merged = False
                
                if cell_value is not None:
                    has_data = True
                
                row_data[header] = {
                    'value': cell_value,
                    'is_merged': is_merged,
                    'coordinate': f"{get_column_letter(col)}{row}"
                }
            
            if has_data:
                result.append(row_data)
        
        return result
    
    def convert_all_sheets(self, output_format: str = 'detailed') -> Dict:
        """
        转换所有工作表
        
        Args:
            output_format: 输出格式 ('detailed', 'simple', 'table')
        """
        if not self.workbook:
            self.load_excel()
        
        result = {
            'file_info': {
                'filename': self.file_path.split('\\')[-1],
                'conversion_time': datetime.now().isoformat(),
                'total_sheets': len(self.workbook.sheetnames)
            },
            'sheets': {}
        }
        
        for sheet_name in self.workbook.sheetnames:
            print(f"正在转换工作表: {sheet_name}")
            
            if output_format == 'table':
                sheet_data = self.convert_to_table_format(sheet_name)
            elif output_format == 'simple':
                sheet_data = self.worksheet_to_dict(sheet_name, 
                                                  include_formulas=False, 
                                                  include_merged_info=False)
            else:  # detailed
                sheet_data = self.worksheet_to_dict(sheet_name, 
                                                  include_formulas=True, 
                                                  include_merged_info=True)
            
            result['sheets'][sheet_name] = sheet_data
        
        return result
    
    def save_json(self, data: Dict, output_path: str, indent: int = 2):
        """保存为JSON文件"""
        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=indent, default=str)
            print(f"JSON文件已保存到: {output_path}")
        except Exception as e:
            raise Exception(f"保存JSON文件失败: {str(e)}")


def main():
    """主函数示例"""
    # 使用示例
    converter = ExcelToJsonConverter("example.xlsx")
    
    try:
        # 转换所有工作表（详细模式）
        detailed_data = converter.convert_all_sheets(output_format='detailed')
        converter.save_json(detailed_data, "output_detailed.json")
        
        # 转换所有工作表（表格模式）
        table_data = converter.convert_all_sheets(output_format='table')
        converter.save_json(table_data, "output_table.json")
        
        # 转换所有工作表（简单模式）
        simple_data = converter.convert_all_sheets(output_format='simple')
        converter.save_json(simple_data, "output_simple.json")
        
        print("转换完成！")
        
    except Exception as e:
        print(f"转换失败: {str(e)}")


if __name__ == "__main__":
    main()