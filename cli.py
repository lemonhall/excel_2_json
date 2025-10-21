#!/usr/bin/env python3
"""
Excel to JSON 命令行工具
支持批量转换和多种输出格式
"""

import argparse
import os
import sys
import glob
from pathlib import Path
from excel_to_json import ExcelToJsonConverter


def process_single_file(input_file: str, output_dir: str, format_type: str, 
                       header_row: int = 1) -> bool:
    """处理单个Excel文件"""
    try:
        print(f"\n开始处理文件: {input_file}")
        
        converter = ExcelToJsonConverter(input_file)
        
        # 生成输出文件名
        base_name = Path(input_file).stem
        output_file = os.path.join(output_dir, f"{base_name}_{format_type}.json")
        
        # 转换数据
        if format_type == 'table':
            # 表格模式需要指定表头行
            data = converter.convert_all_sheets(output_format='table')
        else:
            data = converter.convert_all_sheets(output_format=format_type)
        
        # 保存结果
        converter.save_json(data, output_file)
        
        print(f"✓ 成功转换: {input_file} -> {output_file}")
        return True
        
    except Exception as e:
        print(f"✗ 转换失败: {input_file} - {str(e)}")
        return False


def process_batch(input_pattern: str, output_dir: str, format_type: str,
                 header_row: int = 1) -> None:
    """批量处理Excel文件"""
    # 查找匹配的文件
    files = glob.glob(input_pattern)
    
    if not files:
        print(f"未找到匹配的文件: {input_pattern}")
        return
    
    print(f"找到 {len(files)} 个文件需要处理")
    
    # 确保输出目录存在
    os.makedirs(output_dir, exist_ok=True)
    
    success_count = 0
    fail_count = 0
    
    for file_path in files:
        if process_single_file(file_path, output_dir, format_type, header_row):
            success_count += 1
        else:
            fail_count += 1
    
    print(f"\n处理完成:")
    print(f"  成功: {success_count} 个文件")
    print(f"  失败: {fail_count} 个文件")


def analyze_excel_structure(file_path: str) -> None:
    """分析Excel文件结构"""
    try:
        converter = ExcelToJsonConverter(file_path)
        converter.load_excel()
        
        print(f"\n=== Excel文件结构分析 ===")
        print(f"文件: {file_path}")
        print(f"工作表数量: {len(converter.workbook.sheetnames)}")
        
        for sheet_name in converter.workbook.sheetnames:
            worksheet = converter.workbook[sheet_name]
            merged_cells = converter.analyze_merged_cells(worksheet)
            
            print(f"\n工作表: {sheet_name}")
            print(f"  尺寸: {worksheet.max_row} 行 x {worksheet.max_column} 列")
            print(f"  合并单元格数量: {len(merged_cells)}")
            
            # 检查公式
            formula_count = 0
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        formula_count += 1
            
            print(f"  公式数量: {formula_count}")
            
            # 显示前几行数据预览
            print(f"  数据预览 (前3行):")
            for row_idx in range(1, min(4, worksheet.max_row + 1)):
                row_data = []
                for col_idx in range(1, min(6, worksheet.max_column + 1)):  # 最多显示5列
                    cell = worksheet.cell(row_idx, col_idx)
                    value = str(cell.value)[:20] if cell.value else ""
                    row_data.append(value)
                print(f"    行{row_idx}: {' | '.join(row_data)}")
        
        print(f"\n=== 分析完成 ===")
        
    except Exception as e:
        print(f"分析失败: {str(e)}")


def main():
    parser = argparse.ArgumentParser(
        description="Excel to JSON 转换工具 - 专门处理复杂Excel文件",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 转换单个文件（详细模式）
  python cli.py -i data.xlsx -o output/ -f detailed
  
  # 批量转换（表格模式）
  python cli.py -i "data/*.xlsx" -o output/ -f table
  
  # 分析Excel文件结构
  python cli.py -i data.xlsx --analyze
  
  # 指定表头行号
  python cli.py -i data.xlsx -o output/ -f table --header-row 2

支持的输出格式:
  - detailed: 包含公式、合并单元格等完整信息
  - simple:   基本数据，不包含公式和合并信息
  - table:    表格格式，适合规整的数据表
        """
    )
    
    parser.add_argument(
        '-i', '--input',
        required=True,
        help='输入Excel文件路径或通配符模式 (如: "*.xlsx" 或 "data/file.xlsx")'
    )
    
    parser.add_argument(
        '-o', '--output',
        default='output',
        help='输出目录 (默认: output)'
    )
    
    parser.add_argument(
        '-f', '--format',
        choices=['detailed', 'simple', 'table'],
        default='detailed',
        help='输出格式 (默认: detailed)'
    )
    
    parser.add_argument(
        '--header-row',
        type=int,
        default=1,
        help='表头所在行号，仅在table格式下有效 (默认: 1)'
    )
    
    parser.add_argument(
        '--analyze',
        action='store_true',
        help='仅分析Excel文件结构，不进行转换'
    )
    
    args = parser.parse_args()
    
    # 仅分析模式
    if args.analyze:
        if '*' in args.input or '?' in args.input:
            files = glob.glob(args.input)
            for file_path in files:
                analyze_excel_structure(file_path)
        else:
            analyze_excel_structure(args.input)
        return
    
    # 转换模式
    if '*' in args.input or '?' in args.input:
        # 批量处理
        process_batch(args.input, args.output, args.format, args.header_row)
    else:
        # 单文件处理
        if not os.path.exists(args.input):
            print(f"错误: 文件不存在 - {args.input}")
            sys.exit(1)
        
        os.makedirs(args.output, exist_ok=True)
        success = process_single_file(args.input, args.output, args.format, args.header_row)
        
        if not success:
            sys.exit(1)


if __name__ == "__main__":
    main()