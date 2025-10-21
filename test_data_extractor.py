"""
测试 DataExtractorAgent
"""

import json
import sys
from pathlib import Path

# 添加项目路径
sys.path.insert(0, str(Path(__file__).parent))

from phase2.table_analyzer_agent import TableAnalyzerAgent
from phase2.data_extractor_agent import DataExtractorAgent


def test_data_extractor():
    """测试数据提取 Agent"""
    
    print("=" * 80)
    print("测试 DataExtractorAgent")
    print("=" * 80)
    
    # 加载第一阶段的输出
    try:
        with open("output/test_data_detailed.json", 'r', encoding='utf-8') as f:
            phase1_data = json.load(f)
    except FileNotFoundError:
        print("错误：找不到 output/test_data_detailed.json 文件")
        return
    
    # 创建 Agents
    table_analyzer = TableAnalyzerAgent()
    data_extractor = DataExtractorAgent()
    
    # 分析第一个工作表
    sheets = phase1_data.get('sheets', {})
    sheet_name = list(sheets.keys())[0]
    sheet_data = sheets[sheet_name]
    
    print(f"\n工作表: {sheet_name}")
    print("=" * 80)
    
    # 步骤1: 分析表格
    print("\n【步骤1】分析表格结构...")
    table_analysis = table_analyzer.analyze(sheet_data)
    print(f"\n表格类型: {table_analysis.get('table_type')}")
    print(f"表格标题: {table_analysis.get('table_title')}")
    print(f"列名: {', '.join(table_analysis.get('columns', []))}")
    
    # 步骤2: 提取数据
    print(f"\n{'='*80}")
    print("【步骤2】提取结构化数据...")
    extracted_data = data_extractor.extract(sheet_data, table_analysis)
    
    # 打印结果
    print(f"\n{'='*80}")
    print("提取结果：")
    print("=" * 80)
    print(json.dumps(extracted_data, ensure_ascii=False, indent=2))
    
    # 保存结果
    output_file = "output/extracted_data.json"
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump({
            'table_analysis': table_analysis,
            'extracted_data': extracted_data
        }, f, ensure_ascii=False, indent=2)
    
    print(f"\n结果已保存到: {output_file}")


if __name__ == "__main__":
    test_data_extractor()
