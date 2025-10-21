"""
测试 Phase2 的 Agent 系统
"""

import json
import sys
from pathlib import Path

# 添加项目路径
sys.path.insert(0, str(Path(__file__).parent))

from phase2.config import config
from phase2.table_analyzer_agent import TableAnalyzerAgent


def test_table_analyzer():
    """测试表格分析 Agent"""
    
    print("=" * 80)
    print("测试 TableAnalyzerAgent")
    print("=" * 80)
    
    # 加载第一阶段的输出示例
    try:
        with open("output/test_data_detailed.json", 'r', encoding='utf-8') as f:
            phase1_data = json.load(f)
    except FileNotFoundError:
        print("错误：找不到 output/test_data_detailed.json 文件")
        print("请先运行第一阶段的转换器生成示例数据")
        return
    
    # 创建 Agent
    analyzer = TableAnalyzerAgent()
    
    # 分析每个工作表
    sheets = phase1_data.get('sheets', {})
    
    for sheet_name, sheet_data in sheets.items():
        print(f"\n{'='*80}")
        print(f"分析工作表: {sheet_name}")
        print(f"{'='*80}")
        
        # 执行分析
        result = analyzer.analyze(sheet_data)
        
        # 打印结果
        print(f"\n分析结果：")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        
        print(f"\n{'='*80}\n")
        
        # 只测试第一个工作表
        break


if __name__ == "__main__":
    test_table_analyzer()
