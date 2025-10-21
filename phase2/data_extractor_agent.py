"""
数据提取 Agent
使用 LLM 智能提取和结构化数据
"""

import json
from typing import Dict, List, Any
from .base_agent import BaseAgent


class DataExtractorAgent(BaseAgent):
    """
    数据提取 Agent
    
    根据 TableAnalyzerAgent 的分析结果，智能提取表格中的结构化数据：
    1. 提取表头字段
    2. 提取数据行，转换为结构化对象
    3. 识别和提取统计汇总信息
    4. 处理合并单元格和公式计算值
    """
    
    def __init__(self):
        system_prompt = """你是一个专业的数据提取专家。你的任务是从 Excel 表格的 JSON 数据中提取出干净、结构化的数据。

你会收到：
1. 表格的原始 JSON 数据
2. TableAnalyzer 对表格的分析结果（表格类型、结构信息等）

你需要提取：
1. **表头（headers）**：一个字符串数组，包含所有列的名称
2. **数据行（data_rows）**：一个对象数组，每个对象代表一行数据，键是列名，值是单元格的值
3. **统计信息（statistics）**：提取统计汇总行的数据（如：总计、平均值、最大值等）

注意事项：
- 如果单元格有公式，使用 calculated_value（计算结果）而不是 formula（公式本身）
- 忽略空行和空单元格
- 保持数据类型（数字就是数字，字符串就是字符串）
- 统计行不要放到 data_rows 里，要单独提取到 statistics

请以 JSON 格式返回结果：
```json
{
  "headers": ["列名1", "列名2", "列名3"],
  "data_rows": [
    {"列名1": "值1", "列名2": 123, "列名3": "值3"},
    {"列名1": "值4", "列名2": 456, "列名3": "值6"}
  ],
  "statistics": {
    "总计": 12345,
    "平均值": 6172.5
  },
  "extraction_info": {
    "total_rows_extracted": 2,
    "total_columns": 3,
    "statistics_count": 2
  }
}
```"""
        
        super().__init__(name="DataExtractor", system_prompt=system_prompt)
    
    def extract(self, sheet_data: Dict, table_analysis: Dict) -> Dict:
        """
        提取数据
        
        Args:
            sheet_data: 原始的工作表数据
            table_analysis: TableAnalyzerAgent 的分析结果
            
        Returns:
            结构化的数据对象
        """
        # 根据分析结果确定要提取的行范围
        structure = table_analysis.get('structure', {})
        header_row = structure.get('header_row', 1)
        data_start_row = structure.get('data_start_row', 2)
        
        # 准备简化的数据用于提取
        simplified_data = self._prepare_extraction_data(sheet_data)
        
        # 构建提示
        prompt = f"""请从以下 Excel 表格数据中提取结构化数据。

**表格分析结果**：
- 表格类型：{table_analysis.get('table_type', 'unknown')}
- 表格标题：{table_analysis.get('table_title', '')}
- 表头所在行：第 {header_row} 行
- 数据开始行：第 {data_start_row} 行
- 列名：{', '.join(table_analysis.get('columns', []))}
- 是否有统计行：{structure.get('has_statistics', False)}

**表格数据**：
```json
{json.dumps(simplified_data, ensure_ascii=False, indent=2)}
```

请提取：
1. 表头数组
2. 所有数据行（不包括统计行）
3. 统计信息（如果有的话）

返回 JSON 格式的结果。"""
        
        print(f"\n[{self.name}] 正在提取数据...")
        
        # 调用 LLM
        response = self.chat(prompt, temperature=0.1)
        
        # 提取 JSON 结果
        result = self.extract_json_from_response(response)
        
        if result:
            data_count = len(result.get('data_rows', []))
            stats_count = len(result.get('statistics', {}))
            print(f"[{self.name}] 提取完成：{data_count} 行数据，{stats_count} 个统计项")
            return result
        else:
            print(f"[{self.name}] 提取失败，返回空结果")
            return {
                "headers": [],
                "data_rows": [],
                "statistics": {},
                "extraction_info": {},
                "error": "LLM 返回格式错误"
            }
    
    def _prepare_extraction_data(self, sheet_data: Dict) -> Dict:
        """
        准备用于提取的数据
        将原始数据转换为更容易理解的格式
        """
        data = sheet_data.get('data', {})
        prepared = {}
        
        for row_key in sorted(data.keys(), key=lambda x: int(x.split('_')[1])):
            row_num = int(row_key.split('_')[1])
            row_data = data[row_key]
            
            prepared_row = {}
            for col_key, cell_data in row_data.items():
                if isinstance(cell_data, dict):
                    value = cell_data.get('value')
                    
                    # 处理公式：使用计算值
                    if isinstance(value, dict) and value.get('is_formula'):
                        prepared_row[col_key] = value.get('calculated_value')
                    else:
                        prepared_row[col_key] = value
            
            prepared[f'row_{row_num}'] = prepared_row
        
        return prepared
