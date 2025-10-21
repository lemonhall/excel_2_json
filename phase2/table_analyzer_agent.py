"""
表格分析 Agent
使用 LLM 智能分析表格类型、结构和语义
"""

import json
from typing import Dict, Any
from .base_agent import BaseAgent


class TableAnalyzerAgent(BaseAgent):
    """
    表格分析 Agent
    
    使用 LLM 来理解表格：
    1. 这是什么类型的表格（员工表、财务表、销售表等）
    2. 表格包含什么样的数据
    3. 表格的结构如何（有无表头、合并单元格、统计行等）
    4. 表格的业务含义是什么
    """
    
    def __init__(self):
        system_prompt = """你是一个专业的 Excel 表格分析专家。你的任务是分析用户提供的 Excel 表格数据（JSON 格式），理解它的类型、结构和业务含义。

你需要分析：
1. **表格类型**：这是什么类型的表格？（如：员工信息表、财务报表、销售数据表、库存表、客户信息表等）
2. **表格标题**：表格的标题是什么？
3. **业务描述**：用1-2句话描述这个表格的业务用途
4. **结构特征**：
   - 是否有表头（header）？表头在哪一行？
   - 是否有合并单元格？
   - 是否有公式计算？
   - 是否有统计汇总行？
5. **数据特征**：
   - 包含哪些字段/列？
   - 大约有多少行数据？
   - 数据的完整性如何？
6. **置信度**：你对自己判断的置信度（0-1之间的数值）

请以 JSON 格式返回分析结果：
```json
{
  "table_type": "表格类型（如：employee, financial, sales, inventory, customer, unknown）",
  "table_title": "表格标题",
  "description": "表格的业务描述",
  "confidence": 0.95,
  "structure": {
    "has_header": true,
    "header_row": 1,
    "has_merged_cells": true,
    "has_formulas": true,
    "has_statistics": true,
    "data_start_row": 2,
    "estimated_data_rows": 10
  },
  "columns": ["列名1", "列名2", "列名3"],
  "key_observations": ["关键观察点1", "关键观察点2"]
}
```

请仔细分析，给出准确的判断。"""
        
        super().__init__(name="TableAnalyzer", system_prompt=system_prompt)
    
    def analyze(self, sheet_data: Dict) -> Dict:
        """
        分析表格
        
        Args:
            sheet_data: 第一阶段输出的工作表数据
            
        Returns:
            表格分析结果
        """
        # 准备输入数据 - 简化数据以减少 token 消耗
        simplified_data = self._simplify_sheet_data(sheet_data)
        
        # 构建提示
        prompt = f"""请分析以下 Excel 表格数据：

工作表名称：{sheet_data.get('worksheet_name', 'Unknown')}

表格维度：
- 最大行数：{sheet_data.get('dimensions', {}).get('max_row', 0)}
- 最大列数：{sheet_data.get('dimensions', {}).get('max_column', 0)}

元数据：
- 是否有公式：{sheet_data.get('metadata', {}).get('has_formulas', False)}
- 是否有合并单元格：{sheet_data.get('metadata', {}).get('has_merged_cells', False)}
- 非空单元格数：{sheet_data.get('metadata', {}).get('non_empty_cells', 0)}

表格数据示例（前几行）：
```json
{json.dumps(simplified_data, ensure_ascii=False, indent=2)}
```

请分析这个表格的类型、结构和业务含义，并以 JSON 格式返回结果。"""
        
        print(f"\n[{self.name}] 正在分析表格...")
        
        # 调用 LLM
        response = self.chat(prompt, temperature=0.3)
        
        # 提取 JSON 结果
        result = self.extract_json_from_response(response)
        
        if result:
            print(f"[{self.name}] 分析完成：表格类型 = {result.get('table_type', 'unknown')}, 置信度 = {result.get('confidence', 0)}")
            return result
        else:
            print(f"[{self.name}] 分析失败，返回默认结果")
            return {
                "table_type": "unknown",
                "table_title": "",
                "description": "无法分析表格",
                "confidence": 0.0,
                "structure": {},
                "columns": [],
                "key_observations": [],
                "error": "LLM 返回格式错误"
            }
    
    def _simplify_sheet_data(self, sheet_data: Dict, max_rows: int = 10) -> Dict:
        """
        简化表格数据，只保留前几行用于分析
        
        Args:
            sheet_data: 完整的工作表数据
            max_rows: 最多保留多少行
            
        Returns:
            简化后的数据
        """
        data = sheet_data.get('data', {})
        simplified = {}
        
        row_keys = sorted(data.keys(), key=lambda x: int(x.split('_')[1]))[:max_rows]
        
        for row_key in row_keys:
            row_data = data[row_key]
            simplified_row = {}
            
            for col_key, cell_data in row_data.items():
                if isinstance(cell_data, dict):
                    value = cell_data.get('value')
                    
                    # 简化单元格数据
                    if isinstance(value, dict) and value.get('is_formula'):
                        # 公式单元格：保留公式和计算值
                        simplified_row[col_key] = {
                            'value': value.get('calculated_value'),
                            'formula': value.get('formula'),
                            'is_formula': True
                        }
                    else:
                        # 普通单元格：只保留值
                        simplified_row[col_key] = {'value': value}
                    
                    # 如果是合并单元格，标记一下
                    if cell_data.get('is_merged'):
                        simplified_row[col_key]['is_merged'] = True
            
            simplified[row_key] = simplified_row
        
        return simplified
