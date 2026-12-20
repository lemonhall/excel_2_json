# Excel to JSON 转换器

一个专门处理复杂Excel文件的Python工具，特别适合处理包含大量公式和合并单元格的Excel文件。

## 主要特性

### 🎯 核心功能
- **支持复杂Excel文件**: 处理包含公式、合并单元格的复杂Excel文件
- **多种输出格式**: 详细模式、简单模式、表格模式
- **公式计算**: 自动计算Excel公式并保留原始公式
- **合并单元格处理**: 智能识别和处理合并单元格
- **批量转换**: 支持批量处理多个Excel文件

### 📁 支持的文件格式
- `.xlsx` (Excel 2007及以上)
- `.xls` (Excel 97-2003)

### 🎨 输出格式

1. **详细模式 (detailed)**
   - 包含完整的单元格信息
   - 保留公式和计算结果
   - 记录合并单元格信息
   - 包含格式信息

2. **简单模式 (simple)**
   - 基本数据转换
   - 不包含公式信息
   - 适合简单数据提取

3. **表格模式 (table)**
   - 行列表格格式
   - 适合规整的数据表
   - 便于数据分析

## 安装和使用

### 环境要求
- Python 3.7+
- 依赖库见 `requirements.txt`

### 安装依赖
```bash
pip install -r requirements.txt
```

### 使用方法

#### 1. 命令行使用
```bash
# 转换单个文件（详细模式）
python cli.py -i data.xlsx -o output/ -f detailed

# 批量转换（表格模式）
python cli.py -i "data/*.xlsx" -o output/ -f table

# 分析Excel文件结构
python cli.py -i data.xlsx --analyze

# 指定表头行号
python cli.py -i data.xlsx -o output/ -f table --header-row 2
```

#### 2. 图形界面
```bash
python gui.py
```

#### 3. Python代码调用
```python
from excel_to_json import ExcelToJsonConverter

# 创建转换器
converter = ExcelToJsonConverter("example.xlsx")

# 转换所有工作表（详细模式）
detailed_data = converter.convert_all_sheets(output_format='detailed')
converter.save_json(detailed_data, "output_detailed.json")

# 转换为表格格式
table_data = converter.convert_all_sheets(output_format='table')
converter.save_json(table_data, "output_table.json")
```

## 项目结构

```
excel_2_json/
├── excel_to_json.py      # 核心转换器类
├── cli.py               # 命令行工具
├── gui.py               # 图形用户界面
├── test_examples.py     # 测试用例和示例
├── requirements.txt     # 依赖库列表
└── README.md           # 项目说明
```

## 功能详解

### 处理复杂Excel特性

#### 合并单元格
- 自动识别所有合并单元格区域
- 记录合并范围和主单元格位置
- 为合并区域内的所有单元格分配相同值

#### 公式计算
- 保留原始公式内容
- 自动计算公式结果
- 支持常见Excel函数 (SUM, AVERAGE, MAX, MIN等)

#### 数据类型识别
- 自动识别数字、文本、日期等数据类型
- 保持数据格式信息
- 支持日期时间格式转换

### 输出结构示例

#### 详细模式输出结构
```json
{
  "file_info": {
    "filename": "example.xlsx",
    "conversion_time": "2024-10-22T10:30:00",
    "total_sheets": 2
  },
  "sheets": {
    "工作表1": {
      "worksheet_name": "工作表1",
      "dimensions": {
        "max_row": 10,
        "max_column": 5
      },
      "data": {
        "row_1": {
          "A": {
            "value": "姓名",
            "coordinate": "A1",
            "data_type": "str"
          }
        }
      },
      "merged_cells": {
        "1_1": {
          "value": "合并标题",
          "is_merged": true,
          "main_cell": "1_1",
          "merge_range": "A1:C1",
          "row_span": 1,
          "col_span": 3
        }
      },
      "metadata": {
        "has_formulas": true,
        "has_merged_cells": true,
        "total_cells": 50,
        "non_empty_cells": 25
      }
    }
  }
}
```

#### 表格模式输出结构
```json
{
  "file_info": { ... },
  "sheets": {
    "销售数据": [
      {
        "产品名称": {
          "value": "iPhone 15",
          "is_merged": false,
          "coordinate": "A2"
        },
        "销量": {
          "value": 1200,
          "is_merged": false,
          "coordinate": "B2"
        },
        "金额": {
          "value": {
            "formula": "=A2*B2",
            "calculated_value": 8398800,
            "is_formula": true
          },
          "is_merged": false,
          "coordinate": "C2"
        }
      }
    ]
  }
}
```

## 命令行选项

```bash
python cli.py --help
```

### 参数说明
- `-i, --input`: 输入Excel文件路径或通配符模式
- `-o, --output`: 输出目录 (默认: output)
- `-f, --format`: 输出格式 (detailed|simple|table, 默认: detailed)
- `--header-row`: 表头行号，仅在table格式下有效 (默认: 1)
- `--analyze`: 仅分析Excel文件结构，不进行转换

## 测试和示例

### 运行测试
```bash
python test_examples.py test
```

### 运行示例
```bash
python test_examples.py example
```

这将创建一个包含复杂结构的示例Excel文件并进行转换，展示工具的各种功能。

## 常见使用场景

### 1. 财务报表转换
适合处理包含大量公式的财务报表，保留计算逻辑的同时获取计算结果。

### 2. 数据整理和迁移
将复杂的Excel数据转换为结构化JSON，便于导入数据库或其他系统。

### 3. 报表自动化
批量处理多个报表文件，统一转换为JSON格式用于后续处理。

### 4. 数据分析准备
将Excel数据转换为适合Python数据分析的格式。

## 注意事项

1. **🔥 Excel公式计算**: **这是最重要的问题！**
   - 如果JSON中公式的 `calculated_value` 为 `null`，说明Excel文件中的公式没有被计算
   - **解决方法**: 在Excel中打开文件，按 `F9` 重新计算，然后保存
   - **自动解决**: 运行 `python fix_excel_formulas.py your_file.xlsx`
   - **详细指南**: 参见 `FORMULA_CALCULATION_GUIDE.md`

2. **复杂公式**: 某些复杂的Excel公式可能无法完全计算，建议在Excel中先计算好再转换
3. **大文件处理**: 对于非常大的Excel文件，建议分批处理
4. **编码问题**: 确保Excel文件使用UTF-8编码，避免中文乱码
5. **内存使用**: 处理大文件时注意内存使用情况

## 扩展和定制

工具采用模块化设计，可以根据需要扩展功能：

- 添加新的输出格式
- 支持更多Excel功能
- 集成到其他系统中
- 添加数据验证功能

## 错误处理

工具提供详细的错误信息和日志，帮助定位和解决问题：

- 文件格式错误
- 公式计算错误
- 编码问题
- 内存不足等

## 许可证

本项目采用MIT许可证，详见LICENSE文件。

---

**Tips**: 对于特别复杂的Excel文件，建议先使用分析功能了解文件结构，然后选择合适的转换模式。

---

> **License notice (2026-12-20):** this repository is licensed under the **MIT + NO CLAUDE License (MITNC-1.0)** — see [LICENSE](LICENSE). It supersedes earlier license statements in this README. Third-party components keep their original licenses. Upstream license: https://github.com/the-shop/mitnc
