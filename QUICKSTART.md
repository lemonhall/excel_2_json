# 快速开始指南

## 🎯 项目已经设置完成！

你的Excel转JSON转换器现在已经可以使用了。以下是一些快速开始的方法：

### ✅ 已完成的设置
- ✅ uv虚拟环境已创建
- ✅ 所有依赖已安装
- ✅ 代码已测试并运行正常

### 🚀 快速使用

#### 🔥 重要：处理包含公式的Excel文件
```bash
# 如果Excel文件包含公式，先修复公式计算
python fix_excel_formulas.py your_file.xlsx

# 诊断公式状态
python diagnose_formulas.py
```

#### 1. 命令行使用（推荐）
```bash
# 分析Excel文件结构
python cli.py -i your_file.xlsx --analyze

# 转换为表格格式（最常用）
python cli.py -i your_file.xlsx -o output -f table

# 转换为详细格式（包含公式和合并单元格信息）
python cli.py -i your_file.xlsx -o output -f detailed

# 批量转换
python cli.py -i "*.xlsx" -o output -f table
```

#### 2. 图形界面
```bash
python gui.py
```

#### 3. Python代码中使用
```python
from excel_to_json import ExcelToJsonConverter

converter = ExcelToJsonConverter("your_file.xlsx")
data = converter.convert_all_sheets(output_format='table')
converter.save_json(data, "output.json")
```

### 📁 输出格式说明

1. **table格式** - 最实用，适合数据分析
   - 每行数据作为一个对象
   - 列名作为键，单元格值作为值
   - 保留坐标信息

2. **detailed格式** - 最完整，包含所有信息
   - 保留公式和计算结果
   - 记录合并单元格信息
   - 包含元数据统计

3. **simple格式** - 最简洁，仅基本数据
   - 不包含公式信息
   - 适合简单数据提取

### 🔥 特色功能

- **处理合并单元格** - 自动识别并正确处理
- **公式计算** - 保留公式的同时获取计算结果
- **批量处理** - 一次处理多个Excel文件
- **中文支持** - 完美支持中文内容
- **错误处理** - 详细的错误信息和日志

### 📋 测试文件

项目包含了一个测试文件 `test_data.xlsx`，你可以用它来测试各种功能：

```bash
# 查看测试文件结构
python cli.py -i test_data.xlsx --analyze

# 转换测试文件
python cli.py -i test_data.xlsx -o output -f table
```

### 🛠️ 常用命令

```bash
# Windows 快速启动脚本
start.bat

# 运行测试
python test_examples.py test

# 运行示例（会创建复杂的示例Excel文件）
python test_examples.py example
```

### 💡 使用建议

1. **对于复杂文件**：先用 `--analyze` 参数分析结构
2. **对于数据表**：推荐使用 `table` 格式
3. **对于报表**：使用 `detailed` 格式保留完整信息
4. **批量处理**：使用通配符模式如 `"*.xlsx"`

现在你可以开始处理你的Excel文件了！🎉