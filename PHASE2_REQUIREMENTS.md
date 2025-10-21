# 第二阶段：Excel数据语义化分析器

## 🎯 项目背景

**第一阶段已完成**：Excel → 结构化JSON转换器
- ✅ 处理复杂Excel文件（公式、合并单元格）
- ✅ 输出详细的技术化JSON数据
- ✅ 保留完整的结构和计算信息

**第二阶段目标**：基于 LLM Agent 的智能语义化分析
- 🚀 使用 LLM 智能理解表格类型和结构
- 🚀 自动提取和结构化数据
- 🚀 生成自然语言洞察和摘要
- 🚀 为下游 AI 分析提供高质量输入

---

## 📋 需求分析

### 输入示例（第一阶段输出）
```json
{
  "data": {
    "row_1": {
      "A": {"value": "姓名", "coordinate": "A1"},
      "B": {"value": "年龄", "coordinate": "B1"},
      "C": {"value": "城市", "coordinate": "C1"},
      "D": {"value": "薪资", "coordinate": "D1"}
    },
    "row_2": {
      "A": {"value": "张三", "coordinate": "A2"},
      "B": {"value": 25, "coordinate": "B2"},
      "C": {"value": "北京", "coordinate": "C2"},
      "D": {"value": 8000, "coordinate": "D2"}
    },
    "row_6": {
      "A": {"value": "平均薪资", "coordinate": "A6"},
      "D": {
        "value": {
          "formula": "=AVERAGE(D2:D5)",
          "calculated_value": 13250,
          "is_formula": true
        }
      }
    }
  }
}
```

### 期望输出（第二阶段目标）
```json
{
  "table_semantic": {
    "table_type": "employee_information",
    "table_title": "员工信息汇总表",
    "description": "包含员工基本信息和薪资统计的表格",
    "confidence": 0.95
  },
  "structured_data": {
    "employees": [
      {
        "name": "张三",
        "age": 25,
        "location": "北京",
        "salary": 8000,
        "salary_formatted": "8,000元"
      },
      {
        "name": "李四", 
        "age": 30,
        "location": "上海",
        "salary": 12000,
        "salary_formatted": "12,000元"
      }
    ],
    "statistics": {
      "total_employees": 4,
      "average_salary": 13250,
      "salary_range": {
        "min": 8000,
        "max": 18000
      },
      "location_distribution": {
        "北京": 1,
        "上海": 1,
        "深圳": 1,
        "广州": 1
      }
    }
  },
  "insights": [
    "该表记录了4名员工的基本信息",
    "员工年龄分布在25-35岁之间",
    "平均薪资为13,250元",
    "员工分布在4个不同城市：北京、上海、深圳、广州",
    "薪资最高的是赵六（18,000元），最低的是张三（8,000元）"
  ],
  "natural_language_summary": "这是一份员工信息汇总表，记录了张三、李四、王五、赵六4名员工的基本信息。张三25岁，在北京工作，薪资8000元；李四30岁，在上海工作，薪资12000元；王五28岁，在深圳工作，薪资15000元；赵六35岁，在广州工作，薪资18000元。这4名员工的平均薪资是13250元。",
  "llm_ready_input": {
    "context": "员工薪资分析数据",
    "data_summary": "4名员工，平均薪资13250元，分布在4个城市",
    "key_metrics": ["平均薪资: 13250", "员工数量: 4", "地域分布: 4城市"],
    "analysis_suggestions": [
      "可进行薪资水平分析",
      "可分析地域薪资差异",
      "可进行年龄与薪资关联分析"
    ]
  }
}
```

---

## 🏗️ 系统架构设计（基于 LLM Agent）

### 核心 Agent

1. **TableAnalyzerAgent（表格分析 Agent）**
   - 使用 LLM 理解表格类型（员工表、财务表、销售表等）
   - 分析表格结构（表头位置、数据行范围、统计行位置）
   - 识别表格标题和业务含义
   - 推断列的语义含义

2. **DataExtractorAgent（数据提取 Agent）**
   - 使用 LLM 智能识别表头
   - 提取结构化的数据行
   - 识别和提取统计信息
   - 处理合并单元格和公式计算值

3. **InsightGeneratorAgent（洞察生成 Agent）**（可选）
   - 使用 LLM 生成数据洞察
   - 创建自然语言摘要
   - 提供分析建议
   - 生成 LLM-Ready 的输入格式

### 处理流程

```
输入JSON 
  ↓
TableAnalyzerAgent（理解表格是什么）
  ↓
DataExtractorAgent（提取结构化数据）
  ↓
InsightGeneratorAgent（生成洞察和摘要）
  ↓
输出语义化对象
```

### 技术架构

- **基础框架**：BaseAgent 提供统一的 LLM 调用接口
- **配置管理**：.env 文件管理 OpenAI API 配置
- **Agent 协作**：每个 Agent 专注单一职责，通过数据流串联
- **灵活扩展**：可以轻松添加新的 Agent 处理特定场景

---

## 📊 支持的表格类型

### 优先级1：基础表格类型
- [x] 员工信息表
- [ ] 财务报表
- [ ] 销售数据表
- [ ] 客户信息表

### 优先级2：复杂表格类型
- [ ] 多层级表头表格
- [ ] 交叉分析表
- [ ] 时间序列数据表
- [ ] 多工作表关联表格

### 优先级3：特殊业务表格
- [ ] 金融分析表
- [ ] 风险评估表
- [ ] 合规检查表
- [ ] 审计报告表

---

## 🎛️ 配置和定制

### API 配置（.env 文件）
```bash
# OpenAI API 配置
OPENAI_API_KEY=your_api_key_here
OPENAI_MODEL=deepseek-chat
OPENAI_BASE_URL=https://api.deepseek.com
```

### Agent 参数调优
- **Temperature**：控制 LLM 输出的随机性（0.1-0.9）
- **Max Tokens**：控制输出长度
- **System Prompt**：每个 Agent 的角色定义和任务描述

---

## 🔧 技术实现要点

### 核心优势

1. **智能化**：使用 LLM 理解表格语义，不依赖硬编码规则
2. **鲁棒性**：能处理各种格式和结构的表格
3. **可扩展**：轻松添加新的 Agent 处理特定场景
4. **灵活性**：通过 Prompt 调整即可适应新需求

### LLM 调用策略

- **JSON 输出格式**：要求 LLM 返回结构化的 JSON
- **错误处理**：自动提取 JSON，处理格式错误
- **上下文管理**：合理简化输入数据，减少 token 消耗
- **对话历史**：记录每个 Agent 的对话历史便于调试

---

## 📈 测试和验证

### 测试策略
- 使用真实 Excel 数据测试每个 Agent
- 验证 Agent 之间的协作流程
- 检查输出格式的正确性
- 评估 LLM 理解的准确性

### 性能指标
- **处理速度**：单个表格处理时间
- **API 调用次数**：优化成本
- **准确率**：分析结果的正确率
- **成功率**：处理成功的表格比例

---

## 🎯 里程碑规划

### Phase 1: 核心 Agent（已完成 ✅）
- [x] 环境配置和 OpenAI API 集成
- [x] BaseAgent 基础类
- [x] TableAnalyzerAgent - 表格分析
- [x] DataExtractorAgent - 数据提取

### Phase 2: 增强功能（进行中）
- [ ] InsightGeneratorAgent - 洞察生成
- [ ] Agent 协调器 - 完整流水线
- [ ] 批量处理多个工作表
- [ ] 错误处理和重试机制

### Phase 3: 扩展和优化（计划中）
- [ ] 支持更多表格类型
- [ ] 性能优化和缓存
- [ ] GUI 界面集成
- [ ] 文档和使用指南

---

## 💡 创新点

1. **LLM 驱动**：完全基于 LLM 的智能分析，不依赖硬编码规则
2. **Agent 架构**：模块化设计，每个 Agent 专注单一职责
3. **灵活适应**：通过调整 Prompt 即可适应新的表格类型
4. **易于扩展**：添加新 Agent 非常简单
5. **对话式理解**：像人一样理解表格的含义和结构

---

## 🔮 未来扩展

- **更多表格类型**：根据实际需求逐步添加新的表格类型支持
- **多语言支持**：英文、日文等国际化
- **实时分析**：支持在线 Excel 数据流处理
- **可视化**：生成图表和可视化报告
- **API 服务化**：提供 REST API 接口

---

**备注**：本文档描述基于 LLM Agent 的智能化架构，通过 AI 理解表格语义，相比传统规则引擎更加灵活和鲁棒。