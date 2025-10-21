"""
第二阶段：Excel数据语义化分析器
将技术化JSON转换为具有明确语义的对象
基于 LLM Agent 的智能分析系统
"""

from .config import config
from .base_agent import BaseAgent
from .table_analyzer_agent import TableAnalyzerAgent
from .data_extractor_agent import DataExtractorAgent

__version__ = "2.0.0"
__author__ = "Excel to JSON Team"

__all__ = [
    'config',
    'BaseAgent',
    'TableAnalyzerAgent',
    'DataExtractorAgent'
]