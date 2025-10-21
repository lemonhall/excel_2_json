"""
配置管理和 OpenAI 客户端初始化
"""

import os
from typing import Optional
from dotenv import load_dotenv
from openai import OpenAI

# 加载 .env 文件
load_dotenv()


class Config:
    """配置管理类"""
    
    def __init__(self):
        self.openai_api_key = os.getenv('OPENAI_API_KEY')
        self.openai_model = os.getenv('OPENAI_MODEL', 'deepseek-chat')
        self.openai_base_url = os.getenv('OPENAI_BASE_URL')
        
        if not self.openai_api_key:
            raise ValueError("OPENAI_API_KEY 未设置，请检查 .env 文件")
    
    def get_openai_client(self) -> OpenAI:
        """获取 OpenAI 客户端"""
        return OpenAI(
            api_key=self.openai_api_key,
            base_url=self.openai_base_url
        )


# 全局配置实例
config = Config()
