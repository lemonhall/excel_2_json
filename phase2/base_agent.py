"""
基础 Agent 类
所有智能 Agent 的基类
"""

import json
from typing import Dict, List, Any, Optional
from openai import OpenAI
from .config import config


class BaseAgent:
    """
    基础 Agent 类
    
    所有智能 Agent 都继承此类，提供与 LLM 交互的基础能力
    """
    
    def __init__(self, name: str, system_prompt: str):
        """
        初始化 Agent
        
        Args:
            name: Agent 名称
            system_prompt: 系统提示词，定义 Agent 的角色和任务
        """
        self.name = name
        self.system_prompt = system_prompt
        self.client = config.get_openai_client()
        self.model = config.openai_model
        self.conversation_history = []
    
    def chat(self, user_message: str, temperature: float = 0.7, max_tokens: int = 4000) -> str:
        """
        与 LLM 对话
        
        Args:
            user_message: 用户消息
            temperature: 温度参数，控制随机性
            max_tokens: 最大 token 数
            
        Returns:
            LLM 的回复
        """
        messages = [
            {"role": "system", "content": self.system_prompt},
            {"role": "user", "content": user_message}
        ]
        
        try:
            response = self.client.chat.completions.create(
                model=self.model,
                messages=messages,
                temperature=temperature,
                max_tokens=max_tokens
            )
            
            reply = response.choices[0].message.content
            
            # 记录对话历史
            self.conversation_history.append({
                "user": user_message,
                "assistant": reply
            })
            
            return reply
            
        except Exception as e:
            error_msg = f"LLM 调用失败: {str(e)}"
            print(f"[{self.name}] {error_msg}")
            return f"ERROR: {error_msg}"
    
    def extract_json_from_response(self, response: str) -> Optional[Dict]:
        """
        从 LLM 响应中提取 JSON
        
        Args:
            response: LLM 的响应文本
            
        Returns:
            提取出的 JSON 对象，如果失败返回 None
        """
        # 尝试直接解析
        try:
            return json.loads(response)
        except:
            pass
        
        # 尝试提取 ```json ``` 代码块
        import re
        json_pattern = r'```json\s*(.*?)\s*```'
        matches = re.findall(json_pattern, response, re.DOTALL)
        
        if matches:
            try:
                return json.loads(matches[0])
            except:
                pass
        
        # 尝试提取 {} 括号内容
        try:
            start = response.find('{')
            end = response.rfind('}') + 1
            if start != -1 and end > start:
                return json.loads(response[start:end])
        except:
            pass
        
        print(f"[{self.name}] 无法从响应中提取 JSON")
        return None
    
    def reset_history(self):
        """重置对话历史"""
        self.conversation_history = []
