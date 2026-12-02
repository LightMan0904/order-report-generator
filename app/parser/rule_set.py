"""
解析规则定义 —— ParseRule 和 RuleSet 数据模型。

将每个字段的解析逻辑抽象为独立的规则对象，支持：
  - 多正则模式匹配（按优先级）
  - 后处理函数（如提取子串）
  - 字段依赖（如型号功能号依赖MPU文件名）
  - 兜底模式（如硬件版本的通用V版本号匹配）
"""
from dataclasses import dataclass, field
from typing import Callable, Optional


@dataclass
class ParseRule:
    """单条解析规则"""
    field_name: str                      # 目标字段名（如 "product_model"）
    patterns: list[str] = field(default_factory=list)  # 正则表达式列表，按优先级排列
    fallback_patterns: list[str] = field(default_factory=list)  # 兜底模式
    post_process: Optional[Callable] = None  # 后处理函数
    depends_on: Optional[str] = None       # 依赖字段名（依赖字段需先解析）


@dataclass
class RuleSet:
    """一组解析规则，对应一个项目/产品的解析需求"""
    name: str                            # 规则集名称
    version: str = "1.0"                 # 版本号
    description: str = ""                # 描述
    rules: list[ParseRule] = field(default_factory=list)  # 规则列表
    normalize: Optional[Callable] = None  # 文本预处理函数