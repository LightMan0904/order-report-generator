"""
规则集注册中心 —— 管理所有可用的解析规则集。

支持：
  - 按名称注册/获取规则集
  - 列出所有已注册规则集
  - 默认规则集回退
"""
import logging
from app.parser.rule_set import RuleSet

logger = logging.getLogger(__name__)


class RuleSetRegistry:
    """规则集注册中心（单例模式）"""

    _instance: "RuleSetRegistry | None" = None
    _rule_sets: dict[str, RuleSet] = {}
    _default_name: str = ""

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    @classmethod
    def register(cls, rule_set: RuleSet, default: bool = False) -> None:
        """注册一个规则集"""
        cls._rule_sets[rule_set.name] = rule_set
        if default or not cls._default_name:
            cls._default_name = rule_set.name
        logger.info(f"已注册规则集: {rule_set.name} v{rule_set.version}")

    @classmethod
    def get(cls, name: str = "") -> RuleSet:
        """
        获取指定名称的规则集，若未指定则返回默认规则集。
        规则集不存在时回退到默认规则集。
        """
        if name and name in cls._rule_sets:
            return cls._rule_sets[name]
        if name:
            logger.warning(f"规则集 '{name}' 不存在，回退到默认规则集 '{cls._default_name}'")
        if cls._default_name in cls._rule_sets:
            return cls._rule_sets[cls._default_name]
        raise ValueError("没有可用的规则集，请先注册至少一个 RuleSet")

    @classmethod
    def list_names(cls) -> list[str]:
        """列出所有已注册的规则集名称"""
        return list(cls._rule_sets.keys())

    @classmethod
    def get_default_name(cls) -> str:
        """获取默认规则集名称"""
        return cls._default_name