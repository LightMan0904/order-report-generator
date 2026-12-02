"""
文本解析器 —— 从粘贴的订单详情文本中提取关键字段。

流程：
  原始文本 → 文本清洗(normalize_text) → 规则集匹配 → 字段提取 → OrderFields

支持：
  - 基于规则集的解析引擎（OrderTextParser）
  - 可切换的规则集（通过 RuleSetRegistry）
  - 向后兼容的 parse_order_fields() 接口
  - 中英文冒号兼容、多空格容错、跨行容错、顺序无关
"""
import re
import logging
from app.core.models import OrderFields
from app.parser.rule_set import ParseRule, RuleSet

logger = logging.getLogger(__name__)


def normalize_text(text: str) -> str:
    """
    文本清洗：
    1. 去除首尾空白
    2. 统一换行符为 \\n
    3. 连续空行压缩为单个换行
    4. 全角空格转半角
    5. 多个空格合并为一个
    """
    text = text.strip()
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    # 连续空行压缩
    text = re.sub(r'\n{3,}', '\n\n', text)
    # 全角空格转半角
    text = text.replace('\u3000', ' ')
    # 多个空格合并
    text = re.sub(r' {2,}', ' ', text)
    return text


class OrderTextParser:
    """基于规则集的订单文本解析器"""

    def __init__(self, rule_set: RuleSet):
        self._rule_set = rule_set

    @property
    def rule_set(self) -> RuleSet:
        return self._rule_set

    def parse(self, text: str) -> OrderFields:
        """使用规则集解析文本，返回 OrderFields"""
        fields = OrderFields()

        # 文本预处理
        normalize_fn = self._rule_set.normalize or normalize_text
        normalized = normalize_fn(text)
        full_text = f"\n{normalized}\n"

        # 分离独立规则和依赖规则
        independent_rules = [r for r in self._rule_set.rules if not r.depends_on]
        dependent_rules = [r for r in self._rule_set.rules if r.depends_on]

        # 先执行独立规则（正则匹配）
        for rule in independent_rules:
            self._apply_rule(fields, full_text, rule)

        # 再执行依赖规则（依赖字段已解析完毕）
        for rule in dependent_rules:
            self._apply_rule(fields, full_text, rule)

        logger.info(
            f"文本解析完成 [{self._rule_set.name}]: "
            f"生产单编号={fields.production_order_no}, "
            f"客户编号={fields.customer_no}, 产品型号={fields.product_model}, "
            f"硬件版本={fields.hardware_version}, "
            f"MPU={fields.mpu_filename}, EPU={fields.epu_filename}, "
            f"型号功能号={fields.release_note_filename}"
        )
        return fields

    def _apply_rule(self, fields: OrderFields, text: str, rule: ParseRule) -> None:
        """应用单条解析规则到字段对象"""
        # 如果有 post_process，直接调用（不依赖正则匹配）
        if rule.post_process:
            rule.post_process(fields, text)
            logger.debug(f"{rule.field_name}: {getattr(fields, rule.field_name, '')}")
            return

        # 主正则模式匹配
        for pat in rule.patterns:
            match = re.search(pat, text, re.IGNORECASE)
            if match:
                setattr(fields, rule.field_name, match.group(1).strip())
                logger.debug(f"{rule.field_name}: {getattr(fields, rule.field_name)}")
                return

        # 兜底模式匹配
        for pat in rule.fallback_patterns:
            match = re.search(pat, text, re.IGNORECASE)
            if match:
                val = match.group(0).strip() if not match.groups() else match.group(1).strip()
                setattr(fields, rule.field_name, val)
                logger.debug(f"{rule.field_name}(兜底): {getattr(fields, rule.field_name)}")
                return


# ========== 向后兼容接口 ==========

def parse_order_fields(text: str) -> OrderFields:
    """
    从粘贴的订单详情文本中解析关键字段。
    使用默认注册的规则集进行解析。
    """
    from app.parser.rule_registry import RuleSetRegistry
    parser = OrderTextParser(RuleSetRegistry.get())
    return parser.parse(text)


def parse_order_fields_with_rule_set(text: str, rule_set_name: str) -> OrderFields:
    """使用指定名称的规则集解析文本"""
    from app.parser.rule_registry import RuleSetRegistry
    parser = OrderTextParser(RuleSetRegistry.get(rule_set_name))
    return parser.parse(text)


# ========== 初始化默认规则集 ==========

def _init_default_rule_sets():
    """注册内置规则集（在模块导入时自动执行）"""
    from app.parser.rule_registry import RuleSetRegistry
    from app.parser.rule_sets_default import DEFAULT_RULE_SET

    RuleSetRegistry.register(DEFAULT_RULE_SET, default=True)


_init_default_rule_sets()