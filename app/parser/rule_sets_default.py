"""
默认解析规则集。

定义了从订单详情文本中提取7个关键字段的解析规则。
"""
from app.parser.rule_set import ParseRule, RuleSet
from app.parser.text_parser import normalize_text


def _extract_model_func_no(fields, text: str):
    """从MPU文件名中提取型号功能号：第1个下划线后至第3个下划线前的字符片段"""
    mpu = fields.mpu_filename
    if not mpu:
        return
    if mpu.startswith("RemoteUp_"):
        mpu = mpu[len("RemoteUp_"):]
    parts = mpu.split("_")
    if len(parts) >= 3:
        fields.release_note_filename = f"{parts[0]}_{parts[1]}"


DEFAULT_RULE_SET = RuleSet(
    name="default",
    version="1.0",
    description="默认规则集，支持 7 个字段的提取",
    normalize=normalize_text,
    rules=[
        ParseRule(
            field_name="production_order_no",
            patterns=[
                r'生产单编号[：:\s]*\n\s*([^\n]+)',
                r'生产单编号[：:\s]+([A-Za-z0-9\-]+)',
                r'生产单号[：:\s]+([A-Za-z0-9\-]+)',
                r'订单编号[：:\s]+([A-Za-z0-9\-]+)',
                r'产单编号[：:\s]+([A-Za-z0-9\-]+)',
            ],
        ),
        ParseRule(
            field_name="customer_no",
            patterns=[
                r'客户编号[：:\s]*\n\s*([^\n]+)',
                r'客户编号[：:\s]+([A-Za-z0-9\-]+)',
                r'客户代码[：:\s]+([A-Za-z0-9\-]+)',
                r'客户ID[：:\s]+([A-Za-z0-9\-]+)',
            ],
        ),
        ParseRule(
            field_name="product_model",
            patterns=[
                r'产品型号[：:\s]*\n\s*([^\n]+)',
                r'产品型号[：:\s]+([A-Za-z0-9\-_\.]+)',
                r'型号[：:\s]+([A-Za-z0-9\-_\.]+)',
            ],
        ),
        ParseRule(
            field_name="hardware_version",
            patterns=[
                r'硬件版本[：:\s]*\n\s*([^\n]+)',
                r'硬件版本[：:\s]+([A-Za-z0-9\.\-_]+)',
                r'HW\s*版本[：:\s]+([A-Za-z0-9\.\-_]+)',
            ],
            fallback_patterns=[
                r'V\d+\.\d+[A-Za-z0-9]*',
            ],
        ),
        ParseRule(
            field_name="mpu_filename",
            patterns=[
                r'(RemoteUp[A-Za-z0-9_\-\.\(\)]+)',
            ],
        ),
        ParseRule(
            field_name="epu_filename",
            patterns=[
                r'([A-Za-z0-9_\-]*Epu[A-Za-z0-9_\-\.\(\)]+)',
            ],
        ),
        ParseRule(
            field_name="release_note_filename",
            patterns=[],  # 无正则匹配，由后处理函数从 mpu_filename 提取
            depends_on="mpu_filename",
            post_process=_extract_model_func_no,
        ),
    ],
)