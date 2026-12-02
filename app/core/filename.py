import re
from pathlib import Path

from app.core.models import OrderFields


def parse_release_note_filename(filename: str) -> tuple[str, str]:
    """
    从发布说明文件名解析 model 和 number
    规则：第一个 _ 之前为 model，第一个 _ 和第二个 _ 之间为 number
    返回 (model, number)
    """
    name = Path(filename).name.strip()
    if name.lower().endswith(".xlsx") or name.lower().endswith(".xls"):
        name = name.rsplit(".", 1)[0]
    parts = name.split("_")
    if len(parts) < 2:
        raise ValueError(f"发布说明文件名格式不正确: {filename}")
    model = parts[0]
    number = parts[1]
    return model, number


def _replace_template_tokens(template_name: str, fields: OrderFields) -> str:
    """将模板文件名中的占位关键字替换为真实值。"""
    stem = Path(template_name).stem

    try:
        _, release_number = parse_release_note_filename(fields.release_note_filename)
    except Exception:
        return ""

    token_map = {
        "model": parse_release_note_filename(fields.release_note_filename)[0].strip(),
        "number": release_number.strip(),
        "customer": fields.customer_no.strip(),
        "order": fields.production_order_no.strip(),
    }

    lower_stem = stem.lower()
    if not any(token in lower_stem for token in token_map):
        return ""

    # 模板里只要出现占位符，就要求所有替换值都准备好
    if any(not value for value in token_map.values()):
        return ""

    result = stem
    for token, value in token_map.items():
        result = re.sub(token, value, result, flags=re.IGNORECASE)

    return f"{result}.xlsx"


def build_output_filename(fields: OrderFields, template_path: str | None = None) -> str:
    """
    构建输出文件名。

    优先级：
    1. 若提供模板路径，且模板文件名中包含 model / number / customer / order 等占位符，
       则按模板文件名替换占位符；
    2. 否则保持旧逻辑：{model}_{number}_{customer}_{order}测试报告.xlsx
    """
    if template_path:
        template_based = _replace_template_tokens(Path(template_path).name, fields)
        if template_based:
            return template_based

    model, number = parse_release_note_filename(fields.release_note_filename)
    customer = fields.customer_no.strip()
    order = fields.production_order_no.strip()
    return f"{model}_{number}_{customer}_{order}测试报告.xlsx"
