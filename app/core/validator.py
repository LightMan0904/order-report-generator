from pathlib import Path

from app.core.models import OrderFields


class ValidationResult:
    def __init__(self):
        self.is_valid = True
        self.errors: dict[str, str] = {}  # field_name -> error message

    def add_error(self, field: str, msg: str):
        self.is_valid = False
        self.errors[field] = msg


def validate_order_fields(fields: OrderFields) -> ValidationResult:
    """校验所有关键字段非空"""
    result = ValidationResult()

    field_map = {
        "production_order_no": "生产单编号",
        "customer_no": "客户编号",
        "product_model": "产品型号",
        "hardware_version": "硬件版本",
        "mpu_filename": "MPU文件名",
        "epu_filename": "EPU文件名",
        "release_note_filename": "型号功能号",
    }

    for attr, label in field_map.items():
        value = getattr(fields, attr, "")
        if not value or not value.strip():
            result.add_error(label, f"{label}不能为空")

    return result


def validate_template_path(path: str) -> ValidationResult:
    """校验模板路径"""
    result = ValidationResult()
    if not path:
        result.add_error("template_path", "请先选择模板文件")
        return result

    suffix = Path(path).suffix.lower()
    if suffix not in {".xlsx", ".xls"}:
        result.add_error("template_path", "模板文件必须是 .xls 或 .xlsx 格式")
    return result
