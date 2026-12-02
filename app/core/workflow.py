import logging

from app.core.models import ReportConfig, GenerateResult
from app.core.validator import validate_order_fields, validate_template_path

logger = logging.getLogger(__name__)


def run_generation(config: ReportConfig) -> GenerateResult:
    """执行报告生成工作流"""
    # 默认版本模式为1
    if config.version_mode not in (1, 2):
        config.version_mode = 1

    # 1. 校验模板
    tmpl_result = validate_template_path(config.template_path)
    if not tmpl_result.is_valid:
        return GenerateResult(
            success=False,
            error_message="; ".join(tmpl_result.errors.values())
        )

    # 2. 校验订单字段
    field_result = validate_order_fields(config.order_fields)
    if not field_result.is_valid:
        return GenerateResult(
            success=False,
            error_message="字段校验失败: " + "; ".join(field_result.errors.values())
        )

    # 3. Excel生成：延迟导入重依赖，降低启动时间
    try:
        from app.excel.template_handler import TemplateHandler
        from app.excel.writer import ExcelWriter

        handler = TemplateHandler()
        handler.load_template(config.template_path)
        writer = ExcelWriter(handler)

        if config.version_mode == 1:
            output_path = writer.generate_mode1(config)
        else:
            output_path = writer.generate_mode2(config)

        return GenerateResult(success=True, output_path=output_path)

    except Exception as e:
        logger.exception("报告生成失败")
        return GenerateResult(
            success=False,
            error_message=f"生成失败: {str(e)}"
        )
