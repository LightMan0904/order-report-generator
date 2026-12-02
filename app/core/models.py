from dataclasses import dataclass, field
from datetime import date


@dataclass
class OrderFields:
    """从订单详情文本解析出的7个字段"""
    production_order_no: str = ""    # 生产单编号
    customer_no: str = ""            # 客户编号
    product_model: str = ""          # 产品型号
    hardware_version: str = ""       # 硬件版本
    mpu_filename: str = ""           # MPU 文件名
    epu_filename: str = ""           # EPU 文件名
    release_note_filename: str = ""  # 型号功能号（从MPU文件名中提取）


@dataclass
class ReportConfig:
    """报告生成配置"""
    template_path: str = ""
    order_fields: OrderFields = field(default_factory=OrderFields)
    version_mode: int = 1  # 1=首次生成, 2=版本更新
    output_path: str = ""  # 用户指定的另存为路径，为空则自动生成文件名
    order_notes: str = ""  # 订单备注文本，按行填入测试详情sheet的功能模块列
    today: date = field(default_factory=date.today)


@dataclass
class GenerateResult:
    """生成结果"""
    success: bool = False
    output_path: str = ""
    error_message: str = ""
