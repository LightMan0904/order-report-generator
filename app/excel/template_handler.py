import logging
from pathlib import Path
from openpyxl import load_workbook

logger = logging.getLogger(__name__)


class TemplateHandler:
    """模板处理器"""

    TARGET_SHEET_NAME = "测试报告"
    REQUIRED_MERGES = [
        "A1:L1",
        "C3:C4",
        "F2:L2",
        "E3:G3",
        "E4:G4",
        "H3:I4",
    ]

    def __init__(self):
        self.template_path: Path | None = None
        self.workbook = None

    def _get_target_sheet(self):
        if self.workbook is None:
            raise RuntimeError("请先加载模板")
        if self.TARGET_SHEET_NAME not in self.workbook.sheetnames:
            raise ValueError(f"模板中未找到目标工作表: {self.TARGET_SHEET_NAME}")
        return self.workbook[self.TARGET_SHEET_NAME]

    def load_template(self, path: str):
        """加载模板文件（只读）"""
        self.template_path = Path(path)
        if not self.template_path.exists():
            raise FileNotFoundError(f"模板文件不存在: {path}")

        suffix = self.template_path.suffix.lower()
        if suffix not in {".xlsx", ".xls"}:
            raise ValueError(f"模板文件必须是 .xls 或 .xlsx 格式: {path}")
        if suffix == ".xls":
            raise ValueError(
                f"当前版本仅支持打开 .xlsx 模板，检测到 .xls 文件: {path}"
            )

        logger.info(f"加载模板: {self.template_path}")
        self.workbook = load_workbook(self.template_path)
        return self._get_target_sheet()

    def validate_template(self) -> bool:
        """验证模板结构是否正确"""
        if self.workbook is None:
            raise RuntimeError("请先加载模板")

        ws = self._get_target_sheet()
        merge_strs = {str(m) for m in ws.merged_cells.ranges}

        for required in self.REQUIRED_MERGES:
            if required not in merge_strs:
                logger.error(f"模板缺少必要的合并单元格: {required}")
                raise ValueError(f"模板结构不正确，缺少必要的合并区域: {required}")

        logger.info("模板验证通过")
        return True

    def create_output_copy(self) -> tuple:
        """创建模板副本用于生成输出，返回 (workbook, worksheet)"""
        self.validate_template()
        wb = load_workbook(self.template_path)
        ws = wb[self.TARGET_SHEET_NAME]
        return wb, ws
