"""
订单报告快速生成工具 - 入口文件
"""
import sys
import argparse
from pathlib import Path

# 确保项目根目录在 sys.path 中（仅在非 PyInstaller 环境时添加）
if not getattr(sys, 'frozen', False):
    PROJECT_ROOT = Path(__file__).resolve().parent
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))

from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QIcon

from app.utils.logger import setup_logging, get_logger

APP_TITLE = "订单报告快速生成工具"


def _resource_path(relative_path: str) -> Path:
    """获取资源文件路径，兼容源码运行与 PyInstaller 打包运行"""
    if getattr(sys, "frozen", False):
        base_path = Path(sys._MEIPASS)
    else:
        base_path = Path(__file__).resolve().parent
    return base_path / relative_path


def main():
    # 解析命令行参数
    parser = argparse.ArgumentParser(description="订单报告快速生成工具")
    parser.add_argument(
        "--rule-set", "-r",
        type=str,
        default="",
        help="指定解析规则集名称（如 default），默认使用内置规则集",
    )
    parser.add_argument(
        "--list-rules",
        action="store_true",
        help="列出所有可用的解析规则集",
    )
    args = parser.parse_args()

    setup_logging()
    logger = get_logger("main")

    if args.list_rules:
        from app.parser.rule_registry import RuleSetRegistry
        names = RuleSetRegistry.list_names()
        print("可用的解析规则集:")
        for name in names:
            rs = RuleSetRegistry.get(name)
            print(f"  - {name} v{rs.version}: {rs.description}")
        return

    if args.rule_set:
        from app.parser.rule_registry import RuleSetRegistry
        from app.parser.rule_sets_default import DEFAULT_RULE_SET
        RuleSetRegistry.register(DEFAULT_RULE_SET, default=(args.rule_set == DEFAULT_RULE_SET.name))
        logger.info(f"使用规则集: {args.rule_set}")
    else:
        logger.info("使用默认规则集")

    logger.info("订单报告快速生成工具启动")

    # 延迟导入主窗口，减少启动期开销
    from app.ui.main_window import MainWindow

    app = QApplication(sys.argv)
    app.setApplicationName(APP_TITLE)
    app.setApplicationDisplayName(APP_TITLE)

    icon_path = _resource_path("resources/icons/icon.ico")
    if not icon_path.exists():
        icon_path = _resource_path("resources/icons/icon.png")
    if icon_path.exists():
        app.setWindowIcon(QIcon(str(icon_path)))

    window = MainWindow()
    window.show()

    logger.info("主窗口已显示")
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
