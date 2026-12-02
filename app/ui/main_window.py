"""
主窗口 - 测试报告生成工具 v2.0（文本粘贴版）
Windows Task Manager 风格，light theme，卡片布局，高信息密度
"""
import logging
import sys
from pathlib import Path
from datetime import date

from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QLineEdit, QGroupBox, QFileDialog, QMessageBox,
    QRadioButton, QButtonGroup, QScrollArea, QFrame, QGridLayout,
    QSizePolicy, QSpacerItem, QApplication, QPlainTextEdit, QSplitter
)
from PySide6.QtCore import Qt, QMimeData, Signal, QTimer
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QIcon

from app.core.models import OrderFields, ReportConfig, GenerateResult
from app.core.validator import validate_order_fields
from app.core.workflow import run_generation
from app.utils.file_utils import open_file_with_default_app, open_folder
from app.parser.text_parser import parse_order_fields

logger = logging.getLogger(__name__)

# 文件拖放支持的文件类型
TEMPLATE_FILTER = "Excel 文件 (*.xlsx *.xls)"
APP_TITLE = "订单报告快速生成工具"

def _resource_path(relative_path: str) -> Path:
    """获取资源文件路径，兼容源码运行与 PyInstaller 打包运行"""
    if getattr(sys, "frozen", False):
        base_path = Path(sys._MEIPASS)
    else:
        base_path = Path(__file__).resolve().parents[2]
    return base_path / relative_path


def _find_default_template() -> str:
    """自动查找项目中的默认模板文件

    优先选择项目根目录下包含占位关键字的 Excel 文件（.xlsx 优先，其次 .xls）。
    """
    search_roots = []
    if getattr(sys, "frozen", False):
        search_roots.append(Path(sys._MEIPASS))
    search_roots.append(Path(__file__).resolve().parents[2])
    search_roots.append(Path.cwd())

    def score(candidate: Path) -> tuple[int, str]:
        name = candidate.name.lower()
        priority = 0
        if "model_number_customer_order" in name:
            priority -= 100
        if "测试报告" in candidate.name:
            priority -= 50
        if any(token in name for token in ("model", "number", "customer", "order")):
            priority -= 10
        if candidate.suffix.lower() == ".xlsx":
            priority -= 5
        return priority, candidate.name

    candidates: list[Path] = []
    seen = set()
    for root in search_roots:
        if not root.exists():
            continue
        for pattern in ("*.xlsx", "*.xls"):
            for candidate in sorted(root.glob(pattern)):
                if candidate.is_file() and candidate not in seen:
                    seen.add(candidate)
                    candidates.append(candidate)

    if not candidates:
        return ""

    candidates.sort(key=score)
    return str(candidates[0])

# 7个字段的标签和对应的属性名
FIELD_CONFIG = [
    ("production_order_no", "生产单编号"),
    ("customer_no", "客户编号"),
    ("product_model", "产品型号"),
    ("hardware_version", "硬件版本"),
    ("mpu_filename", "MPU 文件名"),
    ("epu_filename", "EPU 文件名"),
    ("release_note_filename", "型号功能号"),
]


class DropLineEdit(QLineEdit):
    """支持拖放的文本输入框"""
    fileDropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setReadOnly(True)
        self.setPlaceholderText("拖放文件到此处或点击按钮选择...")

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setStyleSheet("border: 2px dashed #4a90d9; background: #e8f0fe;")

    def dragLeaveEvent(self, event):
        self.setStyleSheet("")

    def dropEvent(self, event: QDropEvent):
        self.setStyleSheet("")
        urls = event.mimeData().urls()
        if urls:
            filepath = urls[0].toLocalFile()
            self.fileDropped.emit(filepath)


class MainWindow(QMainWindow):
    """主窗口"""

    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        icon_path = _resource_path("resources/icons/icon.ico")
        if not icon_path.exists():
            icon_path = _resource_path("resources/icons/icon.png")
        if icon_path.exists():
            self.setWindowIcon(QIcon(str(icon_path)))
        self.setMinimumSize(1100, 750)
        self.resize(1200, 800)

        self._order_fields = OrderFields()
        self._template_path = ""

        self._init_ui()
        self._apply_style()

        # 默认打开模板文件
        self._load_default_template()

    # ========== UI 构建 ==========

    def _init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)

        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(12, 12, 12, 12)
        main_layout.setSpacing(10)

        # 顶部：模板导入区（60%）+ 版本模式（40%）
        top_layout = QHBoxLayout()
        top_layout.setSpacing(10)
        top_layout.addWidget(self._create_template_section(), 6)
        top_layout.addWidget(self._create_version_section(), 4)
        main_layout.addLayout(top_layout)

        # 中间：两个文本输入区（50/50）+ 解析结果
        mid_layout = QHBoxLayout()
        mid_layout.setSpacing(10)

        # 左：订单详情文本 + 解析结果
        left_layout = QVBoxLayout()
        left_layout.setSpacing(10)
        left_layout.addWidget(self._create_text_input_section(), 2)
        self._fields_group = self._create_fields_section()
        left_layout.addWidget(self._fields_group, 1)
        mid_layout.addLayout(left_layout, 3)

        # 右：版本模式（已移至顶部）
        main_layout.addLayout(mid_layout, 1)

        # 底部：生成按钮 + 结果
        main_layout.addWidget(self._create_action_section())

    def _create_template_section(self) -> QGroupBox:
        """模板导入区"""
        group = QGroupBox("模板导入")
        layout = QGridLayout(group)
        layout.setSpacing(8)

        layout.addWidget(QLabel("模板文件:"), 0, 0)
        self.template_edit = DropLineEdit()
        self.template_edit.fileDropped.connect(self._on_template_dropped)
        layout.addWidget(self.template_edit, 0, 1)

        btn_template = QPushButton("打开模板")
        btn_template.clicked.connect(self._select_template)
        btn_template.setFixedWidth(80)
        layout.addWidget(btn_template, 0, 2)

        return group

    def _create_text_input_section(self) -> QGroupBox:
        """订单详情文本输入区 + 订单备注文本输入区（50/50）"""
        group = QGroupBox("订单文本输入")
        layout = QVBoxLayout(group)
        layout.setSpacing(8)

        # 使用 QSplitter 实现两个文本区域 50/50 分屏
        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)

        # 左：订单详情文本
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_layout.setSpacing(4)

        left_hint = QLabel('订单详情文本（从浏览器复制）')
        left_hint.setStyleSheet("color: #888; font-size: 11px; padding: 2px;")
        left_layout.addWidget(left_hint)

        self.text_input = QPlainTextEdit()
        self.text_input.setPlaceholderText("请在此粘贴订单详情文本...")
        self.text_input.setMinimumHeight(150)
        # 始终显示滚动条
        self.text_input.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.text_input.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        left_layout.addWidget(self.text_input)

        # 按钮行
        btn_layout = QHBoxLayout()
        btn_paste = QPushButton("从剪贴板粘贴")
        btn_paste.setFixedHeight(30)
        btn_paste.clicked.connect(self._paste_from_clipboard)
        btn_layout.addWidget(btn_paste)

        btn_parse = QPushButton("解析")
        btn_parse.setFixedHeight(30)
        btn_parse.clicked.connect(self._parse_text)
        btn_parse.setStyleSheet(
            "QPushButton { background: #4a90d9; color: white; font-weight: bold; "
            "border-radius: 4px; padding: 4px 16px; }"
            "QPushButton:hover { background: #357abd; }"
        )
        btn_layout.addWidget(btn_parse)

        btn_clear = QPushButton("清空")
        btn_clear.setFixedHeight(30)
        btn_clear.clicked.connect(self._clear_text)
        btn_layout.addWidget(btn_clear)

        btn_layout.addStretch()
        left_layout.addLayout(btn_layout)

        splitter.addWidget(left_widget)

        # 右：订单备注文本
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(4)

        right_hint = QLabel('订单备注文本（从浏览器复制）')
        right_hint.setStyleSheet("color: #888; font-size: 11px; padding: 2px;")
        right_layout.addWidget(right_hint)

        self.notes_input = QPlainTextEdit()
        self.notes_input.setPlaceholderText("请在此粘贴订单备注文本...")
        self.notes_input.setMinimumHeight(150)
        # 始终显示滚动条
        self.notes_input.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.notes_input.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        right_layout.addWidget(self.notes_input)

        # 按钮行
        notes_btn_layout = QHBoxLayout()
        btn_notes_paste = QPushButton("从剪贴板粘贴")
        btn_notes_paste.setFixedHeight(30)
        btn_notes_paste.clicked.connect(self._paste_notes_from_clipboard)
        notes_btn_layout.addWidget(btn_notes_paste)

        btn_notes_clear = QPushButton("清空")
        btn_notes_clear.setFixedHeight(30)
        btn_notes_clear.clicked.connect(self._clear_notes)
        notes_btn_layout.addWidget(btn_notes_clear)

        notes_btn_layout.addStretch()
        right_layout.addLayout(notes_btn_layout)

        splitter.addWidget(right_widget)

        # 设置两个面板等宽
        splitter.setSizes([500, 500])
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 1)

        layout.addWidget(splitter)

        return group

    def _create_fields_section(self) -> QGroupBox:
        """解析结果区"""
        group = QGroupBox("解析结果")
        layout = QGridLayout(group)
        layout.setSpacing(6)

        self.field_inputs: dict[str, QLineEdit] = {}

        for i, (attr, label) in enumerate(FIELD_CONFIG):
            lbl = QLabel(f"{label}:")
            lbl.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            lbl.setMinimumWidth(100)
            layout.addWidget(lbl, i, 0)

            edit = QLineEdit()
            edit.setPlaceholderText(f"请输入{label}")
            edit.textChanged.connect(lambda text, a=attr: self._on_field_changed(a, text))
            self.field_inputs[attr] = edit
            layout.addWidget(edit, i, 1)

        return group

    def _create_version_section(self) -> QGroupBox:
        """版本模式选择"""
        group = QGroupBox("版本模式")
        layout = QVBoxLayout(group)
        layout.setSpacing(10)

        self.mode_group = QButtonGroup(self)

        rb1 = QRadioButton("模式 1：首次生成")
        rb1.setToolTip("起始/结束/测试日期均为当天，不修改版本区")
        self.mode_group.addButton(rb1, 1)
        layout.addWidget(rb1)

        rb2 = QRadioButton("模式 2：版本更新")
        rb2.setToolTip("插入新版本行，版本号自动顺延，起始日期不变")
        self.mode_group.addButton(rb2, 2)
        layout.addWidget(rb2)

        rb1.setChecked(True)

        # 模式说明
        info = QLabel(
            "模式1：起始/结束/测试日期均为当天\n"
            "模式2：插入新版本行，版本号自动顺延"
        )
        info.setWordWrap(True)
        info.setStyleSheet("color: #888; font-size: 11px; padding: 4px;")
        layout.addWidget(info)

        layout.addStretch()
        return group

    def _create_action_section(self) -> QGroupBox:
        """操作区"""
        group = QGroupBox("生成操作")
        layout = QVBoxLayout(group)
        layout.setSpacing(8)

        btn_layout = QHBoxLayout()
        self.btn_generate = QPushButton("生成报告")
        self.btn_generate.setFixedHeight(38)
        self.btn_generate.setMinimumWidth(140)
        self.btn_generate.clicked.connect(self._generate)
        self.btn_generate.setStyleSheet(
            "QPushButton { background: #28a745; color: white; font-weight: bold; "
            "font-size: 14px; border-radius: 4px; }"
            "QPushButton:hover { background: #218838; }"
            "QPushButton:disabled { background: #ccc; }"
        )
        btn_layout.addStretch()
        btn_layout.addWidget(self.btn_generate)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        # 结果区
        self.result_label = QLabel("")
        self.result_label.setWordWrap(True)
        self.result_label.setStyleSheet(
            "padding: 8px; border-radius: 4px; font-size: 12px;"
        )
        self.result_label.setVisible(False)
        layout.addWidget(self.result_label)

        # 结果操作按钮
        self.result_btn_layout = QHBoxLayout()
        self.btn_open_file = QPushButton("打开文件")
        self.btn_open_file.clicked.connect(self._open_output_file)
        self.btn_open_file.setVisible(False)
        self.btn_open_folder = QPushButton("打开文件夹")
        self.btn_open_folder.clicked.connect(self._open_output_folder)
        self.btn_open_folder.setVisible(False)
        self.result_btn_layout.addStretch()
        self.result_btn_layout.addWidget(self.btn_open_file)
        self.result_btn_layout.addWidget(self.btn_open_folder)
        self.result_btn_layout.addStretch()
        layout.addLayout(self.result_btn_layout)

        self._output_path = ""
        return group

    def _apply_style(self):
        """应用全局样式 - Windows Task Manager 风格，light theme"""
        self.setStyleSheet("""
            QMainWindow {
                background: #f0f0f0;
            }
            QGroupBox {
                font-weight: bold;
                font-size: 13px;
                border: 1px solid #d0d0d0;
                border-radius: 6px;
                margin-top: 8px;
                padding-top: 16px;
                background: #ffffff;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 6px;
                color: #333;
            }
            QLineEdit {
                border: 1px solid #ccc;
                border-radius: 4px;
                padding: 4px 8px;
                font-size: 13px;
                background: #fff;
            }
            QLineEdit:focus {
                border-color: #4a90d9;
            }
            QPlainTextEdit {
                border: 1px solid #ccc;
                border-radius: 4px;
                padding: 4px 8px;
                font-size: 13px;
                background: #fff;
                font-family: "Consolas", "Microsoft YaHei", monospace;
            }
            QPlainTextEdit:focus {
                border-color: #4a90d9;
            }
            QPushButton {
                border: 1px solid #ccc;
                border-radius: 4px;
                padding: 4px 12px;
                font-size: 13px;
                background: #f8f8f8;
            }
            QPushButton:hover {
                background: #e8e8e8;
            }
            QRadioButton {
                font-size: 13px;
                spacing: 6px;
            }
            QLabel {
                font-size: 13px;
                color: #333;
            }
            QSplitter::handle {
                background: #d0d0d0;
                width: 3px;
            }
        """)

    # ========== 模板 ==========

    def _select_template(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择测试用例模板", "", TEMPLATE_FILTER
        )
        if path:
            self._set_template(path)

    def _on_template_dropped(self, path: str):
        if path.lower().endswith((".xlsx", ".xls")):
            self._set_template(path)

    def _set_template(self, path: str):
        self._template_path = path
        self.template_edit.setText(path)
        logger.info(f"模板已选择: {path}")

    def _load_default_template(self):
        """启动时自动加载默认模板"""
        template_path = _find_default_template()
        if template_path and Path(template_path).exists():
            self._set_template(template_path)
            logger.info(f"已加载默认模板: {template_path}")
        else:
            logger.warning("未找到默认模板文件")

    # ========== 订单详情文本 ==========

    def _paste_from_clipboard(self):
        """从系统剪贴板粘贴订单详情文本"""
        clipboard = QApplication.clipboard()
        text = clipboard.text()
        if text:
            self.text_input.setPlainText(text)
            logger.info(f"从剪贴板粘贴订单详情文本，长度: {len(text)}")
        else:
            QMessageBox.information(self, "提示", "剪贴板中没有文本内容")

    def _parse_text(self):
        """解析粘贴的订单详情文本"""
        raw_text = self.text_input.toPlainText().strip()
        if not raw_text:
            QMessageBox.warning(self, "提示", "请先粘贴订单详情文本！")
            return

        try:
            from app.parser.text_parser import parse_order_fields
            fields = parse_order_fields(raw_text)

            # 回显到界面
            for attr, _ in FIELD_CONFIG:
                value = getattr(fields, attr, "")
                self.field_inputs[attr].setText(value)

            self._order_fields = fields

            # 统计识别结果
            identified = sum(1 for attr, _ in FIELD_CONFIG if getattr(fields, attr, ""))
            if identified == 0:
                QMessageBox.warning(
                    self, "解析结果",
                    "未能从文本中解析到任何字段，请检查文本内容或手动填写。"
                )
            elif identified < len(FIELD_CONFIG):
                QMessageBox.information(
                    self, "解析结果",
                    f"已识别 {identified}/{len(FIELD_CONFIG)} 个字段，"
                    f"请检查并修正未识别字段。"
                )
            else:
                QMessageBox.information(
                    self, "解析结果",
                    "所有字段已识别，请检查并修正后生成报告。"
                )

        except Exception as e:
            logger.exception("文本解析失败")
            QMessageBox.critical(self, "解析失败", f"文本解析出错:\n{str(e)}")

    def _clear_text(self):
        """清空订单详情文本和字段"""
        self.text_input.clear()
        for edit in self.field_inputs.values():
            edit.clear()
        self._order_fields = OrderFields()

    def _on_field_changed(self, attr: str, text: str):
        setattr(self._order_fields, attr, text)

    # ========== 订单备注文本 ==========

    def _paste_notes_from_clipboard(self):
        """从系统剪贴板粘贴订单备注文本"""
        clipboard = QApplication.clipboard()
        text = clipboard.text()
        if text:
            self.notes_input.setPlainText(text)
            logger.info(f"从剪贴板粘贴订单备注文本，长度: {len(text)}")
        else:
            QMessageBox.information(self, "提示", "剪贴板中没有文本内容")

    def _clear_notes(self):
        """清空订单备注文本"""
        self.notes_input.clear()

    # ========== 生成 ==========

    def _generate(self):
        """生成报告"""
        # 校验模板
        if not self._template_path:
            QMessageBox.warning(self, "提示", "请先选择模板文件！")
            return

        # 收集字段
        for attr, _ in FIELD_CONFIG:
            setattr(self._order_fields, attr, self.field_inputs[attr].text().strip())

        # 校验字段
        result = validate_order_fields(self._order_fields)
        if not result.is_valid:
            # 高亮异常字段
            for field_name, error in result.errors.items():
                if field_name in self.field_inputs:
                    self.field_inputs[field_name].setStyleSheet(
                        "border: 2px solid #e74c3c; background: #fde8e8;"
                    )
            QMessageBox.warning(self, "字段校验失败", "请修正以下字段:\n" + "\n".join(
                f"  - {err}" for err in result.errors.values()
            ))
            return

        # 恢复样式
        for edit in self.field_inputs.values():
            edit.setStyleSheet("")

        # 交互式选择另存为路径
        from app.core.filename import build_output_filename
        default_filename = build_output_filename(self._order_fields, self._template_path)
        save_path, _ = QFileDialog.getSaveFileName(
            self, "保存测试报告", default_filename, TEMPLATE_FILTER
        )
        if not save_path:
            return  # 用户取消

        save_path = str(Path(save_path).with_suffix(".xlsx"))

        # 获取版本模式
        version_mode = self.mode_group.checkedId()

        # 获取订单备注文本
        order_notes = self.notes_input.toPlainText().strip()

        config = ReportConfig(
            template_path=self._template_path,
            order_fields=self._order_fields,
            version_mode=version_mode,
            output_path=save_path,
            order_notes=order_notes,
            today=date.today(),
        )

        self.btn_generate.setEnabled(False)
        self.btn_generate.setText("生成中...")

        # 使用 QTimer 异步执行避免阻塞UI
        def do_generate():
            from app.core.workflow import run_generation
            gen_result = run_generation(config)
            self._on_generation_complete(gen_result)

        QTimer.singleShot(100, do_generate)

    def _on_generation_complete(self, result: GenerateResult):
        self.btn_generate.setEnabled(True)
        self.btn_generate.setText("生成报告")

        if result.success:
            self._output_path = result.output_path
            self.result_label.setText(f"报告已生成: {result.output_path}")
            self.result_label.setStyleSheet(
                "padding: 8px; border-radius: 4px; background: #d4edda; "
                "color: #155724; font-size: 12px;"
            )
            self.result_label.setVisible(True)
            self.btn_open_file.setVisible(True)
            self.btn_open_folder.setVisible(True)
        else:
            self.result_label.setText(f"生成失败: {result.error_message}")
            self.result_label.setStyleSheet(
                "padding: 8px; border-radius: 4px; background: #f8d7da; "
                "color: #721c24; font-size: 12px;"
            )
            self.result_label.setVisible(True)
            self.btn_open_file.setVisible(False)
            self.btn_open_folder.setVisible(False)

    def _open_output_file(self):
        if self._output_path:
            try:
                open_file_with_default_app(self._output_path)
            except Exception as e:
                QMessageBox.warning(self, "错误", f"无法打开文件: {e}")

    def _open_output_folder(self):
        if self._output_path:
            try:
                open_folder(self._output_path)
            except Exception as e:
                QMessageBox.warning(self, "错误", f"无法打开文件夹: {e}")

    def keyPressEvent(self, event):
        """支持 Ctrl+V 粘贴文本"""
        if event.modifiers() == Qt.ControlModifier and event.key() == Qt.Key_V:
            # 若焦点在订单详情文本框内，Qt 默认行为已处理粘贴
            if not self.text_input.hasFocus() and not self.notes_input.hasFocus():
                clipboard = QApplication.clipboard()
                text = clipboard.text()
                if text:
                    self.text_input.setPlainText(text)
                    logger.info("Ctrl+V 粘贴文本到输入框")
                    return
        super().keyPressEvent(event)