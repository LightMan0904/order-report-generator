import copy
import logging
from datetime import date
from pathlib import Path
from math import ceil
import unicodedata

from openpyxl.styles import Alignment, PatternFill
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from app.excel.style_utils import copy_row_style, adjust_merged_cells_after_insert
from app.excel.template_handler import TemplateHandler
from app.core.models import OrderFields, ReportConfig

logger = logging.getLogger(__name__)


class ExcelWriter:
    """Excel 报告写入器"""

    # PRD FR-06 定义的填充位置
    CELL_MAPPINGS = {
        "A1": "title",       # {订单号}订单测试报告
        "F2": "date_range",  # 起始{日期}-结束{日期}
        "E3": "hardware",    # {硬件1}\n{硬件2}
        "E4": "software",    # {MPU}\n{EPU}
        "H3": "test_date",   # 测试{日期}
    }

    def __init__(self, template_handler: TemplateHandler):
        self.template_handler = template_handler

    def _format_date(self, d: date) -> str:
        """格式化日期为 YYYY/MM/DD"""
        return d.strftime("%Y/%m/%d")

    def _write_basic_fields(self, ws, fields: OrderFields, start_date: str, end_date: str, test_date: str):
        """写入基本字段到模板"""
        ws["A1"] = f"{fields.production_order_no}订单测试报告"
        logger.debug(f"A1: {ws['A1'].value}")

        ws["F2"] = f"{start_date}-{end_date}"
        logger.debug(f"F2: {ws['F2'].value}")

        ws["E3"] = f"{fields.product_model}\n{fields.hardware_version}"
        logger.debug(f"E3: {ws['E3'].value}")

        mpu = fields.mpu_filename or ""
        epu = fields.epu_filename or ""
        ws["E4"] = f"{mpu}\n{epu}"
        logger.debug(f"E4: {ws['E4'].value}")

        ws["H3"] = f"{test_date}"
        logger.debug(f"H3: {ws['H3'].value}")

    def _find_v10_row(self, ws) -> int:
        """查找 V1.0 所在行（C列中值为V1.0的单元格）"""
        for row in range(1, ws.max_row + 1):
            cell = ws.cell(row=row, column=3)
            if cell.value and str(cell.value).strip() == "V1.0":
                return row
        raise ValueError("模板中未找到 V1.0 版本行")

    def _get_version_rows(self, ws) -> list[tuple[int, str]]:
        """获取所有版本行信息，返回 [(行号, 版本号), ...]"""
        versions = []
        for row in range(1, ws.max_row + 1):
            cell = ws.cell(row=row, column=3)
            val = str(cell.value).strip() if cell.value else ""
            if val.startswith("V") and val[1:].replace(".", "").isdigit():
                versions.append((row, val))
        return versions

    def _insert_version_rows(self, ws, v10_row: int):
        """在 V1.0 下方插入2行新版本行"""
        insert_after = v10_row + 1
        insert_count = 2
        insert_position = insert_after + 1

        logger.info(f"在行{insert_after}后插入{insert_count}行")

        ws.insert_rows(insert_position, insert_count)

        for offset in range(insert_count):
            source_row = v10_row + offset
            target_row = insert_position + offset
            copy_row_style(ws, source_row, target_row)

        self._fix_merged_cells_after_insert(ws, insert_position, insert_count)

        new_row_hw = insert_position
        new_row_sw = insert_position + 1

        ws.merge_cells(start_row=new_row_hw, start_column=3, end_row=new_row_sw, end_column=3)
        ws.merge_cells(start_row=new_row_hw, start_column=8, end_row=new_row_sw, end_column=9)
        ws.merge_cells(start_row=new_row_hw, start_column=11, end_row=new_row_sw, end_column=12)
        ws.merge_cells(start_row=new_row_hw, start_column=5, end_row=new_row_hw, end_column=7)
        ws.merge_cells(start_row=new_row_sw, start_column=5, end_row=new_row_sw, end_column=7)

        self._renumber_versions(ws, v10_row)
        return new_row_hw

    def _fix_merged_cells_after_insert(self, ws, insert_position: int, insert_count: int):
        """修正插入行后的合并单元格"""
        new_merges = []
        for merge_range in list(ws.merged_cells.ranges):
            min_r, max_r = merge_range.min_row, merge_range.max_row
            min_c, max_c = merge_range.min_col, merge_range.max_col

            if min_r >= insert_position:
                new_merges.append((min_c, max_c, min_r + insert_count, max_r + insert_count))
            elif min_r < insert_position <= max_r:
                new_merges.append((min_c, max_c, min_r, max_r + insert_count))
            else:
                new_merges.append((min_c, max_c, min_r, max_r))

        ws.merged_cells.ranges.clear()
        for mc in new_merges:
            ws.merge_cells(start_row=mc[2], start_column=mc[0], end_row=mc[3], end_column=mc[1])

    def _unmerge_cell(self, ws, row: int, col: int):
        """取消合并包含指定单元格的合并区域，返回合并范围用于重新合并"""
        for merge_range in list(ws.merged_cells.ranges):
            if (merge_range.min_row <= row <= merge_range.max_row and
                    merge_range.min_col <= col <= merge_range.max_col):
                mr = (merge_range.min_col, merge_range.max_col,
                      merge_range.min_row, merge_range.max_row)
                ws.unmerge_cells(
                    start_row=merge_range.min_row, start_column=merge_range.min_col,
                    end_row=merge_range.max_row, end_column=merge_range.max_col
                )
                return mr
        return None

    def _remerge(self, ws, mr: tuple):
        """重新合并单元格"""
        if mr:
            ws.merge_cells(start_row=mr[2], start_column=mr[0], end_row=mr[3], end_column=mr[1])

    def _renumber_versions(self, ws, v10_row: int):
        """重新编号所有版本：V1.0不变，V1.1变V1.2，并在V1.0下方插入V1.1"""
        versions = self._get_version_rows(ws)
        if not versions:
            return

        versions.sort(key=lambda x: x[0])
        v10_versions = [v for v in versions if v[1] == "V1.0"]
        other_versions = [v for v in versions if v[1] != "V1.0"]

        if other_versions:
            for i, (row, _) in enumerate(other_versions):
                mr = self._unmerge_cell(ws, row, 3)
                ws.cell(row=row, column=3).value = f"V1.{i + 2}"
                self._remerge(ws, mr)
                logger.debug(f"重新编号: 行{row} C列 -> V1.{i + 2}")

        if v10_versions:
            new_v11_row = v10_row + 2
            mr = self._unmerge_cell(ws, new_v11_row, 3)
            ws.cell(row=new_v11_row, column=3).value = "V1.1"
            self._remerge(ws, mr)
            logger.debug(f"新版本V1.1设置在行{new_v11_row}")

    @staticmethod
    def _display_width(text: str) -> float:
        """估算文本显示宽度：中文/全角字符按 1 计，其他字符按 0.55 计。"""
        width = 0.0
        for ch in text:
            if ch == "\t":
                width += 4.0
            elif unicodedata.east_asian_width(ch) in ("F", "W", "A"):
                width += 1.0
            else:
                width += 0.55
        return width

    def _column_effective_width(self, ws, col_idx: int, row_idx: int | None = None) -> float:
        """获取列的有效宽度；如果在合并单元格内，则按合并跨度累加。"""
        if row_idx is not None:
            for merged_range in ws.merged_cells.ranges:
                if merged_range.min_row <= row_idx <= merged_range.max_row and merged_range.min_col <= col_idx <= merged_range.max_col:
                    width = 0.0
                    for c in range(merged_range.min_col, merged_range.max_col + 1):
                        letter = get_column_letter(c)
                        width += ws.column_dimensions[letter].width or 8.43
                    return width

        letter = get_column_letter(col_idx)
        return ws.column_dimensions[letter].width or 8.43

    def _estimate_row_height(self, ws, row_idx: int, col_idx: int, text: str) -> float:
        """按文本长度估算行高，尽量接近 Excel 自动换行效果。"""
        if not text:
            return 18.0

        col_width = self._column_effective_width(ws, col_idx, row_idx)
        usable_width = max(col_width - 1.5, 1.0)
        display_width = self._display_width(text)
        wrapped_lines = max(1, ceil(display_width / usable_width))

        # 每行约 18pt，留少量上下边距
        return min(max(18.0, wrapped_lines * 18.0 + 4.0), 180.0)

    def _apply_text_alignment(self, cell):
        """让备注单元格保持左对齐、自动换行，避免格式被复制后不符合预期。"""
        src = cell.alignment
        cell.alignment = Alignment(
            horizontal="left",
            vertical="center",
            textRotation=src.textRotation,
            wrapText=True,
            shrinkToFit=src.shrinkToFit,
            indent=src.indent,
            relativeIndent=src.relativeIndent,
            justifyLastLine=src.justifyLastLine,
            readingOrder=src.readingOrder,
        )

    def _copy_row_style_without_fill(self, ws, source_row: int, target_row: int):
        """复制整行样式，但不复制填充色；不改动行高。"""

        for col in range(1, ws.max_column + 1):
            source_cell = ws.cell(row=source_row, column=col)
            target_cell = ws.cell(row=target_row, column=col)

            if isinstance(target_cell, MergedCell):
                continue
            if isinstance(source_cell, MergedCell):
                continue

            if source_cell.has_style:
                target_cell.font = copy.copy(source_cell.font)
                target_cell.border = copy.copy(source_cell.border)
                target_cell.alignment = copy.copy(source_cell.alignment)
                target_cell.number_format = source_cell.number_format
                target_cell.protection = copy.copy(source_cell.protection)

            # 保持“无填充”，避免继承业务行填充色
            target_cell.fill = PatternFill(fill_type=None)


    def _set_row_height_by_text(self, ws, row_idx: int, col_idx: int, text: str):
        """根据文本内容自适应设置行高。"""
        estimated = self._estimate_row_height(ws, row_idx, col_idx, text)
        default_height = ws.row_dimensions[row_idx].height or 20.0
        # 保底 20，避免过矮；同时根据文本长度自适应扩展
        ws.row_dimensions[row_idx].height = max(float(default_height), float(estimated), 20.0)

    def generate_mode1(self, config: ReportConfig) -> str:
        """模式1：首次生成"""
        logger.info("=== 模式1：首次生成 ===")

        wb, ws = self.template_handler.create_output_copy()
        today_str = self._format_date(config.today)

        self._write_basic_fields(
            ws, config.order_fields,
            start_date=today_str,
            end_date=today_str,
            test_date=today_str
        )

        self._fill_notes_to_detail_sheet(wb, config.order_notes)

        output_path = self._save(wb, config)
        logger.info(f"模式1生成完成: {output_path}")
        return output_path

    def generate_mode2(self, config: ReportConfig) -> str:
        """模式2：版本更新"""
        logger.info("=== 模式2：版本更新 ===")

        wb, ws = self.template_handler.create_output_copy()
        today_str = self._format_date(config.today)

        v10_row = self._find_v10_row(ws)
        logger.debug(f"V1.0在行{v10_row}")

        self._insert_version_rows(ws, v10_row)

        existing_f2 = str(ws["F2"].value or "")
        start_date = today_str
        if "起始" in existing_f2 and "-" in existing_f2:
            parts = existing_f2.split("-")
            if len(parts) >= 1:
                start_part = parts[0].replace("起始", "").strip()
                if start_part:
                    start_date = start_part

        self._write_basic_fields(
            ws, config.order_fields,
            start_date=start_date,
            end_date=today_str,
            test_date=today_str
        )

        self._fill_notes_to_detail_sheet(wb, config.order_notes)

        output_path = self._save(wb, config)
        logger.info(f"模式2生成完成: {output_path}")
        return output_path


    def _fill_notes_to_detail_sheet(self, wb, notes_text: str):
        """将订单备注文本按行填入“测试详情”sheet的“功能模块”列。

        规则：
        1. 定位内容为“功能模块”的单元格
        2. 沿着“功能模块”列向下扫描，遇到有内容的连续区块时，跳过整个区块
        3. 如果当前行落在合并单元格区块中，则把整个合并区块视为一个占用区块
        4. 在最后一个连续占用区块的下一行插入备注行
        5. 插入行后保持原模板边框、左对齐、自动换行
        6. 不继承业务行填充色
        7. 生成行高按文本长度自适应
        8. 每行文本首尾空格必须清除
        """
        if not notes_text or not notes_text.strip():
            logger.info("订单备注为空，跳过填充")
            return

        # 查找“测试详情”sheet
        detail_sheet = None
        for sheet_name in wb.sheetnames:
            if "测试详情" in sheet_name:
                detail_sheet = wb[sheet_name]
                break

        if detail_sheet is None:
            logger.warning("未找到测试详情sheet")
            return

        ws = detail_sheet

        # 找“功能模块”标题单元格
        func_row = None
        func_col = None
        for row in ws.iter_rows():
            for cell in row:
                if str(cell.value or "").strip() == "功能模块":
                    func_row = cell.row
                    func_col = cell.column
                    break
            if func_col is not None:
                break

        if func_col is None:
            logger.warning("未找到功能模块列")
            return

        logger.info(f"功能模块位置：{get_column_letter(func_col)}{func_row}")

        # 解析订单备注：按行切分、去空行、去首尾空格
        lines = [line.strip() for line in notes_text.splitlines() if line.strip()]
        if not lines:
            logger.info("备注内容为空")
            return

        insert_count = len(lines)

        def merged_range_at(row_idx: int, col_idx: int):
            """返回包含指定单元格的合并区域；如果没有则返回 None。"""
            for merged_range in ws.merged_cells.ranges:
                if (
                    merged_range.min_row <= row_idx <= merged_range.max_row
                    and merged_range.min_col <= col_idx <= merged_range.max_col
                ):
                    return merged_range
            return None

        # 从“功能模块”下一行开始向下扫描：
        # - 如果该行是普通内容行，则继续向下找连续内容
        # - 如果该行位于合并区域内，则把整个合并区域作为一个占用块
        # - 一旦遇到第一个真正空白行（且不处于占用块中），就在此处插入
        scan_row = func_row + 1
        last_occupied_row = func_row

        while scan_row <= ws.max_row:
            merged_range = merged_range_at(scan_row, func_col)

            if merged_range is not None:
                top_left = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
                top_left_text = str(top_left.value or "").strip()

                # 合并区域内若有内容，则整个区域都视为占用区块
                if top_left_text:
                    last_occupied_row = max(last_occupied_row, merged_range.max_row)
                    scan_row = merged_range.max_row + 1
                    continue
                # 合并区域本身没有内容，则把它当成空白位置，允许在这里插入
                break

            cell_text = str(ws.cell(row=scan_row, column=func_col).value or "").strip()
            if cell_text:
                last_occupied_row = scan_row
                scan_row += 1
                continue

            break

        insert_row = last_occupied_row + 1
        logger.info(f"功能模块列插入位置: {insert_row}，插入 {insert_count} 行")

        # 插入行并修正合并单元格
        ws.insert_rows(insert_row, insert_count)
        adjust_merged_cells_after_insert(ws, insert_row, insert_count)

        # 复制插入行样式：保留原模板边框/左对齐/自动换行，但不复制填充色
        # 优先使用插入位置后被下移的原行作为样式来源；若超出末尾，则回退到上一行
        style_source_row = insert_row + insert_count
        if style_source_row > ws.max_row:
            style_source_row = max(insert_row - 1, 1)

        for i in range(insert_count):
            target_row = insert_row + i
            self._copy_row_style_without_fill(ws, style_source_row, target_row)

        # 写入文本，并按内容长度自适应行高
        for i, text in enumerate(lines):
            row_no = insert_row + i
            cell = ws.cell(row=row_no, column=func_col)
            if isinstance(cell, MergedCell):
                raise ValueError(
                    f"功能模块列在第 {row_no} 行仍处于合并单元格中，"
                    f"请检查模板中是否存在跨越插入点的合并区域"
                )

            cleaned = text.strip()
            cell.value = cleaned
            self._apply_text_alignment(cell)
            self._set_row_height_by_text(ws, row_no, func_col, cleaned)
            logger.debug(f"写入: {row_no} -> {cleaned}")

        logger.info(f"成功填充 {insert_count} 条备注")
    def _save(self, wb, config: ReportConfig) -> str:
        """保存工作簿到输出文件"""
        from app.core.filename import build_output_filename

        if config.output_path:
            output_path = Path(config.output_path)
        else:
            filename = build_output_filename(config.order_fields, config.template_path)
            output_dir = Path(config.template_path).parent if config.template_path else Path.cwd()
            output_path = output_dir / filename

        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(output_path))
        logger.info(f"报告已保存: {output_path}")
        return str(output_path)
