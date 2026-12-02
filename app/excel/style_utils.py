import copy
from openpyxl.styles import Font, Border, Fill, Alignment, PatternFill
from openpyxl.utils import get_column_letter

def copy_cell_style(source_cell, target_cell):
    """复制单元格样式（字体、边框、填充、对齐）"""
    if source_cell.has_style:
        target_cell.font = copy.copy(source_cell.font)
        target_cell.border = copy.copy(source_cell.border)
        target_cell.fill = copy.copy(source_cell.fill)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy.copy(source_cell.protection)
        target_cell.alignment = copy.copy(source_cell.alignment)

def copy_row_style(ws, source_row: int, target_row: int):
    """复制整行样式（包括行高和每个单元格样式）"""
    # 复制行高
    if ws.row_dimensions[source_row].height:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    
    for col in range(1, ws.max_column + 1):
        source_cell = ws.cell(row=source_row, column=col)
        target_cell = ws.cell(row=target_row, column=col)
        copy_cell_style(source_cell, target_cell)

def copy_range_style(ws, source_start_row: int, source_end_row: int, target_start_row: int):
    """复制多行区域的样式"""
    for offset in range(source_end_row - source_start_row + 1):
        copy_row_style(ws, source_start_row + offset, target_start_row + offset)

def adjust_merged_cells_after_insert(ws, insert_row: int, insert_count: int):
    """
    在指定行插入后，调整所有合并单元格范围。
    insert_row: 插入起始行（即在该行之前插入）
    insert_count: 插入的行数
    """
    new_merges = []
    for merge_range in list(ws.merged_cells.ranges):
        min_row = merge_range.min_row
        max_row = merge_range.max_row

        # 合并区域在插入点及其之后：整体下移
        if min_row >= insert_row:
            new_merges.append((
                merge_range.min_col, merge_range.max_col,
                min_row + insert_count, max_row + insert_count
            ))
        # 合并区域跨越插入点：扩展合并区域
        elif min_row < insert_row <= max_row:
            new_merges.append((
                merge_range.min_col, merge_range.max_col,
                min_row, max_row + insert_count
            ))
        else:
            new_merges.append((
                merge_range.min_col, merge_range.max_col,
                min_row, max_row
            ))

    ws.merged_cells.ranges.clear()
    for min_col, max_col, min_row, max_row in new_merges:
        ws.merge_cells(
            start_row=min_row, start_column=min_col,
            end_row=max_row, end_column=max_col
        )

def merge_and_style(ws, min_row, max_row, min_col, max_col, value=None):
    """合并单元格并设置样式"""
    ws.merge_cells(
        start_row=min_row, start_column=min_col,
        end_row=max_row, end_column=max_col
    )
    if value is not None:
        cell = ws.cell(row=min_row, column=min_col)
        cell.value = value