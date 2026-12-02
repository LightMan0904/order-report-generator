# -*- coding: utf-8 -*-
"""生成一份不含任何客户数据的空白模板（结构满足 TemplateHandler 的合并单元格要求）。"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

root = Path(__file__).resolve().parent.parent
out = root / "测试报告模板.xlsx"

wb = Workbook()
ws = wb.active
ws.title = "测试报告"

thin = Side(style="thin", color="B0B0B0")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
head_fill = PatternFill("solid", fgColor="DDEBF7")

for row in range(1, 13):
    for col in range(1, 13):
        c = ws.cell(row=row, column=col)
        c.border = border
        c.alignment = Alignment(vertical="center", wrap_text=True)

ws.merge_cells("A1:L1")
ws["A1"] = "订单测试报告"
ws["A1"].font = Font(size=16, bold=True)
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

ws["B2"] = "测试人员"
ws["C2"] = ""
ws["E2"] = "起止时间"
ws.merge_cells("F2:L2")
ws["F2"] = "起始YYYY/MM/DD-结束YYYY/MM/DD"

ws["B3"] = "版本信息"
ws.merge_cells("C3:C4")
ws["C3"] = "V1.0"
ws["D3"] = "硬件版本"
ws.merge_cells("E3:G3")
ws["E3"] = "hardware1\nhardware2"
ws.merge_cells("H3:I4")
ws["H3"] = "测试YYYY/MM/DD"

ws["D4"] = "软件版本"
ws.merge_cells("E4:G4")
ws["E4"] = "MPU\nEPU"

for ref in ("A1", "B2", "C2", "E2", "F2"):
    ws[ref].font = Font(bold=(ref in ("A1",)))
ws["B2"].fill = head_fill
ws["E2"].fill = head_fill
ws["B3"].fill = head_fill
ws["D3"].fill = head_fill
ws["B3"].font = Font(bold=True)
ws["D3"].font = Font(bold=True)
ws["D4"].font = Font(bold=True)

for col, width in {"A": 8, "B": 12, "C": 12, "D": 12, "E": 22, "F": 18,
                   "G": 12, "H": 14, "I": 12, "J": 12, "K": 12, "L": 12}.items():
    ws.column_dimensions[col].width = width
for row in range(1, 13):
    ws.row_dimensions[row].height = 26
ws.row_dimensions[1].height = 34

detail = wb.create_sheet("测试详情")
headers = ["用例ID", "功能模块", "测试项", "测试点", "预置条件",
           "输入数据", "步骤描述", "预期结果", "输出数据", "执行结果"]
for i, h in enumerate(headers, 1):
    c = detail.cell(row=1, column=i, value=h)
    c.font = Font(bold=True)
    c.fill = head_fill
    c.border = border
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for i in range(1, len(headers) + 1):
    detail.cell(row=2, column=i).border = border
for col, width in {"A": 12, "B": 45, "C": 28, "D": 28, "E": 20,
                   "F": 18, "G": 32, "H": 32, "I": 18, "J": 12}.items():
    detail.column_dimensions[col].width = width
detail.freeze_panes = "A2"

wb.save(out)
print("wrote", out)
