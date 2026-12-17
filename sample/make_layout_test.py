# -*- coding: utf-8 -*-
"""生成"版式全要素"测试工作簿：不同方向、纸张、缩放、页边距、居中、打印区域、打印标题。"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.properties import PageSetupProperties

OUT = Path(__file__).with_name("版式测试.xlsx")


def fill(ws, rows=45, cols=8):
    for r in range(1, rows + 1):
        ws.append(["列%d" % c + ("_表头" if r == 1 else "") for c in range(1, cols + 1)])
    for col in "ABCDEFGH":
        ws.column_dimensions[col].width = 16


wb = Workbook()

# 1) 横向 A3，适应一页宽
ws = wb.active
ws.title = "横向A3"
fill(ws)
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = "8"          # A3
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_margins.left = 2.0
ws.page_margins.right = 2.0
ws.print_options.horizontalCentered = True
ws.print_title_rows = "1:1"

# 2) 纵向 A4，无缩放，左边距 3cm
ws2 = wb.create_sheet("纵向A4")
fill(ws2, rows=30)
ws2.page_setup.orientation = "portrait"
ws2.page_setup.paperSize = "9"         # A4
ws2.page_margins.left = 3.0
ws2.page_margins.top = 2.5

# 3) 横向 A4，固定缩放 75%
ws3 = wb.create_sheet("横向A4缩放75")
fill(ws3, rows=30)
ws3.page_setup.orientation = "landscape"
ws3.page_setup.paperSize = "9"
ws3.page_setup.scale = 75

# 4) 横向 A4，设置打印区域（只看 B2:F20）
ws4 = wb.create_sheet("打印区域")
fill(ws4, rows=40)
ws4.page_setup.orientation = "landscape"
ws4.page_setup.paperSize = "9"
ws4.print_area = "B2:F20"

# 5) 纵向 A4，手动分页符在 15 行
ws5 = wb.create_sheet("手动分页")
fill(ws5, rows=40)
ws5.page_setup.orientation = "portrait"
ws5.page_setup.paperSize = "9"
ws5.row_breaks.append(__import__("openpyxl").worksheet.pagebreak.Break(id=15))

wb.save(OUT)
print("已生成:", OUT)
