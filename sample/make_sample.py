# -*- coding: utf-8 -*-
"""生成一个用于验证 xlsx2pdf.py 的示例工作簿（含格式、合并单元格、图表、隐藏表）。"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = Path(__file__).with_name("示例报表.xlsx")

wb = Workbook()

thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
head_fill = PatternFill("solid", fgColor="1F4E79")
head_font = Font(color="FFFFFF", bold=True, size=11)

# ---------- 封面 ----------
ws = wb.active
ws.title = "封面"
ws.merge_cells("B2:F3")
c = ws["B2"]
c.value = "2026 年度经营分析报告"
c.font = Font(size=26, bold=True, color="1F4E79")
c.alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells("B5:F5")
ws["B5"].value = "编制部门：数据分析中心    编制日期：2026-11-09"
ws["B5"].alignment = Alignment(horizontal="center")
ws.row_dimensions[2].height = 40
ws.row_dimensions[3].height = 40
for col, w in zip("ABCDEFG", (3, 14, 14, 14, 14, 14, 3)):
    ws.column_dimensions[col].width = w

# ---------- 明细（长表，会跨页） ----------
ws2 = wb.create_sheet("明细数据")
headers = ["序号", "区域", "产品线", "销售额(万元)", "成本(万元)", "毛利(万元)", "毛利率"]
ws2.append(headers)
for i in range(1, 61):
    rev = 120 + (i * 37) % 260
    cost = round(rev * (0.55 + (i % 7) * 0.03), 1)
    ws2.append([i, "区域-%s" % "ABCDEFG"[i % 7], "产品-%02d" % (i % 9 + 1), rev, cost, round(rev - cost, 1), round((rev - cost) / rev, 4)])
for cell in ws2[1]:
    cell.fill = head_fill
    cell.font = head_font
    cell.border = border
    cell.alignment = Alignment(horizontal="center", vertical="center")
for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row, max_col=7):
    for cell in row:
        cell.border = border
for row in range(2, ws2.max_row + 1):
    ws2.cell(row=row, column=7).number_format = "0.0%"
for col, w in zip("ABCDEFG", (6, 12, 12, 14, 12, 12, 10)):
    ws2.column_dimensions[col].width = w
ws2.freeze_panes = "A2"

# ---------- 图表 ----------
ws3 = wb.create_sheet("趋势图表")
ws3.append(["月份", "销售额", "成本"])
for m in range(1, 13):
    ws3.append(["%d月" % m, 800 + m * 45 + (m % 3) * 60, 500 + m * 28])
for cell in ws3[1]:
    cell.fill = head_fill
    cell.font = head_font
chart = BarChart()
chart.title = "月度销售额与成本"
chart.y_axis.title = "万元"
chart.x_axis.title = "月份"
data = Reference(ws3, min_col=2, max_col=3, min_row=1, max_row=13)
cats = Reference(ws3, min_col=1, min_row=2, max_row=13)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.height, chart.width = 9, 18
ws3.add_chart(chart, "F2")

# ---------- 隐藏表（用于验证 --skip-hidden） ----------
ws4 = wb.create_sheet("内部草稿")
ws4["A1"] = "此表默认隐藏，不应出现在导出结果中"
ws4.sheet_state = "hidden"

wb.save(OUT)
print("已生成:", OUT)
