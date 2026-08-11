import openpyxl
from openpyxl.styles import (
    Font, Alignment, Border, Side, PatternFill, NamedStyle
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
import random
from datetime import time

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "员工考勤表"

# ── 20名员工数据 ──
employees = [
    ("张伟", "技术部"), ("李娜", "市场部"), ("王强", "技术部"),
    ("赵敏", "财务部"), ("刘洋", "人事部"), ("陈静", "行政部"),
    ("杨磊", "技术部"), ("周婷", "市场部"), ("吴军", "运维部"),
    ("孙丽", "财务部"), ("马超", "技术部"), ("朱红", "人事部"),
    ("胡涛", "运维部"), ("林芳", "市场部"), ("何勇", "技术部"),
    ("郭雪", "行政部"), ("高飞", "运维部"), ("罗琳", "财务部"),
    ("梁明", "市场部"), ("宋雨", "技术部"),
]

# ── 样式定义 ──
thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
thick_right = Border(
    left=Side(style="thin"),
    right=Side(style="medium"),  # 右侧加粗边框
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
header_font = Font(name="微软雅黑", bold=True, size=12, color="FFFFFF")
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
cell_font = Font(name="微软雅黑", size=11)
cell_align = Alignment(horizontal="center", vertical="center")
title_font = Font(name="微软雅黑", bold=True, size=18, color="1F4E79")
subtitle_font = Font(name="微软雅黑", size=11, color="666666")

# ── 标题行 ──
ws.merge_cells("A1:H1")
ws["A1"] = "员工考勤表"
ws["A1"].font = title_font
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 40

ws.merge_cells("A2:H2")
ws["A2"] = f"考勤月份：2026年8月　　　　　　　　总人数：{len(employees)}人"
ws["A2"].font = subtitle_font
ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[2].height = 25

# ── 表头 (第3行) ──
headers = ["序号", "姓名", "部门", "日期", "上班打卡", "下班打卡", "工时(h)", "备注"]
col_widths = [8, 12, 14, 16, 14, 14, 12, 18]

for col_idx, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=3, column=col_idx, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_align
    cell.border = thick_right if col_idx == len(headers) else thin_border
    ws.column_dimensions[get_column_letter(col_idx)].width = w

ws.row_dimensions[3].height = 30

# ── 数据行 ──
# 每位员工一条记录，日期为2026年8月的工作日
row = 4
seq = 1

for name, dept in employees:
    # 生成随机打卡时间
    morning_h = random.randint(7, 9)
    morning_m = random.randint(0, 59)
    morning_str = f"{morning_h:02d}:{morning_m:02d}"

    evening_h = random.randint(17, 20)
    evening_m = random.randint(0, 59)
    evening_str = f"{evening_h:02d}:{evening_m:02d}"

    # 计算工时
    morning_total = morning_h * 60 + morning_m
    evening_total = evening_h * 60 + evening_m
    hours = round((evening_total - morning_total) / 60, 1)

    # 日期
    day = random.randint(1, 9)
    date_str = f"2026-08-0{day}"

    # 备注
    if morning_h >= 9:
        remark = "迟到"
    elif evening_h < 17:
        remark = "早退"
    else:
        remark = "正常"

    values = [seq, name, dept, date_str, morning_str, evening_str, hours, remark]

    for col_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row, column=col_idx, value=val)
        cell.font = cell_font
        cell.alignment = cell_align
        cell.border = thick_right if col_idx == len(headers) else thin_border

        # 迟到/早退标红
        if col_idx == 8 and val in ("迟到", "早退"):
            cell.font = Font(name="微软雅黑", size=11, color="FF0000", bold=True)

    ws.row_dimensions[row].height = 22
    row += 1
    seq += 1

# ── 奇偶行交替底色 ──
even_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
for r in range(4, row):
    if (r - 4) % 2 == 1:
        for c in range(1, len(headers) + 1):
            ws.cell(row=r, column=c).fill = even_fill

# ── 汇总行 ──
summary_row = row
ws.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=3)
ws.cell(row=summary_row, column=1, value="汇总").font = Font(name="微软雅黑", bold=True, size=11)
ws.cell(row=summary_row, column=1).alignment = Alignment(horizontal="center", vertical="center")
ws.cell(row=summary_row, column=1).border = thin_border
ws.cell(row=summary_row, column=2).border = thin_border
ws.cell(row=summary_row, column=3).border = thin_border

normal_count = sum(1 for _ in range(4, row) if ws.cell(row=_, column=8).value == "正常")
late_count  = sum(1 for _ in range(4, row) if ws.cell(row=_, column=8).value == "迟到")
early_count = sum(1 for _ in range(4, row) if ws.cell(row=_, column=8).value == "早退")

ws.cell(row=summary_row, column=4, value="统计").font = Font(name="微软雅黑", bold=True, size=11)
ws.cell(row=summary_row, column=4).alignment = cell_align
ws.cell(row=summary_row, column=4).border = thin_border

ws.merge_cells(start_row=summary_row, start_column=5, end_row=summary_row, end_column=6)
ws.cell(row=summary_row, column=5,
        value=f"正常：{normal_count}人　　迟到：{late_count}人　　早退：{early_count}人")
ws.cell(row=summary_row, column=5).font = Font(name="微软雅黑", bold=True, size=11)
ws.cell(row=summary_row, column=5).alignment = cell_align
ws.cell(row=summary_row, column=5).border = thin_border
ws.cell(row=summary_row, column=6).border = thin_border

avg_hours = sum(ws.cell(row=r, column=7).value for r in range(4, summary_row)) / len(employees)
ws.cell(row=summary_row, column=7, value=round(avg_hours, 1)).font = Font(name="微软雅黑", bold=True, size=11)
ws.cell(row=summary_row, column=7).alignment = cell_align
ws.cell(row=summary_row, column=7).border = thick_right

ws.cell(row=summary_row, column=8, value="平均工时").font = Font(name="微软雅黑", bold=True, size=11)
ws.cell(row=summary_row, column=8).alignment = cell_align
ws.cell(row=summary_row, column=8).border = thick_right

ws.row_dimensions[summary_row].height = 25

# ── 页面设置：A4纸 ──
ws.page_setup.paperSize = 9          # A4
ws.page_setup.orientation = "portrait"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1

ws.page_margins = PageMargins(
    left=0.5, right=0.5,
    top=0.6, bottom=0.6,
    header=0.3, footer=0.3
)

# ── 打印区域与右侧边框 ──
ws.print_area = f"A1:H{summary_row}"
# 在最右侧列(H)已设置 thick_right border，打印时体现

# ── 冻结窗格（冻结表头） ──
ws.freeze_panes = "A4"

# ── 另加一条工作表级别的右侧粗外框（通过区域边框） ──
# 给整个数据区域右下角加上粗线
last_col_letter = get_column_letter(len(headers))
for r in range(3, summary_row + 1):
    cell = ws.cell(row=r, column=len(headers))
    current = cell.border
    cell.border = Border(
        left=current.left,
        right=Side(style="medium"),
        top=current.top,
        bottom=current.bottom,
    )

# ── 保存 ──
output_path = r"C:\Users\SDUTDrabo\Desktop\first\员工考勤表.xlsx"
wb.save(output_path)
print(f"Attendance sheet generated: {output_path}")
print(f"   Employees: {len(employees)}")
print(f"   Paper size: A4")
print(f"   Columns: No, Name, Dept, Date, Morning Clock-in, Evening Clock-out, Hours, Remarks")
