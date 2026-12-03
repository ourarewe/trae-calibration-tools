# -*- coding: utf-8 -*-
"""深入检查第8个表格"""
import re
from docx import Document

doc = Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\exe_test2.docx")

table = doc.tables[7]  # 第8个表格（索引7）
print("=== 第8个表格 ===")

# 打印基本信息
for i in range(4):
    print("Row %d: %s" % (i, table.rows[i].cells[0].text.strip()[:30]))

# 找基本误差和回程误差允许值
for i, row in enumerate(table.rows):
    t = row.cells[0].text.strip()
    if t == '基本误差':
        print("基本误差允许值单元格内容: '%s'" % row.cells[3].text.strip())
    elif t == '回程误差':
        print("回程误差允许值单元格内容: '%s'" % row.cells[3].text.strip())

# 找数据行
header_row = None
for i, row in enumerate(table.rows):
    if '被检示值' in row.cells[0].text and header_row is None:
        header_row = i
        break

print()
print("数据行:")
data_start = header_row + 2
for i in range(data_start, len(table.rows)):
    row = table.rows[i]
    cell0 = row.cells[0].text.strip()
    try:
        test_val = float(cell0)
    except ValueError:
        if cell0 == '':
            continue
        break
    
    std_up = row.cells[1].text.strip()
    basic_up = row.cells[10].text.strip()
    ret_err = row.cells[16].text.strip()
    
    print("Row %d: 被检=%s 标准上='%s' 基本上='%s' 回程='%s'" % (i, cell0, std_up, basic_up, ret_err))
    
    # 小数位数
    if '.' in std_up:
        print("  标准上小数位: %d" % len(std_up.split('.')[1]))
    if '.' in basic_up:
        print("  基本上小数位: %d" % len(basic_up.split('.')[1]))
