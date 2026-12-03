# -*- coding: utf-8 -*-
"""验证exe处理后的文件 - 全部表格"""
import re
from docx import Document

def parse_allowance(text):
    match = re.search(r'([+-]?\d+\.?\d*)', text)
    if match:
        return abs(float(match.group(1)))
    return None

doc = Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\exe_test3.docx")

print("验证EXE处理后的结果：")
print("总表格数:", len(doc.tables))
print()

all_ok = True
fail_count = 0

for t_idx in range(len(doc.tables)):
    table = doc.tables[t_idx]
    
    header_row = None
    basic_err_row = None
    return_err_row = None
    for i, row in enumerate(table.rows):
        t = row.cells[0].text.strip()
        if '被检示值' in t and header_row is None:
            header_row = i
        elif t == '基本误差':
            basic_err_row = i
        elif t == '回程误差':
            return_err_row = i
    
    if header_row is None:
        continue
    
    basic_allow = parse_allowance(table.rows[basic_err_row].cells[3].text)
    return_allow = parse_allowance(table.rows[return_err_row].cells[3].text)
    
    data_start = header_row + 2
    table_ok = True
    for i in range(data_start, len(table.rows)):
        row = table.rows[i]
        cell0 = row.cells[0].text.strip()
        try:
            test_val = float(cell0)
        except ValueError:
            if cell0 == '':
                continue
            break
        
        std_up = float(row.cells[1].text.strip())
        std_down = float(row.cells[4].text.strip())
        basic_up = float(row.cells[10].text.strip())
        basic_down = float(row.cells[13].text.strip())
        ret_err = float(row.cells[16].text.strip())
        
        # 校验
        if abs(std_up - (test_val + basic_up)) > 1e-9:
            table_ok = False
        if abs(std_down - (test_val + basic_down)) > 1e-9:
            table_ok = False
        if abs(basic_up) > basic_allow + 1e-9:
            table_ok = False
        if abs(basic_down) > basic_allow + 1e-9:
            table_ok = False
        if ret_err > return_allow + 1e-9:
            table_ok = False
        if abs(ret_err - abs(basic_down - basic_up)) > 1e-9:
            table_ok = False
    
    status = "OK" if table_ok else "FAIL"
    if not table_ok:
        all_ok = False
        fail_count += 1
    print("表 %02d: %s (基本误差允许: ±%s, 回程误差允许: %s)" % (t_idx + 1, status, basic_allow, return_allow))

print()
print("=" * 50)
print("总体结论:", "全部通过!" if all_ok else "失败 %d 个表格!" % fail_count)
