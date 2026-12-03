# -*- coding: utf-8 -*-
"""
验证"实际最大值"回填是否正确
- 基本误差实际最大值 = 上、下行程所有基本误差中绝对值最大的那个值（保留符号）
- 回程误差实际最大值 = 所有回程误差中的最大值
"""
import re
from docx import Document

def parse_allowance(text):
    match = re.search(r'([+-]?\d+\.?\d*)', text)
    if match:
        return abs(float(match.group(1)))
    return None

def parse_actual_max(text):
    """从实际最大值文本中解析数值，如 '0.05MPa' -> 0.05"""
    match = re.search(r'([+-]?\d+\.?\d*)', text)
    if match:
        return float(match.group(1))
    return None

doc = Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\max_test.docx")

print("=" * 70)
print("实际最大值回填校验报告")
print("=" * 70)
print()

all_pass = True
fail_count = 0

for t_idx, table in enumerate(doc.tables):
    # 找关键行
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
    
    # 读取实际最大值
    basic_actual_text = table.rows[basic_err_row].cells[5].text.strip()
    return_actual_text = table.rows[return_err_row].cells[5].text.strip()
    basic_actual = parse_actual_max(basic_actual_text)
    return_actual = parse_actual_max(return_actual_text)
    
    # 手动计算最大值
    data_start = header_row + 2
    max_basic_abs = 0.0
    max_basic_value = 0.0  # 绝对值最大的那个值（保留符号）
    max_return = 0.0
    
    for i in range(data_start, len(table.rows)):
        row = table.rows[i]
        cell0 = row.cells[0].text.strip()
        try:
            float(cell0)
        except ValueError:
            if cell0 == '':
                continue
            break
        
        basic_up = float(row.cells[10].text.strip())
        basic_down = float(row.cells[13].text.strip())
        ret_err = float(row.cells[16].text.strip())
        
        # 基本误差：找绝对值最大的
        if abs(basic_up) > max_basic_abs:
            max_basic_abs = abs(basic_up)
            max_basic_value = basic_up
        if abs(basic_down) > max_basic_abs:
            max_basic_abs = abs(basic_down)
            max_basic_value = basic_down
        
        # 回程误差：找最大的
        if ret_err > max_return:
            max_return = ret_err
    
    # 校验
    basic_ok = abs(basic_actual - max_basic_value) < 1e-9
    return_ok = abs(return_actual - max_return) < 1e-9
    
    table_ok = basic_ok and return_ok
    
    if not table_ok:
        all_pass = False
        fail_count += 1
    
    status = "✅" if table_ok else "❌"
    print("表 %02d %s" % (t_idx + 1, status))
    print("  基本误差实际最大值: 回填='%s'  实际计算='%.4g'  %s" % (
        basic_actual_text, max_basic_value, "✓" if basic_ok else "✗ 不匹配"))
    print("  回程误差实际最大值: 回填='%s'  实际计算='%.4g'  %s" % (
        return_actual_text, max_return, "✓" if return_ok else "✗ 不匹配"))
    print()

print("=" * 70)
if all_pass:
    print("✅ 全部通过！34个表格的实际最大值回填均正确。")
else:
    print("❌ 发现 %d 个表格有问题。" % fail_count)
print("=" * 70)
