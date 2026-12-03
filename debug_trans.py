import sys
sys.path.insert(0, r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da")

import traceback
from docx import Document
import random
import re

def get_cell_text(cell):
    return cell.text.strip()

def get_decimal_places(s):
    s = s.strip()
    if '.' in s:
        return len(s.split('.')[-1])
    return 0

def set_cell_text(cell, text):
    # 保留第一段，清除其余段落
    cell.text = text

doc = Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\trans_backhaul_test.docx")

for ti, table in enumerate(doc.tables):
    print(f"\n=== 表{ti+1} ===")
    try:
        header_row_idx = None
        allow_err_row_idx = None
        basic_allowance = None
        
        for i, row in enumerate(table.rows):
            cell0_text = get_cell_text(row.cells[0])
            if '压力检测点' in cell0_text and header_row_idx is None:
                header_row_idx = i
            row_text = ''.join(get_cell_text(c) for c in row.cells)
            m = re.search(r'允许基本误差值[：:]\s*[±]?\s*(\d+\.?\d*)', row_text)
            if m and basic_allowance is None:
                basic_allowance = float(m.group(1))
                allow_err_row_idx = i
        
        print(f"  header_row={header_row_idx}, allow_err_row={allow_err_row_idx}, allow={basic_allowance}")
        print(f"  总列数: {len(table.columns)}")
        
        # 测试第18-20列是否存在
        for col in range(18, 21):
            if col < len(table.rows[allow_err_row_idx].cells):
                t = get_cell_text(table.rows[allow_err_row_idx].cells[col])
                print(f"  列{col}: {t}")
            else:
                print(f"  列{col}: 不存在!")
        
    except Exception as e:
        print(f"  错误: {e}")
        traceback.print_exc()
