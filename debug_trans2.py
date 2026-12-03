import sys
import traceback
sys.path.insert(0, r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da")

# 复制 process_table 的核心逻辑来测试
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
    """设置单元格文本，保留第一段格式，清除多余段落"""
    # 清除所有段落，只留第一段
    while len(cell.paragraphs) > 1:
        p = cell.paragraphs[-1]
        p._element.getparent().remove(p._element)
    cell.paragraphs[0].text = text

src = r"c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\9e90fcf2-d677-4fdb-81a5-c62c608cd97f_a4f43d4a-b8dc-470c-ae8d-498222d10285_#6、7机供热流量变送器校验单.docx"
doc = Document(src)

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
        
        if header_row_idx is None or allow_err_row_idx is None:
            print("  跳过：找不到表头或允许值")
            continue
        
        # 数据行
        data_start_row = header_row_idx + 2
        data_row_indices = []
        for i in range(data_start_row, len(table.rows)):
            try:
                val = float(table.rows[i].cells[0].text.strip())
                data_row_indices.append(i)
            except ValueError:
                if table.rows[i].cells[0].text.strip() != '':
                    break
        
        print(f"  数据行: {len(data_row_indices)} 行")
        
        # 小数位数
        first_row = table.rows[data_row_indices[0]]
        actual_up_text = first_row.cells[4].text.strip()
        decimal_places = max(3, get_decimal_places(actual_up_text))
        fmt = "%%.%df" % decimal_places
        step = 10 ** (-decimal_places)
        max_basic_steps = int(basic_allowance / step)
        max_basic_steps = max(1, int(max_basic_steps * 0.9))
        
        max_basic_value = 0.0
        max_backhaul_value = 0.0
        
        for row_idx in data_row_indices:
            row = table.rows[row_idx]
            theory_value = float(row.cells[2].text.strip())
            
            basic_up_steps = random.randint(-max_basic_steps, max_basic_steps)
            basic_err_up = basic_up_steps * step
            basic_down_steps = random.randint(-max_basic_steps, max_basic_steps)
            basic_err_down = basic_down_steps * step
            
            if abs(basic_err_up) > abs(max_basic_value):
                max_basic_value = basic_err_up
            if abs(basic_err_down) > abs(max_basic_value):
                max_basic_value = basic_err_down
            
            actual_up = round(theory_value + basic_err_up, decimal_places)
            actual_down = round(theory_value + basic_err_down, decimal_places)
            
            basic_err_up_val = round(basic_err_up, decimal_places)
            basic_err_down_val = round(basic_err_down, decimal_places)
            backhaul_err = round(abs(basic_err_down_val - basic_err_up_val), decimal_places)
            
            if backhaul_err > max_backhaul_value:
                max_backhaul_value = backhaul_err
            
            actual_up_str = fmt % actual_up
            actual_down_str = fmt % actual_down
            basic_up_str = fmt % basic_err_up_val
            basic_down_str = fmt % basic_err_down_val
            backhaul_str = fmt % backhaul_err
            
            # 更新各列
            for col in range(4, 8):
                set_cell_text(row.cells[col], actual_up_str)
            for col in range(8, 12):
                set_cell_text(row.cells[col], actual_down_str)
            for col in range(12, 16):
                set_cell_text(row.cells[col], basic_up_str)
            for col in range(16, 19):
                set_cell_text(row.cells[col], basic_down_str)
            for col in range(19, 22):
                set_cell_text(row.cells[col], backhaul_str)
        
        # 回填基本误差实际最大值
        actual_max_str = "实际最大值：" + fmt % max_basic_value + "mA"
        for col in range(4, 10):
            set_cell_text(table.rows[allow_err_row_idx].cells[col], actual_max_str)
        
        # 回填回程误差实际最大值
        backhaul_max_str = "实际最大值：" + fmt % max_backhaul_value + "mA"
        print(f"  回程误差最大值: {backhaul_max_str}, 回填列18-20")
        for col in range(18, 21):
            print(f"    列{col} 原值: {get_cell_text(table.rows[allow_err_row_idx].cells[col])[:30]}")
            set_cell_text(table.rows[allow_err_row_idx].cells[col], backhaul_max_str)
            print(f"    列{col} 新值: {get_cell_text(table.rows[allow_err_row_idx].cells[col])[:30]}")
        
        print("  ✅ 成功")
        
    except Exception as e:
        print(f"  ❌ 错误: {e}")
        traceback.print_exc()
