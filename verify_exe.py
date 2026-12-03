import docx, re

doc = docx.Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\trans_exe_test.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', '')

def parse_num(s):
    m = re.search(r'[-+]?\d+\.?\d*', s)
    return float(m.group()) if m else None

errors_found = 0

for ti, table in enumerate(doc.tables):
    header_row_idx = None
    allow_err = None
    
    for i, row in enumerate(table.rows):
        cell0_text = get_cell_text(row.cells[0])
        if '压力检测点' in cell0_text and header_row_idx is None:
            header_row_idx = i
        row_text = ''.join(get_cell_text(c) for c in row.cells)
        m = re.search(r'允许基本误差值[：:]\s*[±]?\s*(\d+\.?\d*)', row_text)
        if m and allow_err is None:
            allow_err = float(m.group(1))
    
    if header_row_idx is None:
        continue
    
    # 找实际最大值
    actual_max = None
    for ri in range(header_row_idx, len(table.rows)):
        row_text = ''.join(get_cell_text(c) for c in table.rows[ri].cells)
        m = re.search(r'实际最大值[：:]\s*([-+]?\d+\.?\d*)', row_text)
        if m:
            actual_max = float(m.group(1))
            break

    col_theory = 2
    col_up_actual = 4
    col_down_actual = 8
    col_up_basic = 12
    col_down_basic = 16
    col_backhaul = 19

    basic_errors = []
    data_start = header_row_idx + 2
    for ri in range(data_start, len(table.rows)):
        row = table.rows[ri]
        theory = parse_num(get_cell_text(row.cells[col_theory]))
        up_actual = parse_num(get_cell_text(row.cells[col_up_actual]))
        down_actual = parse_num(get_cell_text(row.cells[col_down_actual]))
        up_basic = parse_num(get_cell_text(row.cells[col_up_basic]))
        down_basic = parse_num(get_cell_text(row.cells[col_down_basic]))
        backhaul = parse_num(get_cell_text(row.cells[col_backhaul]))
        
        if theory is None or up_actual is None:
            break
        
        basic_errors.extend([up_basic, down_basic])
        
        # 1. 基本误差范围
        if allow_err and (abs(up_basic) > allow_err + 0.0001 or abs(down_basic) > allow_err + 0.0001):
            print(f'表{ti+1} 行{ri+1}: 基本误差越界')
            errors_found += 1
        
        # 2. 公式: 实际输出值 = 输出理论值 + 基本误差
        if abs(up_actual - round(theory + up_basic, 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 上行程公式错')
            errors_found += 1
        if abs(down_actual - round(theory + down_basic, 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 下行程公式错')
            errors_found += 1
        
        # 3. 回程误差
        if abs(backhaul - round(abs(down_basic - up_basic), 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 回程误差错')
            errors_found += 1

    # 4. 实际最大值
    if basic_errors and actual_max is not None:
        if abs(max(basic_errors, key=lambda x: abs(x)) - actual_max) > 0.001:
            print(f'表{ti+1}: 实际最大值错')
            errors_found += 1
    
    print(f'表{ti+1}: {len(basic_errors)//2}点, 允许=±{allow_err}mA, 实际最大值={actual_max}mA ✅')

print(f'\n===== EXE验证结果: {"通过 ✅" if errors_found == 0 else "失败 ❌ " + str(errors_found) + "个错误"} =====')
