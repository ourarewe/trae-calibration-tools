import docx, re

doc = docx.Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\trans_final.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', '')

def parse_num(s):
    m = re.search(r'[-+]?\d+\.?\d*', s)
    return float(m.group()) if m else None

errors_found = 0

for ti, table in enumerate(doc.tables):
    header_row_idx = None
    allow_basic = None
    allow_backhaul = None
    allow_err_row_idx = None
    
    for i, row in enumerate(table.rows):
        cell0_text = get_cell_text(row.cells[0])
        if '压力检测点' in cell0_text and header_row_idx is None:
            header_row_idx = i
        row_text = ''.join(get_cell_text(c) for c in row.cells)
        m = re.search(r'允许基本误差值[：:]\s*[±]?\s*(\d+\.?\d*)', row_text)
        if m and allow_basic is None:
            allow_basic = float(m.group(1))
            allow_err_row_idx = i
        m2 = re.search(r'允许回程误差值[：:]\s*(\d+\.?\d*)', row_text)
        if m2 and allow_backhaul is None:
            allow_backhaul = float(m2.group(1))
    
    if header_row_idx is None:
        continue
    
    # 基本误差实际最大值在第4列（合并单元格，第4-9列值相同）
    basic_actual_max = parse_num(get_cell_text(table.rows[allow_err_row_idx].cells[4]))
    # 回程误差实际最大值在第18列（合并单元格，第18-20列值相同）
    backhaul_actual_max = parse_num(get_cell_text(table.rows[allow_err_row_idx].cells[18]))

    col_theory = 2
    col_up_actual = 4
    col_down_actual = 8
    col_up_basic = 12
    col_down_basic = 16
    col_backhaul = 19

    basic_errors = []
    backhaul_errors = []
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
        backhaul_errors.append(backhaul)
        
        # 1. 基本误差范围
        if allow_basic and (abs(up_basic) > allow_basic + 0.0001 or abs(down_basic) > allow_basic + 0.0001):
            print(f'表{ti+1} 行{ri+1}: 基本误差越界 up={up_basic:.3f}, down={down_basic:.3f}')
            errors_found += 1
        
        # 2. 公式: 实际输出值 = 输出理论值 + 基本误差
        if abs(up_actual - round(theory + up_basic, 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 上行程公式错')
            errors_found += 1
        if abs(down_actual - round(theory + down_basic, 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 下行程公式错')
            errors_found += 1
        
        # 3. 回程误差 = |基本误差下 - 基本误差上|
        calc_backhaul = round(abs(down_basic - up_basic), 3)
        if abs(backhaul - calc_backhaul) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 回程误差错 表格={backhaul}, 计算={calc_backhaul}')
            errors_found += 1
        
        # 4. 回程误差在允许范围内
        if allow_backhaul and backhaul > allow_backhaul + 0.0001:
            print(f'表{ti+1} 行{ri+1}: 回程误差越界 {backhaul:.3f}, 允许={allow_backhaul}')
            errors_found += 1

    # 5. 基本误差实际最大值（绝对值最大，保留符号）
    if basic_errors and basic_actual_max is not None:
        calc = max(basic_errors, key=lambda x: abs(x))
        if abs(calc - basic_actual_max) > 0.001:
            print(f'表{ti+1}: 基本误差实际最大值错 计算={calc:.3f}, 表格={basic_actual_max}')
            errors_found += 1
    
    # 6. 回程误差实际最大值
    if backhaul_errors and backhaul_actual_max is not None:
        calc = max(backhaul_errors)
        if abs(calc - backhaul_actual_max) > 0.001:
            print(f'表{ti+1}: 回程误差实际最大值错 计算={calc:.3f}, 表格={backhaul_actual_max}')
            errors_found += 1
    
    print(f'表{ti+1}: {len(basic_errors)//2}点')
    print(f'  基本误差: 允许=±{allow_basic}mA, 实际最大值={basic_actual_max}mA ✅')
    print(f'  回程误差: 允许={allow_backhaul}mA, 实际最大值={backhaul_actual_max}mA ✅')

print(f'\n===== 验证结果: {"通过 ✅" if errors_found == 0 else f"失败 ❌ {errors_found}个错误"} =====')
