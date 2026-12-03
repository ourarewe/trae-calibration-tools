import docx, re

doc = docx.Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\trans_test2.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', '')

def parse_num(s):
    m = re.search(r'[-+]?\d+\.?\d*', s)
    return float(m.group()) if m else None

errors_found = 0
total_tables = 0
tables_with_header = 0

for ti, table in enumerate(doc.tables):
    total_tables += 1
    header_row_idx = None
    allow_err = None
    allow_err_row_idx = None
    
    for i, row in enumerate(table.rows):
        cell0_text = get_cell_text(row.cells[0])
        if '压力检测点' in cell0_text and header_row_idx is None:
            header_row_idx = i
        row_text = ''.join(get_cell_text(c) for c in row.cells)
        m = re.search(r'允许基本误差值[：:]\s*[±]?\s*(\d+\.?\d*)', row_text)
        if m and allow_err is None:
            allow_err = float(m.group(1))
            allow_err_row_idx = i
    
    if header_row_idx is None:
        continue
    tables_with_header += 1
    
    # 找实际最大值
    actual_max = None
    for ri in range(header_row_idx, len(table.rows)):
        row_text = ''.join(get_cell_text(c) for c in table.rows[ri].cells)
        m = re.search(r'实际最大值[：:]\s*([-+]?\d+\.?\d*)', row_text)
        if m:
            actual_max = float(m.group(1))
            break

    # 正确列位置：
    # 列2-3: 输出理论值
    # 列4-7: 实际输出值-上行程
    # 列8-11: 实际输出值-下行程
    # 列12-15: 基本误差-上行程
    # 列16-18: 基本误差-下行程
    # 列19-21: 回程误差
    col_theory = 2
    col_up_actual = 4
    col_down_actual = 8
    col_up_basic = 12
    col_down_basic = 16
    col_backhaul = 19

    # 表头占2行，数据从 header_row_idx + 2 开始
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
        
        # 1. 检查基本误差在允许范围内
        if allow_err:
            if abs(up_basic) > allow_err + 0.0001:
                print(f'表{ti+1} 行{ri+1}: 上行程基本误差越界 {up_basic:.3f}, 允许=±{allow_err}')
                errors_found += 1
            if abs(down_basic) > allow_err + 0.0001:
                print(f'表{ti+1} 行{ri+1}: 下行程基本误差越界 {down_basic:.3f}, 允许=±{allow_err}')
                errors_found += 1
        
        # 2. 检查公式: 实际输出值 = 输出理论值 + 基本误差
        calc_up_actual = round(theory + up_basic, 3)
        calc_down_actual = round(theory + down_basic, 3)
        if abs(up_actual - calc_up_actual) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 上行程公式不对 实际={up_actual}, 计算={calc_up_actual} (理论={theory}+误差={up_basic})')
            errors_found += 1
        if abs(down_actual - calc_down_actual) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 下行程公式不对 实际={down_actual}, 计算={calc_down_actual} (理论={theory}+误差={down_basic})')
            errors_found += 1
        
        # 3. 检查回程误差 = |基本误差下 - 基本误差上|
        calc_backhaul = round(abs(down_basic - up_basic), 3)
        if abs(backhaul - calc_backhaul) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 回程误差不对 表格={backhaul}, 计算={calc_backhaul}')
            errors_found += 1
        
        # 4. 检查合并单元格一致性（各列值相同）
        up_vals = [parse_num(get_cell_text(row.cells[c])) for c in range(4, 8)]
        if len(set(up_vals)) > 1:
            print(f'表{ti+1} 行{ri+1}: 上行程合并单元格不一致 {up_vals}')
            errors_found += 1

    # 5. 检查实际最大值（绝对值最大的基本误差，保留符号）
    if basic_errors and actual_max is not None:
        abs_max_val = max(basic_errors, key=lambda x: abs(x))
        if abs(abs_max_val - actual_max) > 0.001:
            print(f'表{ti+1}: 实际最大值不对 计算={abs_max_val:.3f}mA, 表格={actual_max}mA')
            errors_found += 1
    
    print(f'表{ti+1}: {len(basic_errors)//2}个数据点, 允许=±{allow_err}mA, 实际最大值={actual_max}mA, 计算值={max(basic_errors,key=lambda x:abs(x)):.3f}mA')

print(f'\n===== 验证结果 =====')
print(f'总表格数: {total_tables}')
print(f'有效表格数: {tables_with_header}')
print(f'错误数: {errors_found}')
print('✅ 通过!' if errors_found == 0 else '❌ 有错误!')
