import docx, re

doc = docx.Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\#7机主蒸汽流量-压力_测试.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', '')

def parse_num(s):
    m = re.search(r'[-+]?\d+\.?\d*', s)
    return float(m.group()) if m else None

errors_found = 0

for ti, table in enumerate(doc.tables):
    # 1. 找表头行和检定项目行
    header_row_idx = None
    allow_row_idx = None
    for i, row in enumerate(table.rows):
        t0 = get_cell_text(row.cells[0])
        if '压力检测点' in t0 and header_row_idx is None:
            header_row_idx = i
        if ('检定项目' in t0 or '检 定 项 目' in t0) and allow_row_idx is None:
            allow_row_idx = i
    
    if header_row_idx is None:
        continue
    
    # 2. 动态定位各列
    h1 = table.rows[header_row_idx]
    h2 = table.rows[header_row_idx + 1]
    
    # 输出理论值
    col_theory = None
    for ci, c in enumerate(h1.cells):
        if '输出理论值' in c.text.strip():
            col_theory = ci
            break
    
    # 实际输出值-上行程/下行程
    col_actual_up = col_actual_down = None
    actual_cols = [ci for ci, c in enumerate(h1.cells) if '实际输出值' in c.text.strip()]
    for ci in actual_cols:
        sub = h2.cells[ci].text.strip()
        if '上行程' in sub and col_actual_up is None: col_actual_up = ci
        elif '下行程' in sub and col_actual_down is None: col_actual_down = ci
    
    # 基本误差-上行程/下行程
    col_basic_up = col_basic_down = None
    basic_cols = [ci for ci, c in enumerate(h1.cells) if '基本误差' in c.text.strip() and '实际输出值' not in c.text.strip()]
    for ci in basic_cols:
        sub = h2.cells[ci].text.strip()
        if '上行程' in sub and col_basic_up is None: col_basic_up = ci
        elif '下行程' in sub and col_basic_down is None: col_basic_down = ci
    
    # 回程误差
    col_backhaul = None
    for ci, c in enumerate(h1.cells):
        if '回程误差' in c.text.strip():
            col_backhaul = ci
            break
    
    # 3. 解析允许值
    allow_text = ''.join(c.text for c in table.rows[allow_row_idx].cells)
    m = re.search(r'允许基本误差值[：:]\s*[±]?\s*(\d+\.?\d*)', allow_text)
    allow_basic = float(m.group(1)) if m else None
    m2 = re.search(r'允许回程误差值[：:]\s*(\d+\.?\d*)', allow_text)
    allow_backhaul = float(m2.group(1)) if m2 else None
    
    # 4. 解析实际最大值
    allow_row_cells = [c.text.strip() for c in table.rows[allow_row_idx].cells]
    # 基本误差实际最大值（允许基本误差值右边的实际最大值）
    basic_actual_max = None
    for ci, t in enumerate(allow_row_cells):
        if '实际最大值' in t:
            for left in range(ci-1, -1, -1):
                if '允许基本误差值' in allow_row_cells[left]:
                    basic_actual_max = parse_num(t)
                    break
            if basic_actual_max is not None:
                break
    # 回程误差实际最大值
    backhaul_actual_max = None
    for ci, t in enumerate(allow_row_cells):
        if '实际最大值' in t:
            for left in range(ci-1, -1, -1):
                if '允许回程误差值' in allow_row_cells[left]:
                    backhaul_actual_max = parse_num(t)
                    break
            if backhaul_actual_max is not None:
                break
    
    # 5. 收集数据行并验证
    basic_errors = []
    backhaul_errors = []
    data_start = header_row_idx + 2
    for ri in range(data_start, len(table.rows)):
        row = table.rows[ri]
        cell0 = row.cells[0].text.strip()
        try:
            float(cell0)
        except ValueError:
            if cell0: break
            continue
        
        theory = parse_num(row.cells[col_theory].text) if col_theory else None
        up_actual = parse_num(row.cells[col_actual_up].text) if col_actual_up else None
        down_actual = parse_num(row.cells[col_actual_down].text) if col_actual_down else None
        up_basic = parse_num(row.cells[col_basic_up].text) if col_basic_up else None
        down_basic = parse_num(row.cells[col_basic_down].text) if col_basic_down else None
        backhaul = parse_num(row.cells[col_backhaul].text) if col_backhaul else None
        
        if theory is None or up_actual is None:
            break
        
        basic_errors.extend([up_basic, down_basic])
        backhaul_errors.append(backhaul)
        
        # 基本误差范围
        if allow_basic:
            if abs(up_basic) > allow_basic + 0.0001 or abs(down_basic) > allow_basic + 0.0001:
                print(f'表{ti+1} 行{ri+1}: 基本误差越界')
                errors_found += 1
        
        # 公式: 实际输出值 = 输出理论值 + 基本误差
        if abs(up_actual - round(theory + up_basic, 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 上行程公式错')
            errors_found += 1
        if abs(down_actual - round(theory + down_basic, 3)) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 下行程公式错')
            errors_found += 1
        
        # 回程误差公式
        calc = round(abs(down_basic - up_basic), 3)
        if abs(backhaul - calc) > 0.0005:
            print(f'表{ti+1} 行{ri+1}: 回程误差错 表格={backhaul}, 计算={calc}')
            errors_found += 1
        
        # 回程误差范围
        if allow_backhaul and backhaul > allow_backhaul + 0.0001:
            print(f'表{ti+1} 行{ri+1}: 回程误差越界 {backhaul} > {allow_backhaul}')
            errors_found += 1
    
    # 实际最大值验证
    if basic_errors and basic_actual_max is not None:
        calc = max(basic_errors, key=lambda x: abs(x))
        if abs(calc - basic_actual_max) > 0.001:
            print(f'表{ti+1}: 基本误差实际最大值错 计算={calc:.3f}, 表格={basic_actual_max}')
            errors_found += 1
    
    if backhaul_errors and backhaul_actual_max is not None:
        calc = max(backhaul_errors)
        if abs(calc - backhaul_actual_max) > 0.001:
            print(f'表{ti+1}: 回程误差实际最大值错 计算={calc:.3f}, 表格={backhaul_actual_max}')
            errors_found += 1
    
    print(f'表{ti+1}: {len(basic_errors)//2}点, 基本误差允许=±{allow_basic}mA, 回程允许={allow_backhaul}mA')
    print(f'  基本误差实际最大值={basic_actual_max}mA, 回程误差实际最大值={backhaul_actual_max}mA ✅')

print(f'\n===== 验证结果: {"通过 ✅" if errors_found == 0 else f"失败 ❌ {errors_found}个错误"} =====')
