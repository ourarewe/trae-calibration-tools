# -*- coding: utf-8 -*-
"""
全面数据准确性校验
对处理后的文件，逐表逐行校验所有约束条件
"""
import re
import sys
from docx import Document

def parse_allowance(text):
    match = re.search(r'([+-]?\d+\.?\d*)', text)
    if match:
        return abs(float(match.group(1)))
    return None

def verify_file(filepath):
    doc = Document(filepath)
    total_tables = 0
    total_data_rows = 0
    fail_tables = []
    all_issues = []
    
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
            continue  # 不是校验表，跳过
        
        total_tables += 1
        basic_allow = parse_allowance(table.rows[basic_err_row].cells[3].text)
        return_allow = parse_allowance(table.rows[return_err_row].cells[3].text)
        
        table_ok = True
        table_issues = []
        
        data_start = header_row + 2
        data_row_count = 0
        for i in range(data_start, len(table.rows)):
            row = table.rows[i]
            cell0 = row.cells[0].text.strip()
            try:
                test_val = float(cell0)
            except ValueError:
                if cell0 == '':
                    continue
                break
            
            data_row_count += 1
            
            std_up_text = row.cells[1].text.strip()
            std_down_text = row.cells[4].text.strip()
            basic_up_text = row.cells[10].text.strip()
            basic_down_text = row.cells[13].text.strip()
            ret_err_text = row.cells[16].text.strip()
            
            std_up = float(std_up_text)
            std_down = float(std_down_text)
            basic_up = float(basic_up_text)
            basic_down = float(basic_down_text)
            ret_err = float(ret_err_text)
            
            # 小数位数校验
            dec_places = len(std_up_text.split('.')[1]) if '.' in std_up_text else 0
            
            row_issues = []
            
            # 1. 标准示值上行程 = 被检示值 + 基本误差上行程
            calc_std_up = round(test_val + basic_up, dec_places)
            if abs(std_up - calc_std_up) > 1e-9:
                row_issues.append("标准上行程≠被检+基本上(%.3f vs %.3f)" % (std_up, calc_std_up))
            
            # 2. 标准示值下行程 = 被检示值 + 基本误差下行程
            calc_std_down = round(test_val + basic_down, dec_places)
            if abs(std_down - calc_std_down) > 1e-9:
                row_issues.append("标准下行程≠被检+基本下")
            
            # 3. 基本误差上行程在允许范围内
            if abs(basic_up) > basic_allow + 1e-9:
                row_issues.append("基本误差上越界(%.4f > %.4f)" % (abs(basic_up), basic_allow))
            
            # 4. 基本误差下行程在允许范围内
            if abs(basic_down) > basic_allow + 1e-9:
                row_issues.append("基本误差下越界")
            
            # 5. 回程误差在允许范围内
            if ret_err > return_allow + 1e-9:
                row_issues.append("回程误差越界(%.4f > %.4f)" % (ret_err, return_allow))
            
            # 6. 回程误差 = |基本误差下行程 - 基本误差上行程|
            calc_return = round(abs(basic_down - basic_up), dec_places)
            if abs(ret_err - calc_return) > 1e-9:
                row_issues.append("回程误差≠|下-上|(%.3f vs %.3f)" % (ret_err, calc_return))
            
            # 7. 小数位数校验
            for name, val_text in [("标准上", std_up_text), ("标准下", std_down_text),
                                    ("基本上", basic_up_text), ("基本下", basic_down_text),
                                    ("回程误差", ret_err_text)]:
                if '.' in val_text:
                    if len(val_text.split('.')[1]) != dec_places:
                        row_issues.append("%s小数位不一致" % name)
            
            if row_issues:
                table_ok = False
                table_issues.append("  行%d(被检=%s): %s" % (i - data_start + 1, cell0, "; ".join(row_issues)))
        
        total_data_rows += data_row_count
        
        if not table_ok:
            fail_tables.append(t_idx + 1)
            all_issues.append("表%d(允许值:基本误差±%s,回程误差%s):" % (t_idx + 1, basic_allow, return_allow))
            all_issues.extend(table_issues)
    
    return {
        'total_tables': total_tables,
        'total_data_rows': total_data_rows,
        'fail_tables': fail_tables,
        'issues': all_issues,
        'passed': len(fail_tables) == 0
    }

if __name__ == '__main__':
    filepath = r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\testfiles\测试文件B.docx"
    result = verify_file(filepath)
    
    print("=" * 60)
    print("数据准确性全面校验报告")
    print("=" * 60)
    print()
    print("文件: 测试文件B.docx")
    print("校验表格数: %d" % result['total_tables'])
    print("校验数据行: %d" % result['total_data_rows'])
    print()
    
    if result['passed']:
        print("✅ 全部通过！所有约束条件均满足。")
    else:
        print("❌ 发现问题：")
        print()
        for issue in result['issues']:
            print(issue)
    
    print()
    print("校验项：")
    print("  1. 标准示值上行程 = 被检示值 + 基本误差上行程")
    print("  2. 标准示值下行程 = 被检示值 + 基本误差下行程")
    print("  3. 基本误差上行程在允许值范围内")
    print("  4. 基本误差下行程在允许值范围内")
    print("  5. 回程误差在允许值范围内")
    print("  6. 回程误差 = |基本误差下行程 - 基本误差上行程|")
    print("  7. 小数位数一致性")
