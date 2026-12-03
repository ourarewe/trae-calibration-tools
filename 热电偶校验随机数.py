# -*- coding: utf-8 -*-
"""
热电偶校验记录 - 随机数替换工具
支持 .xls 和 .xlsx 格式
功能：
  三组检定点（第一/二/三点），每组：
  1. C列（标准e证，纵向合并3格）：加随机数 ±0.01
  2. G:H、I:J 读数行（每行横向合并2格）：加随机数 ±0.01
  3. 平均行：写 AVERAGE 公式
  4. 与检定点之差：随机数，绝对值 < 误差允许值的绝对值
  5. 实际值：公式 = 平均 + 差值
  小数位数保持原样（至少5位），所有 Sheet 全部处理
"""

import os
import sys
import random
import glob


def get_decimal_places(value):
    """获取数值的小数位数，至少返回5"""
    if value is None:
        return 5
    s = str(value)
    if '.' in s:
        decimals = len(s.split('.')[1])
        return max(decimals, 5)
    return 5


def parse_num(val):
    """解析单元格值为 float，支持文本格式带空格的情况。失败返回 None。"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        try:
            return float(val.strip())
        except ValueError:
            return None
    return None


# 三组检定点的起始行（第一点从第5行开始，第二点第12行，第三点第19行）
GROUP_START_ROWS = [5, 12, 19]

# 每组内行的偏移量：0=读数1, 1=读数2, 2=平均, 3=参考端, 4=差值, 5=实际值, 6=误差
OFF_READ1 = 0
OFF_READ2 = 1
OFF_AVG = 2
OFF_REF = 3
OFF_DIFF = 4
OFF_ACTUAL = 5
OFF_TOLERANCE = 6

# 被检热电偶列：两对合并单元格 (G:H, I:J)，用每对的左列代表
TC_PAIR_COLS = ['G', 'I']  # G列(G:H合并), I列(I:J合并)

# 三组检定点的基准值：{起始行: (F列基准, G:J列基准)}
GROUP_BASE_VALUES = {
    5:  (3.2, 16.3),
    12: (5.2, 24.9),
    19: (7.3, 33.2),
}


# ==================== 通用 Excel COM 处理（格式完美保留）====================

def _process_sheet_com(ws):
    """用 Excel COM 处理单个 Sheet，返回 (成功, 失败原因)"""
    try:
        # 检查是否是热电偶表（C5 是否有数值，支持文本格式）
        c5_val = parse_num(ws.Range("C5").Value)
        if c5_val is None:
            return False, "C5 单元格不是数值（可能不是热电偶校验表）"

        # 用 C5 的小数位数作为标准 e 证列的基准
        c_decimals = get_decimal_places(c5_val)

        # 用 G5 的小数位数作为被检列的基准
        g5_val = ws.Range("G5").Value
        if isinstance(g5_val, (int, float)):
            tc_decimals = get_decimal_places(g5_val)
        else:
            tc_decimals = 5

        for start_row in GROUP_START_ROWS:
            # 检查该组是否有数据（G列读数1是否有值）
            read1_val = ws.Range(f"G{start_row}").Value
            if not isinstance(read1_val, (int, float)):
                continue  # 该组无数据，跳过

            # --- C列（标准e证，纵向合并3格：read1到avg）---
            # C列的合并格在 C{start_row}（左上角），值可能是文本格式
            c_cell = ws.Range(f"C{start_row}")
            c_num = parse_num(c_cell.Value)
            if c_num is not None:
                new_val = round(c_num + random.uniform(-0.01, 0.01), c_decimals)
                c_cell.Value = new_val

            # --- F列（标准热电偶读数）→ 固定基准值 + 随机偏移 ---
            f_base = GROUP_BASE_VALUES[start_row][0]
            # 读数1
            ws.Range(f"F{start_row + OFF_READ1}").Value = round(f_base + random.random() / 10, 5)
            # 读数2
            ws.Range(f"F{start_row + OFF_READ2}").Value = round(f_base + random.random() / 10, 5)

            # 平均行：AVERAGE 公式
            f_avg_row = start_row + OFF_AVG
            f_r1_row = start_row + OFF_READ1
            f_r2_row = start_row + OFF_READ2
            ws.Range(f"F{f_avg_row}").Formula = f"=AVERAGE(F{f_r1_row}:F{f_r2_row})"

            # --- 被检热电偶 G:H 和 I:J → 固定基准值 + 随机偏移 ---
            tc_base = GROUP_BASE_VALUES[start_row][1]
            for tc_col in TC_PAIR_COLS:
                # 读数1行
                ws.Range(f"{tc_col}{start_row + OFF_READ1}").Value = round(tc_base + random.random() / 10, 5)

                # 读数2行
                ws.Range(f"{tc_col}{start_row + OFF_READ2}").Value = round(tc_base + random.random() / 10, 5)

                # 平均行：AVERAGE 公式（读数1:读数2）
                avg_row = start_row + OFF_AVG
                read1_row = start_row + OFF_READ1
                read2_row = start_row + OFF_READ2
                ws.Range(f"{tc_col}{avg_row}").Formula = f"=AVERAGE({tc_col}{read1_row}:{tc_col}{read2_row})"

                # 误差行（允许值）
                tol_row = start_row + OFF_TOLERANCE
                tol_val = ws.Range(f"{tc_col}{tol_row}").Value

                # 差值行：随机数，绝对值 < 允许值的绝对值，符号一致
                diff_row = start_row + OFF_DIFF
                if isinstance(tol_val, (int, float)):
                    abs_tol = abs(tol_val)
                    sign = 1 if tol_val >= 0 else -1
                    diff_rand = sign * random.uniform(0, abs_tol)
                    ws.Range(f"{tc_col}{diff_row}").Value = round(diff_rand, tc_decimals)

                # 实际值行：公式 = 平均 + 差值
                actual_row = start_row + OFF_ACTUAL
                ws.Range(f"{tc_col}{actual_row}").Formula = f"={tc_col}{avg_row}+{tc_col}{diff_row}"

        return True, ""
    except Exception as e:
        return False, "异常错误：%s" % str(e)


def process_file_com(filepath):
    """用 Excel COM 处理文件（格式完美保留）"""
    excel = None
    wb = None
    try:
        import win32com.client as win32
        excel = win32.gencache.EnsureDispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(os.path.abspath(filepath))

        failed_sheets = []
        fail_reasons = {}

        for si in range(1, wb.Sheets.Count + 1):
            ws = wb.Sheets(si)
            try:
                if parse_num(ws.Range("C5").Value) is None:
                    continue
            except Exception:
                continue

            success, reason = _process_sheet_com(ws)
            if not success:
                failed_sheets.append(si)
                fail_reasons[si] = reason

        if not failed_sheets:
            wb.Save()
            wb.Close(False)
            excel.Quit()
            return True, [], {}, ""
        else:
            wb.Close(False)
            excel.Quit()
            return False, failed_sheets, fail_reasons, ""

    except Exception as e:
        try:
            if wb:
                wb.Close(False)
        except Exception:
            pass
        try:
            if excel:
                excel.Quit()
        except Exception:
            pass
        return False, [], {}, "Excel COM 处理失败：%s" % str(e)


def _excel_available():
    """检查 Excel COM 是否可用"""
    try:
        import win32com.client as win32
        excel = win32.gencache.EnsureDispatch("Excel.Application")
        excel.Quit()
        return True
    except Exception:
        return False


# ==================== 降级方案：xlrd/xlwt 处理 .xls ====================

def _get_xls_style(ws_read, wb_write, row, col):
    """获取 .xls 原始单元格样式"""
    import xlwt
    try:
        xf_idx = ws_read.cell_xf_index(row, col)
        if hasattr(wb_write, 'style_list') and xf_idx < len(wb_write.style_list):
            return wb_write.style_list[xf_idx]
    except Exception:
        pass
    return xlwt.Style.default_style


def process_xls_sheet_xlrd(ws_read, ws_write, wb_write):
    """用 xlrd/xlwt 处理单个 .xls Sheet"""
    import xlwt
    try:
        if ws_read.nrows < 26 or ws_read.ncols < 10:
            return False, "表格行数/列数不足"

        c5_cell = ws_read.cell(4, 2)  # C5 = row4, col2
        c5_num = parse_num(c5_cell.value)
        if c5_num is None:
            return False, "C5 单元格不是数值（可能不是热电偶校验表）"

        c_decimals = get_decimal_places(c5_num)

        g5_cell = ws_read.cell(4, 6)  # G5
        if g5_cell.ctype == 2:
            tc_decimals = get_decimal_places(g5_cell.value)
        else:
            tc_decimals = 5

        def _style(r, c):
            return _get_xls_style(ws_read, wb_write, r, c)

        for start_row in GROUP_START_ROWS:
            start_idx = start_row - 1  # 0-based

            # 检查该组是否有数据
            if start_idx + OFF_READ1 >= ws_read.nrows:
                continue
            g_read1 = ws_read.cell(start_idx + OFF_READ1, 6)
            if g_read1.ctype != 2:
                continue

            # --- C列（标准e证，合并3行）---
            c_cell = ws_read.cell(start_idx + OFF_READ1, 2)
            c_num = parse_num(c_cell.value)
            if c_num is not None:
                new_val = round(c_num + random.uniform(-0.01, 0.01), c_decimals)
                ws_write.write(start_idx + OFF_READ1, 2, new_val, _style(start_idx + OFF_READ1, 2))

            # --- F列（标准热电偶读数，col=5）→ 固定基准值 + 随机偏移 ---
            f_base = GROUP_BASE_VALUES[start_row][0]
            # 读数1
            ws_write.write(start_idx + OFF_READ1, 5, round(f_base + random.random() / 10, 5), _style(start_idx + OFF_READ1, 5))
            # 读数2
            ws_write.write(start_idx + OFF_READ2, 5, round(f_base + random.random() / 10, 5), _style(start_idx + OFF_READ2, 5))

            # 平均行：公式
            f_avg_idx = start_idx + OFF_AVG
            f_r1_1b = start_idx + OFF_READ1 + 1
            f_r2_1b = start_idx + OFF_READ2 + 1
            ws_write.write(f_avg_idx, 5, xlwt.Formula(f"AVERAGE(F{f_r1_1b}:F{f_r2_1b})"), _style(f_avg_idx, 5))

            # --- 被检热电偶 G列(6) 和 I列(8) → 固定基准值 + 随机偏移 ---
            tc_base = GROUP_BASE_VALUES[start_row][1]
            for tc_col_idx in [6, 8]:  # G=6, I=8 (0-based)
                tc_col_letter = chr(65 + tc_col_idx)

                # 读数1
                r = start_idx + OFF_READ1
                ws_write.write(r, tc_col_idx, round(tc_base + random.random() / 10, 5), _style(r, tc_col_idx))

                # 读数2
                r = start_idx + OFF_READ2
                ws_write.write(r, tc_col_idx, round(tc_base + random.random() / 10, 5), _style(r, tc_col_idx))

                # 平均行：公式
                r_avg = start_idx + OFF_AVG
                r1 = start_idx + OFF_READ1 + 1  # 转1-based
                r2 = start_idx + OFF_READ2 + 1
                formula = f"AVERAGE({tc_col_letter}{r1}:{tc_col_letter}{r2})"
                ws_write.write(r_avg, tc_col_idx, xlwt.Formula(formula), _style(r_avg, tc_col_idx))

                # 误差行（允许值）
                r_tol = start_idx + OFF_TOLERANCE
                tol_cell = ws_read.cell(r_tol, tc_col_idx)

                # 差值行：随机数
                r_diff = start_idx + OFF_DIFF
                if tol_cell.ctype == 2:
                    tol_val = tol_cell.value
                    abs_tol = abs(tol_val)
                    sign = 1 if tol_val >= 0 else -1
                    diff_rand = sign * random.uniform(0, abs_tol)
                    ws_write.write(r_diff, tc_col_idx, round(diff_rand, tc_decimals), _style(r_diff, tc_col_idx))

                # 实际值行：公式 = 平均 + 差值
                r_actual = start_idx + OFF_ACTUAL
                avg_row_1b = r_avg + 1
                diff_row_1b = r_diff + 1
                formula = f"{tc_col_letter}{avg_row_1b}+{tc_col_letter}{diff_row_1b}"
                ws_write.write(r_actual, tc_col_idx, xlwt.Formula(formula), _style(r_actual, tc_col_idx))

        return True, ""
    except Exception as e:
        return False, "异常错误：%s" % str(e)


def process_xls_file_xlrd(filepath):
    """用 xlrd/xlwt 处理 .xls 文件"""
    import xlrd
    from xlutils.copy import copy as xl_copy
    try:
        rb = xlrd.open_workbook(filepath, formatting_info=True)
    except Exception as e:
        return False, [], {}, "无法打开文件：%s" % e

    try:
        wb_write = xl_copy(rb)
    except Exception as e:
        return False, [], {}, "复制工作簿失败：%s" % e

    failed_sheets = []
    fail_reasons = {}

    for si in range(rb.nsheets):
        ws_read = rb.sheet_by_index(si)
        ws_write = wb_write.get_sheet(si)

        if ws_read.nrows < 26 or ws_read.ncols < 10:
            continue
        try:
            if parse_num(ws_read.cell(4, 2).value) is None:  # C5
                continue
        except IndexError:
            continue

        success, reason = process_xls_sheet_xlrd(ws_read, ws_write, wb_write)
        if not success:
            failed_sheets.append(si + 1)
            fail_reasons[si + 1] = reason

    if not failed_sheets:
        try:
            wb_write.save(filepath)
            return True, [], {}, ""
        except Exception as e:
            return False, [], {}, "保存文件失败：%s" % e
    else:
        return False, failed_sheets, fail_reasons, ""


# ==================== 降级方案：openpyxl 处理 .xlsx ====================

def process_xlsx_file_openpyxl(filepath):
    """用 openpyxl 处理 .xlsx 文件"""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(filepath)
    except Exception as e:
        return False, [], {}, "无法打开文件：%s" % e

    failed_sheets = []
    fail_reasons = {}

    for si, name in enumerate(wb.sheetnames):
        ws = wb[name]
        if ws.max_row < 26 or ws.max_column < 10:
            continue
        c5_val = parse_num(ws.cell(row=5, column=3).value)
        if c5_val is None:
            continue

        c_decimals = get_decimal_places(c5_val)

        g5_val = ws.cell(row=5, column=7).value
        if isinstance(g5_val, (int, float)):
            tc_decimals = get_decimal_places(g5_val)
        else:
            tc_decimals = 5

        try:
            for start_row in GROUP_START_ROWS:
                read1_cell = ws.cell(row=start_row + OFF_READ1, column=7)
                if not isinstance(read1_cell.value, (int, float)):
                    continue

                # C列
                c_cell = ws.cell(row=start_row + OFF_READ1, column=3)
                c_num = parse_num(c_cell.value)
                if c_num is not None:
                    c_cell.value = round(c_num + random.uniform(-0.01, 0.01), c_decimals)

                # F列（标准热电偶读数）→ 固定基准值 + 随机偏移
                f_base = GROUP_BASE_VALUES[start_row][0]
                # 读数1
                ws.cell(row=start_row + OFF_READ1, column=6).value = round(f_base + random.random() / 10, 5)
                # 读数2
                ws.cell(row=start_row + OFF_READ2, column=6).value = round(f_base + random.random() / 10, 5)

                # 平均行：公式
                f_avg_row = start_row + OFF_AVG
                f_r1_row = start_row + OFF_READ1
                f_r2_row = start_row + OFF_READ2
                ws.cell(row=f_avg_row, column=6).value = f"=AVERAGE(F{f_r1_row}:F{f_r2_row})"

                # G列(7) 和 I列(9) → 固定基准值 + 随机偏移
                tc_base = GROUP_BASE_VALUES[start_row][1]
                for tc_col in [7, 9]:
                    tc_letter = chr(65 + tc_col - 1)

                    # 读数1
                    r = start_row + OFF_READ1
                    ws.cell(row=r, column=tc_col).value = round(tc_base + random.random() / 10, 5)

                    # 读数2
                    r = start_row + OFF_READ2
                    ws.cell(row=r, column=tc_col).value = round(tc_base + random.random() / 10, 5)

                    # 平均行公式
                    r_avg = start_row + OFF_AVG
                    r1 = start_row + OFF_READ1
                    r2 = start_row + OFF_READ2
                    ws.cell(row=r_avg, column=tc_col).value = f"=AVERAGE({tc_letter}{r1}:{tc_letter}{r2})"

                    # 误差允许值
                    r_tol = start_row + OFF_TOLERANCE
                    tol_val = ws.cell(row=r_tol, column=tc_col).value

                    # 差值行：随机数
                    r_diff = start_row + OFF_DIFF
                    if isinstance(tol_val, (int, float)):
                        abs_tol = abs(tol_val)
                        sign = 1 if tol_val >= 0 else -1
                        ws.cell(row=r_diff, column=tc_col).value = round(sign * random.uniform(0, abs_tol), tc_decimals)

                    # 实际值公式
                    r_actual = start_row + OFF_ACTUAL
                    ws.cell(row=r_actual, column=tc_col).value = f"={tc_letter}{r_avg}+{tc_letter}{r_diff}"

        except Exception as e:
            failed_sheets.append(si + 1)
            fail_reasons[si + 1] = "异常错误：%s" % str(e)
            continue

    if not failed_sheets:
        try:
            wb.save(filepath)
            return True, [], {}, ""
        except Exception as e:
            return False, [], {}, "保存文件失败：%s" % e
    else:
        return False, failed_sheets, fail_reasons, ""


# ==================== 通用入口 ====================

def process_file(filepath):
    """处理单个文件，自动识别格式，优先用 Excel COM"""
    ext = os.path.splitext(filepath)[1].lower()

    if _excel_available():
        return process_file_com(filepath)

    if ext == '.xlsx':
        return process_xlsx_file_openpyxl(filepath)
    elif ext == '.xls':
        return process_xls_file_xlrd(filepath)
    else:
        return False, [], {}, "不支持的文件格式：%s" % ext


def print_banner():
    print("=" * 60)
    print("  热电偶校验记录 - 随机数替换工具")
    print("  支持 .xls 和 .xlsx 格式")
    print("=" * 60)
    print()


def main():
    print_banner()

    if len(sys.argv) > 1:
        paths = sys.argv[1:]
    else:
        user_input = input("请输入Excel文件路径（支持多个文件，空格分隔）：").strip()
        if not user_input:
            print("未输入路径，程序退出。")
            return
        paths = user_input.split()

    excel_files = []
    for p in paths:
        p = p.strip().strip('"').strip("'")
        if os.path.isdir(p):
            for f in os.listdir(p):
                if f.lower().endswith(('.xls', '.xlsx')) and not f.startswith('~$'):
                    excel_files.append(os.path.join(p, f))
        elif os.path.isfile(p):
            if p.lower().endswith(('.xls', '.xlsx')):
                excel_files.append(p)
        else:
            matched = glob.glob(p)
            for m in matched:
                if m.lower().endswith(('.xls', '.xlsx')) and not os.path.basename(m).startswith('~$'):
                    excel_files.append(m)

    if not excel_files:
        print("未找到任何 .xls / .xlsx 文件。")
        print()
        try:
            input("按回车键退出...")
        except (EOFError, KeyboardInterrupt):
            pass
        return

    print("共找到 %d 个文件待处理。" % len(excel_files))
    print()

    results = []
    all_success = True

    for idx, filepath in enumerate(excel_files, 1):
        filename = os.path.basename(filepath)
        print("[%d/%d] 正在处理: %s" % (idx, len(excel_files), filename))

        if not os.path.isfile(filepath):
            msg = "文件不存在"
            print("  [失败] %s" % msg)
            results.append((filename, False, msg, {}))
            all_success = False
            continue

        success, failed_sheets, fail_reasons, error_msg = process_file(filepath)

        if success:
            print("  [OK] 成功（全部 Sheet 处理完成）")
            results.append((filename, True, "", {}))
        elif error_msg:
            print("  [失败] %s" % error_msg)
            results.append((filename, False, error_msg, {}))
            all_success = False
        else:
            sheets_str = ", ".join(map(str, failed_sheets))
            print("  [失败] 第 %s 个 Sheet 处理失败" % sheets_str)
            for s in failed_sheets:
                reason = fail_reasons.get(s, "未知原因")
                print("    - 第%d个Sheet: %s" % (s, reason))
            results.append((filename, False, "第%s个Sheet失败" % sheets_str, fail_reasons))
            all_success = False

    print()
    print("-" * 60)
    print("处理完成！")
    print()

    success_count = sum(1 for _, s, _, _ in results if s)
    fail_count = len(results) - success_count

    print("成功: %d 个文件" % success_count)
    if fail_count > 0:
        print("失败: %d 个文件" % fail_count)
        print()
        print("失败详情：")
        for filename, success, msg, fail_reasons in results:
            if not success:
                print("  - %s: %s" % (filename, msg))
                for s, reason in fail_reasons.items():
                    print("      · 第%d个Sheet: %s" % (s, reason))

    print()
    try:
        input("按回车键退出...")
    except (EOFError, KeyboardInterrupt):
        pass


if __name__ == '__main__':
    main()
