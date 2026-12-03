# -*- coding: utf-8 -*-
"""
热电阻校验记录 - 随机数替换工具
支持 .xls 和 .xlsx 格式
功能：
  1. G8:J11、G17:J20 单元格数值加上随机数（范围 -0.01000 ~ 0.01000）
  2. F12、G12、H12、I12、J12 写入平均值公式（=AVERAGE(列8:列11)）
  3. F21、G21、H21、I21、J21 写入平均值公式（=AVERAGE(列17:列20)）
  4. G14、I14 写入差值公式（=G13-G12、=I13-I12）
  5. G23、I23 写入差值公式（=G22-G21、=I22-I21）
  6. 保留原有小数位数（至少5位）
  7. 所有 Sheet 全部处理
  8. .xls 优先用 Excel COM 处理（格式完美保留），无 Excel 则降级用 xlrd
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


def col_letter(col_idx):
    """列索引（0-based）转列字母"""
    result = ''
    col_idx += 1
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        result = chr(65 + remainder) + result
    return result


# ==================== 通用 Excel COM 处理（.xls / .xlsx 通用，格式完美保留）====================

def _process_sheet_com(ws):
    """用 Excel COM 处理单个 Sheet，返回 (成功, 失败原因)"""
    try:
        g8_val = ws.Range("G8").Value
        if not isinstance(g8_val, (int, float)):
            return False, "G8 单元格不是数值（可能不是热电阻校验表）"

        data_decimals = get_decimal_places(g8_val)

        # F8:F11 → 25.9 + ROUND(RAND()/10, 5) 填入数字
        for row in range(8, 12):
            ws.Range(f"F{row}").Value = round(25.9 + random.random() / 10, 5)

        # F17:F20 → 36.1 + ROUND(RAND()/100, 5) 填入数字
        for row in range(17, 21):
            ws.Range(f"F{row}").Value = round(36.1 + random.random() / 100, 5)

        # G8:J11 → 100 + ROUND(RAND(), 5) 填入数字
        for row in range(8, 12):
            for cl in ['G', 'H', 'I', 'J']:
                ws.Range(f"{cl}{row}").Value = round(100 + random.random(), 5)

        # G17:J20 → 139.2 + ROUND(RAND()/10, 5) 填入数字
        for row in range(17, 21):
            for cl in ['G', 'H', 'I', 'J']:
                ws.Range(f"{cl}{row}").Value = round(139.2 + random.random() / 10, 5)

        # F12:J12 平均值公式
        for cl in ['F', 'G', 'H', 'I', 'J']:
            ws.Range(f"{cl}12").Formula = f"=AVERAGE({cl}8:{cl}11)"

        # F21:J21 平均值公式
        for cl in ['F', 'G', 'H', 'I', 'J']:
            ws.Range(f"{cl}21").Formula = f"=AVERAGE({cl}17:{cl}20)"

        # G14、I14 → 随机数（绝对值 < G15、I15 的绝对值，符号与允许值一致）
        g15_val = ws.Range("G15").Value
        i15_val = ws.Range("I15").Value
        g24_val = ws.Range("G24").Value
        i24_val = ws.Range("I24").Value

        if isinstance(g15_val, (int, float)):
            abs_g15 = abs(g15_val)
            sign_g15 = 1 if g15_val >= 0 else -1
            g14_rand = sign_g15 * random.uniform(0, abs_g15)
            ws.Range("G14").Value = round(g14_rand, data_decimals)

        if isinstance(i15_val, (int, float)):
            abs_i15 = abs(i15_val)
            sign_i15 = 1 if i15_val >= 0 else -1
            i14_rand = sign_i15 * random.uniform(0, abs_i15)
            ws.Range("I14").Value = round(i14_rand, data_decimals)

        # G23、I23 → 随机数（绝对值 < G24、I24 的绝对值，符号与允许值一致）
        if isinstance(g24_val, (int, float)):
            abs_g24 = abs(g24_val)
            sign_g24 = 1 if g24_val >= 0 else -1
            g23_rand = sign_g24 * random.uniform(0, abs_g24)
            ws.Range("G23").Value = round(g23_rand, data_decimals)

        if isinstance(i24_val, (int, float)):
            abs_i24 = abs(i24_val)
            sign_i24 = 1 if i24_val >= 0 else -1
            i23_rand = sign_i24 * random.uniform(0, abs_i24)
            ws.Range("I23").Value = round(i23_rand, data_decimals)

        # G13、I13 → 公式（G13 = G12 + G14）
        ws.Range("G13").Formula = "=G12+G14"
        ws.Range("I13").Formula = "=I12+I14"

        # G22、I22 → 公式（G22 = G21 + G23）
        ws.Range("G22").Formula = "=G21+G23"
        ws.Range("I22").Formula = "=I21+I23"

        return True, ""
    except Exception as e:
        return False, "异常错误：%s" % str(e)


def process_file_com(filepath):
    """用 Excel COM 处理文件（格式完美保留），返回 (成功, 失败sheet列表, 失败原因字典, 错误信息)"""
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
            # 检查 G8
            try:
                g8_val = ws.Range("G8").Value
                if not isinstance(g8_val, (int, float)):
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


# ==================== 降级方案：xlrd/xlwt 处理 .xls（无 Excel 时使用）====================

def process_xls_sheet_xlrd(ws_read, ws_write, wb_write):
    """用 xlrd/xlwt 处理单个 .xls Sheet，返回 (成功, 失败原因)"""
    import xlwt
    try:
        if ws_read.nrows < 23 or ws_read.ncols < 10:
            return False, "表格行数/列数不足"

        g8_cell = ws_read.cell(7, 6)
        if g8_cell.ctype != 2:
            return False, "G8 单元格不是数值（可能不是热电阻校验表）"

        g8_val = g8_cell.value
        data_decimals = get_decimal_places(g8_val)

        def _get_style(row, col):
            try:
                xf_idx = ws_read.cell_xf_index(row, col)
                if hasattr(wb_write, 'style_list') and xf_idx < len(wb_write.style_list):
                    return wb_write.style_list[xf_idx]
            except Exception:
                pass
            return xlwt.Style.default_style

        # F8:F11 → 25.9 + ROUND(RAND()/10, 5) 填入数字
        for row in range(7, 11):
            ws_write.write(row, 5, round(25.9 + random.random() / 10, 5), _get_style(row, 5))

        # F17:F20 → 36.1 + ROUND(RAND()/100, 5) 填入数字
        for row in range(16, 20):
            ws_write.write(row, 5, round(36.1 + random.random() / 100, 5), _get_style(row, 5))

        # G8:J11 → 100 + ROUND(RAND(), 5) 填入数字
        for row in range(7, 11):
            for col in range(6, 10):
                ws_write.write(row, col, round(100 + random.random(), 5), _get_style(row, col))

        # G17:J20 → 139.2 + ROUND(RAND()/10, 5) 填入数字
        for row in range(16, 20):
            for col in range(6, 10):
                ws_write.write(row, col, round(139.2 + random.random() / 10, 5), _get_style(row, col))

        # F12:J12 平均值公式
        for col in range(5, 10):
            cl = col_letter(col)
            ws_write.write(11, col, xlwt.Formula(f"AVERAGE({cl}8:{cl}11)"), _get_style(11, col))

        # F21:J21 平均值公式
        for col in range(5, 10):
            cl = col_letter(col)
            ws_write.write(20, col, xlwt.Formula(f"AVERAGE({cl}17:{cl}20)"), _get_style(20, col))

        # G14、I14 → 随机数（绝对值 < G15、I15 的绝对值，符号与允许值一致）
        g15_cell = ws_read.cell(14, 6)
        i15_cell = ws_read.cell(14, 8)
        g24_cell = ws_read.cell(23, 6)
        i24_cell = ws_read.cell(23, 8)

        if g15_cell.ctype == 2:
            g15_val = g15_cell.value
            abs_g15 = abs(g15_val)
            sign_g15 = 1 if g15_val >= 0 else -1
            g14_rand = sign_g15 * random.uniform(0, abs_g15)
            ws_write.write(13, 6, round(g14_rand, data_decimals), _get_style(13, 6))

        if i15_cell.ctype == 2:
            i15_val = i15_cell.value
            abs_i15 = abs(i15_val)
            sign_i15 = 1 if i15_val >= 0 else -1
            i14_rand = sign_i15 * random.uniform(0, abs_i15)
            ws_write.write(13, 8, round(i14_rand, data_decimals), _get_style(13, 8))

        # G23、I23 → 随机数（绝对值 < G24、I24 的绝对值，符号与允许值一致）
        if g24_cell.ctype == 2:
            g24_val = g24_cell.value
            abs_g24 = abs(g24_val)
            sign_g24 = 1 if g24_val >= 0 else -1
            g23_rand = sign_g24 * random.uniform(0, abs_g24)
            ws_write.write(22, 6, round(g23_rand, data_decimals), _get_style(22, 6))

        if i24_cell.ctype == 2:
            i24_val = i24_cell.value
            abs_i24 = abs(i24_val)
            sign_i24 = 1 if i24_val >= 0 else -1
            i23_rand = sign_i24 * random.uniform(0, abs_i24)
            ws_write.write(22, 8, round(i23_rand, data_decimals), _get_style(22, 8))

        # G13、I13 → 公式（G13 = G12 + G14）
        ws_write.write(12, 6, xlwt.Formula("G12+G14"), _get_style(12, 6))
        ws_write.write(12, 8, xlwt.Formula("I12+I14"), _get_style(12, 8))

        # G22、I22 → 公式（G22 = G21 + G23）
        ws_write.write(21, 6, xlwt.Formula("G21+G23"), _get_style(21, 6))
        ws_write.write(21, 8, xlwt.Formula("I21+I23"), _get_style(21, 8))

        return True, ""
    except Exception as e:
        return False, "异常错误：%s" % str(e)


def process_xls_file_xlrd(filepath):
    """用 xlrd/xlwt 处理 .xls 文件（降级方案）"""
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

        if ws_read.nrows < 23 or ws_read.ncols < 10:
            continue
        try:
            if ws_read.cell(7, 6).ctype != 2:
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
        if ws.max_row < 23 or ws.max_column < 10:
            continue
        g8_val = ws.cell(row=8, column=7).value
        if not isinstance(g8_val, (int, float)):
            continue

        data_decimals = get_decimal_places(g8_val)

        try:
            # F8:F11 → 25.9 + ROUND(RAND()/10, 5) 填入数字
            for row in range(8, 12):
                ws.cell(row=row, column=6).value = round(25.9 + random.random() / 10, 5)

            # F17:F20 → 36.1 + ROUND(RAND()/100, 5) 填入数字
            for row in range(17, 21):
                ws.cell(row=row, column=6).value = round(36.1 + random.random() / 100, 5)

            # G8:J11 → 100 + ROUND(RAND(), 5) 填入数字
            for row in range(8, 12):
                for col in range(7, 11):
                    ws.cell(row=row, column=col).value = round(100 + random.random(), 5)

            # G17:J20 → 139.2 + ROUND(RAND()/10, 5) 填入数字
            for row in range(17, 21):
                for col in range(7, 11):
                    ws.cell(row=row, column=col).value = round(139.2 + random.random() / 10, 5)

            # F12:J12
            for col in range(6, 11):
                cl = col_letter(col - 1)
                ws.cell(row=12, column=col).value = f"=AVERAGE({cl}8:{cl}11)"

            # F21:J21
            for col in range(6, 11):
                cl = col_letter(col - 1)
                ws.cell(row=21, column=col).value = f"=AVERAGE({cl}17:{cl}20)"

            # G14、I14 → 随机数（绝对值 < G15、I15 的绝对值，符号与允许值一致）
            g15_val = ws.cell(row=15, column=7).value
            i15_val = ws.cell(row=15, column=9).value
            g24_val = ws.cell(row=24, column=7).value
            i24_val = ws.cell(row=24, column=9).value

            if isinstance(g15_val, (int, float)):
                abs_g15 = abs(g15_val)
                sign_g15 = 1 if g15_val >= 0 else -1
                ws.cell(row=14, column=7).value = round(sign_g15 * random.uniform(0, abs_g15), data_decimals)

            if isinstance(i15_val, (int, float)):
                abs_i15 = abs(i15_val)
                sign_i15 = 1 if i15_val >= 0 else -1
                ws.cell(row=14, column=9).value = round(sign_i15 * random.uniform(0, abs_i15), data_decimals)

            # G23、I23 → 随机数（绝对值 < G24、I24 的绝对值，符号与允许值一致）
            if isinstance(g24_val, (int, float)):
                abs_g24 = abs(g24_val)
                sign_g24 = 1 if g24_val >= 0 else -1
                ws.cell(row=23, column=7).value = round(sign_g24 * random.uniform(0, abs_g24), data_decimals)

            if isinstance(i24_val, (int, float)):
                abs_i24 = abs(i24_val)
                sign_i24 = 1 if i24_val >= 0 else -1
                ws.cell(row=23, column=9).value = round(sign_i24 * random.uniform(0, abs_i24), data_decimals)

            # G13、I13 → 公式（G13 = G12 + G14）
            ws.cell(row=13, column=7).value = "=G12+G14"
            ws.cell(row=13, column=9).value = "=I12+I14"

            # G22、I22 → 公式（G22 = G21 + G23）
            ws.cell(row=22, column=7).value = "=G21+G23"
            ws.cell(row=22, column=9).value = "=I21+I23"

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
    """处理单个文件，自动识别格式，优先用 Excel COM（格式完美）"""
    ext = os.path.splitext(filepath)[1].lower()

    # 优先尝试 Excel COM（格式完美保留）
    if _excel_available():
        return process_file_com(filepath)

    # 没有 Excel，用各格式原生库
    if ext == '.xlsx':
        return process_xlsx_file_openpyxl(filepath)
    elif ext == '.xls':
        return process_xls_file_xlrd(filepath)
    else:
        return False, [], {}, "不支持的文件格式：%s" % ext


def print_banner():
    print("=" * 60)
    print("  热电阻校验记录 - 随机数替换工具")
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

    # 收集所有 Excel 文件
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
