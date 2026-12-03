# -*- coding: utf-8 -*-
"""
弹簧管式压力（真空）表校验记录 - 随机数替换工具

功能：将文档中所有校验记录表的以下5列替换为随机数：
  - 标准示值（上行程、下行程）
  - 基本误差（上行程、下行程）
  - 回程误差

约束：
  - 基本误差在表格底部"基本误差允许值"范围内
  - 回程误差在表格底部"回程误差允许值"范围内
  - 标准示值 = 被检示值 + 基本误差
  - 回程误差 = |基本误差下行程 - 基本误差上行程|
  - 小数位数与原表一致，至少保留2位

使用方法：
  方式1：将 .docx 文件拖拽到本程序图标上
  方式2：命令行运行：压力表校验随机数.exe 文件路径.docx
  方式3：双击运行，按提示输入文件路径
"""

import sys
import os
import random
import re
import time

# 修复 Windows 控制台中文乱码问题
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except Exception:
        pass

try:
    from docx import Document
except ImportError:
    print("错误：缺少 python-docx 库，请先安装：pip install python-docx")
    input("\n按回车键退出...")
    sys.exit(1)


def parse_allowance(text):
    """从允许值文本中解析数值，如 '±0.096MPa' -> 0.096"""
    match = re.search(r'([+-]?\d+\.?\d*)', text)
    if match:
        return abs(float(match.group(1)))
    return None


def get_decimal_places(text):
    """获取数值字符串的小数位数"""
    text = text.strip()
    if '.' in text:
        return len(text.split('.')[1])
    return 0


def set_cell_text(cell, new_text):
    """设置单元格文本，保留第一个run的格式"""
    if not cell.paragraphs:
        cell.text = new_text
        return
    para = cell.paragraphs[0]
    if not para.runs:
        cell.text = new_text
        return
    para.runs[0].text = new_text
    # 删除第一个段落中的多余 run
    for run in para.runs[1:]:
        run._element.getparent().remove(run._element)
    # 删除多余的段落（只保留第一个）
    for extra_para in cell.paragraphs[1:]:
        extra_para._element.getparent().remove(extra_para._element)


def process_table(table):
    """
    处理单个表格，替换5列数据为随机数。
    返回 (成功, 失败原因)。
    """
    try:
        # ---------- 1. 定位关键行 ----------
        header_row_idx = None
        basic_err_row_idx = None
        return_err_row_idx = None

        for i, row in enumerate(table.rows):
            cell0_text = row.cells[0].text.strip()
            if '被检示值' in cell0_text and header_row_idx is None:
                header_row_idx = i
            elif cell0_text == '基本误差':
                basic_err_row_idx = i
            elif cell0_text == '回程误差':
                return_err_row_idx = i

        if header_row_idx is None:
            return False, "找不到'被检示值'表头行"
        if basic_err_row_idx is None:
            return False, "找不到'基本误差'行"
        if return_err_row_idx is None:
            return False, "找不到'回程误差'行"

        # ---------- 2. 动态定位各列位置 ----------
        header_row1 = table.rows[header_row_idx]       # 大类别行
        header_row2 = table.rows[header_row_idx + 1]   # 上/下行程行

        # 找"标准示值"大类下的上行程和下行程列
        std_val_cols = []
        for ci, cell in enumerate(header_row1.cells):
            if '标准示值' in cell.text.strip():
                std_val_cols.append(ci)

        col_std_up = col_std_down = None
        for ci in std_val_cols:
            sub_text = header_row2.cells[ci].text.strip()
            if '上行程' in sub_text and col_std_up is None:
                col_std_up = ci
            elif '下行程' in sub_text and col_std_down is None:
                col_std_down = ci

        # 找"基本误差"大类下的上行程和下行程列
        basic_err_cols = []
        for ci, cell in enumerate(header_row1.cells):
            t = cell.text.strip()
            if '基本误差' in t and '标准示值' not in t and '轻敲' not in t:
                basic_err_cols.append(ci)

        col_basic_up = col_basic_down = None
        for ci in basic_err_cols:
            sub_text = header_row2.cells[ci].text.strip()
            if '上行程' in sub_text and col_basic_up is None:
                col_basic_up = ci
            elif '下行程' in sub_text and col_basic_down is None:
                col_basic_down = ci

        # 找"回程误差"列
        col_return = None
        for ci, cell in enumerate(header_row1.cells):
            if '回程误差' in cell.text.strip():
                col_return = ci
                break

        if col_std_up is None:
            return False, "找不到'标准示值-上行程'列"
        if col_std_down is None:
            return False, "找不到'标准示值-下行程'列"
        if col_basic_up is None:
            return False, "找不到'基本误差-上行程'列"
        if col_basic_down is None:
            return False, "找不到'基本误差-下行程'列"
        if col_return is None:
            return False, "找不到'回程误差'列"

        # 计算各列的合并范围
        def get_merge_range(row, start_col):
            if start_col is None:
                return None, None
            val = row.cells[start_col].text.strip()
            end = start_col + 1
            while end < len(row.cells) and row.cells[end].text.strip() == val:
                end += 1
            return start_col, end

        std_up_s, std_up_e = get_merge_range(header_row2, col_std_up)
        std_down_s, std_down_e = get_merge_range(header_row2, col_std_down)
        basic_up_s, basic_up_e = get_merge_range(header_row2, col_basic_up)
        basic_down_s, basic_down_e = get_merge_range(header_row2, col_basic_down)
        return_s, return_e = get_merge_range(header_row1, col_return)

        # ---------- 3. 解析允许值 ----------
        # 基本误差允许值在基本误差行，"允许值"右边紧挨着的数值列
        basic_row_cells = [c.text.strip() for c in table.rows[basic_err_row_idx].cells]
        basic_allowance = None
        for ci, t in enumerate(basic_row_cells):
            m = re.search(r'[±]?\s*(\d+\.?\d*)\s*MPa', t)
            if m and ci >= 2:  # 跳过前两列的标签
                basic_allowance = float(m.group(1))
                break

        return_row_cells = [c.text.strip() for c in table.rows[return_err_row_idx].cells]
        return_allowance = None
        for ci, t in enumerate(return_row_cells):
            m = re.search(r'(\d+\.?\d*)\s*MPa', t)
            if m and ci >= 2:
                return_allowance = float(m.group(1))
                break

        if basic_allowance is None or basic_allowance <= 0:
            return False, "无法解析基本误差允许值"
        if return_allowance is None or return_allowance <= 0:
            return False, "无法解析回程误差允许值"

        # ---------- 4. 收集数据行 ----------
        data_start_row = header_row_idx + 2
        data_row_indices = []

        for i in range(data_start_row, len(table.rows)):
            cell0_text = table.rows[i].cells[0].text.strip()
            try:
                float(cell0_text)
                data_row_indices.append(i)
            except ValueError:
                if cell0_text != '':
                    break

        if not data_row_indices:
            return False, "没有找到数据行"

        # ---------- 5. 确定小数位数 ----------
        first_row = table.rows[data_row_indices[0]]
        std_up_text = first_row.cells[col_std_up].text.strip()
        decimal_places = max(2, get_decimal_places(std_up_text))
        fmt = "%%.%df" % decimal_places

        # 计算步长和最大步数
        step = 10 ** (-decimal_places)
        max_basic_steps = int(basic_allowance / step)
        max_return_steps = int(return_allowance / step)

        max_basic_steps = max(1, int(max_basic_steps * 0.9))
        max_return_steps = max(1, int(max_return_steps * 0.9))

        # ---------- 6. 逐行生成随机数并替换 ----------
        max_basic_value = 0.0
        max_return = 0.0

        for row_idx in data_row_indices:
            row = table.rows[row_idx]
            test_value = float(row.cells[0].text.strip())

            # 生成基本误差（上行程）
            basic_up_steps = random.randint(-max_basic_steps, max_basic_steps)
            basic_err_up = basic_up_steps * step

            # 生成基本误差（下行程）：满足回程误差约束
            min_down_steps = max(-max_basic_steps, basic_up_steps - max_return_steps)
            max_down_steps = min(max_basic_steps, basic_up_steps + max_return_steps)
            basic_down_steps = random.randint(min_down_steps, max_down_steps)
            basic_err_down = basic_down_steps * step

            # 回程误差
            return_err = abs(basic_err_down - basic_err_up)

            # 跟踪最大值
            if abs(basic_err_up) > abs(max_basic_value):
                max_basic_value = basic_err_up
            if abs(basic_err_down) > abs(max_basic_value):
                max_basic_value = basic_err_down
            if return_err > max_return:
                max_return = return_err

            # 计算标准示值
            std_up = round(test_value + basic_err_up, decimal_places)
            std_down = round(test_value + basic_err_down, decimal_places)

            # 格式化字符串
            std_up_str = fmt % std_up
            std_down_str = fmt % std_down
            basic_up_str = fmt % basic_err_up
            basic_down_str = fmt % basic_err_down
            return_err_str = fmt % return_err

            # 更新标准示值-上行程
            for col in range(std_up_s, std_up_e):
                set_cell_text(row.cells[col], std_up_str)

            # 更新标准示值-下行程
            for col in range(std_down_s, std_down_e):
                set_cell_text(row.cells[col], std_down_str)

            # 更新基本误差-上行程
            for col in range(basic_up_s, basic_up_e):
                set_cell_text(row.cells[col], basic_up_str)

            # 更新基本误差-下行程
            for col in range(basic_down_s, basic_down_e):
                set_cell_text(row.cells[col], basic_down_str)

            # 更新回程误差
            for col in range(return_s, return_e):
                set_cell_text(row.cells[col], return_err_str)

        # ---------- 7. 回填实际最大值 ----------
        # 基本误差实际最大值：在允许值右边的列（即允许值之后，非空的第一组数值列）
        basic_max_str = fmt % max_basic_value + "MPa"
        return_max_str = fmt % max_return + "MPa"

        # 找基本误差行的实际最大值列（允许值列之后的下一个数值区域）
        # 先找到允许值的结束列
        basic_allow_end = None
        for ci in range(2, len(basic_row_cells)):
            m = re.search(r'\d+\.?\d*\s*MPa', basic_row_cells[ci])
            if m:
                # 找到合并范围的结束
                end = ci + 1
                while end < len(basic_row_cells) and basic_row_cells[end] == basic_row_cells[ci]:
                    end += 1
                basic_allow_end = end
                break

        if basic_allow_end is not None and basic_allow_end < len(basic_row_cells):
            # 从允许值结束列开始往后找第一个数值列，那就是实际最大值
            for ci in range(basic_allow_end, len(basic_row_cells)):
                m = re.search(r'\d+\.?\d*\s*MPa', basic_row_cells[ci])
                if m:
                    # 找到实际最大值的合并范围
                    end = ci + 1
                    while end < len(basic_row_cells) and basic_row_cells[end] == basic_row_cells[ci]:
                        end += 1
                    for col in range(ci, end):
                        set_cell_text(table.rows[basic_err_row_idx].cells[col], basic_max_str)
                    break

        # 回程误差行的实际最大值
        return_allow_end = None
        for ci in range(2, len(return_row_cells)):
            m = re.search(r'\d+\.?\d*\s*MPa', return_row_cells[ci])
            if m:
                end = ci + 1
                while end < len(return_row_cells) and return_row_cells[end] == return_row_cells[ci]:
                    end += 1
                return_allow_end = end
                break

        if return_allow_end is not None and return_allow_end < len(return_row_cells):
            for ci in range(return_allow_end, len(return_row_cells)):
                m = re.search(r'\d+\.?\d*\s*MPa', return_row_cells[ci])
                if m:
                    end = ci + 1
                    while end < len(return_row_cells) and return_row_cells[end] == return_row_cells[ci]:
                        end += 1
                    for col in range(ci, end):
                        set_cell_text(table.rows[return_err_row_idx].cells[col], return_max_str)
                    break

        return True, ""

    except Exception as e:
        import traceback
        return False, "异常错误：%s" % str(e)


def doc_to_docx(doc_path):
    """用 Word COM 将 .doc 转为 .docx，返回生成的 .docx 路径。失败返回 None。"""
    try:
        import win32com.client as win32
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone

        docx_path = os.path.splitext(doc_path)[0] + "_temp_convert.docx"
        # 如果临时文件已存在，先删
        if os.path.exists(docx_path):
            os.remove(docx_path)

        doc = word.Documents.Open(os.path.abspath(doc_path))
        # wdFormatXMLDocument = 12 (.docx)
        doc.SaveAs(os.path.abspath(docx_path), FileFormat=12)
        doc.Close(False)
        word.Quit()
        return docx_path
    except Exception:
        try:
            word.Quit()
        except Exception:
            pass
        return None


def docx_to_doc(docx_path, doc_path):
    """用 Word COM 将 .docx 另存为 .doc，返回是否成功。"""
    try:
        import win32com.client as win32
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(os.path.abspath(docx_path))
        # wdFormatDocument = 0 (.doc)
        doc.SaveAs(os.path.abspath(doc_path), FileFormat=0)
        doc.Close(False)
        word.Quit()
        return True
    except Exception:
        try:
            word.Quit()
        except Exception:
            pass
        return False


def process_docx_file(filepath):
    """处理 .docx 文件，返回 (成功, 失败页码列表, 失败原因字典, 总体错误信息)"""
    try:
        doc = Document(filepath)
    except Exception as e:
        return False, [], {}, "无法打开文件：%s" % e

    failed_pages = []
    fail_reasons = {}  # {页码: 原因}

    for i, table in enumerate(doc.tables):
        success, reason = process_table(table)
        if not success:
            failed_pages.append(i + 1)
            fail_reasons[i + 1] = reason

    if not failed_pages:
        try:
            doc.save(filepath)
            return True, [], {}, ""
        except Exception as e:
            return False, [], {}, "保存文件失败：%s" % e
    else:
        return False, failed_pages, fail_reasons, ""


def process_file(filepath):
    """处理单个文件，自动识别 .doc / .docx 格式"""
    ext = os.path.splitext(filepath)[1].lower()

    if ext == '.doc':
        # .doc 文件：先转 .docx，处理，再转回来
        docx_path = doc_to_docx(filepath)
        if not docx_path:
            return False, [], {}, "无法将 .doc 转换为 .docx（请确认已安装 Microsoft Word）"
        try:
            success, failed_pages, fail_reasons, error_msg = process_docx_file(docx_path)
            if not success:
                # 失败了也要清理临时文件
                try:
                    os.remove(docx_path)
                except Exception:
                    pass
                return success, failed_pages, fail_reasons, error_msg

            # 处理成功，把 .docx 转回 .doc
            ok = docx_to_doc(docx_path, filepath)
            try:
                os.remove(docx_path)
            except Exception:
                pass
            if not ok:
                return False, [], {}, ".docx 转回 .doc 失败"
            return True, [], {}, ""
        except Exception as e:
            try:
                if os.path.exists(docx_path):
                    os.remove(docx_path)
            except Exception:
                pass
            return False, [], {}, "处理 .doc 文件时异常：%s" % str(e)
    elif ext == '.docx':
        return process_docx_file(filepath)
    else:
        return False, [], {}, "不支持的文件格式：%s" % ext


def print_banner():
    print("=" * 60)
    print("  弹簧管式压力表校验记录 - 随机数替换工具")
    print("  支持 .doc 和 .docx 格式")
    print("=" * 60)
    print()


def main():
    print_banner()

    # 获取文件列表
    files = []
    if len(sys.argv) > 1:
        # 命令行参数或拖拽文件
        files = sys.argv[1:]
    else:
        # 交互模式
        print("请输入要处理的 Word 文件路径（支持 .doc / .docx，多个用空格分隔）：")
        print("（也可以直接把文件拖拽到本窗口后按回车）")
        print()
        user_input = input("文件路径: ").strip()
        if not user_input:
            print("\n未输入文件路径，程序退出。")
            input("\n按回车键退出...")
            return
        # 简单分割（处理带引号的路径）
        import shlex
        try:
            files = shlex.split(user_input, posix=False)
        except Exception:
            files = user_input.split()

    # 过滤出 doc / docx 文件
    word_files = [f for f in files if f.lower().endswith(('.doc', '.docx')) and not os.path.basename(f).startswith('~$')]

    if not word_files:
        print("\n错误：未找到有效的 .doc / .docx 文件。")
        print("请确保文件扩展名为 .doc 或 .docx，且不是临时文件。")
        input("\n按回车键退出...")
        return

    print("共找到 %d 个文件待处理。\n" % len(word_files))

    all_success = True
    results = []

    for idx, filepath in enumerate(word_files, 1):
        filename = os.path.basename(filepath)
        print("[%d/%d] 正在处理: %s" % (idx, len(word_files), filename))

        if not os.path.isfile(filepath):
            msg = "文件不存在"
            print("  ✗ %s" % msg)
            results.append((filename, False, msg, {}))
            all_success = False
            continue

        success, failed_pages, fail_reasons, error_msg = process_file(filepath)

        if success:
            print("  [OK] 成功（全部表格处理完成）")
            results.append((filename, True, "", {}))
        elif error_msg:
            print("  [失败] %s" % error_msg)
            results.append((filename, False, error_msg, {}))
            all_success = False
        else:
            pages_str = ", ".join(map(str, failed_pages))
            print("  [失败] 第 %s 页表格处理失败" % pages_str)
            for p in failed_pages:
                reason = fail_reasons.get(p, "未知原因")
                print("    - 第%d页: %s" % (p, reason))
            results.append((filename, False, "第%s页失败" % pages_str, fail_reasons))
            all_success = False

    print()
    print("-" * 60)
    print("处理完成！")
    print()

    # 汇总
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
                for p, reason in fail_reasons.items():
                    print("      · 第%d页: %s" % (p, reason))

    print()
    try:
        input("按回车键退出...")
    except (EOFError, KeyboardInterrupt):
        pass


if __name__ == '__main__':
    main()
