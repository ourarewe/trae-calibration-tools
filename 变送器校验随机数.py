# -*- coding: utf-8 -*-
"""
流量变送器校验记录 - 随机数替换工具

功能：将文档中所有变送器校验记录表的以下2列替换为随机数：
  - 实际输出值（上行程）
  - 实际输出值（下行程）

约束：
  - 实际输出值 = 输出理论值 + 基本误差
  - 基本误差在"允许基本误差值"范围内
  - 基本误差实际最大值（绝对值最大，保留符号）回填到表格底部
  - 小数位数与原表一致，至少保留3位

使用方法：
  方式1：将 .docx 文件拖拽到本程序图标上
  方式2：命令行运行：变送器校验随机数.exe 文件路径.docx
  方式3：双击运行，按提示输入文件路径
"""

import sys
import os
import random
import re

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
    try:
        input("\n按回车键退出...")
    except (EOFError, KeyboardInterrupt):
        pass
    sys.exit(1)


def parse_allowance(text):
    """从允许值文本中解析数值，如 '±0.08mA' -> 0.08"""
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
    """设置单元格文本，保留第一个run的格式，清除多余段落"""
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
    处理单个变送器校验表格，替换数据为随机数并回填实际最大值。
    返回 (成功, 失败原因)。
    """
    try:
        # ---------- 1. 定位关键行 ----------
        header_row_idx = None       # "压力检测点"表头所在行
        allow_err_row_idx = None    # "检定项目"行（含允许基本误差值）

        for i, row in enumerate(table.rows):
            cell0_text = row.cells[0].text.strip()
            cell3_text = row.cells[3].text.strip() if len(row.cells) > 3 else ''

            if '压力检测点' in cell0_text and header_row_idx is None:
                header_row_idx = i
            elif '检 定 项 目' in cell0_text or '检定项目' in cell0_text:
                allow_err_row_idx = i
            elif '允许基本误差值' in cell3_text and allow_err_row_idx is None:
                allow_err_row_idx = i

        if header_row_idx is None:
            return False, "找不到'压力检测点'表头行"
        if allow_err_row_idx is None:
            return False, "找不到'检定项目/允许基本误差值'行"

        # ---------- 2. 解析允许基本误差值和允许回程误差值 ----------
        allow_row_text = ''.join(c.text for c in table.rows[allow_err_row_idx].cells)
        basic_allowance = parse_allowance(allow_row_text)
        
        # 解析允许回程误差值
        backhaul_allowance = None
        m_back = re.search(r'允许回程误差值[：:]\s*(\d+\.?\d*)', allow_row_text)
        if m_back:
            backhaul_allowance = float(m_back.group(1))

        if basic_allowance is None or basic_allowance <= 0:
            return False, "无法解析基本误差允许值"
        if backhaul_allowance is None or backhaul_allowance <= 0:
            # 如果找不到回程误差允许值，用基本误差允许值代替
            backhaul_allowance = basic_allowance

        # ---------- 3. 动态定位各列位置 ----------
        # 表头占2行：第1行是大类（实际输出值、基本误差等），第2行是子项（上行程、下行程）
        header_row1 = table.rows[header_row_idx]       # 大类别行
        header_row2 = table.rows[header_row_idx + 1]   # 上/下行程行
        
        # 找"输出理论值"列（取第一个出现的列）
        col_theory = None
        for ci, cell in enumerate(header_row1.cells):
            if '输出理论值' in cell.text.strip():
                col_theory = ci
                break
        
        # 找"实际输出值"大类下的上行程和下行程列
        # 先找出所有"实际输出值"合并单元格的列范围
        actual_val_cols = []
        for ci, cell in enumerate(header_row1.cells):
            if '实际输出值' in cell.text.strip():
                actual_val_cols.append(ci)
        
        # 在这些列中，根据第2行的"上行程"/"下行程"区分
        col_actual_up = None  # 上行程第一列
        col_actual_down = None  # 下行程第一列
        for ci in actual_val_cols:
            sub_text = header_row2.cells[ci].text.strip()
            if '上行程' in sub_text and col_actual_up is None:
                col_actual_up = ci
            elif '下行程' in sub_text and col_actual_down is None:
                col_actual_down = ci
        
        # 找"基本误差"大类下的上行程和下行程列
        basic_err_cols = []
        for ci, cell in enumerate(header_row1.cells):
            if '基本误差' in cell.text.strip() and '实际输出值' not in cell.text.strip():
                basic_err_cols.append(ci)
        
        col_basic_up = None
        col_basic_down = None
        for ci in basic_err_cols:
            sub_text = header_row2.cells[ci].text.strip()
            if '上行程' in sub_text and col_basic_up is None:
                col_basic_up = ci
            elif '下行程' in sub_text and col_basic_down is None:
                col_basic_down = ci
        
        # 找"回程误差"列（回程误差没有上/下行程，就是单独一列）
        col_backhaul = None
        for ci, cell in enumerate(header_row1.cells):
            if '回程误差' in cell.text.strip():
                col_backhaul = ci
                break
        
        # 计算每列的合并范围（找到该列开始，到下一个不同值的列之前）
        def get_merge_range(row, start_col):
            """获取从 start_col 开始的合并单元格范围 [start, end)"""
            if start_col is None:
                return None, None
            val = row.cells[start_col].text.strip()
            end = start_col + 1
            while end < len(row.cells) and row.cells[end].text.strip() == val:
                end += 1
            return start_col, end
        
        # 各列的合并范围 (start, end) — end 不包含
        actual_up_start, actual_up_end = get_merge_range(header_row2, col_actual_up)
        actual_down_start, actual_down_end = get_merge_range(header_row2, col_actual_down)
        basic_up_start, basic_up_end = get_merge_range(header_row2, col_basic_up)
        basic_down_start, basic_down_end = get_merge_range(header_row2, col_basic_down)
        # 回程误差在大类别行找合并范围
        backhaul_start, backhaul_end = get_merge_range(header_row1, col_backhaul)

        if col_theory is None:
            return False, "找不到'输出理论值'列"
        if col_actual_up is None:
            return False, "找不到'实际输出值-上行程'列"
        if col_backhaul is None:
            return False, "找不到'回程误差'列"

        # ---------- 4. 收集数据行 ----------
        # 数据从 header_row_idx + 2 开始
        data_start_row = header_row_idx + 2
        data_row_indices = []

        for i in range(data_start_row, len(table.rows)):
            cell0_text = table.rows[i].cells[0].text.strip()
            try:
                float(cell0_text)
                data_row_indices.append(i)
            except ValueError:
                if cell0_text != '':
                    # 遇到非数据行则停止
                    break

        if not data_row_indices:
            return False, "没有找到数据行"

        # ---------- 5. 确定小数位数 ----------
        first_row = table.rows[data_row_indices[0]]
        actual_up_text = first_row.cells[col_actual_up].text.strip()
        decimal_places = max(3, get_decimal_places(actual_up_text))
        fmt = "%%.%df" % decimal_places

        # 计算步长和最大步数（确保四舍五入后不越界）
        step = 10 ** (-decimal_places)
        max_basic_steps = int(basic_allowance / step)  # 向下取整
        max_backhaul_steps = int(backhaul_allowance / step)  # 回程误差最大步数

        # 为安全起见，取 90% 的范围（避免边界值）
        max_basic_steps = max(1, int(max_basic_steps * 0.9))
        max_backhaul_steps = max(1, int(max_backhaul_steps * 0.9))

        # ---------- 6. 逐行生成随机数并替换 ----------
        max_basic_value = 0.0  # 基本误差绝对值最大值（保留符号）
        max_backhaul_value = 0.0  # 回程误差最大值

        for row_idx in data_row_indices:
            row = table.rows[row_idx]
            # 输出理论值
            theory_value = float(row.cells[col_theory].text.strip())

            # 生成基本误差（上行程）
            basic_up_steps = random.randint(-max_basic_steps, max_basic_steps)
            basic_err_up = basic_up_steps * step

            # 生成基本误差（下行程）— 同时满足基本误差范围和回程误差范围
            # 下行程范围：max(-max_basic_steps, basic_up_steps - max_backhaul_steps) ~ min(max_basic_steps, basic_up_steps + max_backhaul_steps)
            down_low = max(-max_basic_steps, basic_up_steps - max_backhaul_steps)
            down_high = min(max_basic_steps, basic_up_steps + max_backhaul_steps)
            if down_low > down_high:
                down_low = down_high = basic_up_steps
            basic_down_steps = random.randint(down_low, down_high)
            basic_err_down = basic_down_steps * step

            # 跟踪最大值（绝对值最大的，保留符号）
            if abs(basic_err_up) > abs(max_basic_value):
                max_basic_value = basic_err_up
            if abs(basic_err_down) > abs(max_basic_value):
                max_basic_value = basic_err_down

            # 计算实际输出值
            actual_up = round(theory_value + basic_err_up, decimal_places)
            actual_down = round(theory_value + basic_err_down, decimal_places)

            # 计算基本误差和回程误差
            basic_err_up_val = round(basic_err_up, decimal_places)
            basic_err_down_val = round(basic_err_down, decimal_places)
            backhaul_err = round(abs(basic_err_down_val - basic_err_up_val), decimal_places)

            # 跟踪回程误差最大值
            if backhaul_err > max_backhaul_value:
                max_backhaul_value = backhaul_err

            # 格式化字符串
            actual_up_str = fmt % actual_up
            actual_down_str = fmt % actual_down
            basic_up_str = fmt % basic_err_up_val
            basic_down_str = fmt % basic_err_down_val
            backhaul_str = fmt % backhaul_err

            # 更新实际输出值-上行程（合并单元格）
            for col in range(actual_up_start, actual_up_end):
                set_cell_text(row.cells[col], actual_up_str)

            # 更新实际输出值-下行程（合并单元格）
            for col in range(actual_down_start, actual_down_end):
                set_cell_text(row.cells[col], actual_down_str)

            # 更新基本误差-上行程（合并单元格）
            for col in range(basic_up_start, basic_up_end):
                set_cell_text(row.cells[col], basic_up_str)

            # 更新基本误差-下行程（合并单元格）
            for col in range(basic_down_start, basic_down_end):
                set_cell_text(row.cells[col], basic_down_str)

            # 更新回程误差（合并单元格）
            for col in range(backhaul_start, backhaul_end):
                set_cell_text(row.cells[col], backhaul_str)

        # ---------- 7. 回填基本误差和回程误差实际最大值 ----------
        # 在"检定项目"行里动态定位：
        # - 基本误差实际最大值：在"允许基本误差值"右边的"实际最大值"
        # - 回程误差实际最大值：在"允许回程误差值"右边的"实际最大值"
        allow_row = table.rows[allow_err_row_idx]
        allow_row_cells = [c.text.strip() for c in allow_row.cells]

        # 找基本误差实际最大值的列范围
        basic_max_start = basic_max_end = None
        for ci, t in enumerate(allow_row_cells):
            if '实际最大值' in t:
                # 检查左边是否有"允许基本误差值"
                for left_ci in range(ci-1, -1, -1):
                    if '允许基本误差值' in allow_row_cells[left_ci]:
                        basic_max_start = ci
                        # 找到结束列
                        basic_max_end = ci + 1
                        while basic_max_end < len(allow_row_cells) and '实际最大值' in allow_row_cells[basic_max_end]:
                            basic_max_end += 1
                        break
                if basic_max_start is not None:
                    break

        # 找回程误差实际最大值的列范围
        backhaul_max_start = backhaul_max_end = None
        for ci, t in enumerate(allow_row_cells):
            if '实际最大值' in t:
                # 检查左边是否有"允许回程误差值"
                for left_ci in range(ci-1, -1, -1):
                    if '允许回程误差值' in allow_row_cells[left_ci]:
                        backhaul_max_start = ci
                        backhaul_max_end = ci + 1
                        while backhaul_max_end < len(allow_row_cells) and '实际最大值' in allow_row_cells[backhaul_max_end]:
                            backhaul_max_end += 1
                        break
                if backhaul_max_start is not None:
                    break

        # 回填基本误差实际最大值
        actual_max_str = "实际最大值：" + fmt % max_basic_value + "mA"
        if basic_max_start is not None:
            for col in range(basic_max_start, basic_max_end):
                set_cell_text(allow_row.cells[col], actual_max_str)

        # 回填回程误差实际最大值
        backhaul_max_str = "实际最大值：" + fmt % max_backhaul_value + "mA"
        if backhaul_max_start is not None:
            for col in range(backhaul_max_start, backhaul_max_end):
                set_cell_text(allow_row.cells[col], backhaul_max_str)

        return True, ""

    except Exception as e:
        return False, "异常错误：%s" % str(e)


def doc_to_docx(doc_path):
    """用 Word COM 将 .doc 转为 .docx，返回生成的 .docx 路径。失败返回 None。"""
    try:
        import win32com.client as win32
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        docx_path = os.path.splitext(doc_path)[0] + "_temp_convert.docx"
        if os.path.exists(docx_path):
            os.remove(docx_path)

        doc = word.Documents.Open(os.path.abspath(doc_path))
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
    """处理 .docx 文件，返回 (成功, 失败页码列表, 失败原因字典, 错误信息)"""
    try:
        doc = Document(filepath)
    except Exception as e:
        return False, [], {}, "无法打开文件：%s" % e

    failed_pages = []
    fail_reasons = {}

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
        docx_path = doc_to_docx(filepath)
        if not docx_path:
            return False, [], {}, "无法将 .doc 转换为 .docx（请确认已安装 Microsoft Word）"
        try:
            success, failed_pages, fail_reasons, error_msg = process_docx_file(docx_path)
            if not success:
                try:
                    os.remove(docx_path)
                except Exception:
                    pass
                return success, failed_pages, fail_reasons, error_msg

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
    print("  流量变送器校验记录 - 随机数替换工具")
    print("  支持 .doc 和 .docx 格式")
    print("=" * 60)
    print()


def main():
    print_banner()

    # 获取文件列表
    files = []
    if len(sys.argv) > 1:
        files = sys.argv[1:]
    else:
        print("请输入要处理的 Word 文件路径（支持 .doc / .docx，多个用空格分隔）：")
        print("（也可以直接把文件拖拽到本窗口后按回车）")
        print()
        user_input = input("文件路径: ").strip()
        if not user_input:
            print("\n未输入文件路径，程序退出。")
            try:
                input("\n按回车键退出...")
            except (EOFError, KeyboardInterrupt):
                pass
            return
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
        try:
            input("\n按回车键退出...")
        except (EOFError, KeyboardInterrupt):
            pass
        return

    print("共找到 %d 个文件待处理。\n" % len(word_files))

    all_success = True
    results = []

    for idx, filepath in enumerate(word_files, 1):
        filename = os.path.basename(filepath)
        print("[%d/%d] 正在处理: %s" % (idx, len(word_files), filename))

        if not os.path.isfile(filepath):
            msg = "文件不存在"
            print("  [失败] %s" % msg)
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
