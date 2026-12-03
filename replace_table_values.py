# -*- coding: utf-8 -*-
"""
弹簧管式压力（真空）表校验记录 - 随机数替换工具
功能：将表格中"标准示值"上下行程、"基本误差"上下行程、"回程误差"共5列替换为随机数
约束：
  - 基本误差在允许值范围内
  - 回程误差在允许值范围内
  - 标准示值 = 被检示值 + 基本误差
  - 小数位数与原表一致，至少2位
用法：python replace_table_values.py <docx文件路径>
"""

import sys
import random
import re
from docx import Document


def parse_allowance(text):
    """从允许值文本中解析数值，如 '±0.096MPa' -> 0.096, '0.064MPa' -> 0.064"""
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
    """
    设置单元格文本，尽量保留原有格式。
    找到第一个 run 并修改其文本，其余 run 删除。
    """
    if not cell.paragraphs:
        cell.text = new_text
        return
    
    para = cell.paragraphs[0]
    if not para.runs:
        cell.text = new_text
        return
    
    # 修改第一个 run 的文本
    para.runs[0].text = new_text
    # 删除多余的 run
    for run in para.runs[1:]:
        run._element.getparent().remove(run._element)


def process_table(table):
    """
    处理单个表格，替换5列数据为随机数。
    返回 True 表示成功，False 表示失败。
    """
    try:
        # ---------- 1. 定位关键行 ----------
        header_row_idx = None       # "被检示值"所在行
        basic_err_row_idx = None    # "基本误差"检定项目行
        return_err_row_idx = None   # "回程误差"检定项目行

        for i, row in enumerate(table.rows):
            cell0_text = row.cells[0].text.strip()
            if '被检示值' in cell0_text and header_row_idx is None:
                header_row_idx = i
            elif cell0_text == '基本误差':
                basic_err_row_idx = i
            elif cell0_text == '回程误差':
                return_err_row_idx = i

        if header_row_idx is None or basic_err_row_idx is None or return_err_row_idx is None:
            return False

        # ---------- 2. 解析允许值 ----------
        # 允许值在第3列（index 3）
        basic_allowance = parse_allowance(table.rows[basic_err_row_idx].cells[3].text)
        return_allowance = parse_allowance(table.rows[return_err_row_idx].cells[3].text)

        if basic_allowance is None or return_allowance is None or basic_allowance <= 0:
            return False

        # ---------- 3. 收集数据行 ----------
        # 数据行从 header_row_idx + 2 开始（跳过子表头"上行程/下行程"行）
        data_start_row = header_row_idx + 2
        data_row_indices = []

        for i in range(data_start_row, len(table.rows)):
            cell0_text = table.rows[i].cells[0].text.strip()
            try:
                float(cell0_text)
                data_row_indices.append(i)
            except ValueError:
                # 非数值：空行继续，其他内容停止（到达表格底部区域）
                if cell0_text != '':
                    break

        if not data_row_indices:
            return False

        # ---------- 4. 确定小数位数 ----------
        first_row = table.rows[data_row_indices[0]]
        std_up_text = first_row.cells[1].text.strip()
        decimal_places = max(2, get_decimal_places(std_up_text))

        # ---------- 5. 逐行生成随机数并替换 ----------
        fmt = "%%.%df" % decimal_places  # 如 "%.2f"

        for row_idx in data_row_indices:
            row = table.rows[row_idx]

            # 读取被检示值
            test_value = float(row.cells[0].text.strip())

            # 生成基本误差（上行程）：在 ±basic_allowance 范围内
            # 取 95% 范围避免四舍五入后越界
            basic_err_up = random.uniform(-basic_allowance * 0.9, basic_allowance * 0.9)

            # 生成基本误差（下行程）：满足回程误差约束
            # |basic_err_down - basic_err_up| <= return_allowance
            # 且 basic_err_down 在 ±basic_allowance 范围内
            min_down = max(-basic_allowance * 0.9, basic_err_up - return_allowance * 0.9)
            max_down = min(basic_allowance * 0.9, basic_err_up + return_allowance * 0.9)

            if min_down > max_down:
                # 理论上不应该发生，保底处理
                basic_err_down = basic_err_up
            else:
                basic_err_down = random.uniform(min_down, max_down)

            # 四舍五入
            basic_err_up = round(basic_err_up, decimal_places)
            basic_err_down = round(basic_err_down, decimal_places)
            return_err = round(abs(basic_err_down - basic_err_up), decimal_places)

            # 越界校验与修正
            if abs(basic_err_up) > basic_allowance:
                basic_err_up = round(basic_allowance if basic_err_up > 0 else -basic_allowance, decimal_places)
            if abs(basic_err_down) > basic_allowance:
                basic_err_down = round(basic_allowance if basic_err_down > 0 else -basic_allowance, decimal_places)
            if return_err > return_allowance:
                # 调整下行程使回程误差刚好等于允许值
                if basic_err_down > basic_err_up:
                    basic_err_down = round(basic_err_up + return_allowance, decimal_places)
                else:
                    basic_err_down = round(basic_err_up - return_allowance, decimal_places)
                return_err = round(abs(basic_err_down - basic_err_up), decimal_places)

            # 计算标准示值
            std_up = round(test_value + basic_err_up, decimal_places)
            std_down = round(test_value + basic_err_down, decimal_places)

            # 格式化字符串
            std_up_str = fmt % std_up
            std_down_str = fmt % std_down
            basic_up_str = fmt % basic_err_up
            basic_down_str = fmt % basic_err_down
            return_err_str = fmt % return_err

            # 更新5个目标列（每组合并单元格的首列）
            set_cell_text(row.cells[1], std_up_str)     # 标准示值-上行程
            set_cell_text(row.cells[4], std_down_str)   # 标准示值-下行程
            set_cell_text(row.cells[10], basic_up_str)  # 基本误差-上行程
            set_cell_text(row.cells[13], basic_down_str) # 基本误差-下行程
            set_cell_text(row.cells[16], return_err_str) # 回程误差

        return True

    except Exception as e:
        print("异常: %s" % e)
        return False


def main():
    if len(sys.argv) < 2:
        print("用法: python replace_table_values.py <docx文件路径>")
        return

    filepath = sys.argv[1]

    try:
        doc = Document(filepath)
    except Exception as e:
        print("失败：无法打开文件 - %s" % e)
        return

    failed_pages = []

    for i, table in enumerate(doc.tables):
        if not process_table(table):
            failed_pages.append(i + 1)  # 页码从1开始

    if not failed_pages:
        doc.save(filepath)
        print("成功")
    else:
        print("失败：第%s页表格处理失败" % ", ".join(map(str, failed_pages)))


if __name__ == '__main__':
    main()
