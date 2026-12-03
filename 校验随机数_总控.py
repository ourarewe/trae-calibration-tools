# -*- coding: utf-8 -*-
"""
校验表随机数总控脚本
自动识别文件类型（压力/变送器/热电阻/热电偶），调用对应脚本处理。
支持拖拽文件或文件夹。
"""

import os
import sys
import time
import tempfile

# 确保同目录下的脚本可以导入
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import 压力表校验随机数 as pressure_mod
import 变送器校验随机数 as transmitter_mod
import 热电阻校验随机数 as rtd_mod
import 热电偶校验随机数 as tc_mod


# 文件类型定义
FILE_TYPES = {
    'pressure':    {'name': '压力表',    'ext': ['.doc', '.docx']},
    'transmitter': {'name': '变送器',    'ext': ['.doc', '.docx']},
    'rtd':         {'name': '热电阻',    'ext': ['.xls', '.xlsx']},
    'tc':          {'name': '热电偶',    'ext': ['.xls', '.xlsx']},
}

# 对应处理函数
PROCESSORS = {
    'pressure':    pressure_mod.process_file,
    'transmitter': transmitter_mod.process_file,
    'rtd':         rtd_mod.process_file,
    'tc':          tc_mod.process_file,
}

# Word 表格类型特征关键词
WORD_TYPE_MARKS = {
    'pressure': [
        '被检示值', '标准示值', '弹簧管', '真空表',
    ],
    'transmitter': [
        '输出理论值', '实际输出值', '变送器', '流量变送',
    ],
}

# Excel 表格类型特征关键词
# 热电阻独有特征词
EXCEL_TYPE_MARKS = {
    'rtd': [
        '热电阻', '被检热电阻', '标准铂热电阻',
        '标准Rtp', '电测设备', '标准（Ω）',
        '实际值（Ω）', '与检定点之差（Ω）', '允许误差（℃）',
    ],
    'tc': [
        '热电偶', '被检热电偶', '标准热电偶',
        '参考端温度', '标准 e 证', '标准e证',
        '检 定 点', '与检定点之差', '误差允许值',
    ],
}


# 格式不匹配的错误关键词（出现这些说明文件格式不对，应跳过而非报错）
FORMAT_MISMATCH_KEYWORDS = [
    '找不到',
    '不是数值',
    '可能不是',
    '行数/列数不足',
    '表格行数',
    '没有找到数据行',
    '不在预期位置',
    '无法解析基本误差',
    '无法解析回程误差',
    '不支持的文件格式',
]


def is_format_mismatch(error_msg, fail_reasons):
    """判断失败是否为格式不匹配（应跳过）"""
    if error_msg:
        for kw in FORMAT_MISMATCH_KEYWORDS:
            if kw in error_msg:
                return True
    # 检查失败原因
    for reason in fail_reasons.values():
        if isinstance(reason, str):
            for kw in FORMAT_MISMATCH_KEYWORDS:
                if kw in reason:
                    return True
    return False


def _detect_word_type(filepath):
    """探测 Word 文件类型，返回 'pressure' / 'transmitter' / None"""
    ext = os.path.splitext(filepath)[1].lower()
    docx_path = filepath

    # .doc 需要先转成 .docx 才能用 python-docx 读取
    if ext == '.doc':
        try:
            import win32com.client as win32
            word = win32.gencache.EnsureDispatch('Word.Application')
            word.Visible = False
            word.DisplayAlerts = 0
            tmp_dir = tempfile.gettempdir()
            tmp_name = os.path.splitext(os.path.basename(filepath))[0] + '_tmp.docx'
            docx_path = os.path.join(tmp_dir, tmp_name)
            doc = word.Documents.Open(filepath)
            doc.SaveAs2(docx_path, FileFormat=16)  # 16 = wdFormatXMLDocument
            doc.Close()
            word.Quit()
        except Exception:
            # 转换失败，无法探测
            return None

    try:
        from docx import Document
        doc = Document(docx_path)
    except Exception:
        return None
    finally:
        # 清理临时文件
        if ext == '.doc' and docx_path != filepath and os.path.exists(docx_path):
            try:
                os.remove(docx_path)
            except Exception:
                pass

    # 收集所有表格的文字内容（前几个表格即可）
    all_text = []
    for ti, table in enumerate(doc.tables[:5]):  # 只看前5个表
        for ri, row in enumerate(table.rows[:10]):  # 只看前10行
            for cell in row.cells[:15]:  # 只看前15列
                txt = cell.text.strip()
                if txt:
                    all_text.append(txt)

    text_joined = ' '.join(all_text)

    # 按特征关键词计分
    scores = {}
    for type_key, marks in WORD_TYPE_MARKS.items():
        score = 0
        for mark in marks:
            if mark in text_joined:
                score += 1
        scores[type_key] = score

    # 返回得分最高的类型
    best_type = max(scores, key=scores.get)
    if scores[best_type] > 0:
        return best_type
    return None


def _detect_excel_type(filepath):
    """探测 Excel 文件类型，返回 'rtd' / 'tc' / None"""
    ext = os.path.splitext(filepath)[1].lower()

    # 收集所有文字内容
    all_text = []

    try:
        if ext == '.xlsx':
            from openpyxl import load_workbook
            wb = load_workbook(filepath, read_only=True, data_only=True)
            ws = wb.worksheets[0]
            # 读取前30行，前15列
            for ri, row in enumerate(ws.iter_rows(min_row=1, max_row=30, max_col=15)):
                for cell in row:
                    v = cell.value
                    if v is not None:
                        all_text.append(str(v))
            wb.close()
        else:  # .xls
            import xlrd
            wb = xlrd.open_workbook(filepath)
            ws = wb.sheet_by_index(0)
            max_row = min(30, ws.nrows)
            max_col = min(15, ws.ncols)
            for ri in range(max_row):
                for ci in range(max_col):
                    v = ws.cell_value(ri, ci)
                    if v != '' and v is not None:
                        all_text.append(str(v))
    except Exception:
        return None

    text_joined = ' '.join(all_text)

    # 按特征关键词计分
    scores = {}
    for type_key, marks in EXCEL_TYPE_MARKS.items():
        score = 0
        for mark in marks:
            if mark in text_joined:
                score += 1
        scores[type_key] = score

    # 返回得分最高的类型（必须至少有1分）
    best_type = max(scores, key=scores.get)
    if scores[best_type] > 0:
        return best_type
    return None


def detect_file_type(filepath):
    """
    根据文件内容（表格结构）识别文件类型。
    返回类型key（如 'pressure'），识别不出返回 None。
    """
    ext = os.path.splitext(filepath)[1].lower()

    if ext in ['.doc', '.docx']:
        return _detect_word_type(filepath)
    elif ext in ['.xls', '.xlsx']:
        return _detect_excel_type(filepath)
    else:
        return None


def get_input_path():
    """获取输入路径：命令行参数 or 拖拽 or 交互输入"""
    if len(sys.argv) > 1:
        # 支持多个参数，取第一个
        path = sys.argv[1].strip().strip('"').strip("'")
        if os.path.exists(path):
            return path

    # 交互输入
    while True:
        print()
        path = input("请拖入文件或文件夹（直接回车退出）：").strip().strip('"').strip("'")
        if not path:
            return None
        if os.path.exists(path):
            return path
        print("路径不存在，请重新输入。")


def collect_files(input_path):
    """收集所有待处理文件，返回 (文件路径列表, 跳过的文件列表)"""
    files = []
    skipped = []

    if os.path.isfile(input_path):
        files.append(input_path)
    else:
        # 文件夹
        for root, dirs, filenames in os.walk(input_path):
            for fn in filenames:
                ext = os.path.splitext(fn)[1].lower()
                if ext in ['.doc', '.docx', '.xls', '.xlsx']:
                    # 跳过临时文件（~$开头）
                    if fn.startswith('~$'):
                        continue
                    files.append(os.path.join(root, fn))

    return sorted(files), skipped


def process_all(input_path):
    """处理所有文件，输出汇总结果"""
    files, _ = collect_files(input_path)

    if not files:
        print("未找到支持的文件（.doc/.docx/.xls/.xlsx）")
        return

    print(f"共找到 {len(files)} 个文件，开始处理...\n")
    print("-" * 60)

    total = len(files)
    success_count = 0
    fail_count = 0
    skip_count = 0
    unknown_count = 0
    # 状态: 'success', 'fail', 'skip', 'unknown'
    results = []  # [(文件名, 类型, 状态, 详情)]

    for i, fpath in enumerate(files, 1):
        fname = os.path.basename(fpath)
        ftype_key = detect_file_type(fpath)

        if ftype_key is None:
            unknown_count += 1
            results.append((fname, "未知", 'unknown', "无法识别文件类型"))
            print(f"[{i}/{total}] ⏭️  {fname}")
            print(f"       类型：未知（跳过）")
            continue

        ftype_name = FILE_TYPES[ftype_key]['name']
        processor = PROCESSORS[ftype_key]

        try:
            success, failed_items, fail_reasons, error_msg = processor(fpath)
        except Exception as e:
            success = False
            failed_items = []
            fail_reasons = {}
            error_msg = f"调用脚本异常：{str(e)}"

        if success:
            success_count += 1
            results.append((fname, ftype_name, 'success', ""))
            print(f"[{i}/{total}] ✅ {fname}")
            print(f"       类型：{ftype_name}  →  成功")
        elif is_format_mismatch(error_msg, fail_reasons):
            # 格式不匹配 → 跳过
            skip_count += 1
            detail = error_msg if error_msg else (list(fail_reasons.values())[0] if fail_reasons else "格式不匹配")
            results.append((fname, ftype_name, 'skip', detail))
            print(f"[{i}/{total}] ⏭️  {fname}")
            print(f"       类型：{ftype_name}  →  跳过（格式不匹配）")
        else:
            fail_count += 1
            detail = error_msg if error_msg else f"失败 {len(failed_items)} 项"
            results.append((fname, ftype_name, 'fail', detail))
            print(f"[{i}/{total}] ❌ {fname}")
            print(f"       类型：{ftype_name}  →  失败")
            if error_msg:
                print(f"       原因：{error_msg}")
            elif failed_items:
                print(f"       失败项：")
                for item in failed_items:
                    reason = fail_reasons.get(item, "")
                    if reason:
                        print(f"         - {item}：{reason}")
                    else:
                        print(f"         - {item}")

    print("-" * 60)
    print()
    print(f"处理完成：共 {total} 个文件，成功 {success_count} 个，失败 {fail_count} 个，跳过 {skip_count} 个，未识别 {unknown_count} 个")

    if fail_count > 0:
        print()
        print("失败文件详情：")
        for fname, ftype_name, status, detail in results:
            if status == 'fail':
                print(f"  - {fname} [{ftype_name}]：{detail}")

    if skip_count > 0 or unknown_count > 0:
        print()
        print("跳过/未识别文件：")
        for fname, ftype_name, status, detail in results:
            if status in ('skip', 'unknown'):
                print(f"  - {fname} [{ftype_name}]：{detail}")


def main():
    print("=" * 60)
    print("  校验表随机数生成器（总控）")
    print("  支持：压力表 / 变送器 / 热电阻 / 热电偶")
    print("=" * 60)

    input_path = get_input_path()
    if not input_path:
        print("已退出。")
        return

    print(f"输入路径：{input_path}")
    print()

    t0 = time.time()
    process_all(input_path)
    elapsed = time.time() - t0
    print()
    print(f"耗时：{elapsed:.1f} 秒")

    print()
    input("按回车键退出...")


if __name__ == '__main__':
    main()
