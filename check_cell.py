# -*- coding: utf-8 -*-
"""检查实际最大值单元格的详细结构"""
from docx import Document

doc = Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\trans_exe_test.docx")

table = doc.tables[0]

# 找检定项目行
for i, row in enumerate(table.rows):
    cell3 = row.cells[3].text.strip()
    if '允许基本误差值' in cell3:
        print("检定项目行: row %d" % i)
        cell = row.cells[4]
        print()
        print("单元格全文: '%s'" % cell.text.strip())
        print()
        print("段落数: %d" % len(cell.paragraphs))
        for p_idx, para in enumerate(cell.paragraphs):
            print("  段落 %d: '%s'" % (p_idx, para.text))
            print("    runs数: %d" % len(para.runs))
            for r_idx, run in enumerate(para.runs):
                print("    run %d: '%s'" % (r_idx, run.text))
        break
