# -*- coding: utf-8 -*-
"""确认实际最大值单元格位置"""
from docx import Document

doc = Document(r'c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\e243baad-b0f6-410d-8a6c-984eeaf8e167_1444c421-b2cf-46f1-ad53-11728e1f23ed_#6、7机强检表.docx')

table = doc.tables[0]

for i, row in enumerate(table.rows):
    cell0 = row.cells[0].text.strip()
    if cell0 in ['检定项目', '基本误差', '回程误差', '示值变动量']:
        print("Row %d (%s):" % (i, cell0))
        for j in range(min(9, len(row.cells))):
            val = row.cells[j].text.strip().replace('\n', ' ')
            if val:
                print("  col %d: '%s'" % (j, val[:40]))
        print()
