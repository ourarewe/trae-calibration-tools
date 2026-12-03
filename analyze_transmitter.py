# -*- coding: utf-8 -*-
"""分析变送器校验单表格结构"""
from docx import Document

doc = Document(r'c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\9e90fcf2-d677-4fdb-81a5-c62c608cd97f_a4f43d4a-b8dc-470c-ae8d-498222d10285_#6、7机供热流量变送器校验单.docx')

print("总表格数:", len(doc.tables))
print()

for t_idx, table in enumerate(doc.tables[:3]):  # 看前3个表
    print("=" * 60)
    print("表格 %d (共 %d 行)" % (t_idx + 1, len(table.rows)))
    print("=" * 60)
    
    for i, row in enumerate(table.rows):
        cell_texts = []
        for j, cell in enumerate(row.cells[:10]):  # 前10列
            text = cell.text.strip().replace('\n', ' ')[:20]
            if text:
                cell_texts.append("[%d]%s" % (j, text))
        
        if cell_texts:
            print("行 %02d: %s" % (i, "  ".join(cell_texts)))
        else:
            print("行 %02d: (空)" % i)
    print()
