import docx

doc = docx.Document(r"c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\9e90fcf2-d677-4fdb-81a5-c62c608cd97f_a4f43d4a-b8dc-470c-ae8d-498222d10285_#6、7机供热流量变送器校验单.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', ' ')

table = doc.tables[0]
print(f'共 {len(table.rows)} 行')
print()
# 打印从第15行开始的内容
for ri in range(12, len(table.rows)):
    row = table.rows[ri]
    print(f'--- 行{ri} ---')
    for ci in range(len(row.cells)):
        t = get_cell_text(row.cells[ci])
        if t and '实际最大值' in t or '回程误差' in t or '允许' in t:
            print(f'  列{ci}: {t}')
