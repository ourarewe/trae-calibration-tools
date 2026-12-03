import docx

doc = docx.Document(r"c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\e243baad-b0f6-410d-8a6c-984eeaf8e167_1444c421-b2cf-46f1-ad53-11728e1f23ed_#6、7机强检表.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', ' ')

table = doc.tables[0]
print(f'表1共 {len(table.rows)} 行, {len(table.columns)} 列')
print()
# 打印前8行
for ri in range(min(8, len(table.rows))):
    row = table.rows[ri]
    print(f'--- 行{ri} ---')
    for ci in range(len(row.cells)):
        t = get_cell_text(row.cells[ci])
        if t:
            print(f'  列{ci}: {t}')

# 找基本误差行和回程误差行
print('\n--- 底部允许值行 ---')
for ri in range(len(table.rows)):
    t0 = get_cell_text(table.rows[ri].cells[0])
    if '基本误差' in t0 or '回程误差' in t0:
        row = table.rows[ri]
        print(f'行{ri}:')
        for ci in range(len(row.cells)):
            t = get_cell_text(row.cells[ci])
            if t:
                print(f'  列{ci}: {t}')
