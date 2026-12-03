import docx

doc = docx.Document(r"C:\Users\Iandme\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6ab2a0acd7aa2745d4e136da\trans_test.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', ' ')

table = doc.tables[0]
print(f'表1共 {len(table.rows)} 行, {len(table.columns)} 列')
print()
for ri in range(min(8, len(table.rows))):
    row = table.rows[ri]
    print(f'--- 行{ri} ---')
    for ci in range(len(row.cells)):
        t = get_cell_text(row.cells[ci])
        if t:
            print(f'  列{ci}: {t}')
