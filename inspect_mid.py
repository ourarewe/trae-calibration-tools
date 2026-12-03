import docx

doc = docx.Document(r"c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\1634164e-771b-49f6-804e-415d187fc5dd_932d4f08-3c73-42ab-9968-732f20df13f5_#7机主蒸汽流量-压力.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', ' ')

table = doc.tables[0]
print(f'表1共 {len(table.rows)} 行')
print()
# 打印第11到18行
for ri in range(11, 19):
    row = table.rows[ri]
    print(f'--- 行{ri} ---')
    for ci in range(len(row.cells)):
        t = get_cell_text(row.cells[ci])
        if t:
            print(f'  列{ci}: {t}')
