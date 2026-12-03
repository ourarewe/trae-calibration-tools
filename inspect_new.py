import docx

doc = docx.Document(r"c:\Users\Iandme\.trae-cn\attachments\6ab2a0acd7aa2745d4e136dd\1634164e-771b-49f6-804e-415d187fc5dd_932d4f08-3c73-42ab-9968-732f20df13f5_#7机主蒸汽流量-压力.docx")

def get_cell_text(cell):
    return cell.text.strip().replace('\n', ' ')

for ti, table in enumerate(doc.tables):
    print(f"\n========== 表{ti+1} (共{len(table.rows)}行, {len(table.columns)}列) ==========")
    # 打印前12行
    for ri in range(min(12, len(table.rows))):
        row = table.rows[ri]
        print(f'--- 行{ri} ---')
        for ci in range(len(row.cells)):
            t = get_cell_text(row.cells[ci])
            if t:
                print(f'  列{ci}: {t}')
    # 打印最后5行
    print(f'... (中间省略) ...')
    for ri in range(max(12, len(table.rows)-5), len(table.rows)):
        row = table.rows[ri]
        print(f'--- 行{ri} ---')
        for ci in range(len(row.cells)):
            t = get_cell_text(row.cells[ci])
            if t:
                print(f'  列{ci}: {t}')
