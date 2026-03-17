import openpyxl, shutil

wb = openpyxl.load_workbook('dados_fut_copia.xlsx')
ws = wb['Planilha1']

renames = {
    'Felipe Fil': 'Fil',
    'Tio Ed': 'Ed',
}

count = 0
for row in ws.iter_rows(min_row=2):
    cell = row[2]  # coluna C = Jogador
    if cell.value and cell.value.strip() in renames:
        old = cell.value.strip()
        cell.value = renames[old]
        count += 1
        print(f'Linha {cell.row}: "{old}" -> "{renames[old]}"')

wb.save('dados_fut_copia.xlsx')
print(f'\nTotal de correções: {count}')

shutil.copy2('dados_fut_copia.xlsx', r'c:\Users\PC_KNUST\OneDrive\Documentos\dados fut.xlsx')
print('Arquivo original atualizado!')
