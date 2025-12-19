# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*80)
print("ESTRUCTURA DE LLANTAS EXTREME")
print("="*80)

wb = load_workbook('LLANTAS EXTREME.xlsx', read_only=True)

print(f"\nHojas disponibles: {wb.sheetnames}")

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    print(f"\n{'='*80}")
    print(f"HOJA: {sheet_name}")
    print(f"Filas: {ws.max_row}, Columnas: {ws.max_column}")
    print("-"*80)
    
    # Mostrar primeras 15 filas
    for row_num in range(1, min(16, ws.max_row + 1)):
        row_data = []
        for col_num in range(1, min(15, ws.max_column + 1)):
            val = ws.cell(row=row_num, column=col_num).value
            if val:
                row_data.append(str(val)[:25])
        if row_data:
            print(f"Fila {row_num:2}: {row_data}")

wb.close()
print("\n" + "="*80)

