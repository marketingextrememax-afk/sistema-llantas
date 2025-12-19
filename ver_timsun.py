# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*70)
print("LLANTAS TIMSUN - CONTENIDO DEL ARCHIVO")
print("="*70)

wb = load_workbook('LLANTASTIMSUN.xlsx', read_only=True)
ws = wb.active

print("\nENCCABEZADOS:")
for col, cell in enumerate(ws[1], 1):
    print(f"   Columna {col}: {cell.value}")

print("\n" + "-"*70)
print("DATOS (primeras 50 filas):")
print("-"*70)

for row_num in range(1, 52):
    row_data = []
    for col_num in range(1, 12):
        val = ws.cell(row=row_num, column=col_num).value
        if val:
            row_data.append(str(val)[:20])
    if row_data:
        print(f"Fila {row_num:2}: {row_data}")

wb.close()

