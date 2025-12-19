# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("Leyendo TBL - MATRICULACION (primeras 20 filas, primeras 10 columnas)...")
wb1 = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws1 = wb1.active

print("\nEstructura del archivo:")
for row_num in range(1, 21):
    row_data = []
    for col_num in range(1, 11):
        cell = ws1.cell(row=row_num, column=col_num)
        val = str(cell.value)[:15] if cell.value else "-"
        row_data.append(val)
    print(f"Fila {row_num:2}: {row_data}")

wb1.close()
print("\nListo!")

