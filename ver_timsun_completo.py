# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*100)
print("LLANTAS TIMSUN - ARCHIVO COMPLETO")
print("="*100)

wb = load_workbook('LLANTASTIMSUN.xlsx', read_only=True)
ws = wb.active

print(f"\nTotal filas: {ws.max_row}")
print(f"Total columnas: {ws.max_column}")

print("\n" + "-"*100)

for row_num in range(1, ws.max_row + 1):
    row_data = []
    for col_num in range(1, ws.max_column + 1):
        val = ws.cell(row=row_num, column=col_num).value
        if val:
            row_data.append(str(val))
    if row_data:
        print(f"{row_num:3}: {row_data}")

wb.close()
print("\n" + "="*100)

