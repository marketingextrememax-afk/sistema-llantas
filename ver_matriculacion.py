# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*80)
print("ESTRUCTURA DE TBL - MATRICULACION")
print("="*80)

wb = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws = wb.active

print(f"\nFilas: {ws.max_row}, Columnas: {ws.max_column}")

# Ver estructura completa de las primeras filas
print("\n" + "-"*80)
print("PRIMERAS 20 FILAS:")
print("-"*80)

for row_num in range(1, 21):
    row_data = []
    for col_num in range(1, min(20, ws.max_column + 1)):
        val = ws.cell(row=row_num, column=col_num).value
        if val:
            row_data.append(str(val)[:20])
    if row_data:
        print(f"Fila {row_num:2}: {row_data}")

# Contar subsegmentos unicos
print("\n" + "-"*80)
print("SUBSEGMENTOS DISPONIBLES (tipos de moto):")
print("-"*80)

subsegmentos = {}
for row_num in range(5, ws.max_row + 1):
    subseg = ws.cell(row=row_num, column=3).value
    if subseg:
        subseg_str = str(subseg).strip()
        if subseg_str not in subsegmentos:
            subsegmentos[subseg_str] = 0
        subsegmentos[subseg_str] += 1

for subseg, count in sorted(subsegmentos.items(), key=lambda x: -x[1]):
    print(f"   {subseg}: {count} modelos")

wb.close()
print("\n" + "="*80)

