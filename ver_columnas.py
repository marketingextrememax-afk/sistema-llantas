# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("Leyendo TBL - MATRICULACION...")
wb1 = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws1 = wb1.active
print("Columnas:")
for col, cell in enumerate(ws1[1], 1):
    print(f"  {col}: {cell.value}")
wb1.close()

print("\nLeyendo MOTOS_LLANTAS_VERIFICADO...")
wb2 = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx', read_only=True)
ws2 = wb2.active
print("Columnas:")
for col, cell in enumerate(ws2[1], 1):
    print(f"  {col}: {cell.value}")
wb2.close()

print("\nListo!")

