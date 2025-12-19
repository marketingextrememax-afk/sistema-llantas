# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*70)
print("COMPARANDO MODELOS DE AXXO EN AMBOS ARCHIVOS")
print("="*70)

# TBL - MATRICULACION
print("\n[1] MODELOS AXXO EN TBL-MATRICULACION:")
print("-"*70)
wb_mat = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws_mat = wb_mat.active

modelos_mat = []
for row_num in range(5, ws_mat.max_row + 1):
    marca_modelo = ws_mat.cell(row=row_num, column=1).value
    if marca_modelo and 'AXXO' in str(marca_modelo).upper():
        modelos_mat.append(marca_modelo)
        print(f"   {marca_modelo}")

print(f"\n   Total AXXO en TBL-MATRICULACION: {len(modelos_mat)}")
wb_mat.close()

# MOTOS_LLANTAS
print("\n[2] MODELOS AXXO EN MOTOS_LLANTAS (unicos):")
print("-"*70)
wb_motos = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx', read_only=True)
ws_motos = wb_motos.active

modelos_motos = set()
for row_num in range(2, ws_motos.max_row + 1):
    marca = ws_motos.cell(row=row_num, column=1).value
    modelo = ws_motos.cell(row=row_num, column=2).value
    if marca and 'AXXO' in str(marca).upper():
        combo = f"{marca} | {modelo}"
        modelos_motos.add(combo)

for m in sorted(modelos_motos):
    print(f"   {m}")

print(f"\n   Total AXXO unicos en MOTOS_LLANTAS: {len(modelos_motos)}")
wb_motos.close()

print("\n" + "="*70)
print("CONCLUSION: Si un modelo no esta en TBL-MATRICULACION,")
print("no podemos asignarle subsegmento automaticamente.")
print("="*70)

