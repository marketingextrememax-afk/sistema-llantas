# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*70)
print("ANALIZANDO ESTRUCTURA DE DATOS")
print("="*70)

# =============================================
# Ver datos de TBL - MATRICULACION
# =============================================
print("\n[1] DATOS EN TBL - MATRICULACION (primeros 30):")
print("-"*70)
wb_mat = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws_mat = wb_mat.active

datos_mat = []
for row_num in range(5, 35):
    marca_modelo = ws_mat.cell(row=row_num, column=1).value
    subseg = ws_mat.cell(row=row_num, column=3).value
    if marca_modelo:
        datos_mat.append((marca_modelo, subseg))
        print(f"   '{marca_modelo}' -> {subseg}")

wb_mat.close()

# =============================================
# Ver datos de MOTOS_LLANTAS_VERIFICADO
# =============================================
print("\n[2] DATOS EN MOTOS_LLANTAS_VERIFICADO (primeros 30):")
print("-"*70)
wb_motos = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx', read_only=True)
ws_motos = wb_motos.active

datos_motos = set()
for row_num in range(2, 100):
    marca = ws_motos.cell(row=row_num, column=1).value
    modelo = ws_motos.cell(row=row_num, column=2).value
    if marca and modelo:
        combinado = f"{marca} {modelo}"
        if combinado not in datos_motos:
            datos_motos.add(combinado)
            if len(datos_motos) <= 30:
                print(f"   MARCA: '{marca}' + MODELO: '{modelo}' = '{combinado}'")

wb_motos.close()

# =============================================
# Ver todas las marcas unicas en ambos archivos
# =============================================
print("\n[3] MARCAS UNICAS EN TBL-MATRICULACION:")
print("-"*70)
wb_mat = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws_mat = wb_mat.active

marcas_mat = set()
for row_num in range(5, ws_mat.max_row + 1):
    marca_modelo = ws_mat.cell(row=row_num, column=1).value
    if marca_modelo:
        # Extraer primera palabra como marca
        primera = str(marca_modelo).split()[0] if marca_modelo else ""
        marcas_mat.add(primera.upper())

print(f"   {sorted(marcas_mat)}")
wb_mat.close()

print("\n[4] MARCAS UNICAS EN MOTOS_LLANTAS:")
print("-"*70)
wb_motos = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx', read_only=True)
ws_motos = wb_motos.active

marcas_motos = set()
for row_num in range(2, ws_motos.max_row + 1):
    marca = ws_motos.cell(row=row_num, column=1).value
    if marca:
        marcas_motos.add(str(marca).upper().strip())

print(f"   {sorted(marcas_motos)}")
wb_motos.close()

# =============================================
# Ver marcas en comun
# =============================================
print("\n[5] MARCAS EN COMUN:")
print("-"*70)
comunes = marcas_mat.intersection(marcas_motos)
print(f"   {sorted(comunes)}")
print(f"\n   Total marcas en TBL-MATRICULACION: {len(marcas_mat)}")
print(f"   Total marcas en MOTOS_LLANTAS: {len(marcas_motos)}")
print(f"   Marcas en comun: {len(comunes)}")

