# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*70)
print("COMPARACION COMPLETA DE AMBOS ARCHIVOS")
print("="*70)

# =============================================
# Cargar TBL - MATRICULACION
# =============================================
print("\n[1] Cargando TBL-MATRICULACION...")
wb_mat = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws_mat = wb_mat.active

# Guardar todos los modelos con su subsegmento
datos_matriculacion = {}
for row_num in range(5, ws_mat.max_row + 1):
    marca_modelo = ws_mat.cell(row=row_num, column=1).value
    subseg = ws_mat.cell(row=row_num, column=3).value
    if marca_modelo and subseg:
        # Extraer marca (primera palabra)
        partes = str(marca_modelo).split()
        marca = partes[0].upper() if partes else ""
        if marca not in datos_matriculacion:
            datos_matriculacion[marca] = []
        datos_matriculacion[marca].append((marca_modelo, subseg))

wb_mat.close()

# =============================================
# Cargar MOTOS_LLANTAS
# =============================================
print("[2] Cargando MOTOS_LLANTAS...")
wb_motos = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx', read_only=True)
ws_motos = wb_motos.active

# Guardar modelos unicos por marca
datos_motos = {}
for row_num in range(2, ws_motos.max_row + 1):
    marca = ws_motos.cell(row=row_num, column=1).value
    modelo = ws_motos.cell(row=row_num, column=2).value
    if marca:
        marca_upper = str(marca).upper().strip()
        if marca_upper not in datos_motos:
            datos_motos[marca_upper] = set()
        if modelo:
            datos_motos[marca_upper].add(str(modelo))

wb_motos.close()

# =============================================
# Mostrar comparacion
# =============================================
print("\n" + "="*70)
print("RESUMEN POR MARCA")
print("="*70)
print(f"{'MARCA':<20} {'EN MATRICULACION':<20} {'EN MOTOS_LLANTAS':<20}")
print("-"*70)

todas_marcas = set(datos_matriculacion.keys()) | set(datos_motos.keys())

for marca in sorted(todas_marcas):
    en_mat = len(datos_matriculacion.get(marca, []))
    en_motos = len(datos_motos.get(marca, set()))
    
    if en_mat == 0:
        status = "<-- SIN DATOS SUBSEG"
    elif en_motos == 0:
        status = ""
    else:
        status = ""
    
    print(f"{marca:<20} {en_mat:<20} {en_motos:<20} {status}")

# =============================================
# Detalle de TBL-MATRICULACION
# =============================================
print("\n" + "="*70)
print("DETALLE: TODOS LOS MODELOS EN TBL-MATRICULACION")
print("="*70)

for marca in sorted(datos_matriculacion.keys()):
    print(f"\n--- {marca} ---")
    for modelo, subseg in datos_matriculacion[marca]:
        print(f"   {modelo} -> {subseg}")

# =============================================
# Resumen final
# =============================================
total_mat = sum(len(v) for v in datos_matriculacion.values())
total_motos = sum(len(v) for v in datos_motos.values())
marcas_sin_subseg = [m for m in datos_motos.keys() if m not in datos_matriculacion]

print("\n" + "="*70)
print("RESUMEN FINAL")
print("="*70)
print(f"Total modelos en TBL-MATRICULACION: {total_mat}")
print(f"Total modelos unicos en MOTOS_LLANTAS: {total_motos}")
print(f"Marcas en MOTOS_LLANTAS sin datos de subsegmento: {len(marcas_sin_subseg)}")

if marcas_sin_subseg:
    print(f"\nMarcas sin subsegmento disponible:")
    for m in sorted(marcas_sin_subseg)[:30]:
        print(f"   - {m}")
    if len(marcas_sin_subseg) > 30:
        print(f"   ... y {len(marcas_sin_subseg) - 30} mas")

