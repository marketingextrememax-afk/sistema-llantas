# -*- coding: utf-8 -*-
from openpyxl import load_workbook

print("="*60)
print("AGREGANDO SUBSEGMENTO A MOTOS_LLANTAS_VERIFICADO")
print("="*60)

# =============================================
# PASO 1: Leer TBL - MATRICULACION
# =============================================
print("\n[1] Leyendo TBL - MATRICULACION...")
wb_mat = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws_mat = wb_mat.active

# Crear diccionario de subsegmentos
# La estructura es: Fila 4 = encabezados, Fila 5+ = datos
# Columna 1 = MARCA MODELO, Columna 3 = Subsegmento
subsegmentos = {}

for row_num in range(5, ws_mat.max_row + 1):
    marca_modelo = ws_mat.cell(row=row_num, column=1).value
    subseg = ws_mat.cell(row=row_num, column=3).value
    
    if marca_modelo and subseg:
        # Normalizar: quitar espacios extra y convertir a mayusculas
        clave = str(marca_modelo).upper().strip()
        subsegmentos[clave] = subseg

print(f"   OK - {len(subsegmentos)} combinaciones MARCA+MODELO cargadas")
wb_mat.close()

# Mostrar algunos ejemplos
print("\n   Ejemplos de claves cargadas:")
for i, (clave, valor) in enumerate(list(subsegmentos.items())[:5]):
    print(f"      '{clave}' -> {valor}")

# =============================================
# PASO 2: Leer y modificar MOTOS_LLANTAS_VERIFICADO
# =============================================
print("\n[2] Leyendo MOTOS_LLANTAS_VERIFICADO...")
wb_motos = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx')
ws_motos = wb_motos.active

# Anadir columna SUBSEGMENTO
ultima_col = ws_motos.max_column + 1
ws_motos.cell(row=1, column=ultima_col, value="SUBSEGMENTO")

encontrados = 0
no_encontrados = 0
no_encontrados_lista = []

total_filas = ws_motos.max_row - 1
print(f"   Total de filas a procesar: {total_filas}")

for row_num in range(2, ws_motos.max_row + 1):
    marca = ws_motos.cell(row=row_num, column=1).value  # MARCA
    modelo = ws_motos.cell(row=row_num, column=2).value  # MODELO
    
    if marca and modelo:
        # Crear clave combinando MARCA + MODELO (como esta en TBL-MATRICULACION)
        clave = f"{str(marca).upper().strip()} {str(modelo).upper().strip()}"
        
        if clave in subsegmentos:
            ws_motos.cell(row=row_num, column=ultima_col, value=subsegmentos[clave])
            encontrados += 1
        else:
            # Intentar solo con el modelo (a veces la marca ya esta incluida)
            clave_modelo = str(modelo).upper().strip()
            if clave_modelo in subsegmentos:
                ws_motos.cell(row=row_num, column=ultima_col, value=subsegmentos[clave_modelo])
                encontrados += 1
            else:
                ws_motos.cell(row=row_num, column=ultima_col, value="NO ENCONTRADO")
                no_encontrados += 1
                if len(no_encontrados_lista) < 10:
                    no_encontrados_lista.append(clave)
    else:
        ws_motos.cell(row=row_num, column=ultima_col, value="SIN DATOS")

# =============================================
# PASO 3: Guardar archivo
# =============================================
print("\n[3] Guardando archivo...")
wb_motos.save('MOTOS_LLANTAS_VERIFICADO.xlsx')

print("\n" + "="*60)
print("PROCESO COMPLETADO!")
print("="*60)
print(f"\nRESULTADOS:")
print(f"   Coincidencias encontradas: {encontrados}")
print(f"   No encontrados: {no_encontrados}")

if no_encontrados_lista:
    print(f"\nEjemplos de registros sin coincidencia:")
    for item in no_encontrados_lista:
        print(f"   - {item}")

print(f"\nArchivo guardado: MOTOS_LLANTAS_VERIFICADO.xlsx")
print(f"Nueva columna 'SUBSEGMENTO' anadida en posicion {ultima_col}")
