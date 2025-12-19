# -*- coding: utf-8 -*-
from openpyxl import load_workbook
import re

print("="*70)
print("AGREGANDO SUBSEGMENTO A MOTOS_LLANTAS_VERIFICADO (VERSION MEJORADA)")
print("="*70)

# =============================================
# PASO 1: Leer TBL - MATRICULACION
# =============================================
print("\n[1] Leyendo TBL - MATRICULACION...")
wb_mat = load_workbook('TBL - MATRICULACION.xlsx', read_only=True)
ws_mat = wb_mat.active

# Crear diccionario de subsegmentos con multiples claves
subsegmentos = {}

def normalizar(texto):
    """Normaliza texto: mayusculas, sin espacios extras, sin guiones"""
    if not texto:
        return ""
    texto = str(texto).upper().strip()
    texto = re.sub(r'[-_]', '', texto)  # Quitar guiones y guiones bajos
    texto = re.sub(r'\s+', ' ', texto)  # Espacios multiples a uno solo
    return texto

def normalizar_sin_espacios(texto):
    """Normaliza sin ningun espacio"""
    return normalizar(texto).replace(' ', '')

for row_num in range(5, ws_mat.max_row + 1):
    marca_modelo = ws_mat.cell(row=row_num, column=1).value
    subseg = ws_mat.cell(row=row_num, column=3).value
    
    if marca_modelo and subseg:
        # Guardar multiples variantes de la clave
        clave_original = normalizar(marca_modelo)
        clave_sin_espacios = normalizar_sin_espacios(marca_modelo)
        
        subsegmentos[clave_original] = subseg
        subsegmentos[clave_sin_espacios] = subseg

print(f"   OK - {len(subsegmentos)} claves cargadas")
wb_mat.close()

# =============================================
# PASO 2: Leer y modificar MOTOS_LLANTAS_VERIFICADO
# =============================================
print("\n[2] Leyendo MOTOS_LLANTAS_VERIFICADO...")
wb_motos = load_workbook('MOTOS_LLANTAS_VERIFICADO.xlsx')
ws_motos = wb_motos.active

# Buscar si ya existe columna SUBSEGMENTO
col_subseg = None
for col in range(1, ws_motos.max_column + 1):
    if ws_motos.cell(row=1, column=col).value == "SUBSEGMENTO":
        col_subseg = col
        break

if col_subseg:
    print(f"   Columna SUBSEGMENTO ya existe en posicion {col_subseg}, actualizando...")
    ultima_col = col_subseg
else:
    ultima_col = ws_motos.max_column + 1
    ws_motos.cell(row=1, column=ultima_col, value="SUBSEGMENTO")
    print(f"   Creando nueva columna SUBSEGMENTO en posicion {ultima_col}")

encontrados = 0
no_encontrados = 0
no_encontrados_lista = []

total_filas = ws_motos.max_row - 1
print(f"   Total de filas a procesar: {total_filas}")

for row_num in range(2, ws_motos.max_row + 1):
    marca = ws_motos.cell(row=row_num, column=1).value
    modelo = ws_motos.cell(row=row_num, column=2).value
    
    if marca and modelo:
        marca_norm = normalizar(marca)
        modelo_norm = normalizar(modelo)
        
        # Intentar multiples formas de buscar
        encontrado = False
        subseg_encontrado = None
        
        # Forma 1: MARCA + MODELO completo
        clave1 = f"{marca_norm} {modelo_norm}"
        if clave1 in subsegmentos:
            subseg_encontrado = subsegmentos[clave1]
            encontrado = True
        
        # Forma 2: Solo MODELO (si el modelo ya incluye la marca)
        if not encontrado and modelo_norm in subsegmentos:
            subseg_encontrado = subsegmentos[modelo_norm]
            encontrado = True
        
        # Forma 3: Si el modelo empieza con la marca, usar solo el modelo
        if not encontrado and modelo_norm.startswith(marca_norm):
            if modelo_norm in subsegmentos:
                subseg_encontrado = subsegmentos[modelo_norm]
                encontrado = True
        
        # Forma 4: Sin espacios
        clave_sin_esp = normalizar_sin_espacios(f"{marca} {modelo}")
        if not encontrado and clave_sin_esp in subsegmentos:
            subseg_encontrado = subsegmentos[clave_sin_esp]
            encontrado = True
        
        # Forma 5: Solo modelo sin espacios
        modelo_sin_esp = normalizar_sin_espacios(modelo)
        if not encontrado and modelo_sin_esp in subsegmentos:
            subseg_encontrado = subsegmentos[modelo_sin_esp]
            encontrado = True
        
        # Forma 6: Busqueda parcial - si alguna clave contiene nuestro modelo
        if not encontrado:
            for clave, valor in subsegmentos.items():
                if modelo_norm in clave or clave in modelo_norm:
                    subseg_encontrado = valor
                    encontrado = True
                    break
        
        if encontrado:
            ws_motos.cell(row=row_num, column=ultima_col, value=subseg_encontrado)
            encontrados += 1
        else:
            ws_motos.cell(row=row_num, column=ultima_col, value="NO ENCONTRADO")
            no_encontrados += 1
            clave_debug = f"{marca} {modelo}"
            if clave_debug not in no_encontrados_lista and len(no_encontrados_lista) < 15:
                no_encontrados_lista.append(clave_debug)
    else:
        ws_motos.cell(row=row_num, column=ultima_col, value="SIN DATOS")

# =============================================
# PASO 3: Guardar archivo
# =============================================
print("\n[3] Guardando archivo...")
wb_motos.save('MOTOS_LLANTAS_VERIFICADO.xlsx')

print("\n" + "="*70)
print("PROCESO COMPLETADO!")
print("="*70)
print(f"\nRESULTADOS:")
print(f"   Coincidencias encontradas: {encontrados}")
print(f"   No encontrados: {no_encontrados}")
print(f"   Porcentaje exito: {encontrados*100//(encontrados+no_encontrados)}%")

if no_encontrados_lista:
    print(f"\nEjemplos de registros sin coincidencia:")
    for item in no_encontrados_lista:
        print(f"   - {item}")

print(f"\nArchivo guardado: MOTOS_LLANTAS_VERIFICADO.xlsx")

