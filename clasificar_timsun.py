# -*- coding: utf-8 -*-
from openpyxl import load_workbook
import re

print("="*70)
print("CLASIFICANDO LLANTAS TIMSUN - POSICION (DELANTERA/TRASERA)")
print("="*70)

# Modelos que terminan en F = FRONT (DELANTERA)
MODELOS_DELANTERA = ['F', '880F', '970F', '613F', '712F', '690F', '750F', '689F', '860F', 
                     '837F', '890F', '829F', '836F', '659F', '870F', '500F', '816F']

# Modelos que terminan en R = REAR (TRASERA)  
MODELOS_TRASERA = ['R', '699R', '880R', '720R', '613R', '712R', '860R', '870R', '690R', 
                   '750R', '837R', '816R']

def determinar_posicion(medida, modelo):
    """Determina si es DELANTERA, TRASERA o AMBAS"""
    medida = str(medida).upper().strip()
    modelo = str(modelo).upper().strip() if modelo else ""
    
    # 1. Por modelo (mas confiable)
    if any(modelo.endswith(m) for m in ['F', 'FA']):
        return "DELANTERA"
    if modelo.endswith('R') and not modelo.endswith('PR'):
        return "TRASERA"
    
    # 2. Extraer ancho de la medida
    ancho = None
    rin = None
    
    # Formato metrico: 120/80-17
    match = re.match(r'(\d+)/(\d+)-(\d+)', medida)
    if match:
        ancho = int(match.group(1))
        rin = int(match.group(3))
    
    # Formato pulgadas: 2.75-18, 3.00-17
    match2 = re.match(r'(\d+\.?\d*)-(\d+)', medida)
    if match2 and not ancho:
        ancho_pulg = float(match2.group(1))
        ancho = int(ancho_pulg * 25.4)  # Convertir a mm
        rin = int(match2.group(2))
    
    # Formato especial: 14X2.50
    match3 = re.match(r'(\d+)[xX](\d+\.?\d*)', medida)
    if match3 and not ancho:
        rin = int(match3.group(1))
        ancho_pulg = float(match3.group(2))
        ancho = int(ancho_pulg * 25.4)
    
    if not ancho:
        return "VERIFICAR"
    
    # 3. Por rin
    if rin == 21:
        return "DELANTERA"
    if rin == 19:
        return "DELANTERA"
    if rin == 8:
        return "TRASERA"
    
    # 4. Por ancho
    if ancho <= 90:
        return "DELANTERA"
    elif ancho <= 100:
        return "DELANTERA"
    elif ancho <= 110:
        if rin in [16, 17, 18, 19]:
            return "AMBAS"
        return "DELANTERA"
    elif ancho <= 120:
        return "AMBAS"
    else:  # > 120mm
        return "TRASERA"

# Cargar archivo
print("\n[1] Cargando LLANTASTIMSUN.xlsx...")
wb = load_workbook('LLANTASTIMSUN.xlsx')
ws = wb.active

# Encontrar columnas
print("[2] Analizando estructura...")
col_medida = None
col_modelo = None

# La fila 2 tiene los encabezados
for col in range(1, ws.max_column + 1):
    val = ws.cell(row=2, column=col).value
    if val:
        val_lower = str(val).lower()
        if 'nombre' in val_lower or 'medida' in val_lower:
            col_medida = col
        if 'modelo' in val_lower:
            col_modelo = col

print(f"   Columna medida: {col_medida}")
print(f"   Columna modelo: {col_modelo}")

# Buscar columna de modelo en los datos (patron TS-xxx)
# Viendo los datos, el modelo esta en diferentes posiciones
# Voy a buscar el patron TS- en cada fila

# Agregar columna POSICION
ultima_col = ws.max_column + 1
ws.cell(row=2, column=ultima_col, value="POSICION")

print("\n[3] Clasificando llantas...")
clasificadas = 0
delanteras = 0
traseras = 0
ambas = 0

for row_num in range(3, ws.max_row + 1):
    # Buscar medida y modelo en la fila
    medida = None
    modelo = None
    
    for col in range(1, ws.max_column):
        val = ws.cell(row=row_num, column=col).value
        if val:
            val_str = str(val)
            # Detectar medida (formato xxx/xx-xx o x.xx-xx)
            if re.match(r'\d+/\d+-\d+', val_str) or re.match(r'\d+\.\d+-\d+', val_str):
                medida = val_str
            # Detectar modelo Timsun (TS-xxx)
            if 'TS-' in val_str.upper() or 'TS' in val_str.upper():
                if re.search(r'TS-?\d+', val_str.upper()):
                    modelo = val_str
    
    if medida:
        posicion = determinar_posicion(medida, modelo)
        ws.cell(row=row_num, column=ultima_col, value=posicion)
        clasificadas += 1
        
        if posicion == "DELANTERA":
            delanteras += 1
        elif posicion == "TRASERA":
            traseras += 1
        elif posicion == "AMBAS":
            ambas += 1

# Guardar
print("\n[4] Guardando archivo...")
wb.save('LLANTASTIMSUN.xlsx')

print("\n" + "="*70)
print("CLASIFICACION COMPLETADA!")
print("="*70)
print(f"\nRESULTADOS:")
print(f"   Total clasificadas: {clasificadas}")
print(f"   DELANTERA: {delanteras}")
print(f"   TRASERA: {traseras}")
print(f"   AMBAS: {ambas}")
print(f"\nArchivo guardado: LLANTASTIMSUN.xlsx")
print(f"Nueva columna 'POSICION' agregada")

