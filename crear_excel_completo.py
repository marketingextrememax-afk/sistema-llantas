from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re

# =============================================
# CLASIFICACION POR MEDIDA: DELANTERA O TRASERA
# =============================================

def determinar_posicion(medida):
    """Determina si es delantera o trasera basado en la medida"""
    medida = str(medida).upper().strip()
    
    # Extraer el ancho de la llanta
    # Formato métrico: 120/80-17 → ancho = 120
    match_metrico = re.match(r'(\d+)/(\d+)-(\d+)', medida)
    # Formato pulgadas: 2.75-18 → ancho = 2.75
    match_pulgadas = re.match(r'(\d+\.?\d*)-(\d+)', medida)
    # Formato especial: 14x2.50 o 14X2.50
    match_especial = re.match(r'(\d+)[xX](\d+\.?\d*)', medida)
    
    ancho = None
    rin = None
    
    if match_metrico:
        ancho = int(match_metrico.group(1))
        rin = int(match_metrico.group(3))
    elif match_pulgadas:
        ancho_pulg = float(match_pulgadas.group(1))
        ancho = ancho_pulg * 25.4  # Convertir a mm aproximado
        rin = int(match_pulgadas.group(2))
    elif match_especial:
        ancho_pulg = float(match_especial.group(2))
        ancho = ancho_pulg * 25.4
        rin = int(match_especial.group(1))
    
    if ancho is None:
        return "VERIFICAR"
    
    # Reglas para determinar posición
    # Basado en estándares de la industria
    
    # Rin 21 casi siempre es delantera (Cross/Enduro)
    if rin == 21:
        return "DELANTERA"
    
    # Rin 19 generalmente delantera en adventure/cross
    if rin == 19:
        return "DELANTERA"
    
    # Rin 10, 12 para scooters - puede ser ambas, pero por ancho:
    if rin in [10, 12]:
        if ancho <= 100:
            return "DELANTERA"
        else:
            return "TRASERA"
    
    # Rin 8 - carguero trasera
    if rin == 8:
        return "TRASERA"
    
    # Para rines 14, 16, 17, 18 - basarse en ancho
    if ancho <= 90:  # Muy angosta
        return "DELANTERA"
    elif ancho <= 100:  # Angosta - puede ser delantera o trasera pequeña
        if rin in [17, 18]:
            return "DELANTERA/TRASERA"  # Depende de la moto
        return "DELANTERA"
    elif ancho <= 110:  # Media
        if rin == 18:
            return "TRASERA"  # 110/90-18 típico trasera enduro
        return "DELANTERA/TRASERA"
    elif ancho <= 120:  # Media-ancha
        if rin in [17, 18]:
            return "TRASERA"
        return "TRASERA"
    else:  # Mayor a 120mm - definitivamente trasera
        return "TRASERA"

# Clasificación visual por imagen (ya determinada)
TIPO_VISUAL = {
    1: "CROSS", 2: "DOBLE", 3: "DOBLE", 4: "CROSS", 5: "ASFALTO",
    6: "DOBLE", 7: "DOBLE", 8: "ASFALTO", 9: "ASFALTO", 10: "ASFALTO",
    11: "ASFALTO", 12: "DOBLE", 13: "ASFALTO", 14: "ASFALTO", 15: "CROSS",
    16: "DOBLE", 17: "ASFALTO", 18: "CROSS", 19: "DOBLE", 20: "ASFALTO",
    21: "DOBLE", 22: "ASFALTO", 23: "ASFALTO", 24: "ASFALTO", 25: "DOBLE",
    26: "DOBLE", 27: "ASFALTO", 28: "ASFALTO", 29: "ASFALTO", 30: "CROSS",
    31: "ASFALTO", 32: "DOBLE", 33: "ASFALTO", 34: "ASFALTO", 35: "DOBLE",
    36: "DOBLE", 37: "DOBLE", 38: "ASFALTO", 39: "DOBLE", 40: "DOBLE",
    41: "ASFALTO", 42: "ASFALTO", 43: "DOBLE", 44: "DOBLE", 45: "CROSS",
    46: "ASFALTO", 47: "DOBLE", 48: "ASFALTO", 49: "ASFALTO", 50: "CROSS",
    51: "DOBLE", 52: "ASFALTO", 53: "DOBLE",
}

print("=" * 60)
print("CREANDO EXCEL CON FILTROS Y POSICION")
print("=" * 60)

# Cargar datos originales
wb_orig = load_workbook('LLANTAS EXTREME.xlsx')
ws_orig = wb_orig['Hoja1']

# Crear nuevo Excel
wb = Workbook()
ws = wb.active
ws.title = "CATALOGO LLANTAS"

# Estilos
header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
cross_fill = PatternFill(start_color="C65911", end_color="C65911", fill_type="solid")
doble_fill = PatternFill(start_color="538135", end_color="538135", fill_type="solid")
asfalto_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
del_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
tras_fill = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
ambas_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
center = Alignment(horizontal='center', vertical='center')

# Encabezados
headers = [
    "CÓDIGO", "MEDIDA", "POSICIÓN", "TIPO LABRADO", "LABRADO", 
    "CARGA/VEL", "TL/TT", "LONAS", "STOCK", "DETALLE"
]

for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center
    cell.border = thin_border

# Procesar datos
print("\nProcesando productos...")
row = 2
img_idx = 0

for ws_row in ws_orig.iter_rows(min_row=3, values_only=True):
    if ws_row[0] and ws_row[3]:
        medida = ws_row[3]
        codigo = ws_row[1]
        tipo_orig = ws_row[4] if ws_row[4] else ""
        carga_vel = ws_row[5] if ws_row[5] else ""
        tl_tt = ws_row[6] if ws_row[6] else ""
        labrado = ws_row[7] if ws_row[7] else ""
        detalle = ws_row[8] if ws_row[8] else ""
        stock = ws_row[9] if ws_row[9] else 0
        
        # Determinar posición
        posicion = determinar_posicion(medida)
        
        # Obtener tipo visual
        img_idx += 1
        tipo_visual = TIPO_VISUAL.get(img_idx, tipo_orig)
        
        # Extraer lonas del detalle
        lonas_match = re.search(r'(\d+)\s*LONAS', str(detalle))
        lonas = lonas_match.group(1) if lonas_match else ""
        
        # Escribir datos
        ws.cell(row=row, column=1, value=codigo).border = thin_border
        ws.cell(row=row, column=2, value=medida).border = thin_border
        
        # Posición con color
        cell_pos = ws.cell(row=row, column=3, value=posicion)
        cell_pos.border = thin_border
        if posicion == "DELANTERA":
            cell_pos.fill = del_fill
        elif posicion == "TRASERA":
            cell_pos.fill = tras_fill
        elif "DELANTERA/TRASERA" in posicion:
            cell_pos.fill = ambas_fill
        
        # Tipo con color
        cell_tipo = ws.cell(row=row, column=4, value=tipo_visual)
        cell_tipo.border = thin_border
        cell_tipo.font = Font(bold=True, color="FFFFFF")
        if tipo_visual == "CROSS":
            cell_tipo.fill = cross_fill
        elif tipo_visual == "DOBLE":
            cell_tipo.fill = doble_fill
        elif tipo_visual == "ASFALTO":
            cell_tipo.fill = asfalto_fill
        
        ws.cell(row=row, column=5, value=labrado).border = thin_border
        ws.cell(row=row, column=6, value=carga_vel).border = thin_border
        ws.cell(row=row, column=7, value=tl_tt).border = thin_border
        ws.cell(row=row, column=8, value=lonas).border = thin_border
        ws.cell(row=row, column=9, value=stock).border = thin_border
        ws.cell(row=row, column=10, value=detalle).border = thin_border
        
        # Alineación
        for col in range(1, 11):
            ws.cell(row=row, column=col).alignment = center
        
        row += 1

# Ajustar anchos de columna
widths = [12, 14, 18, 15, 10, 12, 8, 8, 10, 50]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# AGREGAR FILTROS AUTOMATICOS
ws.auto_filter.ref = f"A1:J{row-1}"

# =============================================
# HOJA 2: RESUMEN POR POSICION
# =============================================
ws2 = wb.create_sheet("RESUMEN")

ws2['A1'] = "RESUMEN DE LLANTAS POR POSICIÓN"
ws2['A1'].font = Font(bold=True, size=14)
ws2.merge_cells('A1:C1')

# Contar por posición
delanteras = sum(1 for r in ws.iter_rows(min_row=2, max_col=3, values_only=True) if r[2] == "DELANTERA")
traseras = sum(1 for r in ws.iter_rows(min_row=2, max_col=3, values_only=True) if r[2] == "TRASERA")
ambas = sum(1 for r in ws.iter_rows(min_row=2, max_col=3, values_only=True) if r[2] and "DELANTERA/TRASERA" in str(r[2]))

ws2['A3'] = "DELANTERA:"
ws2['B3'] = delanteras
ws2['B3'].fill = del_fill

ws2['A4'] = "TRASERA:"
ws2['B4'] = traseras
ws2['B4'].fill = tras_fill

ws2['A5'] = "AMBAS:"
ws2['B5'] = ambas
ws2['B5'].fill = ambas_fill

# Contar por tipo
ws2['A7'] = "RESUMEN POR TIPO DE LABRADO"
ws2['A7'].font = Font(bold=True, size=14)

cross_count = sum(1 for r in ws.iter_rows(min_row=2, max_col=4, values_only=True) if r[3] == "CROSS")
doble_count = sum(1 for r in ws.iter_rows(min_row=2, max_col=4, values_only=True) if r[3] == "DOBLE")
asfalto_count = sum(1 for r in ws.iter_rows(min_row=2, max_col=4, values_only=True) if r[3] == "ASFALTO")

ws2['A9'] = "CROSS:"
ws2['B9'] = cross_count
ws2['B9'].fill = cross_fill
ws2['B9'].font = Font(color="FFFFFF")

ws2['A10'] = "DOBLE:"
ws2['B10'] = doble_count
ws2['B10'].fill = doble_fill
ws2['B10'].font = Font(color="FFFFFF")

ws2['A11'] = "ASFALTO:"
ws2['B11'] = asfalto_count
ws2['B11'].fill = asfalto_fill
ws2['B11'].font = Font(color="FFFFFF")

ws2.column_dimensions['A'].width = 20
ws2.column_dimensions['B'].width = 15

# =============================================
# HOJA 3: GUIA DE POSICIONES
# =============================================
ws3 = wb.create_sheet("GUIA POSICIONES")

guia = [
    ["GUÍA PARA DETERMINAR POSICIÓN DE LLANTA"],
    [""],
    ["REGLAS GENERALES:"],
    [""],
    ["DELANTERA (más angosta):"],
    ["  • Ancho menor a 100mm"],
    ["  • Rin 21 (siempre delantera en cross/enduro)"],
    ["  • Rin 19 (generalmente delantera adventure)"],
    ["  • Medidas típicas: 70/90, 80/90, 90/90, 2.50, 2.75, 3.00"],
    [""],
    ["TRASERA (más ancha):"],
    ["  • Ancho mayor a 110mm"],
    ["  • Medidas típicas: 110/90, 120/80, 130/70, 140/70, 4.10"],
    [""],
    ["DELANTERA/TRASERA (depende de la moto):"],
    ["  • Medidas intermedias: 100/80, 100/90"],
    ["  • Pueden usarse en ambas posiciones según el modelo"],
    [""],
    ["COLORES:"],
    ["  🔵 Azul claro = DELANTERA"],
    ["  🟠 Naranja claro = TRASERA"],
    ["  🟢 Verde claro = AMBAS"],
]

for i, fila in enumerate(guia, 1):
    ws3.cell(row=i, column=1, value=fila[0] if fila else "")
    if i == 1:
        ws3.cell(row=i, column=1).font = Font(bold=True, size=14)

ws3.column_dimensions['A'].width = 60

# Guardar
filename = "CATALOGO_LLANTAS_FILTROS.xlsx"
wb.save(filename)

print(f"\n{'=' * 60}")
print(f"✅ ARCHIVO CREADO: {filename}")
print(f"{'=' * 60}")
print(f"\n📊 RESUMEN:")
print(f"   DELANTERA: {delanteras}")
print(f"   TRASERA: {traseras}")
print(f"   AMBAS: {ambas}")
print(f"\n   CROSS: {cross_count}")
print(f"   DOBLE: {doble_count}")
print(f"   ASFALTO: {asfalto_count}")
print(f"\n📋 HOJAS:")
print(f"   1. CATALOGO LLANTAS - Con filtros automáticos")
print(f"   2. RESUMEN - Conteo por posición y tipo")
print(f"   3. GUIA POSICIONES - Cómo se determinó cada posición")
print(f"\n💡 USA LOS FILTROS en la fila 1 para buscar y filtrar!")

