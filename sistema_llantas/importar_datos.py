# -*- coding: utf-8 -*-
"""
IMPORTADOR DE DATOS - SISTEMA DE LLANTAS
Importa datos de Excel a SQLite
"""

import sqlite3
import os
import re
from openpyxl import load_workbook

DATABASE = 'llantas.db'

def crear_base_datos():
    """Crea las tablas de la base de datos"""
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
    # Tabla llantas EXTREME
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS llantas_extreme (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT,
            foto TEXT,
            medida TEXT,
            tipo TEXT,
            posicion TEXT,
            labrado TEXT,
            carga_velocidad TEXT,
            tl_tt TEXT,
            lonas TEXT,
            stock INTEGER,
            precio REAL,
            ventas INTEGER
        )
    ''')
    
    # Tabla llantas TIMSUN (competencia)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS llantas_timsun (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT,
            foto TEXT,
            medida TEXT,
            tipo TEXT,
            posicion TEXT,
            modelo TEXT,
            carga_velocidad TEXT,
            tl_tt TEXT,
            lonas TEXT,
            marca TEXT,
            precio REAL,
            stock INTEGER
        )
    ''')
    
    # Tabla motos matriculacion
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS motos_matriculacion (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            marca_modelo TEXT,
            cilindraje INTEGER,
            subsegmento TEXT,
            total_matriculaciones INTEGER
        )
    ''')
    
    conn.commit()
    conn.close()
    print("[OK] Base de datos creada")

def determinar_posicion(medida, modelo=""):
    """Determina si la llanta es DELANTERA, TRASERA o AMBAS"""
    medida = str(medida).upper().strip()
    modelo = str(modelo).upper().strip() if modelo else ""
    
    # Por modelo
    if any(modelo.endswith(m) for m in ['F', 'FA']):
        return "DELANTERA"
    if modelo.endswith('R') and not modelo.endswith('PR'):
        return "TRASERA"
    
    # Extraer ancho
    ancho = None
    rin = None
    
    match = re.match(r'(\d+)/(\d+)-(\d+)', medida)
    if match:
        ancho = int(match.group(1))
        rin = int(match.group(3))
    
    match2 = re.match(r'(\d+\.?\d*)-(\d+)', medida)
    if match2 and not ancho:
        ancho_pulg = float(match2.group(1))
        ancho = int(ancho_pulg * 25.4)
        rin = int(match2.group(2))
    
    if not ancho:
        return "VERIFICAR"
    
    if rin in [21, 19]:
        return "DELANTERA"
    if rin == 8:
        return "TRASERA"
    
    if ancho <= 100:
        return "DELANTERA"
    elif ancho <= 120:
        return "AMBAS"
    else:
        return "TRASERA"

def safe_int(val):
    """Convierte a int de forma segura"""
    if val is None:
        return 0
    if isinstance(val, (int, float)):
        return int(val)
    try:
        # Quitar caracteres no numericos
        num_str = re.sub(r'[^\d.-]', '', str(val))
        if num_str:
            return int(float(num_str))
    except:
        pass
    return 0

def safe_float(val):
    """Convierte a float de forma segura"""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    try:
        num_str = re.sub(r'[^\d.-]', '', str(val))
        if num_str:
            return float(num_str)
    except:
        pass
    return 0.0

def importar_extreme():
    """Importa datos de LLANTAS EXTREME.xlsx"""
    print("\n[1] Importando LLANTAS EXTREME...")
    
    archivo = '../LLANTAS EXTREME.xlsx'
    if not os.path.exists(archivo):
        print(f"    ERROR: No se encuentra {archivo}")
        return
    
    wb = load_workbook(archivo, read_only=True)
    ws = wb.active
    
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
    # Limpiar tabla
    cursor.execute('DELETE FROM llantas_extreme')
    
    count = 0
    # Estructura del Excel LLANTAS EXTREME:
    # Col 1: MEDIDAS GEN, Col 2: Codigo, Col 3: FOTO, Col 4: POSICION, Col 5: MEDIDA
    # Col 6: TIPO, Col 7: CARGA, Col 8: VEL, Col 9: TL/TT, Col 10: LABRADO
    # Col 11: LONAS, Col 12: Inventario, Col 13: Precio, Col 14: VENTAS
    
    for row_num in range(3, ws.max_row + 1):
        codigo = ws.cell(row=row_num, column=2).value
        foto = ws.cell(row=row_num, column=3).value
        posicion_orig = ws.cell(row=row_num, column=4).value
        medida = ws.cell(row=row_num, column=5).value
        tipo = ws.cell(row=row_num, column=6).value
        carga = ws.cell(row=row_num, column=7).value
        velocidad = ws.cell(row=row_num, column=8).value
        tl_tt = ws.cell(row=row_num, column=9).value
        labrado = ws.cell(row=row_num, column=10).value
        lonas = ws.cell(row=row_num, column=11).value
        stock = ws.cell(row=row_num, column=12).value
        precio = ws.cell(row=row_num, column=13).value
        ventas = ws.cell(row=row_num, column=14).value
        
        if medida and codigo:
            # Normalizar posicion
            posicion = str(posicion_orig).upper() if posicion_orig else ""
            if "DEL" in posicion and "TRAS" in posicion:
                posicion = "AMBAS"
            elif "DEL" in posicion:
                posicion = "DELANTERA"
            elif "TRAS" in posicion:
                posicion = "TRASERA"
            else:
                posicion = determinar_posicion(medida)
            
            carga_vel = f"{carga}{velocidad}" if carga and velocidad else str(carga or velocidad or "")
            
            cursor.execute('''
                INSERT INTO llantas_extreme 
                (codigo, foto, medida, tipo, posicion, labrado, carga_velocidad, tl_tt, lonas, stock, precio, ventas)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (codigo, foto, medida, tipo, posicion, labrado, carga_vel, tl_tt, 
                  str(lonas) if lonas else "", safe_int(stock), safe_float(precio), safe_int(ventas)))
            count += 1
    
    conn.commit()
    conn.close()
    wb.close()
    print(f"    [OK] {count} llantas EXTREME importadas")

def importar_timsun():
    """Importa datos de LLANTASTIMSUN.xlsx"""
    print("\n[2] Importando LLANTAS TIMSUN...")
    
    archivo = '../LLANTASTIMSUN.xlsx'
    if not os.path.exists(archivo):
        print(f"    ERROR: No se encuentra {archivo}")
        return
    
    wb = load_workbook(archivo, read_only=True)
    ws = wb.active
    
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
    cursor.execute('DELETE FROM llantas_timsun')
    
    count = 0
    for row_num in range(3, ws.max_row + 1):
        row_data = []
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=row_num, column=col).value
            row_data.append(val)
        
        if not row_data or not row_data[0]:
            continue
        
        # Buscar datos en la fila
        codigo = None
        foto = None
        medida = None
        tipo = None
        modelo = None
        tl_tt = None
        precio = None
        stock = None
        
        for val in row_data:
            if val is None:
                continue
            val_str = str(val).strip()
            
            # Codigo
            if val_str.startswith('LLA') or val_str.startswith('LLKIN'):
                codigo = val_str
            # Medida
            elif re.match(r'\d+/\d+-\d+', val_str) or re.match(r'\d+\.\d+-\d+', val_str):
                medida = val_str
            # Tipo
            elif val_str.upper() in ['ASFALTO', 'DOBLE', 'CROSS']:
                tipo = val_str.upper()
            # Modelo Timsun
            elif re.search(r'TS-?\d+', val_str.upper()):
                modelo = val_str
            # TL/TT
            elif val_str.upper() in ['TL', 'TT']:
                tl_tt = val_str.upper()
            # Precio (numero decimal)
            elif isinstance(val, (int, float)) and 10 < val < 500:
                if precio is None:
                    precio = float(val)
            # Stock
            elif isinstance(val, (int, float)) and val < 10000 and precio is not None:
                stock = int(val)
        
        if medida and codigo:
            posicion = determinar_posicion(medida, modelo)
            
            cursor.execute('''
                INSERT INTO llantas_timsun 
                (codigo, foto, medida, tipo, posicion, modelo, tl_tt, marca, precio, stock)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (codigo, foto, medida, tipo, posicion, modelo, tl_tt, 'TIMSUN', precio, stock))
            count += 1
    
    conn.commit()
    conn.close()
    wb.close()
    print(f"    [OK] {count} llantas TIMSUN importadas")

def importar_matriculacion():
    """Importa datos de TBL - MATRICULACION.xlsx"""
    print("\n[3] Importando MATRICULACION...")
    
    archivo = '../TBL - MATRICULACION.xlsx'
    if not os.path.exists(archivo):
        print(f"    ERROR: No se encuentra {archivo}")
        return
    
    wb = load_workbook(archivo, read_only=True)
    ws = wb.active
    
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
    cursor.execute('DELETE FROM motos_matriculacion')
    
    count = 0
    for row_num in range(5, ws.max_row + 1):
        marca_modelo = ws.cell(row=row_num, column=1).value
        cilindraje = ws.cell(row=row_num, column=2).value
        subsegmento = ws.cell(row=row_num, column=3).value
        
        # Buscar total (ultima columna con valor)
        total = 0
        for col in range(ws.max_column, 3, -1):
            val = ws.cell(row=row_num, column=col).value
            if val and isinstance(val, (int, float)):
                total = int(val)
                break
        
        if marca_modelo and subsegmento:
            cursor.execute('''
                INSERT INTO motos_matriculacion 
                (marca_modelo, cilindraje, subsegmento, total_matriculaciones)
                VALUES (?, ?, ?, ?)
            ''', (marca_modelo, safe_int(cilindraje), subsegmento, total))
            count += 1
    
    conn.commit()
    conn.close()
    wb.close()
    print(f"    [OK] {count} motos importadas")

def mostrar_resumen():
    """Muestra resumen de datos importados"""
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
    print("\n" + "="*60)
    print("RESUMEN DE DATOS IMPORTADOS")
    print("="*60)
    
    # EXTREME
    cursor.execute('SELECT COUNT(*) FROM llantas_extreme')
    total_extreme = cursor.fetchone()[0]
    cursor.execute('SELECT COUNT(DISTINCT medida) FROM llantas_extreme')
    medidas_extreme = cursor.fetchone()[0]
    print(f"\nLLANTAS EXTREME:")
    print(f"   Total: {total_extreme}")
    print(f"   Medidas unicas: {medidas_extreme}")
    
    cursor.execute('SELECT tipo, COUNT(*) FROM llantas_extreme GROUP BY tipo')
    for tipo, cant in cursor.fetchall():
        print(f"   - {tipo or 'Sin tipo'}: {cant}")
    
    # TIMSUN
    cursor.execute('SELECT COUNT(*) FROM llantas_timsun')
    total_timsun = cursor.fetchone()[0]
    cursor.execute('SELECT COUNT(DISTINCT medida) FROM llantas_timsun')
    medidas_timsun = cursor.fetchone()[0]
    print(f"\nLLANTAS TIMSUN:")
    print(f"   Total: {total_timsun}")
    print(f"   Medidas unicas: {medidas_timsun}")
    
    cursor.execute('SELECT tipo, COUNT(*) FROM llantas_timsun GROUP BY tipo')
    for tipo, cant in cursor.fetchall():
        print(f"   - {tipo or 'Sin tipo'}: {cant}")
    
    # Comparacion
    cursor.execute('''
        SELECT COUNT(DISTINCT medida) FROM llantas_timsun 
        WHERE medida NOT IN (SELECT DISTINCT medida FROM llantas_extreme)
    ''')
    faltantes = cursor.fetchone()[0]
    print(f"\nCOMPARACION:")
    print(f"   Medidas que TIMSUN tiene y tu NO: {faltantes}")
    
    # MOTOS
    cursor.execute('SELECT COUNT(*) FROM motos_matriculacion')
    total_motos = cursor.fetchone()[0]
    print(f"\nMOTOS MATRICULADAS: {total_motos}")
    
    conn.close()

if __name__ == '__main__':
    print("="*60)
    print("IMPORTADOR DE DATOS - SISTEMA DE LLANTAS")
    print("="*60)
    
    crear_base_datos()
    importar_extreme()
    importar_timsun()
    importar_matriculacion()
    mostrar_resumen()
    
    print("\n" + "="*60)
    print("IMPORTACION COMPLETADA!")
    print("="*60)
    print("\nAhora ejecuta: python app.py")
    print("Y abre en tu navegador: http://localhost:5000")
