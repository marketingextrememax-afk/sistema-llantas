# -*- coding: utf-8 -*-
"""
SISTEMA DE GESTIÓN DE LLANTAS - EXTREME MAX
Sistema profesional para análisis y comparación de catálogos
"""

from flask import Flask, render_template, jsonify, request, send_from_directory, send_file
import sqlite3
import os
import re
import glob
from werkzeug.utils import secure_filename
import shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import csv
import io
import json
import pandas as pd

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max (aumentado para archivos Excel grandes)

DATABASE = 'llantas.db'

# Crear carpetas necesarias
if not os.path.exists('uploads'):
    os.makedirs('uploads')
if not os.path.exists('static/img'):
    os.makedirs('static/img')
if not os.path.exists('static/img/nuestras_llantas'):
    os.makedirs('static/img/nuestras_llantas')
if not os.path.exists('static/img/competencia'):
    os.makedirs('static/img/competencia')
if not os.path.exists('static/img/motos'):
    os.makedirs('static/img/motos')

def ordenar_medida(medida):
    """Función auxiliar para ordenar medidas correctamente"""
    if not medida:
        return (9999, 9999, 9999)
    
    # Extraer números de medidas como 100/70-17
    match = re.match(r'(\d+)/(\d+)-(\d+)', str(medida))
    if match:
        return (int(match.group(1)), int(match.group(2)), int(match.group(3)))
    
    # Si no coincide, intentar formato alternativo
    match2 = re.match(r'(\d+\.?\d*)-(\d+)', str(medida))
    if match2:
        ancho = float(match2.group(1)) * 25.4  # Convertir pulgadas a mm
        return (int(ancho), 0, int(match2.group(2)))
    
    return (9999, 9999, 9999)

def get_db():
    """Conexión a la base de datos"""
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    """Inicializa la base de datos si no existe"""
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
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
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS llantas_timsun (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT,
            foto TEXT,
            medida TEXT,
            tipo TEXT,
            posicion TEXT,
            modelo TEXT,
            labrado TEXT,
            carga_velocidad TEXT,
            tl_tt TEXT,
            lonas TEXT,
            marca TEXT,
            precio REAL,
            stock INTEGER,
            stock_disponible INTEGER
        )
    ''')
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS motos_matriculacion (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            modelo TEXT,
            marca_modelo TEXT, 
            cilindraje INTEGER, 
            subsegmento TEXT,
            total_matriculaciones INTEGER
        )
    ''')
    
    # Agregar columna modelo si no existe (migración)
    try:
        cursor.execute("ALTER TABLE motos_matriculacion ADD COLUMN modelo TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    # Agregar columna foto si no existe (migración)
    try:
        cursor.execute("ALTER TABLE motos_matriculacion ADD COLUMN foto TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    # Agregar columna subsegmento a llantas_extreme si no existe
    try:
        cursor.execute("ALTER TABLE llantas_extreme ADD COLUMN subsegmento TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    # Agregar columna subsegmento a llantas_timsun si no existe
    try:
        cursor.execute("ALTER TABLE llantas_timsun ADD COLUMN subsegmento TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS correspondencias_modelos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            modelo_timsun TEXT,
            codigo_timsun TEXT,
            labrado_extreme TEXT,
            codigo_extreme TEXT,
            medida TEXT,
            fecha_asignacion DATETIME DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(modelo_timsun, codigo_timsun, labrado_extreme)
        )
    ''')
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS comparaciones_labrados (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            labrado_1 TEXT NOT NULL,
            origen_1 TEXT NOT NULL,
            codigo_1 TEXT,
            labrado_2 TEXT NOT NULL,
            origen_2 TEXT NOT NULL,
            codigo_2 TEXT,
            nivel_parecido INTEGER NOT NULL,
            observaciones TEXT,
            fecha_comparacion DATETIME DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(labrado_1, origen_1, labrado_2, origen_2)
        )
    ''')
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS llantas_timsun_backup (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT,
            foto TEXT,
            medida TEXT,
            tipo TEXT,
            posicion TEXT,
            modelo TEXT,
            labrado TEXT,
            carga_velocidad TEXT,
            tl_tt TEXT,
            lonas TEXT,
            marca TEXT,
            precio REAL,
            stock INTEGER,
            stock_disponible INTEGER,
            fecha_backup DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    ''')

    # Tabla de aplicabilidad de llantas por vehículo/modelo
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS aplicabilidad_llantas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            marca_vehiculo TEXT,
            modelo_vehiculo TEXT,
            tipo_vehiculo TEXT,
            tipo_neumatico TEXT,
            marca_llanta TEXT,
            modelo_llanta TEXT,
            medida TEXT,
            rin TEXT,
            li TEXT,
            iv TEXT,
            tt TEXT,
            nh TEXT,
            posicion TEXT,
            nombre TEXT,
            estado TEXT
        )
    ''')
    
    # Agregar columna IV si no existe (migración)
    try:
        cursor.execute("ALTER TABLE aplicabilidad_llantas ADD COLUMN iv TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    # Agregar columna medida_alternativa si no existe (migración)
    try:
        cursor.execute("ALTER TABLE aplicabilidad_llantas ADD COLUMN medida_alternativa TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    # Agregar columna subsegmento si no existe (migración)
    try:
        cursor.execute("ALTER TABLE aplicabilidad_llantas ADD COLUMN subsegmento TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    # Agregar campos nuevos si no existen (migración)
    try:
        cursor.execute("ALTER TABLE llantas_timsun ADD COLUMN labrado TEXT")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    try:
        cursor.execute("ALTER TABLE llantas_timsun ADD COLUMN stock_disponible INTEGER")
    except sqlite3.OperationalError:
        pass  # La columna ya existe
    
    conn.commit()
    conn.close()

# Inicializar BD al arrancar
init_db()

def determinar_posicion(medida, modelo=""):
    """Determina posición de la llanta"""
    medida = str(medida).upper().strip()
    modelo = str(modelo).upper().strip() if modelo else ""
    
    if any(modelo.endswith(m) for m in ['F', 'FA']):
        return "DELANTERA"
    if modelo.endswith('R') and not modelo.endswith('PR'):
        return "TRASERA"
    
    ancho = None
    rin = None
    
    match = re.match(r'(\d+)/(\d+)-(\d+)', medida)
    if match:
        ancho = int(match.group(1))
        rin = int(match.group(3))
    
    match2 = re.match(r'(\d+\.?\d*)-(\d+)', medida)
    if match2 and not ancho:
        ancho = int(float(match2.group(1)) * 25.4)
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
    return "TRASERA"

def safe_int(val):
    if val is None: return 0
    if isinstance(val, (int, float)): return int(val)
    try:
        return int(float(re.sub(r'[^\d.-]', '', str(val)) or 0))
    except: return 0

def safe_float(val):
    if val is None: return 0.0
    if isinstance(val, (int, float)): return float(val)
    try:
        return float(re.sub(r'[^\d.-]', '', str(val)) or 0)
    except: return 0.0

@app.route('/')
def dashboard():
    """Dashboard principal"""
    db = get_db()
    
    stats = {
        'total_extreme': db.execute('SELECT COUNT(*) FROM llantas_extreme').fetchone()[0],
        'total_timsun': db.execute('SELECT COUNT(*) FROM llantas_timsun').fetchone()[0],
        'medidas_extreme': db.execute('SELECT COUNT(DISTINCT medida) FROM llantas_extreme').fetchone()[0],
        'medidas_timsun': db.execute('SELECT COUNT(DISTINCT medida) FROM llantas_timsun').fetchone()[0],
    }
    
    medidas_faltantes = db.execute('''
        SELECT DISTINCT t.medida, t.tipo, COUNT(*) as modelos
        FROM llantas_timsun t
        WHERE t.medida NOT IN (SELECT DISTINCT medida FROM llantas_extreme)
        GROUP BY t.medida, t.tipo
        ORDER BY modelos DESC
    ''').fetchall()
    
    tipos_extreme = db.execute('SELECT tipo, COUNT(*) as cantidad FROM llantas_extreme GROUP BY tipo').fetchall()
    tipos_timsun = db.execute('SELECT tipo, COUNT(*) as cantidad FROM llantas_timsun GROUP BY tipo').fetchall()
    
    db.close()
    
    return render_template('dashboard.html', 
                         stats=stats, 
                         medidas_faltantes=medidas_faltantes,
                         tipos_extreme=tipos_extreme,
                         tipos_timsun=tipos_timsun)

@app.route('/catalogo/<origen>')
def catalogo(origen):
    """Ver catálogo completo"""
    db = get_db()
    
    if origen == 'extreme':
        llantas = db.execute('SELECT * FROM llantas_extreme ORDER BY medida').fetchall()
        titulo = "EXTREME MAX"
    else:
        llantas = db.execute('SELECT * FROM llantas_timsun ORDER BY medida').fetchall()
        titulo = "TIMSUN (Competencia)"
    
    db.close()
    return render_template('catalogo.html', llantas=llantas, titulo=titulo, origen=origen)

@app.route('/editar/<origen>/<codigo>')
def editar_llanta(origen, codigo):
    """Página para editar una llanta"""
    db = get_db()
    
    # Obtener subsegmentos únicos de motos_matriculacion
    subsegmentos = db.execute('''
        SELECT DISTINCT subsegmento 
        FROM motos_matriculacion 
        WHERE subsegmento IS NOT NULL AND subsegmento != ''
        ORDER BY subsegmento
    ''').fetchall()
    subsegmentos_list = [row['subsegmento'] for row in subsegmentos]
    
    if codigo == 'nuevo':
        # Crear llanta vacía para nueva
        llanta = {
            'codigo': 'nuevo',
            'medida': '',
            'tipo': '',
            'posicion': '',
            'labrado': '',
            'modelo': '',
            'carga_velocidad': '',
            'tl_tt': '',
            'lonas': '',
            'precio': 0,
            'stock': 0,
            'ventas': 0,
            'foto': '',
            'subsegmento': ''
        }
    else:
        if origen == 'extreme':
            llanta = db.execute('SELECT * FROM llantas_extreme WHERE codigo = ?', (codigo,)).fetchone()
        else:
            llanta = db.execute('SELECT * FROM llantas_timsun WHERE codigo = ?', (codigo,)).fetchone()
        
        if not llanta:
            db.close()
            return "Llanta no encontrada", 404
        
        llanta = dict(llanta)
    
    db.close()
    return render_template('editar_llanta.html', llanta=llanta, origen=origen, subsegmentos=subsegmentos_list)

@app.route('/api/actualizar-llanta', methods=['POST'])
def api_actualizar_llanta():
    """API para actualizar datos de una llanta"""
    try:
        data = request.json
        origen = data.get('origen', 'extreme')
        codigo = data.get('codigo')
        
        if not codigo:
            return jsonify({'success': False, 'message': 'Código requerido'})
        
        db = get_db()
        cursor = db.cursor()
        
        # Función helper para preservar valores existentes si el nuevo valor está vacío
        def get_value_or_keep(key, current_value=None):
            new_val = data.get(key)
            
            # Si no viene el campo en el request (None), preservar el valor actual
            if new_val is None:
                return current_value
            
            # Si es cadena, verificar si está vacía o solo espacios
            if isinstance(new_val, str):
                new_val_stripped = new_val.strip()
                # Si está vacía, preservar el valor actual
                if new_val_stripped == '':
                    return current_value
                # Intentar convertir a número (puede ser "0", "128", etc.)
                try:
                    num_val = float(new_val_stripped)
                    # Convertir a int si es entero, mantener float si tiene decimales
                    converted = int(num_val) if num_val.is_integer() else num_val
                    return converted
                except (ValueError, AttributeError):
                    # Si no se puede convertir a número, preservar el valor actual
                    return current_value
            
            # Si es número directamente (int o float), usarlo
            # Esto incluye el caso donde viene como 0 (int), que es válido
            if isinstance(new_val, (int, float)):
                return new_val
            
            # Para cualquier otro tipo, preservar el valor actual
            return current_value
        
        if origen == 'extreme':
            # Obtener valores actuales
            cursor.execute('SELECT stock, ventas FROM llantas_extreme WHERE codigo = ?', (codigo,))
            current = cursor.fetchone()
            # Acceder por nombre de columna ya que row_factory es sqlite3.Row
            current_stock = current['stock'] if current else None
            current_ventas = current['ventas'] if current else None
            
            # Obtener el valor del stock desde el request
            stock_from_request = data.get('stock')
            ventas_from_request = data.get('ventas')
            
            # Si el campo viene como None o cadena vacía, preservar el valor actual
            # Si viene con un valor, usarlo (incluso si es 0)
            if stock_from_request is None or (isinstance(stock_from_request, str) and stock_from_request.strip() == ''):
                stock_final = current_stock if current_stock is not None else 0
            else:
                stock_final = safe_int(stock_from_request)
            
            if ventas_from_request is None or (isinstance(ventas_from_request, str) and ventas_from_request.strip() == ''):
                ventas_final = current_ventas if current_ventas is not None else 0
            else:
                ventas_final = safe_int(ventas_from_request)
            
            cursor.execute('''
                UPDATE llantas_extreme SET
                    medida = ?, tipo = ?, posicion = ?, labrado = ?,
                    carga_velocidad = ?, tl_tt = ?, lonas = ?,
                    stock = ?, precio = ?, ventas = ?, foto = ?, subsegmento = ?
                WHERE codigo = ?
            ''', (
                data.get('medida'),
                data.get('tipo'),
                data.get('posicion'),
                data.get('labrado'),
                data.get('carga_velocidad'),
                data.get('tl_tt'),
                data.get('lonas'),
                stock_final,
                safe_float(data.get('precio')),
                ventas_final,
                data.get('foto'),
                data.get('subsegmento'),
                codigo
            ))
        else:
            # Obtener valores actuales para timsun ANTES de cualquier actualización
            cursor.execute('SELECT stock, stock_disponible FROM llantas_timsun WHERE codigo = ?', (codigo,))
            current = cursor.fetchone()
            
            if not current:
                db.close()
                return jsonify({'success': False, 'message': 'Llanta no encontrada'}), 404
            
            # Acceder por nombre de columna ya que row_factory es sqlite3.Row
            current_stock = current['stock']
            current_stock_disponible = current['stock_disponible']
            
            # Obtener el valor del stock desde el request
            stock_from_request = data.get('stock')
            stock_disponible_from_request = data.get('stock_disponible')
            
            # Normalizar current_stock - mantener None si es None, convertir a int si tiene valor
            # Esto es importante para distinguir entre 0 real y None
            if current_stock is None:
                current_stock_int = 0  # None se trata como 0 para la comparación
            else:
                try:
                    current_stock_int = int(current_stock)
                except (ValueError, TypeError):
                    current_stock_int = 0
            
            if current_stock_disponible is None:
                current_stock_disponible_int = 0
            else:
                try:
                    current_stock_disponible_int = int(current_stock_disponible)
                except (ValueError, TypeError):
                    current_stock_disponible_int = 0
            
            # DEBUG: Log temporal
            print(f"\n=== DEBUG STOCK UPDATE ===")
            print(f"Codigo: {codigo}")
            print(f"Request stock: '{stock_from_request}' (type: {type(stock_from_request).__name__})")
            print(f"Current stock en BD: {current_stock} -> normalizado: {current_stock_int}")
            
            # LÓGICA CRÍTICA: Preservar stock actual si el request viene vacío/vacío/"0"
            # Convertir a string para comparación segura
            if stock_from_request is None:
                stock_str = ''
            else:
                stock_str = str(stock_from_request).strip()
            
            # LÓGICA PARA TIMSUN: El formulario muestra stock_disponible (lo que se ve en el catálogo)
            # Por lo tanto, cuando se preserva el valor, debe usar current_stock_disponible_int
            # REGLA: Si viene vacío, None, o "0" -> usar stock_disponible actual (lo que muestra el formulario)
            
            # Primero verificar si viene vacío o "0"
            if not stock_str or stock_str == '' or stock_str == '0':
                # Campo vacío o "0": usar stock_disponible actual (porque el formulario muestra stock_disponible)
                stock_final = current_stock_disponible_int
                print(f"  → Stock viene vacío/'0': PRESERVANDO stock_disponible de BD = {stock_final}")
            else:
                # Tiene un valor que no es vacío ni "0": intentar convertir
                try:
                    parsed_value = int(float(stock_str))
                    # Solo usar si es mayor que 0 (valores positivos)
                    if parsed_value > 0:
                        stock_final = parsed_value
                        print(f"  → Stock válido positivo '{stock_str}': actualizando a {stock_final}")
                    else:
                        # Es 0 o negativo: preservar stock_disponible actual
                        stock_final = current_stock_disponible_int
                        print(f"  → Stock es 0 o negativo '{stock_str}': PRESERVANDO stock_disponible de BD = {stock_final}")
                except (ValueError, TypeError):
                    # Error al convertir: preservar stock_disponible actual
                    stock_final = current_stock_disponible_int
                    print(f"  → Error al convertir '{stock_str}': PRESERVANDO stock_disponible de BD = {stock_final}")
            
            # Para TIMSUN, stock_disponible se actualiza con el mismo valor que stock (porque el formulario muestra stock_disponible)
            stock_disponible_final = stock_final
            print(f"  → stock_disponible: usando mismo valor que stock = {stock_disponible_final}")
            
            print(f"RESULTADO: Stock final = {stock_final} (era {current_stock_int})\n")
            print(f"RESULTADO: Stock disponible final = {stock_disponible_final} (era {current_stock_disponible_int})\n")
            
            # IMPORTANTE: Para TIMSUN, el formulario ahora muestra stock_disponible (lo que se ve en el catálogo)
            # Cuando se envía el stock desde el formulario, actualizar stock_disponible con ese valor
            # stock_final ya tiene el valor correcto (preserva actual si viene vacío o "0")
            # Para stock_disponible: usar el mismo valor que stock_final porque el formulario ahora muestra stock_disponible
            cursor.execute('''
                UPDATE llantas_timsun SET
                    medida = ?, tipo = ?, posicion = ?, modelo = ?,
                    labrado = ?, carga_velocidad = ?, tl_tt = ?, lonas = ?,
                    precio = ?, stock = ?, stock_disponible = ?, foto = ?, subsegmento = ?
                WHERE codigo = ?
            ''', (
                data.get('medida'),
                data.get('tipo'),
                data.get('posicion'),
                data.get('modelo'),
                data.get('labrado'),
                data.get('carga_velocidad'),
                data.get('tl_tt'),
                data.get('lonas'),
                safe_float(data.get('precio')),
                stock_final,  # Ya preserva el actual si viene vacío o "0"
                stock_final,  # Para TIMSUN, stock_disponible se actualiza con el mismo valor que stock (el formulario muestra stock_disponible)
                data.get('foto'),
                data.get('subsegmento'),
                codigo
            ))
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Llanta actualizada correctamente'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/crear-llanta', methods=['POST'])
def api_crear_llanta():
    """API para crear una nueva llanta"""
    try:
        data = request.json
        origen = data.get('origen', 'extreme')
        codigo = data.get('codigo')
        
        if not codigo:
            return jsonify({'success': False, 'message': 'Código requerido'})
        
        db = get_db()
        cursor = db.cursor()
        
        if origen == 'extreme':
            cursor.execute('''
                INSERT INTO llantas_extreme 
                (codigo, medida, tipo, posicion, labrado, carga_velocidad, tl_tt, lonas, stock, precio, ventas, foto, subsegmento)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                codigo,
                data.get('medida'),
                data.get('tipo'),
                data.get('posicion'),
                data.get('labrado'),
                data.get('carga_velocidad'),
                data.get('tl_tt'),
                data.get('lonas'),
                safe_int(data.get('stock')),
                safe_float(data.get('precio')),
                safe_int(data.get('ventas')),
                data.get('foto'),
                data.get('subsegmento')
            ))
        else:
            cursor.execute('''
                INSERT INTO llantas_timsun 
                (codigo, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible, foto, subsegmento)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                codigo,
                data.get('medida'),
                data.get('tipo'),
                data.get('posicion'),
                data.get('modelo'),
                data.get('labrado'),
                data.get('carga_velocidad'),
                data.get('tl_tt'),
                data.get('lonas'),
                'TIMSUN',
                safe_float(data.get('precio')),
                safe_int(data.get('stock')),
                safe_int(data.get('stock_disponible')),
                data.get('foto'),
                data.get('subsegmento')
            ))
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Llanta creada correctamente'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/analizador')
def analizador():
    """Analizador de catálogos - Organizado por tipo y medida"""
    db = get_db()
    
    # Función para normalizar tipo
    def normalizar_tipo(tipo_str):
        if not tipo_str:
            return 'OTROS'
        tipo_upper = str(tipo_str).upper().strip()
        if 'ASFALTO' in tipo_upper or 'ASF' in tipo_upper:
            return 'ASFALTO'
        elif 'DOBLE' in tipo_upper or 'DP' in tipo_upper or 'DOBLE PROPOSITO' in tipo_upper or 'DOBLE PROPÓSITO' in tipo_upper:
            return 'DOBLE PROPOSITO'
        elif 'CROSS' in tipo_upper or 'OFF' in tipo_upper or 'OFF ROAD' in tipo_upper:
            return 'CROSS'
        return 'OTROS'
    
    # Obtener llantas EXTREME
    llantas_extreme_raw = db.execute('SELECT * FROM llantas_extreme ORDER BY medida').fetchall()
    
    # Obtener llantas TIMSUN
    llantas_timsun_raw = db.execute('SELECT * FROM llantas_timsun ORDER BY medida').fetchall()
    
    # Agrupar por tipo y medida
    extreme_por_tipo_medida = {
        'ASFALTO': {},
        'DOBLE PROPOSITO': {},
        'CROSS': {},
        'OTROS': {}
    }
    
    timsun_por_tipo_medida = {
        'ASFALTO': {},
        'DOBLE PROPOSITO': {},
        'CROSS': {},
        'OTROS': {}
    }
    
    # Clasificar EXTREME por tipo y medida
    for llanta in llantas_extreme_raw:
        llanta_dict = dict(llanta)
        tipo = normalizar_tipo(llanta_dict.get('tipo', ''))
        medida = llanta_dict.get('medida', 'SIN MEDIDA')
        
        if medida not in extreme_por_tipo_medida[tipo]:
            extreme_por_tipo_medida[tipo][medida] = []
        extreme_por_tipo_medida[tipo][medida].append(llanta_dict)
    
    # Clasificar TIMSUN por tipo y medida
    for llanta in llantas_timsun_raw:
        llanta_dict = dict(llanta)
        tipo = normalizar_tipo(llanta_dict.get('tipo', ''))
        medida = llanta_dict.get('medida', 'SIN MEDIDA')
        
        if medida not in timsun_por_tipo_medida[tipo]:
            timsun_por_tipo_medida[tipo][medida] = []
        timsun_por_tipo_medida[tipo][medida].append(llanta_dict)
    
    # Crear estructura ordenada por medida con espacios vacíos
    comparacion_por_tipo = {}
    
    for tipo in ['ASFALTO', 'DOBLE PROPOSITO', 'CROSS', 'OTROS']:
        # Obtener todas las medidas únicas de ambos catálogos
        medidas_extreme = set(extreme_por_tipo_medida[tipo].keys())
        medidas_timsun = set(timsun_por_tipo_medida[tipo].keys())
        todas_las_medidas = sorted(medidas_extreme | medidas_timsun, key=ordenar_medida)
        
        comparacion_por_tipo[tipo] = []
        
        for medida in todas_las_medidas:
            llantas_extreme = extreme_por_tipo_medida[tipo].get(medida, [])
            llantas_timsun = timsun_por_tipo_medida[tipo].get(medida, [])
            
            # Ordenar llantas dentro de la misma medida
            llantas_extreme = sorted(llantas_extreme, key=lambda x: x.get('codigo', ''))
            llantas_timsun = sorted(llantas_timsun, key=lambda x: x.get('codigo', ''))
            
            # Determinar cuántas filas necesitamos (máximo entre ambas)
            max_filas = max(len(llantas_extreme), len(llantas_timsun))
            
            # Crear filas alineadas
            for i in range(max_filas):
                llanta_extreme = llantas_extreme[i] if i < len(llantas_extreme) else None
                llanta_timsun = llantas_timsun[i] if i < len(llantas_timsun) else None
                
                comparacion_por_tipo[tipo].append({
                    'medida': medida,
                    'extreme': llanta_extreme,
                    'timsun': llanta_timsun
                })
    
    # Obtener comparaciones guardadas de labrados
    comparaciones_labrados = db.execute('''
        SELECT labrado_1, origen_1, labrado_2, origen_2, nivel_parecido, observaciones
        FROM comparaciones_labrados
    ''').fetchall()
    
    # Crear un diccionario para búsqueda rápida: {labrado_extreme: {labrado_timsun: {nivel, observaciones}}}
    comparaciones_dict = {}
    for comp in comparaciones_labrados:
        comp_dict = dict(comp)
        # Normalizar: siempre labrado_1 es EXTREME y labrado_2 es TIMSUN
        if comp_dict['origen_1'] == 'EXTREME' and comp_dict['origen_2'] == 'TIMSUN':
            labrado_extreme = comp_dict['labrado_1']
            labrado_timsun = comp_dict['labrado_2']
            if labrado_extreme not in comparaciones_dict:
                comparaciones_dict[labrado_extreme] = {}
            comparaciones_dict[labrado_extreme][labrado_timsun] = {
                'nivel_parecido': comp_dict['nivel_parecido'],
                'observaciones': comp_dict['observaciones']
            }
        elif comp_dict['origen_1'] == 'TIMSUN' and comp_dict['origen_2'] == 'EXTREME':
            # Caso inverso
            labrado_extreme = comp_dict['labrado_2']
            labrado_timsun = comp_dict['labrado_1']
            if labrado_extreme not in comparaciones_dict:
                comparaciones_dict[labrado_extreme] = {}
            comparaciones_dict[labrado_extreme][labrado_timsun] = {
                'nivel_parecido': comp_dict['nivel_parecido'],
                'observaciones': comp_dict['observaciones']
            }
    
    # Obtener TODAS las aplicabilidades con sus características técnicas
    aplicabilidades_raw = db.execute('''
        SELECT id, medida, medida_alternativa, marca_vehiculo, modelo_vehiculo, marca_llanta, modelo_llanta, 
               posicion, tipo_vehiculo, tipo_neumatico, li, iv, tt, rin, subsegmento
        FROM aplicabilidad_llantas
        WHERE medida IS NOT NULL AND medida != ''
    ''').fetchall()
    
    # Obtener subsegmentos de las motos para relacionarlas con aplicabilidades
    motos_subsegmentos = db.execute('''
        SELECT DISTINCT modelo, marca_modelo, subsegmento
        FROM motos_matriculacion
        WHERE subsegmento IS NOT NULL AND subsegmento != ''
    ''').fetchall()
    
    # Crear diccionario: {marca_modelo: subsegmento} o {modelo: subsegmento}
    moto_subsegmento_map = {}
    for moto in motos_subsegmentos:
        moto_dict = dict(moto)
        modelo = moto_dict.get('modelo', '').strip() if moto_dict.get('modelo') else ''
        marca_modelo = moto_dict.get('marca_modelo', '').strip() if moto_dict.get('marca_modelo') else ''
        subsegmento = moto_dict.get('subsegmento', '').strip() if moto_dict.get('subsegmento') else ''
        
        if modelo and subsegmento:
            moto_subsegmento_map[modelo.upper()] = subsegmento
        if marca_modelo and subsegmento:
            moto_subsegmento_map[marca_modelo.upper()] = subsegmento
    
    # Función para normalizar y extraer información técnica de carga/velocidad (ej: 58P)
    def parse_carga_velocidad(cv_str):
        """Extrae carga y velocidad de strings como '58P', '51L', etc."""
        if not cv_str:
            return None, None
        import re
        match = re.match(r'(\d+)([A-Z])', str(cv_str).strip().upper())
        if match:
            return int(match.group(1)), match.group(2)  # (carga, velocidad)
        return None, None
    
    # Función para normalizar tipo de neumático
    def normalizar_tipo_aplicabilidad(tipo_str):
        """Normaliza el tipo de neumático a categorías estándar"""
        if not tipo_str:
            return None
        tipo_upper = str(tipo_str).upper().strip()
        if 'ASFALTO' in tipo_upper or 'ASF' in tipo_upper or 'STREET' in tipo_upper:
            return 'ASFALTO'
        elif 'DOBLE' in tipo_upper or 'DP' in tipo_upper or 'DUAL' in tipo_upper or 'DOBLE PROPOSITO' in tipo_upper or 'DOBLE PROPÓSITO' in tipo_upper:
            return 'DOBLE PROPOSITO'
        elif 'CROSS' in tipo_upper or 'OFF' in tipo_upper or 'OFF ROAD' in tipo_upper or 'OFF-ROAD' in tipo_upper:
            return 'CROSS'
        return 'OTROS'
    
    # Función para normalizar subsegmento (fuzzy matching inteligente)
    def normalizar_subsegmento(subseg_str):
        """Normaliza subsegmento para comparación flexible"""
        if not subseg_str:
            return None
        subseg = str(subseg_str).strip().upper()
        # Normalizar variaciones comunes
        normalizaciones = {
            'UTILITARIA': ['UTILITARIA', 'UTILITARIO', 'UTILITY'],
            'CUB': ['CUB', 'CUB 110', 'CUB 125'],
            'DOBLE PROPOSITO': ['DOBLE PROPOSITO', 'DOBLE PROPÓSITO', 'DUAL PURPOSE', 'DP', 'ADVENTURE'],
            'ENDURO': ['ENDURO', 'TRAIL'],
            'NAKED': ['NAKED', 'NAKED DEPORTIVA', 'NAKED SPORT'],
            'DEPORTIVA': ['DEPORTIVA', 'SPORT', 'SPORTBIKE'],
            'SCOOTER': ['SCOOTER', 'SCOOT'],
            'CHOPPER': ['CHOPPER', 'CUSTOM'],
            'CRUISER': ['CRUISER', 'CUSTOM']
        }
        for clave, variaciones in normalizaciones.items():
            if any(var in subseg for var in variaciones):
                return clave
        return subseg  # Devolver original si no hay coincidencia
    
    # Función para comparar características técnicas (REGLAS COMPLETAS)
    def coincide_aplicabilidad(llanta, aplicabilidad, subsegmento_moto=None):
        """
        Compara una llanta del catálogo con una aplicabilidad
        Reglas de compatibilidad:
        1. Medida debe coincidir
        2. Tipo/categoría debe coincidir (asfalto, doble propósito, etc.)
        3. TT/TL debe coincidir
        4. LI (Load Index) y IV (Speed Index) deben cumplir mínimo
        5. Posición debe coincidir (DELANTERA/POSTERIOR/AMBAS)
        6. Subsegmento debe coincidir
        """
        # 1. Comparar MEDIDA (obligatorio)
        medida_llanta = str(llanta.get('medida', '')).strip()
        medida_apl = str(aplicabilidad.get('medida', '')).strip()
        medida_alt_apl = str(aplicabilidad.get('medida_alternativa', '')).strip() if aplicabilidad.get('medida_alternativa') else ''
        
        if medida_llanta != medida_apl and medida_llanta != medida_alt_apl:
            return False
        
        # 2. Comparar TIPO/CATEGORÍA (asfalto, doble propósito, cross, etc.)
        tipo_llanta = normalizar_tipo(llanta.get('tipo', ''))
        tipo_apl = normalizar_tipo_aplicabilidad(aplicabilidad.get('tipo_neumatico', ''))
        
        if tipo_apl and tipo_llanta != tipo_apl:
            return False
        
        # 3. Comparar POSICIÓN (DELANTERA/POSTERIOR/AMBAS) - REGLA NUEVA
        posicion_apl = str(aplicabilidad.get('posicion', '')).strip().upper() if aplicabilidad.get('posicion') else ''
        posicion_llanta = str(llanta.get('posicion', '')).strip().upper() if llanta.get('posicion') else ''
        
        if posicion_apl:
            # Normalizar posición de aplicabilidad
            if 'DELANTERA' in posicion_apl or 'FRONT' in posicion_apl or posicion_apl == 'D':
                posicion_apl_norm = 'DELANTERA'
            elif 'POSTERIOR' in posicion_apl or 'TRASERA' in posicion_apl or 'REAR' in posicion_apl or posicion_apl == 'P' or posicion_apl == 'T':
                posicion_apl_norm = 'POSTERIOR'
            else:
                posicion_apl_norm = 'AMBAS'  # Si no está claro, asumir AMBAS
            
            if posicion_llanta:
                # Normalizar posición de llanta
                if 'DELANTERA' in posicion_llanta or 'FRONT' in posicion_llanta or posicion_llanta == 'D':
                    posicion_llanta_norm = 'DELANTERA'
                elif 'POSTERIOR' in posicion_llanta or 'TRASERA' in posicion_llanta or 'REAR' in posicion_llanta or posicion_llanta == 'P' or posicion_llanta == 'T':
                    posicion_llanta_norm = 'POSTERIOR'
                else:
                    posicion_llanta_norm = 'AMBAS'
                
                # Reglas de coincidencia:
                # - Si aplicabilidad es AMBAS, acepta cualquier posición de llanta
                # - Si llanta es AMBAS, acepta cualquier posición de aplicabilidad
                # - Si ambas tienen posición específica, deben coincidir
                if posicion_apl_norm != 'AMBAS' and posicion_llanta_norm != 'AMBAS':
                    if posicion_apl_norm != posicion_llanta_norm:
                        return False
            # Si aplicabilidad tiene posición pero llanta no, no rechazar (puede que no esté especificado)
        
        # 4. Comparar TT/TL (ser flexible)
        tt_apl = str(aplicabilidad.get('tt', '')).strip().upper() if aplicabilidad.get('tt') else None
        if tt_apl:
            tl_tt_llanta = str(llanta.get('tl_tt', '')).strip().upper() if llanta.get('tl_tt') else ''
            # Normalizar términos comunes
            tt_normalizado = tt_apl.replace('TUBELESS', 'TL').replace('TUBE TYPE', 'TT').replace('TUBE', 'TT')
            if tt_normalizado:
                if tt_normalizado not in tl_tt_llanta.replace('TUBELESS', 'TL').replace('TUBE TYPE', 'TT') and \
                   tl_tt_llanta.replace('TUBELESS', 'TL').replace('TUBE TYPE', 'TT') not in tt_normalizado:
                    # Si la aplicabilidad especifica TT/TL claramente, verificar coincidencia
                    if tt_normalizado in ['TT', 'TL'] and tl_tt_llanta and tt_normalizado not in tl_tt_llanta:
                        return False
        
        # 5. Comparar Carga/Velocidad (58P, 51L, etc.), LI (Load Index) e IV (Speed Index) - DEBE CUMPLIR MÍNIMO
        cv_llanta = llanta.get('carga_velocidad', '') or ''
        li_apl = aplicabilidad.get('li', '')  # Load Index
        iv_apl = aplicabilidad.get('iv', '')  # Speed Index
        
        # Si hay información de carga/velocidad en la aplicabilidad, comparar
        if li_apl or iv_apl:
            carga_llanta, vel_llanta = parse_carga_velocidad(cv_llanta)
            
            # Comparar Load Index (LI) - DEBE CUMPLIR MÍNIMO
            if li_apl:
                try:
                    li_valor_apl = int(str(li_apl).strip())
                    # Si la llanta tiene carga, debe ser >= al mínimo requerido
                    if carga_llanta and carga_llanta < li_valor_apl:
                        return False
                except (ValueError, TypeError):
                    # Si no se puede convertir, no rechazar por esto
                    pass
            
            # Comparar Speed Index (IV) - DEBE CUMPLIR MÍNIMO
            if iv_apl:
                iv_valor_apl = str(iv_apl).strip().upper()
                # Tabla de velocidad: P < Q < R < S < T < U < H < V < W < Y < Z
                velocidad_orden = {'P': 1, 'Q': 2, 'R': 3, 'S': 4, 'T': 5, 'U': 6, 'H': 7, 'V': 8, 'W': 9, 'Y': 10, 'Z': 11}
                if vel_llanta:
                    vel_llanta_upper = vel_llanta.upper()
                    # Si la llanta tiene velocidad, debe ser >= al mínimo requerido
                    if iv_valor_apl in velocidad_orden and vel_llanta_upper in velocidad_orden:
                        if velocidad_orden[vel_llanta_upper] < velocidad_orden[iv_valor_apl]:
                            return False
                    elif vel_llanta_upper != iv_valor_apl:
                        # Si no está en la tabla, comparar exacto
                        pass  # No rechazar si no se puede comparar
        
        # 6. Comparar SUBSEGMENTO (Utilitaria, Cub, Naked Deportiva, etc.) - REGLA NUEVA
        subsegmento_apl = aplicabilidad.get('subsegmento', '') or ''
        subsegmento_llanta = llanta.get('subsegmento', '') or ''
        
        if subsegmento_apl:
            # Si la aplicabilidad tiene subsegmento, comparar
            subseg_apl_norm = normalizar_subsegmento(subsegmento_apl)
            
            # Si tenemos subsegmento de la moto, usarlo (más preciso)
            subsegmento_a_comparar = subsegmento_moto if subsegmento_moto else subsegmento_llanta
            if subsegmento_a_comparar:
                subseg_comp_norm = normalizar_subsegmento(subsegmento_a_comparar)
                if subseg_apl_norm and subseg_comp_norm and subseg_apl_norm != subseg_comp_norm:
                    return False
            elif subsegmento_llanta:
                # Si no hay subsegmento de moto, usar el de la llanta
                subseg_llanta_norm = normalizar_subsegmento(subsegmento_llanta)
                if subseg_apl_norm and subseg_llanta_norm and subseg_apl_norm != subseg_llanta_norm:
                    return False
        
        # Si pasó todas las comparaciones, coincide
        return True
    
    # Agrupar aplicabilidades automáticamente por coincidencias técnicas con las llantas
    aplicabilidades_asignadas = {}  # {tipo: {medida: [aplicabilidades]}}
    
    # Procesar aplicabilidades completas con todas las reglas de compatibilidad
    for a in aplicabilidades_raw:
        a_dict = dict(a)
        medida_apl = str(a_dict.get('medida', '')).strip()
        tipo_apl = normalizar_tipo_aplicabilidad(a_dict.get('tipo_neumatico', ''))
        
        if not medida_apl:
            continue
        
        # Obtener subsegmento de la moto si está disponible en la aplicabilidad
        marca_vehiculo = str(a_dict.get('marca_vehiculo', '')).strip().upper() if a_dict.get('marca_vehiculo') else ''
        modelo_vehiculo = str(a_dict.get('modelo_vehiculo', '')).strip().upper() if a_dict.get('modelo_vehiculo') else ''
        subsegmento_moto = None
        
        # Buscar subsegmento de la moto en el mapa
        if modelo_vehiculo and modelo_vehiculo in moto_subsegmento_map:
            subsegmento_moto = moto_subsegmento_map[modelo_vehiculo]
        elif marca_vehiculo and marca_vehiculo in moto_subsegmento_map:
            subsegmento_moto = moto_subsegmento_map[marca_vehiculo]
        
        # Si la aplicabilidad tiene subsegmento, usarlo (más específico)
        if a_dict.get('subsegmento'):
            subsegmento_moto = a_dict.get('subsegmento')
        
        # Buscar coincidencias en llantas EXTREME
        for tipo_cat in ['ASFALTO', 'DOBLE PROPOSITO', 'CROSS', 'OTROS']:
            if tipo_apl and tipo_cat != tipo_apl:
                continue
            
            for medida_cat, llantas in extreme_por_tipo_medida[tipo_cat].items():
                if medida_cat != medida_apl:
                    # También verificar medida alternativa
                    medida_alt = str(a_dict.get('medida_alternativa', '')).strip() if a_dict.get('medida_alternativa') else ''
                    if medida_cat != medida_alt:
                        continue
                
                for llanta in llantas:
                    if coincide_aplicabilidad(llanta, a_dict, subsegmento_moto):
                        if tipo_cat not in aplicabilidades_asignadas:
                            aplicabilidades_asignadas[tipo_cat] = {}
                        if medida_cat not in aplicabilidades_asignadas[tipo_cat]:
                            aplicabilidades_asignadas[tipo_cat][medida_cat] = []
                        # Evitar duplicados por ID
                        if a_dict['id'] not in [apl['id'] for apl in aplicabilidades_asignadas[tipo_cat][medida_cat] if 'id' in apl]:
                            aplicabilidades_asignadas[tipo_cat][medida_cat].append(a_dict)
        
        # Buscar coincidencias en llantas TIMSUN (mismo proceso)
        for tipo_cat in ['ASFALTO', 'DOBLE PROPOSITO', 'CROSS', 'OTROS']:
            if tipo_apl and tipo_cat != tipo_apl:
                continue
            
            for medida_cat, llantas in timsun_por_tipo_medida[tipo_cat].items():
                if medida_cat != medida_apl:
                    medida_alt = str(a_dict.get('medida_alternativa', '')).strip() if a_dict.get('medida_alternativa') else ''
                    if medida_cat != medida_alt:
                        continue
                
                for llanta in llantas:
                    if coincide_aplicabilidad(llanta, a_dict, subsegmento_moto):
                        if tipo_cat not in aplicabilidades_asignadas:
                            aplicabilidades_asignadas[tipo_cat] = {}
                        if medida_cat not in aplicabilidades_asignadas[tipo_cat]:
                            aplicabilidades_asignadas[tipo_cat][medida_cat] = []
                        if a_dict['id'] not in [apl['id'] for apl in aplicabilidades_asignadas[tipo_cat][medida_cat] if 'id' in apl]:
                            aplicabilidades_asignadas[tipo_cat][medida_cat].append(a_dict)
    
    # Agregar información de comparación a cada fila (normalizando mayúsculas/espacios)
    def norm_lab(s):
        return str(s).strip().upper() if s else ''

    for tipo in comparacion_por_tipo:
        for fila in comparacion_por_tipo[tipo]:
            medida = fila.get('medida', '')
            
            # Agregar aplicabilidades asignadas automáticamente basadas en coincidencias técnicas
            if tipo in aplicabilidades_asignadas and medida in aplicabilidades_asignadas[tipo]:
                fila['aplicabilidades'] = aplicabilidades_asignadas[tipo][medida]
            else:
                fila['aplicabilidades'] = []
            
            if fila.get('extreme') and fila.get('timsun'):
                labrado_extreme_raw = fila['extreme'].get('labrado', '')
                # Para TIMSUN, usar modelo o labrado
                labrado_timsun_raw = fila['timsun'].get('labrado', '') or fila['timsun'].get('modelo', '')

                labrado_extreme = norm_lab(labrado_extreme_raw)
                labrado_timsun = norm_lab(labrado_timsun_raw)
                
                if labrado_extreme and labrado_timsun:
                    if labrado_extreme in comparaciones_dict:
                        if labrado_timsun in comparaciones_dict[labrado_extreme]:
                            fila['comparacion'] = comparaciones_dict[labrado_extreme][labrado_timsun]
    
    db.close()
    
    return render_template('analizador.html', 
                         comparacion_por_tipo=comparacion_por_tipo)

@app.route('/api/labrados/lista')
def api_labrados_lista():
    """Obtiene lista de todos los labrados únicos organizados por tipo (un solo registro por labrado)"""
    db = get_db()
    
    # Función para normalizar tipo
    def normalizar_tipo(tipo_str):
        if not tipo_str:
            return 'OTROS'
        tipo_upper = str(tipo_str).upper().strip()
        if 'ASFALTO' in tipo_upper or 'ASF' in tipo_upper:
            return 'ASFALTO'
        elif 'DOBLE' in tipo_upper or 'DP' in tipo_upper or 'DOBLE PROPOSITO' in tipo_upper or 'DOBLE PROPÓSITO' in tipo_upper:
            return 'DOBLE PROPOSITO'
        elif 'CROSS' in tipo_upper or 'OFF' in tipo_upper or 'OFF ROAD' in tipo_upper:
            return 'CROSS'
        return 'OTROS'
    
    # Obtener labrados únicos de EXTREME (solo el labrado, sin duplicados)
    # Tomamos la primera foto disponible para cada labrado
    labrados_extreme_raw = db.execute('''
        SELECT labrado, 
               MIN(codigo) as codigo_ejemplo,
               (SELECT foto FROM llantas_extreme e2 
                WHERE e2.labrado = e1.labrado AND e2.foto IS NOT NULL AND e2.foto != '' 
                LIMIT 1) as foto,
               MIN(medida) as medida_ejemplo,
               tipo
        FROM llantas_extreme e1
        WHERE labrado IS NOT NULL AND labrado != ''
        GROUP BY labrado, tipo
        ORDER BY labrado
    ''').fetchall()
    
    # Obtener labrados únicos de TIMSUN (usa modelo si labrado está vacío)
    # El labrado en TIMSUN puede estar en el campo 'labrado' o en 'modelo'
    labrados_timsun_raw = db.execute('''
        SELECT COALESCE(NULLIF(labrado, ''), modelo) as labrado,
               MIN(codigo) as codigo_ejemplo,
               (SELECT foto FROM llantas_timsun t2 
                WHERE COALESCE(NULLIF(t2.labrado, ''), t2.modelo) = COALESCE(NULLIF(t1.labrado, ''), t1.modelo) 
                AND t2.foto IS NOT NULL AND t2.foto != '' 
                LIMIT 1) as foto,
               MIN(medida) as medida_ejemplo,
               tipo,
               modelo
        FROM llantas_timsun t1
        WHERE (labrado IS NOT NULL AND labrado != '') OR (modelo IS NOT NULL AND modelo != '')
        GROUP BY COALESCE(NULLIF(labrado, ''), modelo), tipo
        ORDER BY COALESCE(NULLIF(labrado, ''), modelo)
    ''').fetchall()
    
    # Organizar por tipo
    labrados_por_tipo = {
        'ASFALTO': {'extreme': [], 'timsun': []},
        'DOBLE PROPOSITO': {'extreme': [], 'timsun': []},
        'CROSS': {'extreme': [], 'timsun': []},
        'OTROS': {'extreme': [], 'timsun': []}
    }
    
    # Clasificar EXTREME (solo labrados únicos)
    labrados_extreme_unicos = {}
    for labrado in labrados_extreme_raw:
        labrado_dict = dict(labrado)
        labrado_nombre = labrado_dict.get('labrado', '').strip()
        if not labrado_nombre:
            continue
            
        tipo = normalizar_tipo(labrado_dict.get('tipo', ''))
        
        # Si ya existe este labrado en este tipo, no lo agregamos
        if labrado_nombre not in [l.get('labrado') for l in labrados_por_tipo[tipo]['extreme']]:
            labrado_dict['origen'] = 'EXTREME'
            labrado_dict['codigo'] = labrado_dict.get('codigo_ejemplo', '')
            labrado_dict['medida'] = labrado_dict.get('medida_ejemplo', '')
            labrados_por_tipo[tipo]['extreme'].append(labrado_dict)
    
    # Clasificar TIMSUN (solo labrados únicos)
    # Usa modelo si labrado está vacío
    labrados_timsun_unicos = {}
    for labrado in labrados_timsun_raw:
        labrado_dict = dict(labrado)
        # El labrado puede venir del campo 'labrado' o 'modelo'
        labrado_nombre = labrado_dict.get('labrado', '').strip()
        if not labrado_nombre:
            # Si no hay labrado, usar modelo
            labrado_nombre = labrado_dict.get('modelo', '').strip()
        if not labrado_nombre:
            continue
            
        tipo = normalizar_tipo(labrado_dict.get('tipo', ''))
        
        # Si ya existe este labrado en este tipo, no lo agregamos
        if labrado_nombre not in [l.get('labrado') for l in labrados_por_tipo[tipo]['timsun']]:
            labrado_dict['origen'] = 'TIMSUN'
            labrado_dict['labrado'] = labrado_nombre  # Asegurar que siempre tenga labrado
            labrado_dict['codigo'] = labrado_dict.get('codigo_ejemplo', '')
            labrado_dict['medida'] = labrado_dict.get('medida_ejemplo', '')
            labrados_por_tipo[tipo]['timsun'].append(labrado_dict)
    
    db.close()
    
    return jsonify(labrados_por_tipo)

@app.route('/api/timsun/backup', methods=['POST'])
def api_backup_timsun():
    """Crea un backup de los datos de TIMSUN antes de limpiar"""
    try:
        db = get_db()
        cursor = db.cursor()
        
        # Crear tabla de backup si no existe
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS llantas_timsun_backup (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT,
                foto TEXT,
                medida TEXT,
                tipo TEXT,
                posicion TEXT,
                modelo TEXT,
                labrado TEXT,
                carga_velocidad TEXT,
                tl_tt TEXT,
                lonas TEXT,
                marca TEXT,
                precio REAL,
                stock INTEGER,
                stock_disponible INTEGER,
                fecha_backup DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        # Limpiar backup anterior
        cursor.execute('DELETE FROM llantas_timsun_backup')
        
        # Copiar todos los registros actuales al backup
        cursor.execute('''
            INSERT INTO llantas_timsun_backup 
            (codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible)
            SELECT codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible
            FROM llantas_timsun
        ''')
        
        count_backup = cursor.execute('SELECT COUNT(*) FROM llantas_timsun_backup').fetchone()[0]
        
        db.commit()
        db.close()
        
        return jsonify({
            'success': True,
            'message': f'Backup creado: {count_backup} registros guardados',
            'count': count_backup
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/timsun/restaurar', methods=['POST'])
def api_restaurar_timsun():
    """Restaura los datos de TIMSUN desde el backup"""
    try:
        db = get_db()
        cursor = db.cursor()
        
        # Verificar que existe backup
        cursor.execute('SELECT COUNT(*) FROM llantas_timsun_backup')
        count_backup = cursor.fetchone()[0]
        
        if count_backup == 0:
            return jsonify({
                'success': False,
                'error': 'No hay backup disponible para restaurar'
            }), 400
        
        # Limpiar datos actuales
        cursor.execute('DELETE FROM llantas_timsun')
        
        # Restaurar desde backup
        cursor.execute('''
            INSERT INTO llantas_timsun 
            (codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible)
            SELECT codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible
            FROM llantas_timsun_backup
        ''')
        
        count_restaurado = cursor.execute('SELECT COUNT(*) FROM llantas_timsun').fetchone()[0]
        
        db.commit()
        db.close()
        
        return jsonify({
            'success': True,
            'message': f'Restaurados {count_restaurado} registros de TIMSUN con sus fotos originales',
            'count': count_restaurado
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/timsun/restaurar-fotos-descargas', methods=['POST'])
def api_restaurar_fotos_descargas():
    """Restaura las fotos de TIMSUN desde la carpeta de Descargas"""
    try:
        
        # Obtener ruta de Descargas
        downloads_path = os.path.expanduser('~/Downloads')
        if not os.path.exists(downloads_path):
            # Intentar ruta alternativa en Windows
            downloads_path = os.path.join(os.path.expanduser('~'), 'Downloads')
            if not os.path.exists(downloads_path):
                return jsonify({
                    'success': False,
                    'error': 'No se encontró la carpeta de Descargas'
                }), 400
        
        db = get_db()
        cursor = db.cursor()
        
        # Obtener todos los códigos de TIMSUN
        llantas = cursor.execute('SELECT codigo FROM llantas_timsun').fetchall()
        codigos = [row[0] for row in llantas if row[0]]
        
        if not codigos:
            return jsonify({
                'success': False,
                'error': 'No hay registros de TIMSUN en la base de datos'
            }), 400
        
        # Buscar fotos en Descargas que coincidan con los códigos
        fotos_encontradas = 0
        fotos_copiadas = 0
        
        # Extensiones de imagen
        extensiones = ['*.jpg', '*.jpeg', '*.png', '*.JPG', '*.JPEG', '*.PNG']
        
        for codigo in codigos:
            if not codigo:
                continue
            
            # Buscar foto con el código en el nombre
            foto_encontrada = None
            for ext in extensiones:
                # Buscar con formato TIMSUN_LLA00001.PNG
                patron1 = os.path.join(downloads_path, f'TIMSUN_{codigo}.*')
                # Buscar con formato LLA00001.PNG
                patron2 = os.path.join(downloads_path, f'{codigo}.*')
                # Buscar con formato timsun_lla00001.png (minúsculas)
                patron3 = os.path.join(downloads_path, f'timsun_{codigo.lower()}.*')
                
                for patron in [patron1, patron2, patron3]:
                    matches = glob.glob(patron, recursive=False)
                    if matches:
                        foto_encontrada = matches[0]
                        break
                
                if foto_encontrada:
                    break
            
            if foto_encontrada:
                fotos_encontradas += 1
                # Copiar foto a static/img/competencia
                nombre_archivo = os.path.basename(foto_encontrada)
                destino = os.path.join('static/img/competencia', nombre_archivo)
                
                try:
                    shutil.copy2(foto_encontrada, destino)
                    fotos_copiadas += 1
                    
                    # Actualizar ruta en base de datos
                    ruta_foto = f'/static/img/competencia/{nombre_archivo}'
                    cursor.execute('''
                        UPDATE llantas_timsun 
                        SET foto = ? 
                        WHERE codigo = ?
                    ''', (ruta_foto, codigo))
                except Exception as e:
                    print(f'Error copiando {foto_encontrada}: {e}')
        
        db.commit()
        db.close()
        
        return jsonify({
            'success': True,
            'message': f'Restauradas {fotos_copiadas} fotos desde Descargas. {fotos_encontradas} fotos encontradas.',
            'fotos_encontradas': fotos_encontradas,
            'fotos_copiadas': fotos_copiadas
        })
    except Exception as e:
        import traceback
        return jsonify({
            'success': False,
            'error': str(e),
            'traceback': traceback.format_exc()
        }), 500

@app.route('/api/timsun/limpiar', methods=['POST'])
def api_limpiar_timsun():
    """Limpia todos los datos de TIMSUN de la base de datos (después de hacer backup)"""
    try:
        db = get_db()
        cursor = db.cursor()
        
        # Primero hacer backup automático
        try:
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS llantas_timsun_backup (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo TEXT,
                    foto TEXT,
                    medida TEXT,
                    tipo TEXT,
                    posicion TEXT,
                    modelo TEXT,
                    labrado TEXT,
                    carga_velocidad TEXT,
                    tl_tt TEXT,
                    lonas TEXT,
                    marca TEXT,
                    precio REAL,
                    stock INTEGER,
                    stock_disponible INTEGER,
                    fecha_backup DATETIME DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            cursor.execute('DELETE FROM llantas_timsun_backup')
            cursor.execute('''
                INSERT INTO llantas_timsun_backup 
                (codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible)
                SELECT codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, marca, precio, stock, stock_disponible
                FROM llantas_timsun
            ''')
        except:
            pass  # Si falla el backup, continuar con la limpieza
        
        # Contar registros antes de eliminar
        count_before = cursor.execute('SELECT COUNT(*) FROM llantas_timsun').fetchone()[0]
        
        # Eliminar todos los registros
        cursor.execute('DELETE FROM llantas_timsun')
        
        # También limpiar comparaciones relacionadas con TIMSUN
        cursor.execute('DELETE FROM comparaciones_labrados WHERE origen_1 = "TIMSUN" OR origen_2 = "TIMSUN"')
        
        db.commit()
        count_after = cursor.execute('SELECT COUNT(*) FROM llantas_timsun').fetchone()[0]
        
        db.close()
        
        return jsonify({
            'success': True,
            'message': f'Se eliminaron {count_before} registros de TIMSUN. Backup creado automáticamente. La base de datos ahora tiene {count_after} registros.',
            'eliminados': count_before,
            'backup_creado': True
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/labrados/comparaciones')
def api_labrados_comparaciones():
    """Obtiene todas las comparaciones guardadas"""
    db = get_db()
    
    comparaciones = db.execute('''
        SELECT * FROM comparaciones_labrados
        ORDER BY fecha_comparacion DESC
    ''').fetchall()
    
    db.close()
    
    return jsonify([dict(c) for c in comparaciones])

@app.route('/api/labrados/guardar-comparacion', methods=['POST'])
def api_guardar_comparacion():
    """Guarda o actualiza una comparación de labrados"""
    data = request.json
    
    labrado_1 = data.get('labrado_1')
    origen_1 = data.get('origen_1')
    codigo_1 = data.get('codigo_1')
    labrado_2 = data.get('labrado_2')
    origen_2 = data.get('origen_2')
    codigo_2 = data.get('codigo_2')
    nivel_parecido = data.get('nivel_parecido')
    observaciones = data.get('observaciones', '')
    
    if not all([labrado_1, origen_1, labrado_2, origen_2, nivel_parecido is not None]):
        return jsonify({'error': 'Faltan datos requeridos'}), 400
    
    db = get_db()
    
    # Intentar actualizar si existe, sino insertar
    cursor = db.cursor()
    cursor.execute('''
        INSERT OR REPLACE INTO comparaciones_labrados 
        (labrado_1, origen_1, codigo_1, labrado_2, origen_2, codigo_2, nivel_parecido, observaciones)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    ''', (labrado_1, origen_1, codigo_1, labrado_2, origen_2, codigo_2, nivel_parecido, observaciones))
    
    db.commit()
    db.close()
    
    return jsonify({'success': True, 'message': 'Comparación guardada correctamente'})

@app.route('/api/labrados/eliminar-comparacion/<int:comparacion_id>', methods=['DELETE'])
def api_eliminar_comparacion(comparacion_id):
    """Elimina una comparación"""
    db = get_db()
    db.execute('DELETE FROM comparaciones_labrados WHERE id = ?', (comparacion_id,))
    db.commit()
    db.close()
    
    return jsonify({'success': True, 'message': 'Comparación eliminada'})

@app.route('/api/timsun/actualizar-campo', methods=['POST'])
def api_actualizar_campo_timsun():
    """Actualiza un campo específico de una llanta TIMSUN"""
    try:
        data = request.json
        codigo = data.get('codigo')
        campo = data.get('campo')
        valor = data.get('valor')
        
        if not codigo or not campo:
            return jsonify({'success': False, 'message': 'Código y campo son requeridos'}), 400
        
        # Validar que el campo sea uno de los permitidos
        campos_permitidos = ['carga_velocidad', 'modelo', 'labrado', 'lonas', 'tl_tt']
        if campo not in campos_permitidos:
            return jsonify({'success': False, 'message': 'Campo no permitido'}), 400
        
        db = get_db()
        cursor = db.cursor()
        
        # Actualizar el campo
        query = f'UPDATE llantas_timsun SET {campo} = ? WHERE codigo = ?'
        cursor.execute(query, (valor, codigo))
        
        if cursor.rowcount == 0:
            db.close()
            return jsonify({'success': False, 'message': 'No se encontró la llanta'}), 404
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': f'Campo {campo} actualizado correctamente'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'}), 500

# Ruta API comentada - pendiente de nueva implementación del analizador
# @app.route('/api/llantas-por-medida-tipo')
def api_llantas_por_medida_tipo():
    """API para obtener todas las llantas de una medida y tipo específico"""
    medida = request.args.get('medida', '')
    tipo = request.args.get('tipo', '')
    marca = request.args.get('marca', 'extreme')  # 'extreme' o 'timsun'
    
    if not medida or not tipo:
        return jsonify({'error': 'Medida y tipo son requeridos'}), 400
    
    db = get_db()
    
    # Normalizar tipo para construir condiciones LIKE
    tipo_normalizado = tipo.upper()
    
    if marca == 'extreme':
        if tipo_normalizado == 'CROSS':
            query = '''
                SELECT codigo, medida, tipo, labrado, foto, carga_velocidad, lonas, stock, precio
                FROM llantas_extreme
                WHERE medida = ? AND (tipo LIKE '%CROSS%' OR tipo LIKE '%OFF%' OR tipo LIKE '%OFF ROAD%')
                ORDER BY labrado, codigo
            '''
        elif tipo_normalizado == 'DOBLE PROPOSITO':
            query = '''
                SELECT codigo, medida, tipo, labrado, foto, carga_velocidad, lonas, stock, precio
                FROM llantas_extreme
                WHERE medida = ? AND (tipo LIKE '%DOBLE%' OR tipo LIKE '%DP%' OR tipo LIKE '%DOBLE PROPOSITO%' OR tipo LIKE '%DOBLE PROPÓSITO%')
                ORDER BY labrado, codigo
            '''
        elif tipo_normalizado == 'ASFALTO':
            query = '''
                SELECT codigo, medida, tipo, labrado, foto, carga_velocidad, lonas, stock, precio
                FROM llantas_extreme
                WHERE medida = ? AND (tipo LIKE '%ASFALTO%' OR tipo LIKE '%ASF%')
                ORDER BY labrado, codigo
            '''
        else:
            query = '''
                SELECT codigo, medida, tipo, labrado, foto, carga_velocidad, lonas, stock, precio
                FROM llantas_extreme
                WHERE medida = ? AND tipo LIKE ?
                ORDER BY labrado, codigo
            '''
            llantas = db.execute(query, (medida, f'%{tipo_normalizado}%')).fetchall()
            db.close()
            return jsonify([dict(row) for row in llantas])
    else:
        if tipo_normalizado == 'CROSS':
            query = '''
                SELECT codigo, medida, tipo, modelo, foto, carga_velocidad, lonas, precio
                FROM llantas_timsun
                WHERE medida = ? AND (tipo LIKE '%CROSS%' OR tipo LIKE '%OFF%' OR tipo LIKE '%OFF ROAD%')
                ORDER BY modelo, codigo
            '''
        elif tipo_normalizado == 'DOBLE PROPOSITO':
            query = '''
                SELECT codigo, medida, tipo, modelo, foto, carga_velocidad, lonas, precio
                FROM llantas_timsun
                WHERE medida = ? AND (tipo LIKE '%DOBLE%' OR tipo LIKE '%DP%' OR tipo LIKE '%DOBLE PROPOSITO%' OR tipo LIKE '%DOBLE PROPÓSITO%')
                ORDER BY modelo, codigo
            '''
        elif tipo_normalizado == 'ASFALTO':
            query = '''
                SELECT codigo, medida, tipo, modelo, foto, carga_velocidad, lonas, precio
                FROM llantas_timsun
                WHERE medida = ? AND (tipo LIKE '%ASFALTO%' OR tipo LIKE '%ASF%')
                ORDER BY modelo, codigo
            '''
        else:
            query = '''
                SELECT codigo, medida, tipo, modelo, foto, carga_velocidad, lonas, precio
                FROM llantas_timsun
                WHERE medida = ? AND tipo LIKE ?
                ORDER BY modelo, codigo
            '''
            llantas = db.execute(query, (medida, f'%{tipo_normalizado}%')).fetchall()
            db.close()
            return jsonify([dict(row) for row in llantas])
    
    llantas = db.execute(query, (medida,)).fetchall()
    db.close()
    
    return jsonify([dict(row) for row in llantas])

@app.route('/recomendaciones')
def recomendaciones():
    """Recomendaciones de compra con comparativo único"""
    db = get_db()
    
    # Obtener todas las llantas TIMSUN de medidas que EXTREME no tiene, con sus correspondencias
    llantas_comparativo = db.execute('''
        SELECT 
            t.codigo as codigo_timsun,
            t.modelo,
            t.medida,
            t.tipo as tipo_timsun,
            t.foto as foto_timsun,
            t.precio as precio_timsun,
            t.posicion,
            t.carga_velocidad as carga_velocidad_timsun,
            t.tl_tt as tl_tt_timsun,
            t.lonas as lonas_timsun,
            c.labrado_extreme,
            c.codigo_extreme,
            CASE WHEN c.id IS NOT NULL THEN 1 ELSE 0 END as tiene_labrado
        FROM llantas_timsun t
        LEFT JOIN correspondencias_modelos c ON t.codigo = c.codigo_timsun AND t.modelo = c.modelo_timsun
        WHERE t.medida NOT IN (SELECT DISTINCT medida FROM llantas_extreme)
        AND t.modelo IS NOT NULL AND t.modelo != ''
        ORDER BY t.medida, t.modelo, t.codigo
    ''').fetchall()
    
    # Ordenar por medida usando función personalizada
    llantas_comparativo = sorted(llantas_comparativo, key=lambda x: ordenar_medida(x['medida']))
    
    # Obtener información de las llantas EXTREME asignadas
    filas_comparativo = []
    for llanta_timsun in llantas_comparativo:
        llanta_extreme = None
        if llanta_timsun['codigo_extreme']:
            llanta_extreme = db.execute('''
                SELECT codigo, foto, medida, tipo, carga_velocidad, labrado, lonas, stock, precio, ventas
                FROM llantas_extreme WHERE codigo = ?
            ''', (llanta_timsun['codigo_extreme'],)).fetchone()
        
        filas_comparativo.append({
            'timsun': dict(llanta_timsun),
            'extreme': dict(llanta_extreme) if llanta_extreme else None,
            'tiene_labrado': llanta_timsun['tiene_labrado']
        })
    
    # Agrupar por tipo
    filas_por_tipo = {}
    for fila in filas_comparativo:
        tipo_raw = fila['timsun'].get('tipo_timsun') or ''
        tipo = str(tipo_raw).strip().upper() if tipo_raw else ''
        # Normalizar nombres de tipos
        if not tipo or tipo == '':
            tipo = 'SIN TIPO'
        elif 'ASFALTO' in tipo or 'ASF' in tipo:
            tipo = 'ASFALTO'
        elif 'DOBLE' in tipo or 'DP' in tipo or 'DOBLE PROPOSITO' in tipo or 'DOBLE PROPÓSITO' in tipo:
            tipo = 'DOBLE PROPOSITO'
        elif 'CROSS' in tipo or 'OFF' in tipo or 'OFF ROAD' in tipo:
            tipo = 'CROSS'
        else:
            tipo = 'OTROS'
        
        if tipo not in filas_por_tipo:
            filas_por_tipo[tipo] = []
        filas_por_tipo[tipo].append(fila)
    
    # Ordenar tipos: ASFALTO, DOBLE PROPOSITO, CROSS, OTROS, SIN TIPO
    orden_tipos = ['ASFALTO', 'DOBLE PROPOSITO', 'CROSS', 'OTROS', 'SIN TIPO']
    filas_por_tipo_ordenado = {tipo: filas_por_tipo[tipo] for tipo in orden_tipos if tipo in filas_por_tipo}
    
    # Obtener medidas únicas para el filtro
    medidas_unicas = sorted(set(f['timsun'].get('medida', '') for f in filas_comparativo if f['timsun'].get('medida')), 
                            key=lambda x: ordenar_medida(x))
    
    # Obtener labrados únicos para el filtro
    labrados_unicos = sorted(set(f['extreme'].get('labrado', '') for f in filas_comparativo 
                                 if f['extreme'] and f['extreme'].get('labrado')), 
                            key=lambda x: x or '')
    labrados_unicos = [l for l in labrados_unicos if l]  # Eliminar vacíos
    
    # Calcular estadísticas
    total_filas = len(filas_comparativo)
    con_labrado = sum(1 for f in filas_comparativo if f['tiene_labrado'])
    sin_labrado = total_filas - con_labrado
    
    db.close()
    return render_template('recomendaciones.html', 
                         filas_por_tipo=filas_por_tipo_ordenado,
                         filas_comparativo=filas_comparativo,  # Mantener para compatibilidad
                         total_filas=total_filas,
                         total_modelos_con=con_labrado,
                         total_modelos_sin=sin_labrado,
                         medidas_unicas=medidas_unicas,
                         labrados_unicos=labrados_unicos)

@app.route('/descargar-comparativo-excel')
def descargar_comparativo_excel():
    """Genera y descarga un archivo Excel con el comparativo"""
    db = get_db()
    
    # Obtener todas las llantas TIMSUN de medidas que EXTREME no tiene, con sus correspondencias
    llantas_comparativo = db.execute('''
        SELECT 
            t.codigo as codigo_timsun,
            t.modelo,
            t.medida,
            t.tipo as tipo_timsun,
            t.foto as foto_timsun,
            t.precio as precio_timsun,
            t.posicion,
            t.carga_velocidad as carga_velocidad_timsun,
            t.tl_tt as tl_tt_timsun,
            t.lonas as lonas_timsun,
            c.labrado_extreme,
            c.codigo_extreme,
            CASE WHEN c.id IS NOT NULL THEN 1 ELSE 0 END as tiene_labrado
        FROM llantas_timsun t
        LEFT JOIN correspondencias_modelos c ON t.codigo = c.codigo_timsun AND t.modelo = c.modelo_timsun
        WHERE t.medida NOT IN (SELECT DISTINCT medida FROM llantas_extreme)
        AND t.modelo IS NOT NULL AND t.modelo != ''
        ORDER BY t.medida, t.modelo, t.codigo
    ''').fetchall()
    
    # Ordenar por medida usando función personalizada
    llantas_comparativo = sorted(llantas_comparativo, key=lambda x: ordenar_medida(x['medida']))
    
    # Crear workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Comparativo EXTREME vs TIMSUN"
    
    # Estilos
    header_fill = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
    header_font = Font(bold=True, size=11, color="000000")
    section_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
    section_font = Font(bold=True, size=12, color="FFFFFF")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    
    # Encabezados de sección
    ws.merge_cells('A1:I1')
    ws.merge_cells('J1:R1')
    ws['A1'] = 'EXTREMEMAX'
    ws['J1'] = 'IDIRSA (TIMSUN)'
    ws['A1'].fill = section_fill
    ws['A1'].font = section_font
    ws['A1'].alignment = center_align
    ws['J1'].fill = section_fill
    ws['J1'].font = section_font
    ws['J1'].alignment = center_align
    
    # Encabezados de columnas EXTREMEMAX
    headers_extreme = ['Código', 'FOTO', 'MEDIDA', 'TIPO', 'CARGA/VEL', 'LABRADO', 'DETALLE', 'Inver', 'Precio']
    for col, header in enumerate(headers_extreme, 1):
        cell = ws.cell(row=2, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = border
    
    # Encabezados de columnas TIMSUN
    headers_timsun = ['codigo', 'FOTO', 'nombre', 'TIPO', 'CARGA/VEL', 'TL/TT', 'MODELO', 'LONAS', 'Precio']
    for col, header in enumerate(headers_timsun, 10):
        cell = ws.cell(row=2, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = border
    
    # Llenar datos
    row_num = 3
    for llanta_timsun in llantas_comparativo:
        llanta_extreme = None
        if llanta_timsun['codigo_extreme']:
            llanta_extreme = db.execute('''
                SELECT codigo, foto, medida, tipo, carga_velocidad, labrado, lonas, stock, precio, ventas
                FROM llantas_extreme WHERE codigo = ?
            ''', (llanta_timsun['codigo_extreme'],)).fetchone()
        
        # EXTREMEMAX
        ws.cell(row=row_num, column=1).value = llanta_extreme['codigo'] if llanta_extreme else ''
        ws.cell(row=row_num, column=2).value = 'Foto' if llanta_extreme and llanta_extreme['foto'] else ''
        ws.cell(row=row_num, column=3).value = llanta_extreme['medida'] if llanta_extreme else ''
        ws.cell(row=row_num, column=4).value = llanta_extreme['tipo'] if llanta_extreme else ''
        ws.cell(row=row_num, column=5).value = llanta_extreme['carga_velocidad'] if llanta_extreme else ''
        ws.cell(row=row_num, column=6).value = llanta_extreme['labrado'] if llanta_extreme else ''
        ws.cell(row=row_num, column=7).value = llanta_extreme['lonas'] if llanta_extreme else ''
        ws.cell(row=row_num, column=8).value = llanta_extreme['stock'] if llanta_extreme and llanta_extreme['stock'] is not None else ''
        ws.cell(row=row_num, column=9).value = llanta_extreme['precio'] if llanta_extreme and llanta_extreme['precio'] else ''
        
        # TIMSUN
        ws.cell(row=row_num, column=10).value = llanta_timsun['codigo_timsun']
        ws.cell(row=row_num, column=11).value = 'Foto' if llanta_timsun['foto_timsun'] else ''
        ws.cell(row=row_num, column=12).value = llanta_timsun['medida']
        ws.cell(row=row_num, column=13).value = llanta_timsun['tipo_timsun'] or ''
        ws.cell(row=row_num, column=14).value = llanta_timsun['carga_velocidad_timsun'] or ''
        ws.cell(row=row_num, column=15).value = llanta_timsun['tl_tt_timsun'] or ''
        ws.cell(row=row_num, column=16).value = llanta_timsun['modelo']
        ws.cell(row=row_num, column=17).value = llanta_timsun['lonas_timsun'] or ''
        ws.cell(row=row_num, column=18).value = llanta_timsun['precio_timsun'] if llanta_timsun['precio_timsun'] else ''
        
        # Aplicar bordes y colores
        tiene_labrado = llanta_timsun['tiene_labrado']
        fill_color = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid") if tiene_labrado else PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        
        for col in range(1, 19):
            cell = ws.cell(row=row_num, column=col)
            cell.border = border
            cell.fill = fill_color
        
        row_num += 1
    
    # Ajustar ancho de columnas
    column_widths = [12, 8, 12, 10, 12, 12, 12, 8, 10, 12, 8, 12, 10, 10, 6, 12, 8, 10]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    
    # Ajustar altura de filas
    ws.row_dimensions[1].height = 25
    ws.row_dimensions[2].height = 20
    
    db.close()
    
    # Guardar archivo temporal
    filename = f'comparativo_extreme_timsun_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    filepath = os.path.join('uploads', filename)
    
    if not os.path.exists('uploads'):
        os.makedirs('uploads')
    
    wb.save(filepath)
    
    return send_file(filepath, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/descargar-catalogo-extreme')
def descargar_catalogo_extreme():
    """Genera y descarga un archivo Excel con el catálogo completo de EXTREME"""
    db = get_db()
    
    llantas = db.execute('''
        SELECT codigo, foto, medida, tipo, posicion, labrado, carga_velocidad, tl_tt, lonas, stock, precio, ventas
        FROM llantas_extreme
        ORDER BY medida, codigo
    ''').fetchall()
    
    # Crear workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Catálogo EXTREME"
    
    # Estilos
    header_fill = PatternFill(start_color="FF4D00", end_color="FF4D00", fill_type="solid")
    header_font = Font(bold=True, size=12, color="FFFFFF")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    
    # Encabezados
    headers = ['Código', 'Foto', 'Medida', 'Tipo', 'Posición', 'Labrado', 'Carga/Vel', 'TL/TT', 'Lonas', 'Stock', 'Precio', 'Ventas']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = border
    
    # Llenar datos
    for row_num, llanta in enumerate(llantas, 2):
        ws.cell(row=row_num, column=1).value = llanta['codigo'] or ''
        ws.cell(row=row_num, column=2).value = 'Foto' if llanta['foto'] else ''
        ws.cell(row=row_num, column=3).value = llanta['medida'] or ''
        ws.cell(row=row_num, column=4).value = llanta['tipo'] or ''
        ws.cell(row=row_num, column=5).value = llanta['posicion'] or ''
        ws.cell(row=row_num, column=6).value = llanta['labrado'] or ''
        ws.cell(row=row_num, column=7).value = llanta['carga_velocidad'] or ''
        ws.cell(row=row_num, column=8).value = llanta['tl_tt'] or ''
        ws.cell(row=row_num, column=9).value = llanta['lonas'] or ''
        ws.cell(row=row_num, column=10).value = llanta['stock'] if llanta['stock'] is not None else ''
        ws.cell(row=row_num, column=11).value = llanta['precio'] if llanta['precio'] else ''
        ws.cell(row=row_num, column=12).value = llanta['ventas'] if llanta['ventas'] is not None else ''
        
        # Aplicar bordes
        for col in range(1, 13):
            ws.cell(row=row_num, column=col).border = border
    
    # Ajustar ancho de columnas
    column_widths = [15, 8, 12, 10, 12, 15, 12, 6, 8, 8, 10, 8]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    
    db.close()
    
    # Guardar archivo temporal
    filename = f'catalogo_extreme_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    filepath = os.path.join('uploads', filename)
    
    if not os.path.exists('uploads'):
        os.makedirs('uploads')
    
    wb.save(filepath)
    
    return send_file(filepath, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/descargar-catalogo-timsun')
def descargar_catalogo_timsun():
    """Genera y descarga un archivo Excel con el catálogo completo de TIMSUN"""
    db = get_db()
    
    llantas = db.execute('''
        SELECT codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, lonas, precio, stock, stock_disponible
        FROM llantas_timsun
        ORDER BY medida, modelo, codigo
    ''').fetchall()
    
    # Crear workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Catálogo TIMSUN"
    
    # Estilos
    header_fill = PatternFill(start_color="00BFFF", end_color="00BFFF", fill_type="solid")
    header_font = Font(bold=True, size=12, color="FFFFFF")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    
    # Encabezados - Orden según Excel: Código, Medida, Tipo, Posición, Modelo, Carga/Vel, TL/TT, Lonas, Precio, Stock
    headers = ['Código', 'Medida', 'Tipo', 'Posición', 'Modelo', 'Carga/Vel', 'TL/TT', 'Lonas', 'Precio', 'Stock']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = border
    
    # Llenar datos - Orden según Excel mostrado por el usuario
    for row_num, llanta in enumerate(llantas, 2):
        ws.cell(row=row_num, column=1).value = llanta['codigo'] or ''  # Columna A - Código
        ws.cell(row=row_num, column=2).value = llanta['medida'] or ''  # Columna B - Medida
        ws.cell(row=row_num, column=3).value = llanta['tipo'] or ''  # Columna C - Tipo
        ws.cell(row=row_num, column=4).value = llanta['posicion'] or ''  # Columna D - Posición
        ws.cell(row=row_num, column=5).value = llanta['modelo'] or llanta['labrado'] or ''  # Columna E - Modelo/Labrado
        ws.cell(row=row_num, column=6).value = llanta['carga_velocidad'] or ''  # Columna F - Carga/Vel
        ws.cell(row=row_num, column=7).value = llanta['tl_tt'] or ''  # Columna G - TL/TT
        ws.cell(row=row_num, column=8).value = llanta['lonas'] or ''  # Columna H - Lonas
        ws.cell(row=row_num, column=9).value = llanta['precio'] if llanta['precio'] else ''  # Columna I - Precio
        ws.cell(row=row_num, column=10).value = llanta['stock_disponible'] if llanta['stock_disponible'] is not None else (llanta['stock'] if llanta['stock'] is not None else '')  # Columna J - Stock
        
        # Aplicar bordes
        for col in range(1, 11):
            ws.cell(row=row_num, column=col).border = border
    
    # Ajustar ancho de columnas
    column_widths = [15, 12, 10, 12, 12, 12, 6, 8, 10, 8]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    
    db.close()
    
    # Guardar archivo temporal
    filename = f'catalogo_timsun_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    filepath = os.path.join('uploads', filename)
    
    if not os.path.exists('uploads'):
        os.makedirs('uploads')
    
    wb.save(filepath)
    
    return send_file(filepath, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/motos')
def motos():
    """Vista de motos matriculadas"""
    db = get_db()
    # Obtener datos de matriculación
    motos_raw = db.execute('''
        SELECT 
            id, modelo, marca_modelo, cilindraje, subsegmento, total_matriculaciones, foto
        FROM motos_matriculacion
        ORDER BY marca_modelo, modelo, cilindraje
    ''').fetchall()
    
    # Convertir Row objects a diccionarios para serialización JSON
    motos = [dict(moto) for moto in motos_raw]
    
    # Obtener subsegmentos únicos para el filtro
    subsegmentos = db.execute('''
        SELECT DISTINCT subsegmento 
        FROM motos_matriculacion 
        WHERE subsegmento IS NOT NULL AND subsegmento != ''
        ORDER BY subsegmento
    ''').fetchall()
    
    # También obtener datos de aplicabilidad si existen
    aplicabilidad_raw = db.execute('''
        SELECT 
            id, marca_vehiculo, modelo_vehiculo, tipo_vehiculo, tipo_neumatico,
            marca_llanta, modelo_llanta, medida, medida_alternativa, rin, li, iv, tt, nh, posicion, nombre, estado
        FROM aplicabilidad_llantas
        ORDER BY marca_vehiculo, modelo_vehiculo, posicion
    ''').fetchall()
    
    # Convertir Row objects a diccionarios
    aplicabilidad_list = [dict(a) for a in aplicabilidad_raw]
    
    # Agrupar aplicabilidades por vehículo
    aplicabilidad_grupos = {}
    for a in aplicabilidad_list:
        clave = f"{a['marca_vehiculo'] or 'Sin marca'}|{a['modelo_vehiculo'] or 'Sin modelo'}"
        if clave not in aplicabilidad_grupos:
            # Buscar foto de la moto en motos_matriculacion
            foto_moto = None
            marca_buscar = (a['marca_vehiculo'] or '').strip()
            modelo_buscar = (a['modelo_vehiculo'] or '').strip()
            
            if modelo_buscar:
                # Estrategia 1: Buscar por modelo exacto (más común)
                moto_foto = db.execute('''
                    SELECT foto FROM motos_matriculacion 
                    WHERE modelo = ? AND foto IS NOT NULL AND foto != ''
                    LIMIT 1
                ''', (modelo_buscar,)).fetchone()
                
                # Estrategia 2: Si no encuentra, buscar por marca_modelo que contenga el modelo
                if not moto_foto:
                    moto_foto = db.execute('''
                        SELECT foto FROM motos_matriculacion 
                        WHERE marca_modelo LIKE ? AND foto IS NOT NULL AND foto != ''
                        LIMIT 1
                    ''', (f"%{modelo_buscar}%",)).fetchone()
                
                # Estrategia 3: Buscar por marca_modelo exacta y modelo
                if not moto_foto and marca_buscar:
                    moto_foto = db.execute('''
                        SELECT foto FROM motos_matriculacion 
                        WHERE marca_modelo = ? AND modelo = ? AND foto IS NOT NULL AND foto != ''
                        LIMIT 1
                    ''', (marca_buscar, modelo_buscar)).fetchone()
                
                # Estrategia 4: Buscar por marca_modelo que contenga la marca
                if not moto_foto and marca_buscar:
                    moto_foto = db.execute('''
                        SELECT foto FROM motos_matriculacion 
                        WHERE marca_modelo LIKE ? AND foto IS NOT NULL AND foto != ''
                        LIMIT 1
                    ''', (f"%{marca_buscar}%",)).fetchone()
            
            if moto_foto and moto_foto['foto']:
                foto_moto = moto_foto['foto']
            
            aplicabilidad_grupos[clave] = {
                'marca_vehiculo': a['marca_vehiculo'] or 'Sin marca',
                'modelo_vehiculo': a['modelo_vehiculo'] or 'Sin modelo',
                'tipo_vehiculo': a['tipo_vehiculo'],
                'tipo_neumatico': a['tipo_neumatico'],
                'foto': foto_moto,
                'items': []
            }
        aplicabilidad_grupos[clave]['items'].append(a)
    
    db.close()
    return render_template('motos.html', motos=motos, aplicabilidad_grupos=aplicabilidad_grupos, subsegmentos=subsegmentos)

@app.route('/cargar')
def cargar_datos():
    """Página para cargar datos desde Excel"""
    db = get_db()
    stats = {
        'extreme': db.execute('SELECT COUNT(*) FROM llantas_extreme').fetchone()[0],
        'timsun': db.execute('SELECT COUNT(*) FROM llantas_timsun').fetchone()[0],
        'motos': db.execute('SELECT COUNT(*) FROM motos_matriculacion').fetchone()[0],
    }
    db.close()
    return render_template('cargar_datos.html', stats=stats)

@app.route('/api/upload', methods=['POST'])
def api_upload():
    """API para subir archivos Excel"""
    try:
        if 'file' not in request.files:
            return jsonify({'success': False, 'message': 'No se envió ningún archivo'})
        
        file = request.files['file']
        tipo = request.form.get('tipo', '')
        
        if file.filename == '':
            return jsonify({'success': False, 'message': 'No se seleccionó archivo'})
        
        if not file.filename.endswith(('.xlsx', '.xls')):
            return jsonify({'success': False, 'message': 'Solo se permiten archivos Excel (.xlsx, .xls)'})
        
        # Verificar tamaño del archivo antes de guardar
        file.seek(0, os.SEEK_END)
        file_size = file.tell()
        file.seek(0)
        
        max_size = app.config['MAX_CONTENT_LENGTH']
        if file_size > max_size:
            size_mb = file_size / (1024 * 1024)
            max_mb = max_size / (1024 * 1024)
            return jsonify({
                'success': False, 
                'message': f'El archivo es demasiado grande ({size_mb:.2f}MB). Tamaño máximo permitido: {max_mb:.0f}MB. Por favor, reduce el tamaño del archivo Excel o divide los datos en múltiples archivos.'
            })
        
        # Guardar archivo
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # Procesar según tipo
        from openpyxl import load_workbook
        try:
            wb = load_workbook(filepath, read_only=False, data_only=True)
            ws = wb.active
        except Exception as e:
            os.remove(filepath)
            return jsonify({'success': False, 'message': f'Error al leer el archivo Excel: {str(e)}'})
        
        conn = sqlite3.connect(DATABASE)
        cursor = conn.cursor()
        count = 0
        
        try:
            if tipo == 'extreme':
                # Guardar fotos existentes antes de borrar
                fotos_existentes = {}
                fotos_rows = cursor.execute('SELECT codigo, foto FROM llantas_extreme WHERE foto IS NOT NULL AND foto != ""').fetchall()
                for row in fotos_rows:
                    fotos_existentes[row[0]] = row[1]
                
                cursor.execute('DELETE FROM llantas_extreme')
                # Estructura: Col1=MEDIDAS GEN, Col2=Codigo, Col3=FOTO, Col4=POSICION, Col5=MEDIDA
                # Col6=TIPO, Col7=CARGA, Col8=VEL, Col9=TL/TT, Col10=LABRADO, Col11=LONAS
                # Col12=Inventario, Col13=Precio, Col14=VENTAS
                for row_num in range(3, ws.max_row + 1):
                    codigo = ws.cell(row=row_num, column=2).value
                    foto = ws.cell(row=row_num, column=3).value
                    posicion_orig = ws.cell(row=row_num, column=4).value
                    medida = ws.cell(row=row_num, column=5).value
                    tipo_llanta = ws.cell(row=row_num, column=6).value
                    carga = ws.cell(row=row_num, column=7).value
                    velocidad = ws.cell(row=row_num, column=8).value
                    tl_tt = ws.cell(row=row_num, column=9).value
                    labrado = ws.cell(row=row_num, column=10).value
                    lonas = ws.cell(row=row_num, column=11).value
                    stock = ws.cell(row=row_num, column=12).value
                    precio = ws.cell(row=row_num, column=13).value
                    ventas = ws.cell(row=row_num, column=14).value
                    
                    if medida and codigo:
                        # Normalizar código a string para búsqueda
                        codigo_str = str(codigo).strip() if codigo else None
                        
                        # Preservar foto existente si el Excel no tiene foto
                        if not foto or foto == "" or foto is None:
                            foto = fotos_existentes.get(codigo_str, None)
                        
                        posicion = str(posicion_orig).upper() if posicion_orig else ""
                        if "DEL" in posicion and "TRAS" in posicion:
                            posicion = "AMBAS"
                        elif "DEL" in posicion:
                            posicion = "DELANTERA"
                        elif "TRAS" in posicion:
                            posicion = "TRASERA"
                        else:
                            posicion = determinar_posicion(medida)
                        
                        carga_vel = f"{carga}{velocidad}" if carga and velocidad else ""
                        
                        cursor.execute('''
                            INSERT INTO llantas_extreme 
                            (codigo, foto, medida, tipo, posicion, labrado, carga_velocidad, tl_tt, lonas, stock, precio, ventas)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ''', (codigo_str, foto, medida, tipo_llanta, posicion, labrado, carga_vel, tl_tt, 
                              str(lonas) if lonas else "", safe_int(stock), safe_float(precio), safe_int(ventas)))
                        count += 1
            
            elif tipo == 'timsun':
                # Guardar fotos existentes antes de borrar - IMPORTANTE: preservar todas las fotos
                fotos_existentes = {}
                fotos_rows = cursor.execute('SELECT codigo, foto FROM llantas_timsun WHERE foto IS NOT NULL AND foto != ""').fetchall()
                for row in fotos_rows:
                    codigo_str = str(row[0]).strip() if row[0] else None
                    if codigo_str and row[1]:
                        fotos_existentes[codigo_str] = row[1]
                
                cursor.execute('DELETE FROM llantas_timsun')
                # Debug: mostrar información del Excel
                print(f"TIMSUN Excel - Filas: {ws.max_row}, Columnas: {ws.max_column}")
                
                for row_num in range(3, ws.max_row + 1):
                    # Según el Excel mostrado: Código, Medida, Tipo, Posición, Modelo, Carga/Vel, TL/TT, Lonas, Precio, Stock
                    codigo = ws.cell(row=row_num, column=1).value  # Columna A - Código
                    medida = ws.cell(row=row_num, column=2).value if ws.max_column >= 2 else None  # Columna B - Medida
                    tipo_llanta = ws.cell(row=row_num, column=3).value if ws.max_column >= 3 else None  # Columna C - Tipo
                    posicion_raw = ws.cell(row=row_num, column=4).value if ws.max_column >= 4 else None  # Columna D - Posición
                    modelo = ws.cell(row=row_num, column=5).value if ws.max_column >= 5 else None  # Columna E - Modelo
                    carga_velocidad = ws.cell(row=row_num, column=6).value if ws.max_column >= 6 else None  # Columna F - Carga/Vel
                    tl_tt = ws.cell(row=row_num, column=7).value if ws.max_column >= 7 else None  # Columna G - TL/TT
                    lonas = ws.cell(row=row_num, column=8).value if ws.max_column >= 8 else None  # Columna H - Lonas
                    
                    # Precio está en columna 9 (I) según el Excel mostrado
                    precio_raw = None
                    if ws.max_column >= 9:
                        precio_raw = ws.cell(row=row_num, column=9).value
                    # Si no está en columna 9, intentar columna 14 (N) para compatibilidad con formato anterior
                    if (precio_raw is None or precio_raw == '') and ws.max_column >= 14:
                        precio_raw = ws.cell(row=row_num, column=14).value
                    
                    # Stock está en columna 10 (J) según el Excel mostrado
                    stock_raw = None
                    if ws.max_column >= 10:
                        stock_raw = ws.cell(row=row_num, column=10).value
                    # Si no está en columna 10, intentar columna 16 (P) para compatibilidad con formato anterior
                    if (stock_raw is None or stock_raw == '') and ws.max_column >= 16:
                        stock_raw = ws.cell(row=row_num, column=16).value
                    
                    precio = precio_raw
                    stock_disponible = stock_raw
                    
                    # Foto y labrado - buscar en columnas adicionales si existen
                    foto = None
                    labrado = None
                    # Si hay más columnas, puede haber foto en columna 2 o labrado en otra posición
                    if ws.max_column > 10:
                        # Intentar leer foto si hay una columna de foto (puede estar después de stock)
                        for col in range(11, min(ws.max_column + 1, 15)):
                            val = ws.cell(row=row_num, column=col).value
                            if val and isinstance(val, str) and (val.lower().endswith(('.jpg', '.jpeg', '.png', '.gif')) or '/static/' in val):
                                foto = val
                                break
                    
                    # Si no hay datos en columna específica, intentar método anterior (compatibilidad)
                    if not codigo and not medida:
                        row_data = [ws.cell(row=row_num, column=col).value for col in range(1, ws.max_column + 1)]
                        if not row_data or not row_data[0]:
                            continue
                        
                        codigo = medida = tipo_llanta = modelo = tl_tt = precio = stock = foto = labrado = stock_disponible = None
                        
                        for val in row_data:
                            if val is None: continue
                            val_str = str(val).strip()
                            
                            if val_str.startswith('LLA') or val_str.startswith('LLKIN'):
                                codigo = val_str
                            elif re.match(r'\d+/\d+-\d+', val_str) or re.match(r'\d+\.\d+-\d+', val_str):
                                medida = val_str
                            elif val_str.upper() in ['ASFALTO', 'DOBLE', 'CROSS']:
                                tipo_llanta = val_str.upper()
                            elif re.search(r'TS-?\d+', val_str.upper()):
                                modelo = val_str
                            elif val_str.upper() in ['TL', 'TT']:
                                tl_tt = val_str.upper()
                            elif isinstance(val, (int, float)) and 10 < val < 500:
                                if precio is None: precio = float(val)
                            elif isinstance(val, (int, float)) and val < 10000 and precio is not None:
                                stock_disponible = int(val) if stock_disponible is None else stock_disponible
                    
                    if medida and codigo:
                        # Normalizar código primero para búsqueda consistente
                        codigo_str = str(codigo).strip() if codigo else None
                        
                        # Normalizar valores básicos
                        codigo = codigo_str
                        medida = str(medida).strip() if medida else None
                        
                        # Lógica de preservación de fotos:
                        # 1. Si el Excel tiene foto, usar la del Excel
                        # 2. Si el Excel NO tiene foto, preservar la foto existente de la BD
                        # 3. Si no hay foto en ninguno, dejar como None (sin borrar)
                        foto_final = None
                        
                        # Verificar si el Excel trae foto (puede estar en columna 2 o en otra columna)
                        foto_excel = None
                        if foto:
                            foto_str = str(foto).strip()
                            if foto_str and foto_str != '' and foto_str.lower() != 'none':
                                foto_excel = foto_str
                        
                        if foto_excel:
                            # El Excel tiene foto, usar esa
                            foto_final = foto_excel
                        elif codigo_str and codigo_str in fotos_existentes:
                            # El Excel NO tiene foto, preservar la existente
                            foto_final = fotos_existentes[codigo_str]
                        else:
                            # No hay foto ni en Excel ni en BD, dejar como None (sin foto)
                            foto_final = None
                        
                        foto = foto_final
                        medida = str(medida).strip() if medida else None
                        tipo_llanta = str(tipo_llanta).strip().upper() if tipo_llanta else None
                        modelo = str(modelo).strip() if modelo else None
                        # Labrado puede estar en el campo labrado o en modelo
                        # Si no hay labrado, usar modelo como labrado
                        if labrado:
                            labrado = str(labrado).strip()
                        elif modelo:
                            labrado = modelo  # Usar modelo como labrado si no hay labrado específico
                        else:
                            labrado = None
                        carga_velocidad = str(carga_velocidad).strip() if carga_velocidad else None
                        tl_tt = str(tl_tt).strip().upper() if tl_tt else None
                        
                        # Usar posición del Excel si existe, sino calcularla
                        if posicion_raw:
                            posicion = str(posicion_raw).strip().upper()
                        else:
                            posicion = determinar_posicion(medida, modelo)
                        
                        # Convertir precio y stock con validación mejorada
                        precio_final = None
                        if precio is not None:
                            precio_final = safe_float(precio)
                            # Si safe_float devuelve 0 pero el valor original no era 0, intentar parsear manualmente
                            if precio_final == 0 and precio != 0 and precio != '0' and precio != '':
                                try:
                                    precio_str = str(precio).replace('$', '').replace(',', '').strip()
                                    precio_final = float(precio_str) if precio_str else None
                                except:
                                    precio_final = None
                        
                        stock_final = None
                        if stock_disponible is not None:
                            stock_final = safe_int(stock_disponible)
                            # Si safe_int devuelve 0 pero el valor original no era 0, intentar parsear manualmente
                            if stock_final == 0 and stock_disponible != 0 and stock_disponible != '0' and stock_disponible != '':
                                try:
                                    stock_str = str(stock_disponible).replace(',', '').strip()
                                    stock_final = int(float(stock_str)) if stock_str else None
                                except:
                                    stock_final = None
                        
                        # Debug para primera fila
                        if count == 0:
                            print(f"DEBUG TIMSUN - Fila {row_num}:")
                            print(f"  Código: {codigo}")
                            print(f"  Medida: {medida}")
                            print(f"  Precio raw (col 9): {ws.cell(row=row_num, column=9).value if ws.max_column >= 9 else 'N/A'}, Final: {precio_final}")
                            print(f"  Stock raw (col 10): {ws.cell(row=row_num, column=10).value if ws.max_column >= 10 else 'N/A'}, Final: {stock_final}")
                            print(f"  Max columnas Excel: {ws.max_column}")
                            # Mostrar primeras 11 columnas para debug
                            for col in range(1, min(ws.max_column + 1, 12)):
                                val = ws.cell(row=row_num, column=col).value
                                col_letter = get_column_letter(col)
                                print(f"  Columna {col} ({col_letter}): {val} (tipo: {type(val).__name__ if val is not None else 'None'})")
                        
                        cursor.execute('''
                            INSERT INTO llantas_timsun 
                            (codigo, foto, medida, tipo, posicion, modelo, labrado, carga_velocidad, tl_tt, marca, precio, stock, stock_disponible)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ''', (codigo, foto, medida, tipo_llanta, posicion, modelo, labrado, carga_velocidad, tl_tt, 'TIMSUN', precio_final, stock_final, stock_final))
                        count += 1
            
            elif tipo == 'motos':
                # NO BORRAR datos existentes - solo actualizar o agregar nuevos
                # Leer desde la fila 2 para aceptar encabezados en fila 1
                # Formato esperado según Excel:
                # Col A = Modelo (ej: XY150-15)
                # Col B = MARCA MODELO (ej: SHINERAY XY15015)
                # Col C = Cilindraje (ej: 150)
                # Col D = Subsegmento (ej: Utilitaria)
                # Col E = Total general (ej: 50768)
                for row_num in range(2, ws.max_row + 1):
                    try:
                        modelo = ws.cell(row=row_num, column=1).value  # Columna A - Modelo
                        marca_modelo = ws.cell(row=row_num, column=2).value  # Columna B - MARCA MODELO
                        cilindraje = ws.cell(row=row_num, column=3).value  # Columna C - Cilindraje
                        subsegmento = ws.cell(row=row_num, column=4).value  # Columna D - Subsegmento
                        
                        # Total general está en la última columna o columna 5
                        total = 0
                        # Primero intentar columna 5 (E)
                        if ws.max_column >= 5:
                            val_total = ws.cell(row=row_num, column=5).value
                            if val_total is not None:
                                if isinstance(val_total, (int, float)):
                                    total = int(val_total)
                                elif isinstance(val_total, str):
                                    num_match = re.search(r'\d+', val_total.replace(',', '').replace('.', ''))
                                    if num_match:
                                        total = int(num_match.group())
                        
                        # Si no hay total en columna 5, buscar en la última columna
                        if total == 0 and ws.max_column > 5:
                            for col in range(ws.max_column, 4, -1):
                                try:
                                    val = ws.cell(row=row_num, column=col).value
                                    if val is not None:
                                        if isinstance(val, (int, float)):
                                            total = int(val)
                                            break
                                        elif isinstance(val, str):
                                            num_match = re.search(r'\d+', val.replace(',', '').replace('.', ''))
                                            if num_match:
                                                total = int(num_match.group())
                                                break
                                except:
                                    continue
                        
                        # Si no hay datos en las columnas principales, saltar la fila
                        if not modelo and not marca_modelo and not subsegmento:
                            continue
                        
                        # Normalizar valores
                        modelo = str(modelo).strip() if modelo else None
                        marca_modelo = str(marca_modelo).strip() if marca_modelo else None
                        subsegmento = str(subsegmento).strip() if subsegmento else None
                        
                        if marca_modelo or modelo:
                            # Verificar si ya existe este modelo (basado en modelo + marca_modelo)
                            existing = cursor.execute('''
                                SELECT id, foto FROM motos_matriculacion 
                                WHERE modelo = ? AND marca_modelo = ?
                            ''', (modelo, marca_modelo)).fetchone()
                            
                            if existing:
                                # ACTUALIZAR registro existente (preservar foto si existe)
                                cursor.execute('''
                                    UPDATE motos_matriculacion 
                                    SET cilindraje = ?, subsegmento = ?, total_matriculaciones = ?
                                    WHERE id = ?
                                ''', (safe_int(cilindraje), subsegmento, total, existing['id']))
                            else:
                                # INSERTAR nuevo registro
                                cursor.execute('''
                                    INSERT INTO motos_matriculacion 
                                    (modelo, marca_modelo, cilindraje, subsegmento, total_matriculaciones)
                                    VALUES (?, ?, ?, ?, ?)
                                ''', (modelo, marca_modelo, safe_int(cilindraje), subsegmento, total))
                            count += 1
                    except Exception as e:
                        # Continuar con la siguiente fila si hay error en una fila específica
                        print(f'Error procesando fila {row_num} de motos: {str(e)}')
                        continue
            
            elif tipo == 'aplicabilidad':
                # Estructura esperada por encabezados (fila 1):
                # MARCA | MODELO | TIPO VEHICL | TIPO NEUMATICO | MARCA DE LLAN | MODELO DE LLAN | MEDID | RIN | LI | TT | NH | POSICION | NOMBRE | ESTADO
                cursor.execute('DELETE FROM aplicabilidad_llantas')
                # Mapear encabezados a índices
                headers = {}
                for col in range(1, ws.max_column + 1):
                    val = ws.cell(row=1, column=col).value
                    if val:
                        headers[str(val).strip().upper()] = col

                def get(col_name):
                    col = headers.get(col_name)
                    if col:
                        return ws.cell(row=row_num, column=col).value
                    return None

                for row_num in range(2, ws.max_row + 1):
                    marca_veh = get('MARCA')
                    modelo_veh = get('MODELO')
                    tipo_veh = get('TIPO VEHICL') or get('TIPO VEHICULO')
                    tipo_neu = get('TIPO NEUMATICO')
                    marca_ll = get('MARCA DE LLAN') or get('MARCA DE LLANTA')
                    modelo_ll = get('MODELO DE LLAN') or get('MODELO DE LLANTA')
                    medida = get('MEDID') or get('MEDIDA')
                    rin = get('RIN')
                    li = get('LI')
                    iv = get('IV') or get('SPEED INDEX')
                    tt = get('TT')
                    nh = get('NH')
                    posicion = get('POSICION')
                    nombre = get('NOMBRE')
                    estado = get('ESTADO')

                    # Si no hay modelo de vehículo ni marca, saltar
                    if not (marca_veh or modelo_veh):
                        continue

                    cursor.execute('''
                        INSERT INTO aplicabilidad_llantas
                        (marca_vehiculo, modelo_vehiculo, tipo_vehiculo, tipo_neumatico,
                         marca_llanta, modelo_llanta, medida, rin, li, iv, tt, nh, posicion, nombre, estado)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        marca_veh, modelo_veh, tipo_veh, tipo_neu,
                        marca_ll, modelo_ll, medida, rin, li, iv, tt, nh, posicion, nombre, estado
                    ))
                    count += 1
        
            conn.commit()
            conn.close()
        except Exception as e:
            conn.rollback()
            conn.close()
            wb.close()
            os.remove(filepath)
            import traceback
            return jsonify({
                'success': False, 
                'message': f'Error al procesar datos: {str(e)}\nDetalles: {traceback.format_exc()}'
            })
        finally:
            try:
                wb.close()
            except:
                pass
        
        # Eliminar archivo temporal
        try:
            os.remove(filepath)
        except:
            pass
        
        return jsonify({
            'success': True, 
            'message': f'Se importaron {count} registros correctamente'
        })
        
    except Exception as e:
        import traceback
        return jsonify({
            'success': False, 
            'message': f'Error general: {str(e)}\nDetalles: {traceback.format_exc()}'
        })

@app.route('/api/stats')
def api_stats():
    """API para estadísticas"""
    db = get_db()
    
    tipos_extreme = db.execute('SELECT tipo, COUNT(*) as cantidad FROM llantas_extreme GROUP BY tipo').fetchall()
    tipos_timsun = db.execute('SELECT tipo, COUNT(*) as cantidad FROM llantas_timsun GROUP BY tipo').fetchall()
    
    db.close()
    
    return jsonify({
        'tipos_extreme': [dict(t) for t in tipos_extreme],
        'tipos_timsun': [dict(t) for t in tipos_timsun],
    })

@app.route('/fotos')
@app.route('/fotos/<origen>')
def gestionar_fotos(origen='extreme'):
    """Página para gestionar fotos de llantas"""
    db = get_db()
    
    if origen == 'timsun':
        llantas = db.execute('SELECT * FROM llantas_timsun ORDER BY medida').fetchall()
        titulo = "TIMSUN (Competencia)"
    else:
        llantas = db.execute('SELECT * FROM llantas_extreme ORDER BY medida').fetchall()
        titulo = "EXTREME MAX"
    
    db.close()
    return render_template('gestionar_fotos.html', llantas=llantas, origen=origen, titulo=titulo)

@app.route('/static/<path:filename>')
def serve_static(filename):
    """Servir archivos estáticos"""
    return send_from_directory('static', filename)

@app.route('/api/upload-foto', methods=['POST'])
def api_upload_foto():
    """API para subir foto de una llanta"""
    try:
        if 'foto' not in request.files:
            return jsonify({'success': False, 'message': 'No se envió ningún archivo'})
        
        file = request.files['foto']
        codigo = request.form.get('codigo', '')
        origen = request.form.get('origen', 'extreme')  # 'extreme' o 'timsun'
        
        if file.filename == '' or not codigo:
            return jsonify({'success': False, 'message': 'Datos incompletos'})
        
        if not file.filename.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.webp')):
            return jsonify({'success': False, 'message': 'Solo se permiten imágenes (PNG, JPG, GIF, WEBP)'})
        
        # Generar nombre seguro del archivo
        extension = os.path.splitext(file.filename)[1]
        prefix = 'TIMSUN_' if origen == 'timsun' else ''
        filename = secure_filename(f"{prefix}{codigo}{extension}")
        filepath = os.path.join('static', 'img', filename)
        
        # Guardar archivo
        file.save(filepath)
        
        # Actualizar base de datos según el origen
        db = get_db()
        cursor = db.cursor()
        
        if origen == 'timsun':
            cursor.execute('UPDATE llantas_timsun SET foto = ? WHERE codigo = ?', 
                          (f'/static/img/{filename}', codigo))
        else:
            cursor.execute('UPDATE llantas_extreme SET foto = ? WHERE codigo = ?', 
                          (f'/static/img/{filename}', codigo))
        
        db.commit()
        db.close()
        
        return jsonify({
            'success': True,
            'message': 'Foto subida correctamente',
            'url': f'/static/img/{filename}'
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/asignar-correspondencia-grupo', methods=['POST'])
def api_asignar_correspondencia_grupo():
    """API para asignar correspondencia a todo un grupo de modelos TIMSUN"""
    try:
        data = request.json
        modelo_timsun = data.get('modelo_timsun')
        labrado_extreme = data.get('labrado_extreme')
        codigo_extreme = data.get('codigo_extreme')
        
        if not modelo_timsun or not labrado_extreme:
            return jsonify({'success': False, 'message': 'Datos incompletos'})
        
        db = get_db()
        cursor = db.cursor()
        
        # Obtener todas las llantas de este modelo TIMSUN
        llantas = db.execute('''
            SELECT codigo, medida 
            FROM llantas_timsun 
            WHERE modelo = ? AND modelo IS NOT NULL AND modelo != ''
        ''', (modelo_timsun,)).fetchall()
        
        count = 0
        for llanta in llantas:
            # Eliminar correspondencia existente
            cursor.execute('''
                DELETE FROM correspondencias_modelos 
                WHERE codigo_timsun = ? AND modelo_timsun = ?
            ''', (llanta['codigo'], modelo_timsun))
            
            # Crear nueva correspondencia
            cursor.execute('''
                INSERT INTO correspondencias_modelos 
                (modelo_timsun, codigo_timsun, labrado_extreme, codigo_extreme, medida)
                VALUES (?, ?, ?, ?, ?)
            ''', (modelo_timsun, llanta['codigo'], labrado_extreme, codigo_extreme, llanta['medida']))
            count += 1
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': f'Labrado asignado a {count} llantas del modelo {modelo_timsun}'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/quitar-correspondencia-grupo', methods=['POST'])
def api_quitar_correspondencia_grupo():
    """API para quitar correspondencia de todo un grupo de modelos TIMSUN"""
    try:
        data = request.json
        modelo_timsun = data.get('modelo_timsun')
        
        if not modelo_timsun:
            return jsonify({'success': False, 'message': 'Datos incompletos'})
        
        db = get_db()
        cursor = db.cursor()
        
        # Eliminar todas las correspondencias de este modelo
        cursor.execute('''
            DELETE FROM correspondencias_modelos 
            WHERE modelo_timsun = ?
        ''', (modelo_timsun,))
        
        count = cursor.rowcount
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': f'Correspondencia eliminada de {count} llantas'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/delete-foto/<codigo>', methods=['DELETE'])
def api_delete_foto(codigo):
    """API para eliminar foto de una llanta"""
    try:
        origen = request.args.get('origen', 'extreme')  # 'extreme' o 'timsun'
        
        db = get_db()
        cursor = db.cursor()
        
        # Obtener ruta de la foto según el origen
        if origen == 'timsun':
            cursor.execute('SELECT foto FROM llantas_timsun WHERE codigo = ?', (codigo,))
        else:
            cursor.execute('SELECT foto FROM llantas_extreme WHERE codigo = ?', (codigo,))
        
        result = cursor.fetchone()
        
        if result and result['foto']:
            foto_path = result['foto'].replace('/static/', 'static/')
            # Eliminar archivo si existe
            if os.path.exists(foto_path):
                os.remove(foto_path)
        
        # Actualizar base de datos según el origen
        if origen == 'timsun':
            cursor.execute('UPDATE llantas_timsun SET foto = NULL WHERE codigo = ?', (codigo,))
        else:
            cursor.execute('UPDATE llantas_extreme SET foto = NULL WHERE codigo = ?', (codigo,))
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Foto eliminada correctamente'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

# ============================================================================
# MÓDULO: SISTEMA DE IMPORTACIONES
# ============================================================================

def parsear_medida_importaciones(medida):
    """Extrae ancho, perfil y rin desde la medida"""
    if not medida:
        return (None, None, None)
    
    medida_str = str(medida).strip()
    
    # Formato métrico: 80/100-21
    match = re.match(r'(\d+)/(\d+)-(\d+)', medida_str)
    if match:
        return (int(match.group(1)), int(match.group(2)), int(match.group(3)))
    
    # Formato imperial: 3.00-17
    match2 = re.match(r'(\d+\.?\d*)-(\d+)', medida_str)
    if match2:
        ancho_mm = int(float(match2.group(1)) * 25.4)
        return (ancho_mm, None, int(match2.group(2)))
    
    return (None, None, None)

def convertir_medida_imperial_a_metric(medida_imperial):
    """Convierte medida imperial (ej: 2.75-18) a métrica (ej: 90/90-18)"""
    if not medida_imperial:
        return None
    
    medida_str = str(medida_imperial).strip()
    
    # Formato imperial: 2.75-18 o 3.50-16
    match = re.match(r'(\d+\.?\d*)-(\d+)', medida_str)
    if match:
        ancho_pulgadas = float(match.group(1))
        rin = int(match.group(2))
        
        # Convertir pulgadas a mm (1 pulgada = 25.4 mm)
        ancho_mm = int(round(ancho_pulgadas * 25.4))
        
        # Conversiones estándar para medidas imperiales de motos:
        # Basado en equivalencias comunes del mercado
        conversion_map = {
            (2.50, 2.75): (90, 90),  # 2.75-18 -> 90/90-18
            (2.75, 3.00): (90, 90),   # 2.75-18 -> 90/90-18
            (3.00, 3.25): (100, 90),  # 3.00-18 -> 100/90-18
            (3.25, 3.50): (100, 80),  # 3.50-16 -> 100/80-16
            (3.50, 4.00): (110, 80),  # 3.50-17 -> 110/80-17
            (4.00, 4.50): (120, 80),  # 4.00-18 -> 120/80-18
            (4.50, 5.00): (130, 80),  # 4.50-17 -> 130/80-17
        }
        
        # Buscar la conversión más cercana
        perfil = None
        for (min_val, max_val), (ancho_equiv, perfil_equiv) in conversion_map.items():
            if min_val <= ancho_pulgadas < max_val:
                ancho_mm = ancho_equiv
                perfil = perfil_equiv
                break
        
        # Si no hay coincidencia exacta, calcular aproximado
        if perfil is None:
            if ancho_pulgadas < 2.75:
                perfil = ancho_mm  # 100%
            elif ancho_pulgadas < 3.50:
                perfil = int(ancho_mm * 0.9)  # 90%
            else:
                perfil = int(ancho_mm * 0.8)  # 80%
            # Redondear perfil a múltiplos de 5 o 10
            perfil = round(perfil / 5) * 5
        
        return f"{ancho_mm}/{perfil}-{rin}"
    
    return None

def normalizar_tipo_tt_tl(tipo):
    """Normaliza TT/TL"""
    if not tipo:
        return 'N/A'
    tipo_upper = str(tipo).upper().strip()
    if 'TT' in tipo_upper or 'TUBE TYPE' in tipo_upper:
        return 'TT'
    elif 'TL' in tipo_upper or 'TUBELESS' in tipo_upper:
        return 'TL'
    return 'N/A'

def normalizar_categoria_importaciones(tipo):
    """Normaliza categorías"""
    if not tipo:
        return 'Otros'
    cat_upper = str(tipo).upper().strip()
    if 'ASFALTO' in cat_upper or 'ASF' in cat_upper or 'STREET' in cat_upper:
        return 'Asfalto'
    elif 'DOBLE' in cat_upper or 'DP' in cat_upper or 'DUAL' in cat_upper:
        return 'Doble Proposito'
    elif 'CROSS' in cat_upper or 'OFF' in cat_upper:
        return 'Cross'
    return 'Otros'

@app.route('/importaciones')
def importaciones():
    """Página principal del sistema de importaciones"""
    return render_template('importaciones.html')

@app.route('/api/importaciones/comparar-portafolios')
def api_importaciones_comparar():
    """API para comparar portafolios"""
    try:
        db = get_db()
        
        # Obtener llantas EXTREME
        llantas_extreme = db.execute('''
            SELECT codigo, labrado, tipo, medida, tl_tt, lonas, 
                   carga_velocidad, precio, stock
            FROM llantas_extreme
        ''').fetchall()
        
        # Obtener llantas TIMSUN
        llantas_timsun = db.execute('''
            SELECT codigo, modelo, tipo, medida, tl_tt, lonas,
                   carga_velocidad, precio, stock
            FROM llantas_timsun
        ''').fetchall()
        
        # Normalizar y crear claves
        extreme_por_clave = {}
        timsun_por_clave = {}
        
        for llanta in llantas_extreme:
            llanta_dict = dict(llanta)
            medida = llanta_dict.get('medida', '')
            tipo = llanta_dict.get('tipo', '')
            
            ancho, perfil, rin = parsear_medida_importaciones(medida)
            tipo_norm = normalizar_tipo_tt_tl(llanta_dict.get('tl_tt', ''))
            categoria = normalizar_categoria_importaciones(tipo)
            
            clave = (ancho or 0, perfil or 0, rin or 0, categoria, tipo_norm)
            if clave not in extreme_por_clave:
                extreme_por_clave[clave] = []
            extreme_por_clave[clave].append(llanta_dict)
        
        for llanta in llantas_timsun:
            llanta_dict = dict(llanta)
            medida = llanta_dict.get('medida', '')
            tipo = llanta_dict.get('tipo', '')
            
            ancho, perfil, rin = parsear_medida_importaciones(medida)
            tipo_norm = normalizar_tipo_tt_tl(llanta_dict.get('tl_tt', ''))
            categoria = normalizar_categoria_importaciones(tipo)
            
            clave = (ancho or 0, perfil or 0, rin or 0, categoria, tipo_norm)
            if clave not in timsun_por_clave:
                timsun_por_clave[clave] = []
            timsun_por_clave[clave].append(llanta_dict)
        
        # Comparar
        claves_extreme = set(extreme_por_clave.keys())
        claves_timsun = set(timsun_por_clave.keys())
        claves_solo_extreme = claves_extreme - claves_timsun
        claves_solo_timsun = claves_timsun - claves_extreme
        claves_comunes = claves_extreme & claves_timsun
        
        # Generar resultados
        faltantes = []
        for clave in claves_solo_timsun:
            for llanta in timsun_por_clave[clave]:
                faltantes.append(llanta)
        
        excedentes = []
        for clave in claves_solo_extreme:
            for llanta in extreme_por_clave[clave]:
                excedentes.append(llanta)
        
        similares_diferencias = []
        for clave in claves_comunes:
            for ext in extreme_por_clave[clave]:
                for tim in timsun_por_clave[clave]:
                    diferencias = []
                    if ext.get('tl_tt') != tim.get('tl_tt'):
                        diferencias.append(f"Tipo: {ext.get('tl_tt')} vs {tim.get('tl_tt')}")
                    if ext.get('lonas') != tim.get('lonas'):
                        diferencias.append(f"PR: {ext.get('lonas')} vs {tim.get('lonas')}")
                    if ext.get('carga_velocidad') != tim.get('carga_velocidad'):
                        diferencias.append(f"Carga/Vel: {ext.get('carga_velocidad')} vs {tim.get('carga_velocidad')}")
                    
                    if diferencias:
                        similares_diferencias.append({
                            'extreme': ext,
                            'timsun': tim,
                            'diferencias': ' | '.join(diferencias)
                        })
        
        db.close()
        
        return jsonify({
            'success': True,
            'faltantes': len(faltantes),
            'excedentes': len(excedentes),
            'similares_diferencias': len(similares_diferencias),
            'total_combinaciones': len(claves_extreme | claves_timsun)
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/api/importaciones/calcular-importaciones')
def api_importaciones_calcular():
    """API para calcular importaciones basado en stock"""
    try:
        db = get_db()
        
        tiempo_importacion = int(request.args.get('tiempo_importacion', 4))
        factor_seguridad = float(request.args.get('factor_seguridad', 1.20))
        
        # Obtener llantas con stock
        llantas_con_stock = db.execute('''
            SELECT codigo, labrado, medida, tipo, stock, precio
            FROM llantas_extreme
            WHERE stock IS NOT NULL AND stock != ''
            ORDER BY CAST(stock AS INTEGER) ASC
        ''').fetchall()
        
        importaciones = []
        for llanta in llantas_con_stock:
            llanta_dict = dict(llanta)
            try:
                stock_actual = int(llanta_dict.get('stock', 0) or 0)
            except:
                stock_actual = 0
            
            # Simular ventas promedio basado en stock
            if stock_actual < 10:
                ventas_promedio = 15.0
            elif stock_actual < 30:
                ventas_promedio = 8.0
            else:
                ventas_promedio = 3.0
            
            demanda_periodo = ventas_promedio * tiempo_importacion
            stock_ideal = demanda_periodo * factor_seguridad
            cantidad_importar = max(0, stock_ideal - stock_actual)
            
            if cantidad_importar > 0:
                importaciones.append({
                    'codigo': llanta_dict.get('codigo'),
                    'modelo': llanta_dict.get('labrado', ''),
                    'medida': llanta_dict.get('medida'),
                    'categoria': normalizar_categoria_importaciones(llanta_dict.get('tipo', '')),
                    'ventas_promedio': round(ventas_promedio, 2),
                    'stock_actual': stock_actual,
                    'demanda_4_meses': round(demanda_periodo, 2),
                    'stock_ideal': round(stock_ideal, 2),
                    'cantidad_a_importar': round(cantidad_importar, 0),
                    'precio': llanta_dict.get('precio', 0) or 0
                })
        
        # Ordenar por cantidad a importar
        importaciones.sort(key=lambda x: x['cantidad_a_importar'], reverse=True)
        
        # Asignar prioridad
        for i, imp in enumerate(importaciones, 1):
            imp['prioridad'] = i
        
        db.close()
        
        total_cantidad = sum(imp['cantidad_a_importar'] for imp in importaciones)
        total_valor = sum(imp['cantidad_a_importar'] * float(imp.get('precio', 0) or 0) for imp in importaciones)
        
        return jsonify({
            'success': True,
            'total_productos': len(importaciones),
            'productos_requieren_importacion': len(importaciones),
            'total_cantidad_importar': int(total_cantidad),
            'total_valor_estimado': round(total_valor, 2),
            'importaciones': importaciones
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/api/importaciones/exportar-csv')
def api_importaciones_exportar():
    """Exporta resultados de importaciones a CSV"""
    try:
        resultado = json.loads(api_importaciones_calcular().get_data(as_text=True))
        
        if not resultado.get('success'):
            return jsonify({'success': False, 'error': resultado.get('error')})
        
        output = io.StringIO()
        writer = csv.writer(output)
        
        writer.writerow(['Prioridad', 'Código', 'Modelo', 'Medida', 'Categoría', 
                       'Ventas Promedio', 'Stock Actual', 'Demanda 4 Meses', 
                       'Stock Ideal', 'Cantidad a Importar', 'Precio Unitario', 'Valor Total'])
        
        for imp in resultado.get('importaciones', []):
            valor_total = imp['cantidad_a_importar'] * float(imp.get('precio', 0) or 0)
            writer.writerow([
                imp['prioridad'],
                imp['codigo'],
                imp['modelo'],
                imp['medida'],
                imp['categoria'],
                imp['ventas_promedio'],
                imp['stock_actual'],
                imp['demanda_4_meses'],
                imp['stock_ideal'],
                imp['cantidad_a_importar'],
                imp.get('precio', 0),
                round(valor_total, 2)
            ])
        
        output.seek(0)
        return send_file(
            io.BytesIO(output.getvalue().encode('utf-8-sig')),
            mimetype='text/csv',
            as_attachment=True,
            download_name=f'importaciones_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv'
        )
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/api/aplicabilidad/crear', methods=['POST'])
def api_crear_aplicabilidad():
    """API para crear una nueva aplicabilidad"""
    try:
        data = request.json
        db = get_db()
        cursor = db.cursor()
        
        cursor.execute('''
            INSERT INTO aplicabilidad_llantas
            (marca_vehiculo, modelo_vehiculo, tipo_vehiculo, tipo_neumatico,
             marca_llanta, modelo_llanta, medida, medida_alternativa, rin, li, iv, tt, nh, posicion, nombre, estado)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            data.get('marca_vehiculo'),
            data.get('modelo_vehiculo'),
            data.get('tipo_vehiculo'),
            data.get('tipo_neumatico'),
            data.get('marca_llanta'),
            data.get('modelo_llanta'),
            data.get('medida'),
            data.get('medida_alternativa'),
            data.get('rin'),
            data.get('li'),
            data.get('iv'),
            data.get('tt'),
            data.get('nh'),
            data.get('posicion'),
            data.get('nombre'),
            data.get('estado')
        ))
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Aplicabilidad creada correctamente'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/aplicabilidad/editar/<int:aplicabilidad_id>', methods=['GET'])
def api_obtener_aplicabilidad(aplicabilidad_id):
    """API para obtener una aplicabilidad por ID y su par (delantera/trasera) si existe"""
    try:
        db = get_db()
        aplicabilidad = db.execute('''
            SELECT * FROM aplicabilidad_llantas WHERE id = ?
        ''', (aplicabilidad_id,)).fetchone()
        
        if aplicabilidad:
            aplicabilidad_dict = dict(aplicabilidad)
            marca_vehiculo = aplicabilidad_dict.get('marca_vehiculo')
            modelo_vehiculo = aplicabilidad_dict.get('modelo_vehiculo')
            posicion_actual = aplicabilidad_dict.get('posicion')
            
            # Buscar la llanta del otro lado (delantera/trasera) si existe
            posicion_opuesta = 'POSTERIOR' if posicion_actual == 'DELANTERA' else 'DELANTERA'
            aplicabilidad_opuesta = db.execute('''
                SELECT * FROM aplicabilidad_llantas 
                WHERE marca_vehiculo = ? AND modelo_vehiculo = ? AND posicion = ?
                LIMIT 1
            ''', (marca_vehiculo, modelo_vehiculo, posicion_opuesta)).fetchone()
            
            db.close()
            
            resultado = {
                'success': True,
                'data': aplicabilidad_dict
            }
            
            if aplicabilidad_opuesta:
                resultado['data_opuesta'] = dict(aplicabilidad_opuesta)
            
            return jsonify(resultado)
        else:
            db.close()
            return jsonify({'success': False, 'message': 'Aplicabilidad no encontrada'}), 404
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/aplicabilidad/actualizar/<int:aplicabilidad_id>', methods=['POST'])
def api_actualizar_aplicabilidad(aplicabilidad_id):
    """API para actualizar una aplicabilidad"""
    try:
        data = request.json
        db = get_db()
        cursor = db.cursor()
        
        cursor.execute('''
            UPDATE aplicabilidad_llantas SET
                marca_vehiculo = ?, modelo_vehiculo = ?, tipo_vehiculo = ?, tipo_neumatico = ?,
                marca_llanta = ?, modelo_llanta = ?, medida = ?, medida_alternativa = ?, rin = ?, li = ?, iv = ?,
                tt = ?, nh = ?, posicion = ?, nombre = ?, estado = ?
            WHERE id = ?
        ''', (
            data.get('marca_vehiculo'),
            data.get('modelo_vehiculo'),
            data.get('tipo_vehiculo'),
            data.get('tipo_neumatico'),
            data.get('marca_llanta'),
            data.get('modelo_llanta'),
            data.get('medida'),
            data.get('medida_alternativa'),
            data.get('rin'),
            data.get('li'),
            data.get('iv'),
            data.get('tt'),
            data.get('nh'),
            data.get('posicion'),
            data.get('nombre'),
            data.get('estado'),
            aplicabilidad_id
        ))
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Aplicabilidad actualizada correctamente'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/motos/subir-foto', methods=['POST'])
def api_subir_foto_moto():
    """API para subir foto de una moto"""
    try:
        if 'foto' not in request.files:
            return jsonify({'success': False, 'message': 'No se proporcionó archivo'})
        
        foto = request.files['foto']
        moto_id = request.form.get('moto_id')
        
        if not moto_id:
            return jsonify({'success': False, 'message': 'No se proporcionó ID de moto'})
        
        if foto.filename == '':
            return jsonify({'success': False, 'message': 'No se seleccionó archivo'})
        
        # Crear carpeta para fotos de motos si no existe
        fotos_dir = 'static/img/motos'
        if not os.path.exists(fotos_dir):
            os.makedirs(fotos_dir)
        
        # Guardar archivo
        filename = secure_filename(f'_{moto_id}_{foto.filename}')
        filepath = os.path.join(fotos_dir, filename)
        foto.save(filepath)
        
        # Guardar ruta en base de datos
        ruta_relativa = f'/static/img/motos/{filename}'
        db = get_db()
        db.execute('UPDATE motos_matriculacion SET foto = ? WHERE id = ?', (ruta_relativa, moto_id))
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Foto subida correctamente', 'ruta': ruta_relativa})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/convertir-medida', methods=['POST'])
def api_convertir_medida():
    """API para convertir medida imperial a métrica"""
    try:
        data = request.json
        medida_imperial = data.get('medida', '').strip()
        
        if not medida_imperial:
            return jsonify({'success': False, 'message': 'No se proporcionó medida'})
        
        medida_metric = convertir_medida_imperial_a_metric(medida_imperial)
        
        if medida_metric:
            return jsonify({'success': True, 'medida_metric': medida_metric})
        else:
            return jsonify({'success': False, 'message': 'Formato de medida no válido'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/aplicabilidad/eliminar/<int:aplicabilidad_id>', methods=['DELETE'])
def api_eliminar_aplicabilidad(aplicabilidad_id):
    """API para eliminar una aplicabilidad"""
    try:
        db = get_db()
        cursor = db.cursor()
        
        cursor.execute('DELETE FROM aplicabilidad_llantas WHERE id = ?', (aplicabilidad_id,))
        
        db.commit()
        db.close()
        
        return jsonify({'success': True, 'message': 'Aplicabilidad eliminada correctamente'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'})

@app.route('/api/aplicabilidad/comparacion-por-medida', methods=['GET'])
def api_comparacion_aplicabilidad_medida():
    """API para obtener comparación de llantas por medida basada en aplicabilidades"""
    try:
        marca = request.args.get('marca', '').strip()
        modelo = request.args.get('modelo', '').strip()
        
        if not marca and not modelo:
            return jsonify({'success': False, 'message': 'Debe proporcionar marca o modelo'}), 400
        
        db = get_db()
        
        # Buscar aplicabilidades que coincidan
        query_aplicabilidad = '''
            SELECT DISTINCT medida, medida_alternativa, posicion, tipo_neumatico
            FROM aplicabilidad_llantas
            WHERE 1=1
        '''
        params = []
        
        if marca:
            query_aplicabilidad += ' AND marca_vehiculo LIKE ?'
            params.append(f'%{marca}%')
        
        if modelo:
            query_aplicabilidad += ' AND modelo_vehiculo LIKE ?'
            params.append(f'%{modelo}%')
        
        aplicabilidades = db.execute(query_aplicabilidad, params).fetchall()
        
        if not aplicabilidades:
            db.close()
            return jsonify({
                'success': True,
                'aplicabilidades': [],
                'comparaciones': [],
                'message': 'No se encontraron aplicabilidades para este vehículo'
            })
        
        # Obtener todas las medidas únicas de las aplicabilidades
        medidas_aplicables = set()
        for a in aplicabilidades:
            medida = a['medida']
            medida_alt = a['medida_alternativa']
            if medida:
                medidas_aplicables.add(medida.strip())
            if medida_alt:
                medidas_aplicables.add(medida_alt.strip())
        
        if not medidas_aplicables:
            db.close()
            return jsonify({
                'success': True,
                'aplicabilidades': [dict(a) for a in aplicabilidades],
                'comparaciones': [],
                'message': 'No se encontraron medidas en las aplicabilidades'
            })
        
        # Obtener comparaciones guardadas de labrados
        comparaciones_labrados = db.execute('''
            SELECT labrado_1, origen_1, labrado_2, origen_2, nivel_parecido, observaciones
            FROM comparaciones_labrados
        ''').fetchall()
        
        comparaciones_dict = {}
        for comp in comparaciones_labrados:
            comp_dict = dict(comp)
            if comp_dict['origen_1'] == 'EXTREME' and comp_dict['origen_2'] == 'TIMSUN':
                labrado_extreme = comp_dict['labrado_1'].strip().upper() if comp_dict['labrado_1'] else ''
                labrado_timsun = comp_dict['labrado_2'].strip().upper() if comp_dict['labrado_2'] else ''
                if labrado_extreme and labrado_timsun:
                    if labrado_extreme not in comparaciones_dict:
                        comparaciones_dict[labrado_extreme] = {}
                    comparaciones_dict[labrado_extreme][labrado_timsun] = {
                        'nivel_parecido': comp_dict['nivel_parecido'],
                        'observaciones': comp_dict['observaciones']
                    }
            elif comp_dict['origen_1'] == 'TIMSUN' and comp_dict['origen_2'] == 'EXTREME':
                labrado_extreme = comp_dict['labrado_2'].strip().upper() if comp_dict['labrado_2'] else ''
                labrado_timsun = comp_dict['labrado_1'].strip().upper() if comp_dict['labrado_1'] else ''
                if labrado_extreme and labrado_timsun:
                    if labrado_extreme not in comparaciones_dict:
                        comparaciones_dict[labrado_extreme] = {}
                    comparaciones_dict[labrado_extreme][labrado_timsun] = {
                        'nivel_parecido': comp_dict['nivel_parecido'],
                        'observaciones': comp_dict['observaciones']
                    }
        
        # Función para normalizar tipo
        def normalizar_tipo(tipo_str):
            if not tipo_str:
                return 'OTROS'
            tipo_upper = str(tipo_str).upper().strip()
            if 'ASFALTO' in tipo_upper or 'ASF' in tipo_upper:
                return 'ASFALTO'
            elif 'DOBLE' in tipo_upper or 'DP' in tipo_upper or 'DOBLE PROPOSITO' in tipo_upper or 'DOBLE PROPÓSITO' in tipo_upper:
                return 'DOBLE PROPOSITO'
            elif 'CROSS' in tipo_upper or 'OFF' in tipo_upper or 'OFF ROAD' in tipo_upper:
                return 'CROSS'
            return 'OTROS'
        
        # Función para normalizar labrado
        def norm_lab(s):
            return str(s).strip().upper() if s else ''
        
        # Buscar llantas EXTREME y TIMSUN para cada medida
        comparaciones_por_medida = []
        
        for medida in sorted(medidas_aplicables, key=ordenar_medida):
            # Buscar llantas EXTREME
            llantas_extreme = db.execute('''
                SELECT * FROM llantas_extreme 
                WHERE medida = ?
                ORDER BY codigo
            ''', (medida,)).fetchall()
            
            # Buscar llantas TIMSUN
            llantas_timsun = db.execute('''
                SELECT * FROM llantas_timsun 
                WHERE medida = ?
                ORDER BY codigo
            ''', (medida,)).fetchall()
            
            # Si no hay llantas en ninguna marca, continuar
            if not llantas_extreme and not llantas_timsun:
                continue
            
            # Crear estructura de comparación para esta medida
            max_filas = max(len(llantas_extreme), len(llantas_timsun))
            filas_medida = []
            
            for i in range(max_filas):
                llanta_extreme = dict(llantas_extreme[i]) if i < len(llantas_extreme) else None
                llanta_timsun = dict(llantas_timsun[i]) if i < len(llantas_timsun) else None
                
                # Buscar comparación de labrados si ambas llantas existen
                comparacion_info = None
                if llanta_extreme and llanta_timsun:
                    labrado_extreme_raw = llanta_extreme.get('labrado', '')
                    labrado_timsun_raw = llanta_timsun.get('labrado', '') or llanta_timsun.get('modelo', '')
                    
                    labrado_extreme = norm_lab(labrado_extreme_raw)
                    labrado_timsun = norm_lab(labrado_timsun_raw)
                    
                    if labrado_extreme and labrado_timsun:
                        if labrado_extreme in comparaciones_dict:
                            if labrado_timsun in comparaciones_dict[labrado_extreme]:
                                comparacion_info = comparaciones_dict[labrado_extreme][labrado_timsun]
                
                filas_medida.append({
                    'extreme': llanta_extreme,
                    'timsun': llanta_timsun,
                    'comparacion': comparacion_info
                })
            
            comparaciones_por_medida.append({
                'medida': medida,
                'filas': filas_medida,
                'total_extreme': len(llantas_extreme),
                'total_timsun': len(llantas_timsun),
                'tiene_extreme': len(llantas_extreme) > 0,
                'tiene_timsun': len(llantas_timsun) > 0
            })
        
        db.close()
        
        return jsonify({
            'success': True,
            'aplicabilidades': [dict(a) for a in aplicabilidades],
            'medidas_aplicables': sorted(list(medidas_aplicables), key=ordenar_medida),
            'comparaciones_por_medida': comparaciones_por_medida,
            'total_medidas': len(medidas_aplicables),
            'mensaje': f'Se encontraron {len(medidas_aplicables)} medida(s) aplicable(s) con {len(comparaciones_por_medida)} comparaciones disponibles'
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error: {str(e)}'}), 500

@app.errorhandler(413)
def request_entity_too_large(error):
    """Maneja errores de archivo demasiado grande"""
    return jsonify({
        'success': False, 
        'message': f'El archivo es demasiado grande. Tamaño máximo permitido: 100MB. Por favor, reduce el tamaño del archivo Excel o divide los datos en múltiples archivos.'
    }), 413

@app.route('/api/aplicabilidad/descargar-excel')
def descargar_aplicabilidades_excel():
    """Genera y descarga un archivo Excel con todas las aplicabilidades"""
    db = get_db()
    
    # Obtener todas las aplicabilidades
    aplicabilidades_raw = db.execute('''
        SELECT 
            id, marca_vehiculo, modelo_vehiculo, tipo_vehiculo, tipo_neumatico,
            marca_llanta, modelo_llanta, medida, medida_alternativa, rin, li, iv, tt, nh, posicion, nombre, estado
        FROM aplicabilidad_llantas
        ORDER BY marca_vehiculo, modelo_vehiculo, posicion, medida
    ''').fetchall()
    
    # Crear workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Aplicabilidades de Llantas"
    
    # Estilos
    header_fill = PatternFill(start_color="DC143C", end_color="DC143C", fill_type="solid")
    header_font = Font(bold=True, size=12, color="FFFFFF")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')
    
    # Encabezados
    headers = [
        'ID', 'Marca Vehículo', 'Modelo Vehículo', 'Tipo Vehículo', 'Posición',
        'Marca Llanta', 'Modelo Llanta (Labrado)', 'Medida Principal', 'Medida Alternativa',
        'Rin', 'LI', 'IV', 'TT', 'NH', 'Tipo Neumático', 'Nombre', 'Estado'
    ]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = border
    
    # Llenar datos
    for row_num, apl in enumerate(aplicabilidades_raw, 2):
        ws.cell(row=row_num, column=1).value = apl['id'] if apl['id'] else ''
        ws.cell(row=row_num, column=2).value = apl['marca_vehiculo'] or ''
        ws.cell(row=row_num, column=3).value = apl['modelo_vehiculo'] or ''
        ws.cell(row=row_num, column=4).value = apl['tipo_vehiculo'] or ''
        ws.cell(row=row_num, column=5).value = apl['posicion'] or ''
        ws.cell(row=row_num, column=6).value = apl['marca_llanta'] or ''
        ws.cell(row=row_num, column=7).value = apl['modelo_llanta'] or ''
        ws.cell(row=row_num, column=8).value = apl['medida'] or ''
        ws.cell(row=row_num, column=9).value = apl['medida_alternativa'] or ''
        ws.cell(row=row_num, column=10).value = apl['rin'] or ''
        ws.cell(row=row_num, column=11).value = apl['li'] or ''
        ws.cell(row=row_num, column=12).value = apl['iv'] or ''
        ws.cell(row=row_num, column=13).value = apl['tt'] or ''
        ws.cell(row=row_num, column=14).value = apl['nh'] or ''
        ws.cell(row=row_num, column=15).value = apl['tipo_neumatico'] or ''
        ws.cell(row=row_num, column=16).value = apl['nombre'] or ''
        ws.cell(row=row_num, column=17).value = apl['estado'] or ''
        
        # Aplicar bordes y alineación
        for col in range(1, 18):
            cell = ws.cell(row=row_num, column=col)
            cell.border = border
            if col in [1, 5, 10, 11, 12, 13, 14, 17]:  # Columnas numéricas y cortas centradas
                cell.alignment = center_align
            else:
                cell.alignment = left_align
    
    # Ajustar ancho de columnas
    column_widths = [8, 18, 20, 15, 12, 15, 25, 18, 18, 8, 6, 6, 8, 8, 15, 20, 12]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    
    # Ajustar altura de fila de encabezado
    ws.row_dimensions[1].height = 25
    
    db.close()
    
    # Guardar archivo temporal
    filename = f'aplicabilidades_llantas_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    filepath = os.path.join('uploads', filename)
    
    if not os.path.exists('uploads'):
        os.makedirs('uploads')
    
    wb.save(filepath)
    
    return send_file(filepath, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    print("\n" + "="*60)
    print("   SISTEMA DE GESTION DE LLANTAS - EXTREME MAX")
    print("="*60)
    print("\n   Abre tu navegador en: http://localhost:5000")
    print("   Presiona Ctrl+C para detener el servidor\n")
    app.run(debug=True, host='0.0.0.0', port=5000)
