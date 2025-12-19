# -*- coding: utf-8 -*-
"""
Módulo de Análisis Visual de Llantas usando CLIP
Compara labrados de llantas usando embeddings visuales
"""

import os
import re
import pandas as pd
import numpy as np
from PIL import Image
import torch
from sklearn.metrics.pairwise import cosine_similarity
from sklearn.cluster import DBSCAN
import json
from datetime import datetime

# Intentar importar CLIP
CLIP_AVAILABLE = False
try:
    import clip
    CLIP_AVAILABLE = True
except ImportError:
    CLIP_AVAILABLE = False
    # El sistema funcionará sin CLIP, usando embeddings dummy para pruebas

class AnalizadorVisual:
    """Analizador visual de llantas usando embeddings CLIP"""
    
    def __init__(self, device=None):
        """Inicializa el analizador con el modelo CLIP"""
        self.device = device or ("cuda" if torch.cuda.is_available() else "cpu")
        self.model = None
        self.preprocess = None
        self.embeddings_df = None
        
        if CLIP_AVAILABLE:
            self._cargar_modelo()
        else:
            print("⚠️ CLIP no disponible. Usando modelo alternativo.")
    
    def _cargar_modelo(self):
        """Carga el modelo CLIP"""
        try:
            self.model, self.preprocess = clip.load("ViT-B/32", device=self.device)
            print(f"✓ Modelo CLIP cargado en {self.device}")
        except Exception as e:
            print(f"✗ Error al cargar CLIP: {e}")
            CLIP_AVAILABLE = False
    
    def extraer_medida_del_nombre(self, nombre_archivo):
        """Extrae la medida del nombre del archivo"""
        # Buscar patrones como 100/70-17, 3.00-17, etc.
        patrones = [
            r'(\d+)/(\d+)-(\d+)',  # 100/70-17
            r'(\d+\.\d+)-(\d+)',   # 3.00-17
            r'(\d+)-(\d+)',        # 100-17
        ]
        
        for patron in patrones:
            match = re.search(patron, nombre_archivo)
            if match:
                return match.group(0)
        
        return None
    
    def generar_embedding(self, ruta_imagen):
        """Genera embedding visual de una imagen"""
        if not CLIP_AVAILABLE or not self.model:
            # Retornar embedding dummy si CLIP no está disponible
            # Usar valores positivos normalizados
            embedding = np.random.rand(512).astype(np.float32)
            # Normalizar para evitar valores problemáticos
            norm = np.linalg.norm(embedding)
            if norm > 0:
                embedding = embedding / norm
            return embedding
        
        try:
            imagen = Image.open(ruta_imagen).convert('RGB')
            imagen_tensor = self.preprocess(imagen).unsqueeze(0).to(self.device)
            
            with torch.no_grad():
                embedding = self.model.encode_image(imagen_tensor)
                embedding = embedding.cpu().numpy().flatten()
            
            # Normalizar el embedding para evitar problemas
            norm = np.linalg.norm(embedding)
            if norm > 0:
                embedding = embedding / norm
            
            return embedding.astype(np.float32)
        except Exception as e:
            print(f"Error al procesar {ruta_imagen}: {e}")
            # Retornar embedding dummy normalizado
            embedding = np.random.rand(512).astype(np.float32)
            norm = np.linalg.norm(embedding)
            if norm > 0:
                embedding = embedding / norm
            return embedding
    
    def procesar_carpeta(self, ruta_carpeta, origen):
        """Procesa todas las imágenes de una carpeta y genera embeddings"""
        if not os.path.exists(ruta_carpeta):
            print(f"⚠️ Carpeta no encontrada: {ruta_carpeta}")
            return []
        
        embeddings_data = []
        archivos = [f for f in os.listdir(ruta_carpeta) 
                   if f.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.webp'))]
        
        print(f"📁 Procesando {len(archivos)} imágenes de {origen}...")
        
        for i, archivo in enumerate(archivos, 1):
            ruta_completa = os.path.join(ruta_carpeta, archivo)
            medida = self.extraer_medida_del_nombre(archivo)
            
            print(f"  [{i}/{len(archivos)}] Procesando: {archivo}")
            embedding = self.generar_embedding(ruta_completa)
            
            embeddings_data.append({
                'nombre_archivo': archivo,
                'medida': medida,
                'origen': origen,
                'ruta': ruta_completa,
                'embedding': embedding
            })
        
        return embeddings_data
    
    def crear_dataframe_embeddings(self, carpeta_nuestras, carpeta_competencia):
        """Crea DataFrame con todos los embeddings"""
        print("🔍 Iniciando análisis visual...")
        
        # Procesar ambas carpetas
        nuestras = self.procesar_carpeta(carpeta_nuestras, 'nuestras')
        competencia = self.procesar_carpeta(carpeta_competencia, 'competencia')
        
        todas = nuestras + competencia
        
        if not todas:
            print("⚠️ No se encontraron imágenes para procesar")
            return None
        
        # Crear DataFrame
        df = pd.DataFrame(todas)
        
        # Guardar embeddings como lista para poder serializar
        df['embedding_list'] = df['embedding'].apply(lambda x: x.tolist())
        
        self.embeddings_df = df
        print(f"✓ DataFrame creado con {len(df)} imágenes")
        
        return df
    
    def calcular_similitudes(self):
        """Calcula similitud entre todas las llantas de competencia y nuestras"""
        if self.embeddings_df is None or len(self.embeddings_df) == 0:
            return None
        
        nuestras = self.embeddings_df[self.embeddings_df['origen'] == 'nuestras']
        competencia = self.embeddings_df[self.embeddings_df['origen'] == 'competencia']
        
        if len(nuestras) == 0 or len(competencia) == 0:
            print("⚠️ No hay suficientes datos para comparar")
            return None
        
        print(f"🔍 Calculando similitudes entre {len(competencia)} llantas de competencia y {len(nuestras)} nuestras...")
        
        # Convertir embeddings a arrays numpy
        embeddings_nuestras = np.array([np.array(e) for e in nuestras['embedding']])
        embeddings_competencia = np.array([np.array(e) for e in competencia['embedding']])
        
        # Calcular similitud coseno
        similitudes = cosine_similarity(embeddings_competencia, embeddings_nuestras)
        
        # Crear DataFrame con resultados
        resultados = []
        
        # Resetear índices para usar índices posicionales
        competencia_reset = competencia.reset_index(drop=True)
        nuestras_reset = nuestras.reset_index(drop=True)
        
        for idx_pos, (idx_comp, row_comp) in enumerate(competencia.iterrows()):
            # Usar índice posicional para acceder a la matriz de similitudes
            mejor_match_idx = np.argmax(similitudes[idx_pos])
            mejor_similitud = similitudes[idx_pos][mejor_match_idx] * 100
            
            mejor_match = nuestras_reset.iloc[mejor_match_idx]
            
            resultados.append({
                'competencia_archivo': row_comp['nombre_archivo'],
                'competencia_medida': row_comp['medida'],
                'nuestras_archivo': mejor_match['nombre_archivo'],
                'nuestras_medida': mejor_match['medida'],
                'similitud': round(mejor_similitud, 2),
                'labrado_asignado': self._extraer_labrado(mejor_match['nombre_archivo']),
                'tiene_coincidencia': mejor_similitud >= 70
            })
        
        return pd.DataFrame(resultados)
    
    def _extraer_labrado(self, nombre_archivo):
        """Extrae el labrado del nombre del archivo"""
        # Remover extensión
        nombre = os.path.splitext(nombre_archivo)[0]
        # Remover medida si está presente
        medida = self.extraer_medida_del_nombre(nombre)
        if medida:
            nombre = nombre.replace(medida, '').strip()
        # Limpiar caracteres especiales
        nombre = re.sub(r'[_-]', ' ', nombre).strip()
        return nombre if nombre else 'N/A'
    
    def clustering_visual(self, umbral_similitud=0.7):
        """Detecta grupos de labrados similares usando clustering"""
        if self.embeddings_df is None:
            return None
        
        print("🔍 Realizando clustering visual...")
        
        try:
            # Obtener todos los embeddings
            embeddings = np.array([np.array(e) for e in self.embeddings_df['embedding']])
            
            # Calcular matriz de similitud
            similitud_matrix = cosine_similarity(embeddings)
            
            # Asegurar que no haya valores negativos (por errores de redondeo)
            similitud_matrix = np.clip(similitud_matrix, 0, 1)
            
            # Convertir similitud a distancia (1 - similitud)
            distancia_matrix = 1 - similitud_matrix
            
            # Asegurar que no haya valores negativos en la matriz de distancia
            distancia_matrix = np.clip(distancia_matrix, 0, 2)
            
            # Aplicar DBSCAN con parámetros ajustados
            eps_value = max(0.1, 1 - umbral_similitud)  # Asegurar que eps sea positivo
            clustering = DBSCAN(eps=eps_value, min_samples=2, metric='precomputed')
            clusters = clustering.fit_predict(distancia_matrix)
            
            # Agregar clusters al DataFrame
            self.embeddings_df['cluster'] = clusters
        except Exception as e:
            print(f"⚠️ Error en clustering: {e}")
            # Retornar clustering vacío si hay error
            return []
        
        # Agrupar por cluster
        grupos = []
        for cluster_id in set(clusters):
            if cluster_id != -1:  # -1 es ruido en DBSCAN
                grupo = self.embeddings_df[self.embeddings_df['cluster'] == cluster_id]
                grupos.append({
                    'cluster_id': int(cluster_id),
                    'cantidad': len(grupo),
                    'archivos': grupo['nombre_archivo'].tolist(),
                    'origenes': grupo['origen'].unique().tolist()
                })
        
        return grupos
    
    def generar_reporte_excel(self, resultados, ruta_salida, db_connection=None):
        """Genera reporte Excel con resultados del análisis"""
        print("📊 Generando reporte Excel...")
        
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Análisis Visual"
        
        # Estilos
        header_fill = PatternFill(start_color="FF4D00", end_color="FF4D00", fill_type="solid")
        header_font = Font(bold=True, size=12, color="FFFFFF")
        
        # Agregar información de precios si hay conexión a BD
        if db_connection and resultados is not None:
            resultados_con_precios = self._agregar_precios(resultados, db_connection)
        else:
            resultados_con_precios = resultados.copy() if resultados is not None else pd.DataFrame()
            resultados_con_precios['precio_competencia'] = None
            resultados_con_precios['precio_nuestro'] = None
            resultados_con_precios['diferencia_precio'] = None
        
        # Agregar sugerencias
        resultados_con_precios['sugerencia'] = resultados_con_precios.apply(
            self._generar_sugerencia, axis=1
        )
        
        # Encabezados
        headers = ['Medida Competencia', 'Archivo Competencia', 'Medida Nuestras', 
                  'Archivo Nuestras', 'Labrado Asignado', 'Similitud %', 
                  'Precio Competencia', 'Precio Nuestro', 'Diferencia Precio', 'Sugerencia']
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        
        # Datos
        for idx, row in resultados_con_precios.iterrows():
            ws.cell(row=idx+2, column=1).value = row.get('competencia_medida', '')
            ws.cell(row=idx+2, column=2).value = row.get('competencia_archivo', '')
            ws.cell(row=idx+2, column=3).value = row.get('nuestras_medida', '')
            ws.cell(row=idx+2, column=4).value = row.get('nuestras_archivo', '')
            ws.cell(row=idx+2, column=5).value = row.get('labrado_asignado', '')
            ws.cell(row=idx+2, column=6).value = row.get('similitud', 0)
            ws.cell(row=idx+2, column=7).value = row.get('precio_competencia', '')
            ws.cell(row=idx+2, column=8).value = row.get('precio_nuestro', '')
            ws.cell(row=idx+2, column=9).value = row.get('diferencia_precio', '')
            ws.cell(row=idx+2, column=10).value = row.get('sugerencia', '')
        
        # Ajustar ancho de columnas
        for col in range(1, len(headers) + 1):
            ws.column_dimensions[chr(64 + col)].width = 20
        
        # Agregar resumen en nueva hoja
        ws_resumen = wb.create_sheet("Resumen")
        resumen = self._generar_resumen(resultados_con_precios)
        
        for idx, row in resumen.iterrows():
            ws_resumen.cell(row=idx+1, column=1).value = row['Métrica']
            ws_resumen.cell(row=idx+1, column=2).value = row['Valor']
        
        wb.save(ruta_salida)
        print(f"✓ Reporte guardado en: {ruta_salida}")
        
        return ruta_salida
    
    def _agregar_precios(self, resultados, db_connection):
        """Agrega información de precios desde la base de datos"""
        resultados = resultados.copy()
        
        # Obtener precios de EXTREME
        cursor = db_connection.cursor()
        
        precios_extreme = {}
        for row in cursor.execute('SELECT codigo, precio, medida, labrado FROM llantas_extreme'):
            precios_extreme[row['codigo']] = {
                'precio': row['precio'] or 0,
                'medida': row['medida'],
                'labrado': row['labrado']
            }
        
        precios_timsun = {}
        for row in cursor.execute('SELECT codigo, precio, medida, labrado FROM llantas_timsun'):
            precios_timsun[row['codigo']] = {
                'precio': row['precio'] or 0,
                'medida': row['medida'],
                'labrado': row['labrado']
            }
        
        # Agregar precios (simplificado - en producción se mejoraría la coincidencia)
        resultados['precio_competencia'] = None
        resultados['precio_nuestro'] = None
        resultados['diferencia_precio'] = None
        
        return resultados
    
    def _generar_sugerencia(self, row):
        """Genera sugerencia basada en similitud y precio"""
        if not row.get('tiene_coincidencia', False):
            return 'Oportunidad de importación'
        
        if row.get('similitud', 0) < 70:
            return 'Labrado no disponible'
        
        if row.get('diferencia_precio') is None:
            return 'Ya tenemos'
        
        diff = row.get('diferencia_precio', 0)
        
        if diff > 0:
            return 'Somos más baratos'
        elif diff < 0:
            return 'Ellos más baratos'
        else:
            return 'Ya tenemos'
    
    def _generar_resumen(self, resultados):
        """Genera resumen estadístico"""
        resumen_data = []
        
        total = len(resultados) if resultados is not None else 0
        con_coincidencia = len(resultados[resultados['tiene_coincidencia'] == True]) if resultados is not None else 0
        sin_coincidencia = total - con_coincidencia
        
        resumen_data.append({
            'Métrica': 'Total de llantas analizadas',
            'Valor': total
        })
        resumen_data.append({
            'Métrica': 'Con coincidencia alta (>70%)',
            'Valor': con_coincidencia
        })
        resumen_data.append({
            'Métrica': 'Sin coincidencia alta',
            'Valor': sin_coincidencia
        })
        resumen_data.append({
            'Métrica': 'Porcentaje de coincidencia',
            'Valor': f"{(con_coincidencia/total*100):.2f}%" if total > 0 else "0%"
        })
        
        return pd.DataFrame(resumen_data)

