# Analizador Visual de Llantas

## Descripción

Sistema de análisis visual que compara labrados de llantas usando embeddings de imágenes con CLIP (Contrastive Language-Image Pre-Training). Permite identificar automáticamente qué labrados de la competencia corresponden a los tuyos basándose en similitud visual.

## Instalación

### 1. Instalar dependencias

```powershell
# Opción 1: Usar el script automático
.\instalar_clip.ps1

# Opción 2: Instalación manual
pip install -r requirements.txt
pip install git+https://github.com/openai/CLIP.git
```

### 2. Preparar las carpetas de imágenes

Crea las siguientes carpetas en `static/img/`:

- `nuestras_llantas/` - Coloca aquí las imágenes de tus llantas
- `competencia/` - Coloca aquí las imágenes de la competencia

**Formato recomendado para nombres de archivos:**
- Incluye la medida en el nombre: `100-70-17_HX095.jpg`
- O simplemente el código: `LL50029.jpg`

El sistema extraerá automáticamente la medida del nombre del archivo.

## Uso

1. **Preparar imágenes:**
   - Coloca las imágenes de tus llantas en `static/img/nuestras_llantas/`
   - Coloca las imágenes de la competencia en `static/img/competencia/`

2. **Ejecutar análisis:**
   - Ve a la sección "Analizador" en el sistema web
   - Haz clic en "Iniciar Análisis Visual"
   - Espera a que se procesen las imágenes (puede tomar varios minutos)

3. **Revisar resultados:**
   - El sistema mostrará:
     - Estadísticas de coincidencias
     - Tabla con comparaciones
     - Porcentaje de similitud visual
     - Labrados asignados

4. **Exportar resultados:**
   - Haz clic en "Exportar a Excel"
   - El archivo incluirá:
     - Medida
     - Labrado asignado
     - Similitud
     - Diferencia de precio (si está disponible)
     - Sugerencias

## Funcionalidades

### 1. Embeddings Visuales
- Genera embeddings usando CLIP (ViT-B/32)
- Cada imagen se convierte en un vector de 512 dimensiones
- Los embeddings capturan características visuales del labrado

### 2. Cálculo de Similitud
- Usa cosine similarity para comparar embeddings
- Identifica la llanta más similar de tu catálogo para cada llanta de competencia
- Muestra porcentaje de similitud (0-100%)

### 3. Clustering
- Detecta grupos de labrados similares usando DBSCAN
- Identifica patrones visuales comunes

### 4. Sugerencias Automáticas
- **>70% similitud**: "Ya tenemos" o "Coincidencia encontrada"
- **<70% similitud**: "Oportunidad de importación"
- Compara precios cuando están disponibles

## Requisitos del Sistema

- Python 3.8+
- PyTorch (CPU o GPU)
- CLIP de OpenAI
- Al menos 4GB de RAM (8GB recomendado)
- Espacio en disco para modelos (~500MB)

## Notas

- El primer análisis puede tardar más porque CLIP descarga el modelo
- Si no tienes GPU, el procesamiento será más lento pero funcional
- Las imágenes se procesan en lotes para optimizar memoria
- Los resultados se guardan en `uploads/` para referencia futura

## Solución de Problemas

### Error: "CLIP no está disponible"
```powershell
pip install git+https://github.com/openai/CLIP.git
```

### Error: "Out of memory"
- Reduce el número de imágenes por lote
- Cierra otras aplicaciones
- Usa CPU en lugar de GPU

### Procesamiento muy lento
- Considera usar GPU si está disponible
- Reduce la resolución de las imágenes
- Procesa en lotes más pequeños

