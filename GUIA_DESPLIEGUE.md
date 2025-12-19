# 🚀 Guía de Despliegue - Sistema de Llantas

Esta guía te ayudará a subir tu sistema a un hosting para que puedas usarlo desde cualquier lugar.

## 📋 Requisitos Previos

1. **Cuenta de GitHub** (gratuita): https://github.com
2. **Cuenta en el hosting** (Render, Railway, etc.)

---

## 🌐 Opción 1: Render.com (RECOMENDADO - Gratis)

### Paso 1: Subir código a GitHub

1. Instala Git si no lo tienes: https://git-scm.com/downloads
2. Abre PowerShell en la carpeta del proyecto:
```powershell
cd C:\Users\Usuario\Desktop\LLANTAS
```

3. Inicializa Git y sube el código:
```powershell
git init
git add .
git commit -m "Sistema de Llantas - Primera versión"
```

4. Crea un repositorio en GitHub (github.com → New Repository)
5. Conecta tu repositorio local con GitHub:
```powershell
git remote add origin https://github.com/TU_USUARIO/TU_REPOSITORIO.git
git branch -M main
git push -u origin main
```

### Paso 2: Desplegar en Render

1. Ve a https://render.com y crea una cuenta (puedes usar GitHub)
2. Click en "New +" → "Web Service"
3. Conecta tu repositorio de GitHub
4. Configuración:
   - **Name**: sistema-llantas
   - **Environment**: Python 3
   - **Build Command**: `pip install -r sistema_llantas/requirements.txt`
   - **Start Command**: `cd sistema_llantas && gunicorn app:app --bind 0.0.0.0:$PORT`
   - **Plan**: Free (o Starter si quieres siempre activo)

5. Click en "Create Web Service"
6. Espera a que se despliegue (puede tardar 10-15 minutos la primera vez)

### Paso 3: Configurar Base de Datos

**IMPORTANTE**: SQLite no funciona bien en Render porque los archivos se borran. Tienes dos opciones:

#### Opción A: Usar PostgreSQL (Recomendado)
1. En Render, crea una nueva "PostgreSQL" database
2. Obtén la URL de conexión
3. Modifica `app.py` para usar PostgreSQL en lugar de SQLite

#### Opción B: Importar datos después del despliegue
1. Una vez desplegado, usa la función de importar datos desde Excel en la interfaz web

---

## 🚂 Opción 2: Railway.app

1. Ve a https://railway.app y crea cuenta
2. Click en "New Project" → "Deploy from GitHub repo"
3. Selecciona tu repositorio
4. Railway detectará automáticamente que es Python
5. Configura:
   - **Root Directory**: `sistema_llantas`
   - **Start Command**: `gunicorn app:app --bind 0.0.0.0:$PORT`

---

## 🐍 Opción 3: PythonAnywhere

1. Ve a https://www.pythonanywhere.com
2. Crea cuenta gratuita
3. Sube tus archivos vía interfaz web o Git
4. Configura el WSGI file para apuntar a `app.py`
5. Recarga la aplicación

---

## ⚠️ Consideraciones Importantes

### 1. Base de Datos SQLite
- SQLite funciona en desarrollo local
- En hosting, los archivos pueden borrarse
- **Solución**: Migrar a PostgreSQL o MySQL

### 2. Archivos Estáticos (Imágenes)
- Las 595 imágenes necesitan espacio
- En planes gratuitos puede ser limitado
- **Solución**: Usar servicios de almacenamiento (AWS S3, Cloudinary)

### 3. PyTorch y Transformers
- Son muy pesados (varios GB)
- Pueden causar problemas en planes gratuitos
- **Solución**: 
  - Usar modelos más ligeros
  - O usar un servicio externo para ML

### 4. Variables de Entorno
- No subas credenciales en el código
- Usa variables de entorno del hosting

---

## 🔧 Modificaciones Necesarias para Producción

### 1. Cambiar SQLite a PostgreSQL (Recomendado)

Necesitarás modificar `app.py` para usar PostgreSQL. Te puedo ayudar con esto.

### 2. Configurar Variables de Entorno

En Render/Railway, agrega variables de entorno:
- `FLASK_ENV=production`
- `DATABASE_URL` (si usas PostgreSQL)

### 3. Optimizar para Producción

- Desactivar `debug=True` en `app.py`
- Usar un servidor WSGI (gunicorn) ✅ Ya está configurado

---

## 📝 Checklist de Despliegue

- [ ] Código subido a GitHub
- [ ] Cuenta creada en hosting
- [ ] Repositorio conectado
- [ ] Build Command configurado
- [ ] Start Command configurado
- [ ] Variables de entorno configuradas
- [ ] Base de datos configurada (PostgreSQL o SQLite)
- [ ] Imágenes subidas
- [ ] Datos importados
- [ ] Pruebas realizadas

---

## 🆘 ¿Necesitas Ayuda?

Si necesitas ayuda con:
- Migrar de SQLite a PostgreSQL
- Optimizar el código para producción
- Configurar almacenamiento de imágenes
- Cualquier otro ajuste

¡Solo dímelo y te ayudo! 🚀

---

## 🔗 Enlaces Útiles

- **Render.com**: https://render.com
- **Railway.app**: https://railway.app
- **PythonAnywhere**: https://www.pythonanywhere.com
- **GitHub**: https://github.com
- **Documentación Flask**: https://flask.palletsprojects.com/

