# 🚀 Guía Paso a Paso: Desplegar en Render.com

## ✅ ¿Qué es Render?

**Render.com** es una plataforma de hosting en la nube **100% real y confiable** que te permite:
- ✅ Desplegar aplicaciones web gratis (con limitaciones)
- ✅ Conectar con GitHub automáticamente
- ✅ SSL gratuito (https://)
- ✅ Actualización automática cuando subes cambios
- ✅ Base de datos PostgreSQL gratis

**Es usado por miles de desarrolladores** y es una alternativa moderna a Heroku.

---

## 📋 PASO 1: Crear Cuenta en GitHub (Si no tienes)

### 1.1. Ve a GitHub
- Abre: https://github.com
- Click en "Sign up" (Registrarse)

### 1.2. Completa el registro
- Usuario
- Email
- Contraseña
- Verifica tu email

### 1.3. Crea un repositorio nuevo
1. Click en tu foto de perfil (arriba derecha)
2. Click en "Your repositories"
3. Click en el botón verde "New"
4. **Nombre del repositorio**: `sistema-llantas` (o el que prefieras)
5. Marca **"Public"** o **"Private"** (como prefieras)
6. **NO marques** "Add a README file"
7. Click en "Create repository"

---

## 📦 PASO 2: Subir tu Código a GitHub

### 2.1. Instalar Git (Si no lo tienes)
1. Descarga: https://git-scm.com/downloads
2. Instala con opciones por defecto
3. Reinicia PowerShell

### 2.2. Abre PowerShell en tu proyecto
```powershell
cd C:\Users\Usuario\Desktop\LLANTAS
```

### 2.3. Inicializa Git y sube el código

**Opción A: Usar el script automático (FÁCIL)**
```powershell
# Primera vez - inicializar
git init
git add .
git commit -m "Sistema inicial de llantas"

# Conectar con GitHub (reemplaza TU_USUARIO y TU_REPO)
git remote add origin https://github.com/TU_USUARIO/TU_REPO.git
git branch -M main
git push -u origin main
```

**Opción B: Usar el script que creé**
```powershell
.\actualizar_hosting.ps1
```
(Sigue las instrucciones en pantalla)

### 2.4. Verifica en GitHub
- Ve a tu repositorio en GitHub
- Deberías ver todos tus archivos

---

## 🌐 PASO 3: Crear Cuenta en Render

### 3.1. Ve a Render
- Abre: https://render.com
- Click en "Get Started for Free" o "Sign Up"

### 3.2. Registrarse con GitHub (RECOMENDADO)
1. Click en "Sign up with GitHub"
2. Autoriza a Render a acceder a tu GitHub
3. Esto conecta automáticamente tus repositorios

### 3.3. O registrarse con Email
1. Ingresa tu email
2. Crea una contraseña
3. Verifica tu email

---

## 🚀 PASO 4: Desplegar tu Sistema en Render

### 4.1. Crear Nuevo Web Service
1. En el panel de Render, click en **"New +"** (botón azul arriba)
2. Selecciona **"Web Service"**

### 4.2. Conectar Repositorio
1. Si usaste "Sign up with GitHub", verás tus repositorios
2. Selecciona **"sistema-llantas"** (o el nombre que le pusiste)
3. Click en **"Connect"**

### 4.3. Configurar el Servicio

Llena estos campos:

#### **Name:**
```
sistema-llantas
```

#### **Region:**
```
Oregon (US West)  (o el más cercano a ti)
```

#### **Branch:**
```
main  (o master, según tu repositorio)
```

#### **Root Directory:**
```
sistema_llantas
```
⚠️ **IMPORTANTE**: Esto le dice a Render dónde está tu `app.py`

#### **Environment:**
```
Python 3
```

#### **Build Command:**
```
pip install -r requirements.txt
```

#### **Start Command:**
```
gunicorn app:app --bind 0.0.0.0:$PORT
```

#### **Plan:**
- **Free**: Gratis, pero se suspende después de 15 min de inactividad
- **Starter ($7/mes)**: Siempre activo, recomendado para producción

### 4.4. Variables de Entorno (Opcional por ahora)
Puedes dejarlo vacío por ahora. Después agregaremos:
- `FLASK_ENV=production`
- `DATABASE_URL` (si usas PostgreSQL)

### 4.5. Crear el Servicio
1. Revisa toda la configuración
2. Click en **"Create Web Service"**
3. ⏳ **Espera 10-15 minutos** mientras Render:
   - Instala Python
   - Instala las dependencias (puede tardar por PyTorch)
   - Inicia tu aplicación

---

## ✅ PASO 5: Verificar el Despliegue

### 5.1. Ver el Log
- En Render, verás los logs en tiempo real
- Busca: "Your service is live at https://..."
- Si hay errores, aparecerán en rojo

### 5.2. Acceder a tu Sistema
- Render te dará una URL como: `https://sistema-llantas.onrender.com`
- Click en la URL o cópiala
- Abre en tu navegador

### 5.3. Si hay Errores
- Revisa los logs en Render
- Los errores comunes:
  - **"Module not found"**: Falta una dependencia en `requirements.txt`
  - **"Port already in use"**: Ya está configurado, ignóralo
  - **"Database error"**: Necesitas configurar PostgreSQL (ver abajo)

---

## 🗄️ PASO 6: Configurar Base de Datos (IMPORTANTE)

### ⚠️ Problema con SQLite
SQLite guarda archivos en disco, pero en Render los archivos se borran al reiniciar.

### ✅ Solución: PostgreSQL (Gratis en Render)

#### 6.1. Crear Base de Datos PostgreSQL
1. En Render, click en **"New +"**
2. Selecciona **"PostgreSQL"**
3. **Name**: `llantas-db`
4. **Database**: `llantas`
5. **User**: `llantas_user` (o déjalo por defecto)
6. **Plan**: **Free** (512 MB)
7. Click en **"Create Database"**

#### 6.2. Obtener URL de Conexión
1. En tu base de datos PostgreSQL, busca **"Internal Database URL"**
2. Cópiala, se ve así:
```
postgresql://usuario:password@host:5432/database
```

#### 6.3. Agregar Variable de Entorno
1. Ve a tu Web Service
2. Click en **"Environment"**
3. Agrega nueva variable:
   - **Key**: `DATABASE_URL`
   - **Value**: (pega la URL que copiaste)
4. Click en **"Save Changes"**

#### 6.4. Modificar app.py para PostgreSQL
**Necesitarás que yo te ayude con esto**, porque hay que cambiar de SQLite a PostgreSQL.

---

## 🔄 PASO 7: Actualizar el Sistema (Después de Cambios)

### Cada vez que hagas cambios:

1. **Yo arreglo el código** aquí en Cursor
2. **Tú ejecutas**:
   ```powershell
   .\actualizar_hosting.ps1
   ```
3. **Render se actualiza automáticamente** en 2-5 minutos
4. **¡Listo!** Tu sistema está actualizado

---

## 💰 Planes de Render

### Plan Free (Gratis)
- ✅ 750 horas/mes
- ✅ 512 MB RAM
- ✅ Se suspende después de 15 min de inactividad
- ✅ PostgreSQL gratis (512 MB)
- ⚠️ Primera carga puede tardar 30-60 segundos (porque se "despierta")

### Plan Starter ($7/mes)
- ✅ Siempre activo
- ✅ 512 MB RAM
- ✅ Carga instantánea
- ✅ Ideal para producción

### Plan Standard ($25/mes)
- ✅ 2 GB RAM
- ✅ Mejor rendimiento
- ✅ Para sistemas más grandes

---

## 🆘 Problemas Comunes y Soluciones

### Error: "Build failed"
- **Causa**: Falta dependencia o error en `requirements.txt`
- **Solución**: Revisa los logs, agrega la dependencia faltante

### Error: "Module not found"
- **Causa**: No instaló todas las dependencias
- **Solución**: Verifica que `requirements.txt` tenga todas las librerías

### Error: "Database locked" o "No such table"
- **Causa**: SQLite no funciona bien en Render
- **Solución**: Migra a PostgreSQL (Paso 6)

### El sitio carga muy lento la primera vez
- **Causa**: Plan Free se suspende después de inactividad
- **Solución**: Normal, espera 30-60 segundos. O usa plan Starter.

### PyTorch es muy pesado
- **Causa**: PyTorch ocupa varios GB
- **Solución**: 
  - El build puede tardar 20-30 minutos
  - Considera usar modelos más ligeros
  - O usar un servicio externo para ML

---

## 📝 Checklist de Despliegue

- [ ] Cuenta de GitHub creada
- [ ] Código subido a GitHub
- [ ] Cuenta de Render creada
- [ ] Web Service creado en Render
- [ ] Build completado sin errores
- [ ] URL del sitio funcionando
- [ ] Base de datos PostgreSQL creada (opcional por ahora)
- [ ] Variables de entorno configuradas
- [ ] Sistema accesible desde internet

---

## 🎯 Próximos Pasos

Una vez desplegado:

1. **Probar todas las funcionalidades**
2. **Migrar a PostgreSQL** (si usas base de datos)
3. **Configurar dominio personalizado** (opcional)
4. **Optimizar para producción**

---

## 🆘 ¿Necesitas Ayuda?

Si tienes problemas:
1. Revisa los **logs en Render** (muestran errores detallados)
2. Revisa esta guía
3. **Pregúntame** y te ayudo a resolverlo

---

## 🔗 Enlaces Útiles

- **Render.com**: https://render.com
- **Panel de Render**: https://dashboard.render.com
- **Documentación Render**: https://render.com/docs
- **GitHub**: https://github.com

---

## ✅ Resumen Rápido

1. **GitHub**: Sube tu código
2. **Render**: Crea cuenta y conecta GitHub
3. **Web Service**: Configura y despliega
4. **Espera**: 10-15 minutos
5. **¡Listo!**: Tu sistema está en internet

**¡Render es 100% real y confiable!** 🚀

