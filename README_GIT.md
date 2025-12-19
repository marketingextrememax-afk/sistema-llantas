# 📚 Guía Rápida: Git y GitHub para tu Sistema

## ¿Por qué necesito Git?

Git te permite:
- ✅ Guardar versiones de tu código
- ✅ Subir cambios al hosting automáticamente
- ✅ Que yo pueda seguir arreglándote el código
- ✅ Recuperar versiones anteriores si algo sale mal

---

## 🚀 Configuración Inicial (Solo una vez)

### Paso 1: Instalar Git

1. Descarga Git: https://git-scm.com/downloads
2. Instálalo con las opciones por defecto
3. Reinicia PowerShell

### Paso 2: Crear cuenta en GitHub

1. Ve a https://github.com
2. Crea una cuenta gratuita
3. Verifica tu email

### Paso 3: Crear repositorio en GitHub

1. En GitHub, click en "New" (botón verde)
2. Nombre: `sistema-llantas` (o el que prefieras)
3. Marca "Public" o "Private"
4. **NO** marques "Initialize with README"
5. Click "Create repository"

### Paso 4: Conectar tu proyecto local con GitHub

Abre PowerShell en tu carpeta del proyecto:

```powershell
cd C:\Users\Usuario\Desktop\LLANTAS

# Inicializar Git (solo primera vez)
git init

# Agregar todos los archivos
git add .

# Crear primer commit
git commit -m "Sistema inicial de llantas"

# Conectar con GitHub (reemplaza TU_USUARIO y TU_REPO)
git remote add origin https://github.com/TU_USUARIO/TU_REPO.git

# Subir código
git branch -M main
git push -u origin main
```

---

## 🔄 Actualizar el Código (Cada vez que hagas cambios)

### Opción 1: Usar el script automático (FÁCIL)

```powershell
.\actualizar_hosting.ps1
```

El script te guiará paso a paso.

### Opción 2: Comandos manuales

```powershell
# Ver qué archivos cambiaron
git status

# Agregar todos los cambios
git add .

# Guardar cambios con un mensaje
git commit -m "Descripción de lo que arreglé"

# Subir a GitHub
git push
```

---

## 🤖 ¿Cómo funciona con el hosting?

1. **Tú (o yo) haces cambios** en el código
2. **Subes los cambios** a GitHub (`git push`)
3. **El hosting detecta** los cambios automáticamente
4. **El hosting se actualiza** en 2-5 minutos
5. **Tu sistema está actualizado** sin hacer nada más

---

## 💡 Flujo de Trabajo con Auto (Yo)

### Escenario 1: Arreglo rápido

1. Me dices: "Arregla el problema de búsqueda"
2. Yo hago los cambios aquí en Cursor
3. Tú ejecutas: `.\actualizar_hosting.ps1`
4. El hosting se actualiza automáticamente
5. ¡Listo! 🎉

### Escenario 2: Cambio desde otra computadora

1. Clonas el repositorio: `git clone https://github.com/TU_USUARIO/TU_REPO.git`
2. Haces cambios
3. Subes: `git add . && git commit -m "Cambios" && git push`
4. El hosting se actualiza

### Escenario 3: Recuperar versión anterior

```powershell
# Ver historial
git log

# Volver a una versión anterior
git checkout COMMIT_ID

# O volver al último
git checkout main
```

---

## ⚠️ Problemas Comunes

### "Git no está instalado"
- Solución: Instala Git desde https://git-scm.com/downloads

### "No se puede conectar a GitHub"
- Verifica tu conexión a internet
- Verifica tus credenciales (usuario y contraseña/token)

### "El hosting no se actualiza"
- Verifica que el repositorio esté conectado en el panel del hosting
- Espera 2-5 minutos (puede tardar)
- Revisa los logs en el panel del hosting

### "Conflicto de cambios"
- Si trabajas desde varias computadoras, primero haz: `git pull`
- Luego: `git push`

---

## 📝 Comandos Útiles

```powershell
# Ver estado actual
git status

# Ver historial de cambios
git log

# Ver diferencias
git diff

# Deshacer cambios no guardados
git checkout -- archivo.py

# Ver qué archivos están siendo rastreados
git ls-files
```

---

## 🎯 Resumen

1. **Una vez**: Configura Git y GitHub
2. **Cada cambio**: Ejecuta `.\actualizar_hosting.ps1`
3. **Listo**: El hosting se actualiza solo

---

## 🆘 ¿Necesitas Ayuda?

Si tienes problemas:
1. Revisa los mensajes de error
2. Consulta esta guía
3. Pregúntame y te ayudo

¡Con Git, puedo seguir arreglándote el código sin problemas! 🚀

