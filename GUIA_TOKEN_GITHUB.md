# 🔐 Guía: Crear Token de GitHub para Subir Código

## ¿Por qué necesito un token?

GitHub ya no acepta contraseñas para operaciones Git. Necesitas un **Personal Access Token (PAT)**.

---

## 📝 PASO 1: Crear Token de Acceso

### 1.1. Ve a la configuración de GitHub

1. Abre: https://github.com
2. Click en tu foto de perfil (arriba derecha)
3. Click en **"Settings"**

### 1.2. Ir a Developer Settings

1. En el menú izquierdo, baja hasta el final
2. Click en **"Developer settings"**

### 1.3. Crear Personal Access Token

1. Click en **"Personal access tokens"**
2. Click en **"Tokens (classic)"**
3. Click en **"Generate new token"**
4. Click en **"Generate new token (classic)"**

### 1.4. Configurar el Token

1. **Note**: Escribe algo como "Sistema Llantas" o "Token para Render"
2. **Expiration**: Elige cuánto tiempo quieres que dure (90 días, 1 año, o "No expiration")
3. **Select scopes**: Marca estas opciones:
   - ✅ **repo** (Full control of private repositories)
     - Esto incluye: repo:status, repo_deployment, public_repo, repo:invite, security_events
4. Click en **"Generate token"** (abajo)

### 1.5. Copiar el Token

⚠️ **IMPORTANTE**: GitHub solo te mostrará el token UNA VEZ. Cópialo inmediatamente.

El token se verá algo así:
```
ghp_xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
```

**Guárdalo en un lugar seguro** (bloc de notas, por ahora).

---

## 🚀 PASO 2: Usar el Token para Subir Código

### Opción A: Usar el Token en la URL (Fácil)

Cuando Git te pida usuario y contraseña:
- **Username**: Tu usuario de GitHub (`marketingextrememax-afk`)
- **Password**: Pega el token que copiaste (NO tu contraseña)

### Opción B: Configurar Git Credential Manager (Recomendado)

1. Abre PowerShell
2. Ejecuta:
```powershell
git config --global credential.helper manager-core
```

3. Luego intenta hacer push de nuevo:
```powershell
git push -u origin main
```

4. Cuando te pida credenciales:
   - **Username**: `marketingextrememax-afk`
   - **Password**: Pega tu token

### Opción C: Usar el Token en la URL directamente

Puedes modificar la URL del remoto para incluir el token:

```powershell
git remote set-url origin https://TU_TOKEN@github.com/marketingextrememax-afk/sistema-llantas.git
```

Reemplaza `TU_TOKEN` con el token que copiaste.

---

## ✅ PASO 3: Verificar que Funcionó

Después de hacer push, verifica en GitHub:
- Ve a: https://github.com/marketingextrememax-afk/sistema-llantas
- Deberías ver todos tus archivos
- Navega a `sistema_llantas/static/img/` y verifica que las fotos estén ahí

---

## 🔒 Seguridad del Token

- ✅ **No compartas** tu token con nadie
- ✅ **No lo subas** a GitHub (ya está en .gitignore)
- ✅ Si lo pierdes, puedes crear uno nuevo
- ✅ Puedes revocar tokens viejos desde Settings → Developer settings → Personal access tokens

---

## 🆘 Problemas Comunes

### "Invalid username or token"
- Verifica que copiaste el token completo
- Asegúrate de que el token tenga permisos "repo"
- Verifica que no haya espacios al copiar

### "Token expired"
- Crea un nuevo token
- O usa uno con "No expiration"

### "Permission denied"
- Verifica que el token tenga el scope "repo" marcado
- Verifica que tengas permisos en el repositorio

---

## 📝 Resumen Rápido

1. **Crear token**: GitHub → Settings → Developer settings → Personal access tokens → Generate new token
2. **Marca "repo"** en los permisos
3. **Copia el token** (solo se muestra una vez)
4. **Usa el token** como contraseña cuando Git te lo pida

---

## 🎯 Siguiente Paso

Una vez que subas el código a GitHub, podrás:
1. Desplegar en Render.com
2. Conectar Render con tu repositorio
3. ¡Tu sistema estará en internet!

---

¿Necesitas ayuda? ¡Pregúntame! 🚀

