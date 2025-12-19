# Script para actualizar el código en el hosting
# Este script sube tus cambios a GitHub, y el hosting se actualiza automáticamente

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "   ACTUALIZAR SISTEMA EN HOSTING" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# Verificar si Git está instalado
try {
    $gitVersion = git --version 2>&1
    Write-Host "[OK] Git encontrado: $gitVersion" -ForegroundColor Green
} catch {
    Write-Host "[ERROR] Git no está instalado" -ForegroundColor Red
    Write-Host "   Instala Git desde: https://git-scm.com/downloads" -ForegroundColor Yellow
    Read-Host "Presiona Enter para salir"
    exit 1
}

Write-Host ""
Write-Host "[*] Verificando estado del repositorio..." -ForegroundColor Yellow

# Verificar si estamos en un repositorio Git
if (-not (Test-Path ".git")) {
    Write-Host "[!] No se encontró un repositorio Git" -ForegroundColor Yellow
    Write-Host "[*] Inicializando repositorio..." -ForegroundColor Yellow
    
    $crearRepo = Read-Host "¿Deseas inicializar un nuevo repositorio Git? (S/N)"
    if ($crearRepo -eq "S" -or $crearRepo -eq "s") {
        git init
        Write-Host "[OK] Repositorio inicializado" -ForegroundColor Green
    } else {
        Write-Host "[INFO] Puedes inicializar manualmente con: git init" -ForegroundColor Yellow
        exit 0
    }
}

# Verificar cambios
$status = git status --short
if ([string]::IsNullOrWhiteSpace($status)) {
    Write-Host "[INFO] No hay cambios para subir" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "¿Deseas forzar una actualización? (S/N)" -ForegroundColor Yellow
    $forzar = Read-Host
    if ($forzar -ne "S" -and $forzar -ne "s") {
        exit 0
    }
} else {
    Write-Host "[*] Cambios detectados:" -ForegroundColor Yellow
    git status --short
    Write-Host ""
}

# Agregar cambios
Write-Host "[*] Agregando cambios..." -ForegroundColor Yellow
git add .

# Pedir mensaje de commit
Write-Host ""
Write-Host "Ingresa un mensaje para describir los cambios:" -ForegroundColor Cyan
Write-Host "  (Ejemplo: 'Arreglé el problema de búsqueda', 'Agregué nueva funcionalidad')" -ForegroundColor Gray
$mensaje = Read-Host "Mensaje"

if ([string]::IsNullOrWhiteSpace($mensaje)) {
    $mensaje = "Actualización automática - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
}

# Hacer commit
Write-Host ""
Write-Host "[*] Creando commit..." -ForegroundColor Yellow
git commit -m $mensaje

if ($LASTEXITCODE -ne 0) {
    Write-Host "[ERROR] No se pudo crear el commit" -ForegroundColor Red
    Read-Host "Presiona Enter para salir"
    exit 1
}

Write-Host "[OK] Commit creado exitosamente" -ForegroundColor Green

# Verificar si hay un remote configurado
$remote = git remote -v
if ([string]::IsNullOrWhiteSpace($remote)) {
    Write-Host ""
    Write-Host "[!] No hay repositorio remoto configurado" -ForegroundColor Yellow
    Write-Host "[*] Para conectar con GitHub:" -ForegroundColor Yellow
    Write-Host "   1. Crea un repositorio en GitHub" -ForegroundColor Gray
    Write-Host "   2. Ejecuta: git remote add origin https://github.com/TU_USUARIO/TU_REPO.git" -ForegroundColor Gray
    Write-Host "   3. Ejecuta: git push -u origin main" -ForegroundColor Gray
    Write-Host ""
    
    $configurar = Read-Host "¿Deseas configurar el repositorio remoto ahora? (S/N)"
    if ($configurar -eq "S" -or $configurar -eq "s") {
        $repoUrl = Read-Host "Ingresa la URL de tu repositorio GitHub (ej: https://github.com/usuario/repo.git)"
        if (-not [string]::IsNullOrWhiteSpace($repoUrl)) {
            git remote add origin $repoUrl
            Write-Host "[OK] Repositorio remoto configurado" -ForegroundColor Green
        }
    } else {
        exit 0
    }
}

# Subir cambios
Write-Host ""
Write-Host "[*] Subiendo cambios a GitHub..." -ForegroundColor Yellow
Write-Host "   (El hosting se actualizará automáticamente)" -ForegroundColor Gray
Write-Host ""

# Intentar push
git push

if ($LASTEXITCODE -eq 0) {
    Write-Host ""
    Write-Host "============================================================" -ForegroundColor Green
    Write-Host "[OK] ¡Cambios subidos exitosamente!" -ForegroundColor Green
    Write-Host "============================================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "El hosting detectará los cambios y se actualizará en unos minutos." -ForegroundColor Yellow
    Write-Host "Puedes ver el progreso en el panel de tu hosting (Render, Railway, etc.)" -ForegroundColor Yellow
} else {
    Write-Host ""
    Write-Host "[ERROR] No se pudieron subir los cambios" -ForegroundColor Red
    Write-Host ""
    Write-Host "Posibles soluciones:" -ForegroundColor Yellow
    Write-Host "  1. Verifica tu conexión a internet" -ForegroundColor Gray
    Write-Host "  2. Verifica tus credenciales de GitHub" -ForegroundColor Gray
    Write-Host "  3. Si es la primera vez, usa: git push -u origin main" -ForegroundColor Gray
}

Write-Host ""
Read-Host "Presiona Enter para salir"

