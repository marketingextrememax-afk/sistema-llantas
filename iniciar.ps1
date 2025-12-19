# Script de ejecucion para Sistema de LLANTAS
# Autor: Sistema LLANTAS
# Descripcion: Ejecuta el sistema web de gestion de llantas

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "   SISTEMA DE LLANTAS - EXTREME MAX" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# Obtener la ruta del script actual
$scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
$sistemaPath = Join-Path $scriptPath "sistema_llantas"

# Cambiar al directorio del sistema
Set-Location $sistemaPath

# Verificar si Python esta instalado
Write-Host "[*] Verificando Python..." -ForegroundColor Yellow
try {
    $pythonVersion = python --version 2>&1
    if ($LASTEXITCODE -eq 0) {
        Write-Host "[OK] Python encontrado: $pythonVersion" -ForegroundColor Green
    } else {
        throw "Python no encontrado"
    }
} catch {
    Write-Host "[ERROR] Python no esta instalado o no esta en el PATH" -ForegroundColor Red
    Write-Host "   Por favor, instala Python desde https://www.python.org/" -ForegroundColor Yellow
    Read-Host "Presiona Enter para salir"
    exit 1
}

# Verificar si las dependencias estan instaladas
Write-Host "[*] Verificando dependencias..." -ForegroundColor Yellow
try {
    python -c "import flask; import openpyxl" 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) {
        Write-Host "[OK] Dependencias instaladas correctamente" -ForegroundColor Green
    } else {
        throw "Dependencias no instaladas"
    }
} catch {
    Write-Host "[!] Instalando dependencias..." -ForegroundColor Yellow
    python -m pip install --upgrade pip
    pip install -r requirements.txt
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[ERROR] No se pudieron instalar las dependencias" -ForegroundColor Red
        Write-Host "   Intenta ejecutar manualmente: pip install -r sistema_llantas\requirements.txt" -ForegroundColor Yellow
        Read-Host "Presiona Enter para salir"
        exit 1
    }
    Write-Host "[OK] Dependencias instaladas correctamente" -ForegroundColor Green
}

Write-Host ""

# Verificar si existe la base de datos
$dbPath = Join-Path $sistemaPath "llantas.db"
if (-not (Test-Path $dbPath)) {
    Write-Host "[!] Base de datos no encontrada" -ForegroundColor Yellow
    Write-Host "[*] Importando datos de Excel..." -ForegroundColor Yellow
    python importar_datos.py
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[ERROR] No se pudieron importar los datos" -ForegroundColor Red
        Read-Host "Presiona Enter para salir"
        exit 1
    }
    Write-Host "[OK] Datos importados correctamente" -ForegroundColor Green
    Write-Host ""
}

# Verificar si el puerto 5000 esta en uso (opcional)
Write-Host "[*] Verificando puerto 5000..." -ForegroundColor Yellow
try {
    $portInUse = Get-NetTCPConnection -LocalPort 5000 -ErrorAction SilentlyContinue
    if ($portInUse) {
        Write-Host "[!] ADVERTENCIA: El puerto 5000 esta en uso" -ForegroundColor Yellow
        Write-Host "   Es posible que el servidor ya este ejecutandose" -ForegroundColor Yellow
        Write-Host "   Si es asi, ve a: http://localhost:5000" -ForegroundColor Yellow
        $continuar = Read-Host "Deseas continuar de todas formas? (S/N)"
        if ($continuar -ne "S" -and $continuar -ne "s") {
            exit 0
        }
    } else {
        Write-Host "[OK] Puerto 5000 disponible" -ForegroundColor Green
    }
} catch {
    # Si la verificacion del puerto falla, continuar de todas formas
    Write-Host "[*] Continuando con el inicio..." -ForegroundColor Yellow
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "[2] Iniciando servidor web..." -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
Write-Host ""
Write-Host "   Abre tu navegador en: http://localhost:5000" -ForegroundColor Yellow
Write-Host "   Presiona Ctrl+C para detener el servidor" -ForegroundColor Yellow
Write-Host ""

# Iniciar la aplicacion Flask
python app.py

# Si el script termina, restaurar la ubicacion original
Set-Location $scriptPath
