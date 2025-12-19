Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "   SISTEMA DE LLANTAS - EXTREME MAX" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# Verificar si Python está instalado
try {
    $pythonVersion = python --version 2>&1
    Write-Host "[✓] Python encontrado: $pythonVersion" -ForegroundColor Green
} catch {
    Write-Host "[✗] ERROR: Python no está instalado o no está en el PATH" -ForegroundColor Red
    Write-Host "   Por favor, instala Python desde https://www.python.org/" -ForegroundColor Yellow
    Read-Host "Presiona Enter para salir"
    exit 1
}

# Verificar si las dependencias están instaladas
Write-Host "[*] Verificando dependencias..." -ForegroundColor Yellow
try {
    python -c "import flask; import openpyxl" 2>&1 | Out-Null
    Write-Host "[✓] Dependencias instaladas correctamente" -ForegroundColor Green
} catch {
    Write-Host "[!] Instalando dependencias..." -ForegroundColor Yellow
    pip install -r requirements.txt
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[✗] ERROR: No se pudieron instalar las dependencias" -ForegroundColor Red
        Read-Host "Presiona Enter para salir"
        exit 1
    }
}

Write-Host ""

# Verificar si existe la base de datos
if (-not (Test-Path "llantas.db")) {
    Write-Host "[1] Importando datos de Excel..." -ForegroundColor Yellow
    python importar_datos.py
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[✗] ERROR: No se pudieron importar los datos" -ForegroundColor Red
        Read-Host "Presiona Enter para salir"
        exit 1
    }
    Write-Host ""
}

Write-Host "[2] Iniciando servidor web..." -ForegroundColor Green
Write-Host ""
Write-Host "   Abre tu navegador en: http://localhost:5000" -ForegroundColor Yellow
Write-Host "   Presiona Ctrl+C para detener el servidor" -ForegroundColor Yellow
Write-Host ""

# Cambiar al directorio del script
Set-Location $PSScriptRoot

# Iniciar la aplicación
python app.py

