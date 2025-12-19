@echo off
echo ============================================================
echo    SISTEMA DE LLANTAS - EXTREME MAX
echo ============================================================
echo.

REM Verificar si existe la base de datos
if not exist "llantas.db" (
    echo [1] Importando datos de Excel...
    python importar_datos.py
    echo.
)

echo [2] Iniciando servidor web...
echo.
echo    Abre tu navegador en: http://localhost:5000
echo    Presiona Ctrl+C para detener
echo.
python app.py
pause

