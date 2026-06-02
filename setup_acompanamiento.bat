@echo off
echo ============================================================
echo   SETUP - Modulo de Acompanamiento FTTH
echo   Pipeline de Calidad - Telecom Argentina, Tucuman
echo ============================================================
echo.

cd /d C:\Dx_pipeline

echo [1/4] Activando entorno virtual...
call venv\Scripts\activate
if errorlevel 1 (
    echo ERROR: No se pudo activar el venv.
    pause
    exit /b 1
)
echo      OK
echo.

echo [2/4] Verificando dependencias...
pip install openpyxl pandas --quiet 2>nul
echo      OK
echo.

echo [3/4] Creando tabla intervenciones_supervisor en pipeline.db...
python db_init.py
if errorlevel 1 (
    echo ERROR: Fallo db_init.py
    pause
    exit /b 1
)
echo      OK
echo.

echo [4/4] Verificando que la tabla existe...
python -c "import sqlite3; conn=sqlite3.connect(r'C:\Dx_db\pipeline.db'); cols=[r[1] for r in conn.execute('PRAGMA table_info(intervenciones_supervisor)').fetchall()]; print(f'      Tabla: {len(cols)} columnas OK'); conn.close()"
if errorlevel 1 (
    echo ERROR: La tabla no se creo correctamente
    pause
    exit /b 1
)
echo.

echo ============================================================
echo   SETUP COMPLETO
echo ============================================================
echo.
echo   Proximos pasos:
echo   1. Crear el Microsoft Forms (ver GUIA_FORMS.md)
echo   2. Agregar ruta del Excel de Forms en config.json
echo   3. Cargar seed: python cargar_acompaNamientos.py --seed seed.xlsx
echo   4. Verificar: python cargar_acompaNamientos.py --resumen
echo ============================================================
pause
