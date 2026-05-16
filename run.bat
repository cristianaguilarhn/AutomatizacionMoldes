@echo off
REM Script para iniciar la herramienta en Windows

echo.
echo ============================================
echo Herramienta de Actualización de Documentos Word
echo ============================================
echo.

REM Verificar si el entorno virtual existe
if not exist .venv (
    echo [*] Creando entorno virtual...
    python -m venv .venv
    if errorlevel 1 (
        echo [!] Error: No se pudo crear el entorno virtual
        echo [*] Asegúrese de tener Python 3.9+ instalado
        pause
        exit /b 1
    )
)

REM Activar entorno virtual
echo [*] Activando entorno virtual...
call .venv\Scripts\activate.bat

REM Instalar dependencias si es necesario
if not exist .venv\Lib\site-packages\fastapi (
    echo [*] Instalando dependencias...
    pip install -r requirements.txt > nul 2>&1
    if errorlevel 1 (
        echo [!] Error al instalar dependencias
        pause
        exit /b 1
    )
)

REM Generar documentos de prueba
if not exist molde_viejo.docx (
    echo [*] Generando documentos de prueba...
    python generate_test_docs.py
    if errorlevel 1 (
        echo [!] Error al generar documentos de prueba
        pause
        exit /b 1
    )
)

REM Iniciar FastAPI
echo.
echo [✓] Todo listo! Iniciando servidor FastAPI...
echo.
echo    Abre tu navegador en: http://127.0.0.1:8000
echo    Para detener el servidor, presiona CTRL+C
echo.

uvicorn backend.main:app --reload

pause
