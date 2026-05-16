#!/bin/bash
# Script para iniciar la herramienta en Linux/Mac

echo ""
echo "============================================"
echo "Herramienta de Actualización de Documentos Word"
echo "============================================"
echo ""

# Verificar si el entorno virtual existe
if [ ! -d ".venv" ]; then
    echo "[*] Creando entorno virtual..."
    python3 -m venv .venv
    if [ $? -ne 0 ]; then
        echo "[!] Error: No se pudo crear el entorno virtual"
        echo "[*] Asegúrese de tener Python 3.9+ instalado"
        exit 1
    fi
fi

# Activar entorno virtual
echo "[*] Activando entorno virtual..."
source .venv/bin/activate

# Instalar dependencias si es necesario
if ! python3 -c "import fastapi" 2>/dev/null; then
    echo "[*] Instalando dependencias..."
    pip install -r requirements.txt > /dev/null 2>&1
    if [ $? -ne 0 ]; then
        echo "[!] Error al instalar dependencias"
        exit 1
    fi
fi

# Generar documentos de prueba
if [ ! -f "molde_viejo.docx" ]; then
    echo "[*] Generando documentos de prueba..."
    python3 generate_test_docs.py
    if [ $? -ne 0 ]; then
        echo "[!] Error al generar documentos de prueba"
        exit 1
    fi
fi

# Iniciar FastAPI
echo ""
echo "[✓] Todo listo! Iniciando servidor FastAPI..."
echo ""
echo "    Abre tu navegador en: http://127.0.0.1:8000"
echo "    Para detener el servidor, presiona CTRL+C"
echo ""

uvicorn backend.main:app --reload
