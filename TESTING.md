# Guía de Pruebas Rápidas

## Inicio rápido (opción más fácil)

### Windows
```powershell
.\run.bat
```

### Linux/Mac
```bash
chmod +x run.sh
./run.sh
```

Esto automáticamente:
1. Crea el entorno virtual
2. Instala dependencias
3. Genera documentos de prueba
4. Inicia el servidor

---

## Inicio manual

### 1. Crear entorno virtual
```bash
python -m venv .venv
```

### 2. Activar entorno

**Windows (PowerShell):**
```powershell
.venv\Scripts\Activate.ps1
```

**Windows (CMD):**
```cmd
.venv\Scripts\activate.bat
```

**Linux/Mac:**
```bash
source .venv/bin/activate
```

### 3. Instalar dependencias
```bash
pip install -r requirements.txt
```

### 4. Generar documentos de prueba
```bash
python generate_test_docs.py
```

Esto genera:
- `molde_viejo.docx` - Documento con datos reales
- `molde_nuevo.docx` - Documento con placeholders {{variable}}

### 5. Iniciar servidor
```bash
cd backend
uvicorn main:app --reload
```

### 6. Abrir navegador
```
http://127.0.0.1:8000
```

---

## Flujo de pruebas

1. **Página inicial**: Sube `molde_viejo.docx` y `molde_nuevo.docx`

2. **Pantalla de revisión**: Verás:
   - Tabla de mapeo con campos detectados
   - Advertencias de campos no mapeados
   - Información sobre imágenes encontradas (ubicación, tipo)
   - Campos editables para ajustar manualmente

3. **Selección de firmas**: Elige:
   - Conservar firmas existentes (predeterminado)
   - Subir nuevas firmas
   - Omitir firmas

4. **Generación**: El documento final se descarga como `updated.docx`

5. **Respaldo**: Los originales y el resultado se guardan en:
   ```
   data/outputs/<uid>/
   ├── old.original.docx
   ├── new.original.docx
   ├── review.json
   └── result.docx
   ```

---

## Validaciones probadas

✓ Error si no se sube molde viejo
✓ Error si no se sube molde nuevo
✓ Error si archivos no son .docx
✓ Error si no se detectan campos
✓ Advertencia si campos no se mapean
✓ Extracción de paragrafos, tablas, encabezados, pies
✓ Detección de imágenes con ubicación
✓ Respaldo automático de originales

---

## Troubleshooting

**"Python no encontrado"**
- Instale Python 3.9+ desde https://www.python.org/

**"ModuleNotFoundError"**
- Verifique que el entorno virtual esté activado
- Ejecute `pip install -r requirements.txt`

**"Puerto 8000 ocupado"**
- Use `uvicorn backend.main:app --reload --port 8001`

**"Documentos de prueba no se generan"**
- Ejecute `python generate_test_docs.py` manualmente
- Verifique que python-docx esté instalado

---

## Archivos generados

- `molde_viejo.docx` - Documento con datos (para pruebas)
- `molde_nuevo.docx` - Plantilla con placeholders (para pruebas)
- `run.bat` / `run.sh` - Scripts de inicio rápido
- `generate_test_docs.py` - Generador de documentos de prueba
