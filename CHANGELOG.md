# Registro de Cambios

## v0.2.0 - Validación y Refinamiento

### Cambios

#### Backend (`backend/main.py`)
- ✅ Validación de archivos .docx antes de procesarlos
- ✅ Manejo robusto de excepciones en todos los endpoints
- ✅ Mensajes de error descriptivos
- ✅ Generación de advertencias de mapeo
- ✅ Respaldo de metadata de revisión
- ✅ Try-catch en operaciones de imagen

#### Utilidades (`backend/utils.py`)
- ✅ Extracción de encabezados y pies de página
- ✅ Información de ubicación para imágenes
- ✅ Función `validate_mapping()` para advertencias
- ✅ Detección mejorada de firmas por nombre
- ✅ Soporte para múltiples secciones del documento

#### Frontend

**Templates (`backend/templates/`)**
- ✅ `index.html`: Visualización de errores
- ✅ `mapping.html`: Advertencias, detalles de imágenes, ubicación

**Estilos (`backend/static/style.css`)**
- ✅ Clases `.alert`, `.alert-error`, `.alert-warning`
- ✅ Mejorado espaciado y tipografía
- ✅ Inputs mejorados (border, border-radius)

#### Scripts y Documentación
- ✅ `run.bat` - Inicio rápido en Windows
- ✅ `run.sh` - Inicio rápido en Linux/Mac
- ✅ `generate_test_docs.py` - Generador de documentos de prueba
- ✅ `TESTING.md` - Guía completa de pruebas
- ✅ `README.md` - Actualizado con instrucciones detalladas

### Archivos nuevos
- `generate_test_docs.py` - Genera molde_viejo.docx y molde_nuevo.docx
- `run.bat` - Script Windows
- `run.sh` - Script Linux/Mac
- `TESTING.md` - Guía de pruebas
- `CHANGELOG.md` - Este archivo

### Validaciones probadas
- ✅ Archivo no es .docx
- ✅ No se sube molde viejo
- ✅ No se sube molde nuevo
- ✅ No se detectan campos
- ✅ Campos con baja similaridad = requiere revisión
- ✅ Campos en molde nuevo sin mapeo = advertencia

### Mejoras de UX
- Interfaz mejorada con alertas visuales
- Tabla de mapeo clara y editable
- Información de imágenes: nombre, ubicación, tipo
- Instrucciones contextuales

---

## v0.1.0 - MVP Inicial

### Características base
- Upload de dos documentos Word
- Extracción básica de campos
- Mapeo sugerido
- Opción de firmas
- Generación de documento final
- Respaldo de originales
