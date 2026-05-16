# Actualizador de Documentos Word - ARSA

Herramienta interna para actualizar documentos Word institucionales sin modificar contenido no seleccionado.

El MVP visible trabaja con tres operaciones:

- `CAMBIO_DISENO`
- `CAMBIO_FIRMA`
- `CAMBIO_DISENO_FIRMA`

Las operaciones anteriores de acuerdo/delegacion, bloque legal y cambio completo de molde quedan como legado interno y no forman parte del flujo principal del MVP.

## Instalacion

```bash
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
```

Si no se usa entorno virtual:

```bash
python -m pip install fastapi uvicorn python-docx jinja2 python-multipart docxtpl pillow
```

## Ejecucion

```bash
python -m uvicorn backend.main:app --reload --port 8001
```

Abrir:

```text
http://127.0.0.1:8001
```

Si prefiere usar el puerto 8000:

```bash
python -m uvicorn backend.main:app --reload --port 8000
```

## Estructura

```text
backend/
  main.py                 Rutas FastAPI y flujo de operaciones
  utils.py                Procesamiento DOCX, versionado y reemplazo de imagen
  templates/
    index.html            Pantalla principal
    operation_review.html Resumen previo y diagnostico
    operation_result.html Resultado final
  static/
    style.css             Estilos simples de la interfaz
data/
  uploads/                Archivos temporales por sesion
  outputs/                Documentos generados y trazabilidad
```

## Seguridad de datos

No suba documentos reales, firmas, imagenes institucionales, archivos de prueba con datos sensibles, previews ni resultados generados. El `.gitignore` excluye `data/uploads/`, `data/outputs/`, `backend/static/previews/`, `DOC/` y archivos `.docx`, `.pdf`, `.png`, `.jpg`, `.jpeg`.

## Flujo Simplificado

### CAMBIO_DISENO

Entrada:

- Documento original `.docx`
- Molde visual nuevo `.docx`
- Modo de diseno: `seguro` o `completo`

Modo seguro, por defecto:

- Copia header/footer/fondo visual si esta en header/footer.
- No cambia margenes.
- No cambia tamano de pagina.
- No cambia orientacion.

Modo completo:

- Copia header/footer/fondo visual.
- Copia margenes.
- Copia tamano y orientacion de pagina.

No se modifica el cuerpo, tablas, variables, QR, firma ni bloque legal.

### CAMBIO_FIRMA

Entrada:

- Documento original `.docx`
- Imagen de firma completa `.png`, `.jpg` o `.jpeg`

La imagen de firma ya debe incluir firma manuscrita, nombre, cargo y acuerdo/delegacion si aplica.

El sistema reemplaza el binario de una imagen existente dentro del `.docx` usando el contenedor XML original. Esto conserva ubicacion, tamano, anclaje, wrapping y formato. No usa `add_picture` como metodo principal, no agrega parrafos y no inserta la firma al final si no encuentra una candidata.

Modos de reemplazo:

- `automatico_reemplazar_firma_detectada`
- `reemplazar_ultima_imagen_del_body`
- `reemplazar_imagen_por_indice`

Si no se detecta una firma, use el diagnostico de imagenes y seleccione el indice manualmente.

### CAMBIO_DISENO_FIRMA

Ejecuta en orden:

1. `CAMBIO_DISENO`
2. `CAMBIO_FIRMA`

El segundo paso toma como entrada el documento generado por el primer paso. El resultado final mantiene una sola salida versionada.

## Diagnostico de Imagenes

Antes de aplicar firma, el resumen previo lista las imagenes detectadas:

- indice
- ubicacion: body, header o footer
- archivo interno, por ejemplo `word/media/image1.png`
- dimensiones aproximadas cuando estan disponibles
- posible tipo: firma, logo, QR, fondo o desconocido
- texto cercano
- si es candidata de reemplazo
- razon de la clasificacion

La deteccion automatica evita header/footer, logos, QR y fondos. Si hay varias candidatas, se recomienda seleccionar el indice manualmente.

## Previsualizacion de Firma

En `CAMBIO_FIRMA` y `CAMBIO_DISENO_FIRMA`, la pantalla de revision muestra:

- firma detectada actualmente en el Word
- nueva firma cargada por el usuario

La preview se extrae a `backend/static/previews/<uid>/` y no modifica el documento original.

## Procesamiento por Lote

La pantalla principal permite cargar multiples documentos con `document_files`.

Flujos permitidos:

- `CAMBIO_DISENO`: un molde visual para todos
- `CAMBIO_FIRMA`: una imagen de firma completa para todos
- `CAMBIO_DISENO_FIRMA`: un molde visual y una firma para todos

Antes de ejecutar se muestra un dry-run por documento:

- cantidad de imagenes
- candidata de firma
- estado: listo, advertencia o error
- advertencia
- salida estimada

Solo se procesan documentos con estado `listo`. Los documentos con error o advertencia quedan sin modificar.

Cada lote se guarda en:

```text
data/outputs/batch_<fecha_hora>_<id>/
```

El resultado incluye:

- documentos `.docx` generados
- `resultados_lote.zip`
- `reporte_lote.json`
- `reporte_lote.csv`

## Versionado de Salida

Los archivos generados conservan el nombre base del original y agregan version consecutiva:

```text
archivo_original.docx
archivo_original_v1.docx
archivo_original_v2.docx
archivo_original_v3.docx
```

Si la entrada ya tiene version, se limpia el sufijo para calcular la siguiente:

```text
CERTIFICADO_DM002_v10.docx -> CERTIFICADO_DM002_v11.docx
```

El sistema valida que el archivo de entrada nunca sea el mismo archivo de salida.

## Troubleshooting

`ERR_CONNECTION_REFUSED`: el servidor no esta levantado. Ejecute `python -m uvicorn backend.main:app --reload`.

`ModuleNotFoundError`: instale dependencias con `python -m pip install -r requirements.txt`.

`Puerto 8000 ocupado`: use `--port 8001` y abra `http://127.0.0.1:8001`.

`No se detecto una imagen de firma`: revise el diagnostico y seleccione `reemplazar_imagen_por_indice`.

## Validacion

```bash
python -m compileall backend
```
