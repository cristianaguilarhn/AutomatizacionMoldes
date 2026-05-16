from fastapi import FastAPI, Request, UploadFile, File, Form
from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from uuid import uuid4
import os
import shutil
import csv
import zipfile
from typing import List
from datetime import datetime
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from backend import utils

BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
BACKEND_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, 'data', 'uploads')
OUTPUT_DIR = os.path.join(BASE_DIR, 'data', 'outputs')
PREVIEW_DIR = os.path.join(BACKEND_DIR, 'static', 'previews')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(PREVIEW_DIR, exist_ok=True)

app = FastAPI()
app.mount("/static", StaticFiles(directory=os.path.join(BACKEND_DIR, 'static')), name="static")
templates = Jinja2Templates(directory=os.path.join(BACKEND_DIR, 'templates'))


def visible_operations_context():
    return {
        'operations': utils.VISIBLE_OPERATION_TYPES,
        'signature_operations': {
            key: utils.operation_uses_signature(config)
            for key, config in utils.VISIBLE_OPERATION_TYPES.items()
        },
    }


def manual_validation_checklist(operation_type):
    if operation_type == 'CAMBIO_DISENO':
        return [
            'Verificar que el contenido del cuerpo no cambió.',
            'Verificar que el QR se conserva.',
            'Verificar que la firma existente se conserva.',
            'Verificar que solo cambió header/footer/diseño visual.',
        ]
    if operation_type == 'CAMBIO_FIRMA':
        return [
            'Verificar que el diseño no cambió.',
            'Verificar que el contenido del cuerpo no cambió.',
            'Verificar que el QR se conserva.',
            'Verificar que solo cambió la imagen de firma.',
        ]
    if operation_type == 'CAMBIO_DISENO_FIRMA':
        return [
            'Verificar que el diseño visual cambió.',
            'Verificar que la firma cambió.',
            'Verificar que el contenido del cuerpo no cambió.',
            'Verificar que el QR se conserva.',
        ]
    return []


def signature_mode_to_image_selector(signature_mode, diagnostics, manual_index):
    if signature_mode == 'reemplazar_imagen_por_indice':
        return manual_index
    if signature_mode in ('reemplazar_ultima_imagen_del_body', 'reemplazar_ultima_imagen_del_cuerpo'):
        body_images = [
            img for img in diagnostics
            if img.get('location') == 'body' and img.get('probable_type') not in ('qr', 'logo', 'fondo')
        ]
        if not body_images:
            return None
        return str(body_images[-1].get('index'))
    return 'auto_detect'


def versioning_log(output_info, input_path):
    return [
        f"input_path={os.path.abspath(input_path)}",
        f"output_path={os.path.abspath(output_info.get('output_path', ''))}",
        f"nombre_original={output_info.get('nombre_original')}",
        f"nombre_base_limpio={output_info.get('nombre_base_limpio')}",
        f"nombre_base_detectado={output_info.get('nombre_base_detectado')}",
        f"versiones_encontradas={output_info.get('versiones_encontradas')}",
        f"version_detectada={output_info.get('version_detectada')}",
        f"version_generada={output_info.get('version_generada')}",
    ]


def preview_url_for_path(path):
    if not path:
        return ''
    absolute = os.path.abspath(path)
    preview_root = os.path.abspath(PREVIEW_DIR)
    if not absolute.startswith(preview_root + os.sep):
        return ''
    return '/static/previews/' + os.path.relpath(absolute, preview_root).replace(os.sep, '/')


def build_signature_previews(uid, document, signature_data, image_index):
    previews = {
        'detected_signature_url': '',
        'new_signature_url': '',
        'detected_signature_index': image_index,
        'body_images': [],
    }
    preview_dir = os.path.join(PREVIEW_DIR, uid)
    diagnostics = utils.get_image_diagnostics(document['path'])
    for image in diagnostics:
        if image.get('location') == 'body':
            image_preview = utils.extract_docx_image_preview(
                document['path'],
                diagnostics,
                image.get('index'),
                preview_dir,
                prefix=f"body_{image.get('index')}",
            )
            previews['body_images'].append({
                'index': image.get('index'),
                'url': preview_url_for_path(image_preview),
                'probable_type': image.get('probable_type'),
                'is_candidate': image.get('is_candidate'),
                'reason': image.get('reason'),
            })
    detected_path = utils.extract_docx_image_preview(
        document['path'],
        diagnostics,
        image_index,
        preview_dir,
        prefix='firma_actual',
    )
    previews['detected_signature_url'] = preview_url_for_path(detected_path)
    signature_path = signature_data.get('path')
    if signature_path and os.path.exists(signature_path):
        os.makedirs(preview_dir, exist_ok=True)
        extension = os.path.splitext(signature_data.get('filename') or signature_path)[1] or '.png'
        output_path = os.path.join(preview_dir, utils.sanitize_windows_filename(f'firma_nueva{extension}'))
        shutil.copy(signature_path, output_path)
        previews['new_signature_url'] = preview_url_for_path(output_path)
    return previews


def build_document_dry_run(document, operation_type, output_info, signature_mode):
    row = {
        'documento': document['filename'],
        'imagenes': 0,
        'candidata_firma': 'no aplica',
        'candidata_indice': None,
        'estado': 'listo',
        'advertencia': '',
        'salida_estimada': output_info.get('nombre_generado'),
        'formato': 'desconocido',
    }
    try:
        if not is_valid_docx(document['filename']):
            raise ValueError('Archivo no es .docx')
        row['formato'] = utils.detect_document_page_format(document['path'])
        if operation_type in ('CAMBIO_FIRMA', 'CAMBIO_DISENO_FIRMA'):
            diagnostics = utils.get_image_diagnostics(document['path'])
            candidate = utils.detect_signature_image_candidate(diagnostics)
            valid_body_images = [
                img for img in diagnostics
                if img.get('location') == 'body' and img.get('probable_type') not in ('qr', 'logo', 'fondo')
            ]
            row['imagenes'] = len(diagnostics)
            row['candidata_indice'] = candidate
            row['candidata_firma'] = candidate if candidate is not None else 'no'
            risky = [img for img in diagnostics if img.get('probable_type') in ('qr', 'logo')]
            if risky:
                row['advertencia'] = 'Se detectaron QR/logos; se evitaran por seguridad.'
            if signature_mode == 'automatico_reemplazar_firma_detectada' and candidate is None:
                row['estado'] = 'requiere revisión'
                row['advertencia'] = 'No hay candidata clara; requiere índice manual o usar última imagen del body.'
            if signature_mode == 'reemplazar_ultima_imagen_del_body':
                if valid_body_images:
                    row['estado'] = 'listo'
                    row['advertencia'] = 'Se usará la última imagen válida del body.'
                else:
                    row['estado'] = 'requiere revisión'
                    row['advertencia'] = 'No hay imagen válida en el body para reemplazar.'
            if row['imagenes'] == 0:
                row['estado'] = 'error'
                row['advertencia'] = 'No se detectaron imagenes.'
    except Exception as exc:
        row['estado'] = 'error'
        row['advertencia'] = str(exc)
    return row


def process_layer_document(source_doc, output_info, operation_type, operation_config, visual_template_path, visual_mode, sig_path, firma_ubicacion, firma_indice):
    output_path = output_info['output_path']
    result = {
        'output_path': output_path,
        'logs': versioning_log(output_info, source_doc['path']),
        'technical_summary': {},
        'signature_updated': 'no',
        'legal_applied': 'no',
        'content_modified': 'no',
    }
    signature_replacement_result = None
    if os.path.abspath(source_doc['path']) == os.path.abspath(output_path):
        raise ValueError('input_path y output_path no pueden ser el mismo archivo.')

    if operation_type == 'CAMBIO_DISENO':
        result = utils.apply_layer_operation(
            source_doc['path'],
            output_path,
            operation_type,
            visual_template_path=visual_template_path or None,
            visual_mode=visual_mode,
        )
        result['logs'] = versioning_log(output_info, source_doc['path']) + result.get('logs', [])
    elif operation_type == 'CAMBIO_FIRMA':
        diagnostics = utils.get_image_diagnostics(source_doc['path'])
        image_index_param = signature_mode_to_image_selector(firma_ubicacion, diagnostics, firma_indice)
        if image_index_param is None:
            raise ValueError('No se detecto una imagen de firma para reemplazar. Use el diagnostico y seleccione el indice manualmente.')
        signature_replacement_result = utils.replace_existing_image_keep_layout(source_doc['path'], sig_path, output_path, image_index_param)
        if not signature_replacement_result['success']:
            raise ValueError(signature_replacement_result['message'])
        result['logs'].extend(signature_replacement_result.get('logs', []))
        result['logs'].append('Firma reemplazada manteniendo el contenedor XML original.')
        result['signature_updated'] = 'si'
    elif operation_type == 'CAMBIO_DISENO_FIRMA':
        intermediate_path = os.path.join(os.path.dirname(output_path), f'__intermedio_{uuid4().hex}.docx')
        design_result = utils.apply_layer_operation(
            source_doc['path'],
            intermediate_path,
            'CAMBIO_DISENO',
            visual_template_path=visual_template_path or None,
            visual_mode=visual_mode,
        )
        diagnostics = utils.get_image_diagnostics(intermediate_path)
        image_index_param = signature_mode_to_image_selector(firma_ubicacion, diagnostics, firma_indice)
        if image_index_param is None:
            raise ValueError('No se detecto una imagen de firma para reemplazar. Use el diagnostico y seleccione el indice manualmente.')
        signature_replacement_result = utils.replace_existing_image_keep_layout(intermediate_path, sig_path, output_path, image_index_param)
        if not signature_replacement_result['success']:
            raise ValueError(signature_replacement_result['message'])
        result['logs'].extend(design_result.get('logs', []))
        result['logs'].extend(signature_replacement_result.get('logs', []))
        result['logs'].append('Cambio de diseno aplicado primero; firma reemplazada despues.')
        result['technical_summary'] = design_result.get('technical_summary', {})
        result['signature_updated'] = 'si'
        try:
            os.remove(intermediate_path)
        except OSError:
            pass
    else:
        raise ValueError('Operacion no permitida en el MVP.')
    return result, signature_replacement_result


def is_valid_docx(filename):
    return filename and filename.lower().endswith('.docx')


def build_review_stats(mappings, new_fields, manual_values=None):
    manual_values = manual_values or {}
    mapped_values = {}
    automatic_completed = 0
    requires_review = 0

    for mapping in mappings:
        new_name = mapping.get('new_name', '').strip()
        value = mapping.get('old_value', '').strip()
        status = mapping.get('status', '')

        if not new_name:
            requires_review += 1
            continue

        mapped_values[new_name] = value
        if status == 'coincidente' and value:
            automatic_completed += 1
        else:
            requires_review += 1

    manual_completed = sum(1 for value in manual_values.values() if value.strip())
    empty_fields = [
        field for field in new_fields
        if field != 'signature'
        and not mapped_values.get(field, '').strip()
        and not manual_values.get(field, '').strip()
    ]

    return {
        'automatic_completed': automatic_completed,
        'requires_review': requires_review,
        'manual_completed': manual_completed,
        'empty_count': len(empty_fields),
        'empty_fields': empty_fields,
    }


def render_mapping_response(
    request,
    uid,
    metadata,
    warnings=None,
    mappings=None,
    pending_new_fields=None,
    manual_values=None,
    status_code=200,
):
    mappings = mappings if mappings is not None else metadata.get('mappings', [])
    pending_new_fields = (
        pending_new_fields
        if pending_new_fields is not None
        else metadata.get('pending_new_fields', [])
    )
    manual_values = manual_values or {}
    new_fields = metadata.get('new_fields', [])
    stats = build_review_stats(mappings, new_fields, manual_values)

    return templates.TemplateResponse(request, 'mapping.html', {
        'request': request,
        'uid': uid,
        'old_fields': metadata.get('old_fields', []),
        'mappings': mappings,
        'signatures': metadata.get('old_images', []),
        'new_fields': new_fields,
        'warnings': warnings if warnings is not None else metadata.get('warnings', []),
        'unmatched_old_fields': metadata.get('unmatched_old_fields', []),
        'pending_new_fields': pending_new_fields,
        'manual_values': manual_values,
        'review_stats': stats,
        'image_count': len(metadata.get('old_images', [])),
        'output_info': metadata.get('output_info'),
        'signature_data': metadata.get('signature_data', {}),
    }, status_code=status_code)


def render_operation_response(request, uid, metadata, warnings=None, status_code=200, form_values=None):
    operation_type = metadata.get('operation_type')
    documents = metadata.get('documents', [])
    merged_warnings = metadata.get('warnings', [])
    if warnings:
        merged_warnings = merged_warnings + warnings
    summary = utils.build_operation_summary(operation_type, len(documents), merged_warnings)
    form_values = form_values or {}
    if 'visual_mode' not in form_values:
        form_values['visual_mode'] = metadata.get('visual_mode', 'seguro')

    return templates.TemplateResponse(request, 'operation_review.html', {
        'request': request,
        'uid': uid,
        'operation_type': operation_type,
        'summary': summary,
        'documents': documents,
        'operation_config': metadata.get('operation_config', {}),
        'visual_setup_report': metadata.get('visual_setup_report'),
        'generated_documents': metadata.get('generated_documents', []),
        'signature_data': metadata.get('signature_data', {}),
        'image_diagnostics': metadata.get('image_diagnostics', []),
        'image_candidate_index': metadata.get('image_candidate_index'),
        'signature_previews': metadata.get('signature_previews', {}),
        'dry_run': metadata.get('dry_run', []),
        'is_batch': metadata.get('is_batch', False),
        'form_values': form_values,
    }, status_code=status_code)


@app.get('/download/{uid}/{filename}')
def download_generated(uid: str, filename: str):
    safe_filename = utils.sanitize_windows_filename(filename)
    output_path = os.path.abspath(os.path.join(OUTPUT_DIR, uid, safe_filename))
    output_dir = os.path.abspath(os.path.join(OUTPUT_DIR, uid))
    if not output_path.startswith(output_dir + os.sep) or not os.path.exists(output_path):
        return RedirectResponse('/', status_code=302)
    media_types = {
        '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        '.zip': 'application/zip',
        '.json': 'application/json',
        '.csv': 'text/csv',
    }
    return FileResponse(output_path, media_type=media_types.get(os.path.splitext(safe_filename)[1].lower(), 'application/octet-stream'), filename=safe_filename)


@app.get('/', response_class=HTMLResponse)
def index(request: Request):
    context = {
        'request': request,
        **visible_operations_context(),
    }
    return templates.TemplateResponse(request, 'index.html', context)


@app.post('/upload', response_class=HTMLResponse)
async def upload(
    request: Request,
    operation_type: str = Form('CAMBIO_DISENO'),
    documents: List[UploadFile] = File(None),
    document_files: List[UploadFile] = File(None),
    old_doc: UploadFile = File(None),
    new_template: UploadFile = File(None),
    firma_file: UploadFile = File(None),
    nombre_autoridad: str = Form(''),
    cargo_autoridad: str = Form(''),
    acuerdo_delegacion: str = Form(''),
    firma_tamano: str = Form('mediano'),
    firma_ubicacion: str = Form('automatico_reemplazar_firma_detectada'),
    firma_indice: str = Form('0'),
    firma_placeholder: str = Form('{{FIRMA_AUTORIDAD}}'),
    visual_mode: str = Form('seguro'),
):
    if operation_type != 'CAMBIO_COMPLETO_MOLDE':
        return await prepare_layer_operation(
            request,
            operation_type,
            documents,
            document_files,
            old_doc,
            new_template,
            firma_file,
            nombre_autoridad,
            cargo_autoridad,
            acuerdo_delegacion,
            firma_tamano,
            firma_ubicacion,
            firma_indice,
            firma_placeholder,
            visual_mode,
        )

    # Validar archivos
    errors = []
    
    if not old_doc or not old_doc.filename:
        errors.append('Debe subir el molde viejo.')
    elif not is_valid_docx(old_doc.filename):
        errors.append('El molde viejo debe ser un archivo .docx')
    
    if not new_template or not new_template.filename:
        errors.append('Debe subir el molde nuevo.')
    elif not is_valid_docx(new_template.filename):
        errors.append('El molde nuevo debe ser un archivo .docx')
    
    if errors:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': errors,
        }, status_code=400)

    uid = str(uuid4())
    outdir = os.path.join(UPLOAD_DIR, uid)
    os.makedirs(outdir, exist_ok=True)
    old_path = os.path.join(outdir, 'old.docx')
    new_path = os.path.join(outdir, 'new.docx')
    signature_path = ''
    signature_filename = ''

    try:
        with open(old_path, 'wb') as f:
            f.write(await old_doc.read())
        with open(new_path, 'wb') as f:
            f.write(await new_template.read())
        if firma_file and firma_file.filename:
            signature_filename = utils.sanitize_windows_filename(firma_file.filename)
            signature_dir = os.path.join(outdir, 'assets')
            os.makedirs(signature_dir, exist_ok=True)
            signature_path = os.path.join(signature_dir, signature_filename)
            with open(signature_path, 'wb') as handle:
                handle.write(await firma_file.read())
    except Exception as e:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': [f'Error al guardar archivos: {str(e)}'],
        }, status_code=500)

    try:
        # Extraer campos del molde viejo
        old_fields = utils.extract_fields_from_docx(old_path)
        old_placeholders = utils.extract_template_fields(old_path)
        for placeholder in old_placeholders:
            normalized = utils.normalize_name(placeholder)
            if not any(utils.normalize_name(field['name']) == normalized for field in old_fields):
                old_fields.append({'name': placeholder, 'value': '', 'sources': ['placeholder']})

        # Extraer campos del molde nuevo
        new_fields = utils.extract_template_fields(new_path)

        if not old_fields:
            return templates.TemplateResponse(request, 'index.html', {
                'request': request,
                **visible_operations_context(),
                'errors': ['No se detectaron variables o campos en el molde viejo.'],
            }, status_code=400)

        if not new_fields:
            return templates.TemplateResponse(request, 'index.html', {
                'request': request,
                **visible_operations_context(),
                'errors': ['No se detectaron variables o campos en el molde nuevo.'],
            }, status_code=400)

        # Extraer imágenes (firmas)
        images_dir = os.path.join(outdir, 'images')
        signatures = utils.extract_images_from_docx(old_path, images_dir)

        # Sugerir mapeos
        mappings = utils.suggest_mapping(old_fields, new_fields)

        # Validar y generar advertencias
        validation = utils.validate_mapping(mappings, new_fields)
        warnings = validation['warnings']
        unmatched_old_fields = validation['unmatched_old_fields']
        pending_new_fields = validation['pending_new_fields']
        signature_data = utils.build_signature_data(
            filename=signature_filename,
            path=signature_path,
            authority_name=nombre_autoridad.strip(),
            authority_title=cargo_autoridad.strip(),
            delegation_text=acuerdo_delegacion.strip(),
            size=firma_tamano,
            location=firma_ubicacion,
            placeholder=firma_placeholder,
        )
        if utils.operation_uses_signature(utils.get_operation_config('CAMBIO_COMPLETO_MOLDE')):
            if not signature_data['uploaded']:
                warnings.append({
                    'level': 'advertencia',
                    'message': 'Cambio completo incluye firma: no se cargo imagen de firma.',
                })
            if not signature_data['authority_complete']:
                warnings.append({
                    'level': 'advertencia',
                    'message': 'Datos de autoridad incompletos: nombre, cargo o acuerdo/delegacion no fueron llenados.',
                })

        metadata = {
            'mappings': mappings,
            'old_images': signatures,
            'old_fields': old_fields,
            'new_fields': new_fields,
            'warnings': warnings,
            'unmatched_old_fields': unmatched_old_fields,
            'pending_new_fields': pending_new_fields,
            'original_filename': old_doc.filename,
            'signature_data': signature_data,
            'output_info': utils.build_versioned_output_info(
                old_doc.filename,
                os.path.join(OUTPUT_DIR, uid),
                'CAMBIO_COMPLETO_MOLDE',
                search_dir=OUTPUT_DIR,
            ),
        }
        utils.save_json(os.path.join(outdir, 'review.json'), metadata)

        return render_mapping_response(request, uid, metadata)

    except Exception as e:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': [f'Error al procesar documentos: {str(e)}'],
        }, status_code=500)


async def prepare_layer_operation(
    request,
    operation_type,
    documents,
    document_files,
    old_doc,
    visual_template,
    firma_file=None,
    nombre_autoridad='',
    cargo_autoridad='',
    acuerdo_delegacion='',
    firma_tamano='mediano',
    firma_ubicacion='automatico_reemplazar_firma_detectada',
    firma_indice='0',
    firma_placeholder='{{FIRMA_AUTORIDAD}}',
    visual_mode='seguro',
):
    config = utils.get_operation_config(operation_type)
    errors = []
    warnings = []
    selected_docs = [doc for doc in (document_files or []) if doc and doc.filename]
    selected_docs.extend([doc for doc in (documents or []) if doc and doc.filename])
    if not selected_docs and old_doc and old_doc.filename:
        selected_docs = [old_doc]

    if not selected_docs:
        errors.append('Debe subir al menos un documento Word existente.')

    for doc in selected_docs:
        if not is_valid_docx(doc.filename):
            errors.append(f'El documento {doc.filename} debe ser un archivo .docx')

    if config['design']:
        if not visual_template or not visual_template.filename:
            errors.append('Debe subir una plantilla visual base para aplicar el diseno.')
        elif not is_valid_docx(visual_template.filename):
            errors.append('La plantilla visual debe ser un archivo .docx')

    if errors:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': errors,
        }, status_code=400)

    uid = str(uuid4())
    outdir = os.path.join(UPLOAD_DIR, uid)
    os.makedirs(outdir, exist_ok=True)
    document_paths = []

    try:
        for index, doc in enumerate(selected_docs):
            path = os.path.join(outdir, f'document_{index}.docx')
            with open(path, 'wb') as handle:
                handle.write(await doc.read())
            document_paths.append({
                'filename': doc.filename,
                'path': path,
            })

        visual_path = ''
        if visual_template and visual_template.filename:
            visual_path = os.path.join(outdir, 'visual_template.docx')
            with open(visual_path, 'wb') as handle:
                handle.write(await visual_template.read())

        signature_path = ''
        signature_filename = ''
        if firma_file and firma_file.filename:
            signature_filename = utils.sanitize_windows_filename(firma_file.filename)
            signature_dir = os.path.join(outdir, 'assets')
            os.makedirs(signature_dir, exist_ok=True)
            signature_path = os.path.join(signature_dir, signature_filename)
            with open(signature_path, 'wb') as handle:
                handle.write(await firma_file.read())
    except Exception as e:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': [f'Error al guardar archivos: {str(e)}'],
        }, status_code=500)

    signature_data = utils.build_signature_data(
        filename=signature_filename,
        path=signature_path,
        authority_name=nombre_autoridad.strip(),
        authority_title=cargo_autoridad.strip(),
        delegation_text=acuerdo_delegacion.strip(),
        size=firma_tamano,
        location=firma_ubicacion,
        placeholder=firma_placeholder,
    )
    if utils.operation_uses_signature(config):
        if not signature_data['uploaded']:
            warnings.append('La operacion requiere firma: no se cargo imagen de firma. Podra continuar despues de revisar esta advertencia.')

    if len(document_paths) > 50 and len(document_paths) <= 200:
        warnings.append('Lote de 51 a 200 documentos: puede tardar varios minutos.')
    elif len(document_paths) > 200:
        warnings.append('Lote mayor a 200 documentos: se permite, pero se recomienda dividirlo en lotes mas pequenos.')

    # Obtener diagnóstico de imágenes para operaciones de cambio de firma
    image_diagnostics = []
    image_candidate_index = None
    if utils.operation_uses_signature(config) and document_paths:
        try:
            image_diagnostics = utils.get_image_diagnostics(document_paths[0]['path'])
            if image_diagnostics:
                image_candidate_index = utils.detect_signature_image_candidate(image_diagnostics)
        except Exception as e:
            print(f"Error obteniendo diagnóstico de imágenes: {str(e)}")

    visual_setup_report = None
    if config['design'] and visual_path and document_paths:
        visual_setup_report = utils.build_visual_setup_report(document_paths[0]['path'], visual_path)
        if visual_setup_report.get('has_differences'):
            warnings.append(
                'Advertencia de alineación: el documento original y la plantilla visual tienen distinta configuración de página. Use modo seguro para copiar solo '
                'header/footer/fondo sin mover el contenido, o modo completo para adoptar la configuracion de la plantilla.'
            )
        if visual_setup_report.get('page_size_differs'):
            warnings.append(
                'El documento original y el molde visual tienen diferente tamaño de página. En modo seguro se conservará el tamaño original para evitar desalineación.'
            )

    generated_documents = []
    reserved_names = set()
    for document in document_paths:
        output_info = utils.build_versioned_output_info(
            document['filename'],
            os.path.join(OUTPUT_DIR, uid),
            operation_type,
            search_dir=OUTPUT_DIR,
            input_path=document['path'],
        )
        while output_info['nombre_generado'].lower() in reserved_names:
            version = output_info['version'] + 1
            base_name = output_info['nombre_base_limpio']
            versions_found = sorted(set(output_info.get('versiones_encontradas', []) + [output_info['version']]))
            candidate_name = f'{base_name}_v{version}.docx'
            candidate_path = os.path.join(OUTPUT_DIR, uid, candidate_name)
            output_info.update({
                'nombre_generado': candidate_name,
                'nombre_base_limpio': base_name,
                'nombre_base_detectado': base_name,
                'versiones_encontradas': versions_found,
                'version': version,
                'version_generada': version,
                'output_path': candidate_path,
            })
        reserved_names.add(output_info['nombre_generado'].lower())
        generated_documents.append(output_info)

    dry_run = [
        build_document_dry_run(document, operation_type, generated_documents[index], firma_ubicacion)
        for index, document in enumerate(document_paths)
    ]

    signature_previews = {}
    if utils.operation_uses_signature(config) and document_paths:
        preview_index = signature_mode_to_image_selector(firma_ubicacion, image_diagnostics, firma_indice)
        signature_previews = build_signature_previews(uid, document_paths[0], signature_data, preview_index)

    metadata = {
        'operation_type': operation_type,
        'operation_config': config,
        'documents': document_paths,
        'visual_template_path': visual_path,
        'visual_mode': visual_mode if visual_mode in ('seguro', 'completo') else 'seguro',
        'visual_setup_report': visual_setup_report,
        'generated_documents': generated_documents,
        'signature_data': signature_data,
        'image_diagnostics': image_diagnostics,
        'image_candidate_index': image_candidate_index,
        'signature_previews': signature_previews,
        'dry_run': dry_run,
        'is_batch': len(document_paths) > 1,
        'warnings': warnings,
    }
    utils.save_json(os.path.join(outdir, 'operation.json'), metadata)
    return render_operation_response(request, uid, metadata)


@app.post('/apply-operation')
async def apply_operation(
    request: Request,
    uid: str = Form(...),
    signature: UploadFile = File(None),
    firma_file: UploadFile = File(None),
    authority_name: str = Form(''),
    authority_title: str = Form(''),
    delegation_text: str = Form(''),
    nombre_autoridad: str = Form(''),
    cargo_autoridad: str = Form(''),
    acuerdo_delegacion: str = Form(''),
    firma_tamano: str = Form('mediano'),
    firma_ubicacion: str = Form('automatico_reemplazar_firma_detectada'),
    firma_placeholder: str = Form('{{FIRMA_AUTORIDAD}}'),
    legal_text: str = Form(''),
    insertion_mode: str = Form('append'),
    visual_mode: str = Form('seguro'),
):
    outdir = os.path.join(UPLOAD_DIR, uid)
    review_path = os.path.join(outdir, 'operation.json')
    if not os.path.exists(review_path):
        return RedirectResponse('/', status_code=302)

    metadata = utils.load_json(review_path)
    documents = metadata.get('documents', [])
    warnings = metadata.get('warnings', [])
    if not documents:
        return RedirectResponse('/', status_code=302)

    operation_config = metadata.get('operation_config', {})
    stored_signature = metadata.get('signature_data', {})
    authority_name = (nombre_autoridad or authority_name or stored_signature.get('authority_name', '')).strip()
    authority_title = (cargo_autoridad or authority_title or stored_signature.get('authority_title', '')).strip()
    delegation_text = (acuerdo_delegacion or delegation_text or stored_signature.get('delegation_text', '')).strip()
    firma_tamano = firma_tamano or stored_signature.get('size', 'mediano')
    firma_ubicacion = firma_ubicacion or stored_signature.get('location', 'automatico_reemplazar_firma_detectada')
    firma_placeholder = firma_placeholder or stored_signature.get('placeholder', '{{FIRMA_AUTORIDAD}}')
    validation_warnings = []
    form_values = {
        'authority_name': authority_name,
        'authority_title': authority_title,
        'delegation_text': delegation_text,
        'legal_text': legal_text,
        'insertion_mode': insertion_mode,
        'visual_mode': visual_mode or metadata.get('visual_mode', 'seguro'),
        'nombre_autoridad': authority_name,
        'cargo_autoridad': authority_title,
        'acuerdo_delegacion': delegation_text,
        'firma_tamano': firma_tamano,
        'firma_ubicacion': firma_ubicacion,
        'firma_placeholder': firma_placeholder,
    }

    submitted_signature = firma_file if firma_file and firma_file.filename else signature
    stored_signature_path = stored_signature.get('path', '')
    if utils.operation_uses_signature(operation_config) and not stored_signature_path and (not submitted_signature or not submitted_signature.filename):
        validation_warnings.append('Debe cargar una imagen de firma para validar esta operacion.')
    if metadata.get('operation_type') == 'SOLO_ACTUALIZAR_DELEGACION' and not delegation_text.strip():
        validation_warnings.append('Debe ingresar el acuerdo o delegacion a actualizar.')
    if operation_config.get('legal') and not legal_text.strip():
        validation_warnings.append('Debe ingresar el texto del bloque legal.')

    if validation_warnings:
        return render_operation_response(
            request,
            uid,
            metadata,
            warnings=validation_warnings,
            status_code=400,
            form_values=form_values,
        )

    try:
        sig_path = ''
        if submitted_signature is not None and submitted_signature.filename:
            sig_dir = os.path.join(outdir, 'assets')
            os.makedirs(sig_dir, exist_ok=True)
            safe_signature_name = utils.sanitize_windows_filename(submitted_signature.filename)
            sig_path = os.path.join(sig_dir, safe_signature_name)
            with open(sig_path, 'wb') as handle:
                handle.write(await submitted_signature.read())
        elif stored_signature_path:
            sig_path = stored_signature_path

        # Leer datos adicionales del formulario
        form = await request.form()
        firma_indice = form.get('firma_indice', '0')
        avoid_header_footer = 'evitar_header_footer' in form
        avoid_qr_logos = 'evitar_qr_logos' in form

        backup_dir = os.path.join(OUTPUT_DIR, uid)
        os.makedirs(backup_dir, exist_ok=True)
        if len(documents) > 1:
            batch_uid = 'batch_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '_' + uid[:8]
            batch_dir = os.path.join(OUTPUT_DIR, batch_uid)
            os.makedirs(batch_dir, exist_ok=True)
            shutil.copy(review_path, os.path.join(batch_dir, 'operation.json'))
            operation_type = metadata.get('operation_type')
            visual_mode = visual_mode if visual_mode in ('seguro', 'completo') else metadata.get('visual_mode', 'seguro')
            dry_run_rows = metadata.get('dry_run', [])
            report_rows = []
            generated_files = []
            reserved_names = set()

            for index, source_doc in enumerate(documents):
                dry_state = dry_run_rows[index] if index < len(dry_run_rows) else build_document_dry_run(source_doc, operation_type, {}, firma_ubicacion)
                if dry_state.get('estado') != 'listo':
                    report_rows.append({
                        'documento_original': source_doc.get('filename'),
                        'documento_generado': '',
                        'operacion': operation_type,
                        'estado': 'omitido',
                        'formato_detectado': dry_state.get('formato', 'desconocido'),
                        'imagenes_detectadas': dry_state.get('imagenes', 0),
                        'advertencias': dry_state.get('advertencia', 'Documento no listo en dry-run.'),
                        'firma_reemplazada': '',
                        'imagen_reemplazada': '',
                        'version_generada': '',
                        'error': '',
                    })
                    continue

                output_info = utils.build_versioned_output_info(
                    source_doc['filename'],
                    batch_dir,
                    operation_type,
                    search_dir=OUTPUT_DIR,
                    status='generado',
                    input_path=source_doc['path'],
                )
                while output_info['nombre_generado'].lower() in reserved_names:
                    version = output_info['version'] + 1
                    base_name = output_info['nombre_base_limpio']
                    output_info.update({
                        'nombre_generado': f'{base_name}_v{version}.docx',
                        'version': version,
                        'version_generada': version,
                        'output_path': os.path.join(batch_dir, f'{base_name}_v{version}.docx'),
                    })
                reserved_names.add(output_info['nombre_generado'].lower())

                try:
                    result, signature_replacement_result = process_layer_document(
                        source_doc,
                        output_info,
                        operation_type,
                        operation_config,
                        metadata.get('visual_template_path') or None,
                        visual_mode,
                        sig_path or None,
                        firma_ubicacion,
                        firma_indice,
                    )
                    generated_files.append(output_info['output_path'])
                    report_rows.append({
                        'documento_original': source_doc.get('filename'),
                        'documento_generado': output_info['nombre_generado'],
                        'operacion': operation_type,
                        'estado': 'exitoso',
                        'formato_detectado': dry_state.get('formato', 'desconocido'),
                        'imagenes_detectadas': dry_state.get('imagenes', 0),
                        'advertencias': dry_state.get('advertencia', ''),
                        'firma_reemplazada': signature_replacement_result.get('media_file') if signature_replacement_result else '',
                        'imagen_reemplazada': signature_replacement_result.get('media_file') if signature_replacement_result else '',
                        'version_generada': output_info['version_generada'],
                        'error': '',
                    })
                except Exception as exc:
                    report_rows.append({
                        'documento_original': source_doc.get('filename'),
                        'documento_generado': '',
                        'operacion': operation_type,
                        'estado': 'error',
                        'formato_detectado': dry_state.get('formato', 'desconocido'),
                        'imagenes_detectadas': dry_state.get('imagenes', 0),
                        'advertencias': dry_state.get('advertencia', ''),
                        'firma_reemplazada': '',
                        'imagen_reemplazada': '',
                        'version_generada': '',
                        'error': str(exc),
                    })

            report_json = os.path.join(batch_dir, 'reporte_lote.json')
            report_csv = os.path.join(batch_dir, 'reporte_lote.csv')
            utils.save_json(report_json, report_rows)
            with open(report_csv, 'w', newline='', encoding='utf-8') as handle:
                fieldnames = ['documento_original', 'documento_generado', 'formato_detectado', 'operacion', 'estado', 'imagenes_detectadas', 'firma_reemplazada', 'advertencias', 'version_generada', 'error']
                writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction='ignore')
                writer.writeheader()
                writer.writerows(report_rows)

            zip_name = 'resultados_lote.zip'
            zip_path = os.path.join(batch_dir, zip_name)
            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
                for generated_path in generated_files:
                    zip_out.write(generated_path, os.path.basename(generated_path))
                zip_out.write(report_json, os.path.basename(report_json))
                zip_out.write(report_csv, os.path.basename(report_csv))

            exitosos = sum(1 for row in report_rows if row['estado'] == 'exitoso')
            errores = sum(1 for row in report_rows if row['estado'] == 'error')
            omitidos = sum(1 for row in report_rows if row['estado'] == 'omitido')
            con_advertencia = sum(1 for row in report_rows if row.get('advertencias'))
            return templates.TemplateResponse(request, 'batch_result.html', {
                'request': request,
                'uid': batch_uid,
                'operation_label': operation_config.get('label', operation_type),
                'total': len(documents),
                'exitosos': exitosos,
                'errores': errores,
                'omitidos': omitidos,
                'con_advertencia': con_advertencia,
                'rows': report_rows,
                'zip_name': zip_name,
                'report_json': 'reporte_lote.json',
                'report_csv': 'reporte_lote.csv',
            })

        source_doc = documents[0]
        output_info = utils.build_versioned_output_info(
            source_doc['filename'],
            backup_dir,
            metadata.get('operation_type'),
            search_dir=OUTPUT_DIR,
            status='generado',
            input_path=source_doc['path'],
        )
        output_path = output_info['output_path']
        shutil.copy(source_doc['path'], os.path.join(backup_dir, 'document.original.docx'))
        shutil.copy(review_path, os.path.join(backup_dir, 'operation.json'))

        operation_type = metadata.get('operation_type')
        visual_mode = visual_mode if visual_mode in ('seguro', 'completo') else metadata.get('visual_mode', 'seguro')
        signature_replacement_result = None
        result = {
            'output_path': output_path,
            'logs': versioning_log(output_info, source_doc['path']),
            'technical_summary': {},
            'signature_updated': 'no',
            'legal_applied': 'no',
            'content_modified': 'no',
        }

        if os.path.abspath(source_doc['path']) == os.path.abspath(output_path):
            output_info = utils.build_versioned_output_info(
                source_doc['filename'],
                backup_dir,
                operation_type,
                search_dir=OUTPUT_DIR,
                status='generado',
                input_path=source_doc['path'],
            )
            output_path = output_info['output_path']
            result['output_path'] = output_path
            result['logs'] = versioning_log(output_info, source_doc['path'])

        if operation_type == 'CAMBIO_DISENO':
            result = utils.apply_layer_operation(
                source_doc['path'],
                output_path,
                operation_type,
                visual_template_path=metadata.get('visual_template_path') or None,
                visual_mode=visual_mode,
            )
            result['logs'] = versioning_log(output_info, source_doc['path']) + result.get('logs', [])

        elif operation_type == 'CAMBIO_FIRMA':
            diagnostics = utils.get_image_diagnostics(source_doc['path'])
            image_index_param = signature_mode_to_image_selector(firma_ubicacion, diagnostics, firma_indice)
            if image_index_param is None:
                raise ValueError('No se detecto una imagen de firma para reemplazar. Use el diagnostico y seleccione el indice manualmente.')
            signature_replacement_result = utils.replace_existing_image_keep_layout(
                source_doc['path'],
                sig_path,
                output_path,
                image_index_or_candidate=image_index_param,
            )
            if not signature_replacement_result['success']:
                raise ValueError(signature_replacement_result['message'])
            result['logs'].extend(signature_replacement_result.get('logs', []))
            result['logs'].append('Firma reemplazada manteniendo el contenedor XML original.')
            result['signature_updated'] = 'si'

        elif operation_type == 'CAMBIO_DISENO_FIRMA':
            intermediate_path = os.path.join(backup_dir, '__intermedio_diseno.docx')
            design_result = utils.apply_layer_operation(
                source_doc['path'],
                intermediate_path,
                'CAMBIO_DISENO',
                visual_template_path=metadata.get('visual_template_path') or None,
                visual_mode=visual_mode,
            )
            diagnostics = utils.get_image_diagnostics(intermediate_path)
            image_index_param = signature_mode_to_image_selector(firma_ubicacion, diagnostics, firma_indice)
            if image_index_param is None:
                raise ValueError('No se detecto una imagen de firma para reemplazar. Use el diagnostico y seleccione el indice manualmente.')
            signature_replacement_result = utils.replace_existing_image_keep_layout(
                intermediate_path,
                sig_path,
                output_path,
                image_index_or_candidate=image_index_param,
            )
            if not signature_replacement_result['success']:
                raise ValueError(signature_replacement_result['message'])
            result['logs'].extend(design_result.get('logs', []))
            result['logs'].extend(signature_replacement_result.get('logs', []))
            result['logs'].append('Cambio de diseno aplicado primero; firma reemplazada despues.')
            result['technical_summary'] = design_result.get('technical_summary', {})
            result['signature_updated'] = 'si'

        else:
            raise ValueError('Operacion no permitida en el MVP.')

        operation_type = metadata.get('operation_type')
        design_applied = 'sí' if operation_config.get('design') else 'no'
        signature_applied = 'sí' if utils.operation_uses_signature(operation_config) else 'no'
        result_summary = {
            'operation_type': operation_type,
            'operation_label': operation_config.get('label', operation_type),
            'documento_original': source_doc['filename'],
            'archivo_generado': output_info['nombre_generado'],
            'version_generada': output_info['version'],
            'diseno_aplicado': design_applied,
            'firma_aplicada': signature_applied,
            'modo_diseno': visual_mode if operation_config.get('design') else 'no aplica',
            'ubicacion_firma': firma_ubicacion if utils.operation_uses_signature(operation_config) else 'no aplica',
            'modo_firma_usado': firma_ubicacion if utils.operation_uses_signature(operation_config) else 'no aplica',
            'imagen_reemplazada': (
                signature_replacement_result.get('media_file') if signature_replacement_result else 'no aplica'
            ),
            'advertencias': warnings,
        }
        utils.save_json(os.path.join(backup_dir, 'operation_result.json'), {
            'operation_type': metadata.get('operation_type'),
            'document': source_doc['filename'],
            'output_path': output_path,
            'logs': result.get('logs', []),
            'resumen_tecnico': result.get('technical_summary', {}),
            'firma_actualizada': result.get('signature_updated', 'no'),
            'bloque_legal_aplicado': result.get('legal_applied', 'no'),
            'campos_contenido_modificados': result.get('content_modified', 'no'),
            'firma': {
                'imagen_cargada': bool(sig_path),
                'nombre_autoridad': authority_name,
                'cargo_autoridad': authority_title,
                'acuerdo_delegacion': delegation_text,
                'tamano': firma_tamano,
                'ubicacion': firma_ubicacion,
                'placeholder': firma_placeholder,
            },
            'resumen_resultado': result_summary,
            'checklist_validacion_manual': manual_validation_checklist(operation_type),
            'trazabilidad': output_info,
        })

        return templates.TemplateResponse(request, 'operation_result.html', {
            'request': request,
            'uid': uid,
            'operation_label': operation_config.get('label', metadata.get('operation_type')),
            'result_summary': result_summary,
            'checklist': manual_validation_checklist(operation_type),
            'warnings': warnings,
            'download': output_info,
            'logs': result.get('logs', []),
        })
    except ValueError as e:
        return render_operation_response(
            request,
            uid,
            metadata,
            warnings=[str(e)],
            status_code=400,
            form_values=form_values,
        )
    except Exception as e:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': [f'Error al aplicar operacion: {str(e)}'],
        }, status_code=500)


@app.post('/apply')
async def apply(request: Request, uid: str = Form(...), signature: UploadFile = File(None), signature_action: str = Form('no')):
    outdir = os.path.join(UPLOAD_DIR, uid)
    if not os.path.isdir(outdir):
        return RedirectResponse('/', status_code=302)

    review_path = os.path.join(outdir, 'review.json')
    if not os.path.exists(review_path):
        return RedirectResponse('/', status_code=302)

    try:
        metadata = utils.load_json(review_path)
        new_path = os.path.join(outdir, 'new.docx')
        form = await request.form()
        context = {}
        mapping_count = int(form.get('mapping_count', 0))
        current_mappings = []

        # Procesar mapeos
        for index in range(mapping_count):
            old_name = form.get(f'old_name_{index}', '').strip()
            new_name = form.get(f'new_name_{index}', '').strip()
            value = form.get(f'old_value_{index}', '').strip()
            original_mapping = metadata.get('mappings', [])[index] if index < len(metadata.get('mappings', [])) else {}
            current_mapping = {
                **original_mapping,
                'old_name': old_name,
                'old_value': value,
                'new_name': new_name,
            }
            current_mappings.append(current_mapping)
            if new_name:
                context[new_name] = value

        pending_count = int(form.get('pending_count', 0))
        manual_values = {}
        for index in range(pending_count):
            pending_name = form.get(f'pending_name_{index}', '').strip()
            pending_value = form.get(f'pending_value_{index}', '').strip()
            if pending_name:
                manual_values[pending_name] = pending_value
                if pending_value or pending_name not in context:
                    context[pending_name] = pending_value

        missing_context_fields = [
            field for field in metadata.get('new_fields', [])
            if field != 'signature' and not context.get(field, '').strip()
        ]
        continue_with_empty = form.get('continue_with_empty') == 'yes'
        if missing_context_fields and not continue_with_empty:
            warnings = metadata.get('warnings', []) + [{
                    'level': 'advertencia',
                    'message': 'Hay campos requeridos vacios: ' + ', '.join(missing_context_fields),
            }]
            return render_mapping_response(
                request,
                uid,
                metadata,
                warnings=warnings,
                mappings=current_mappings,
                pending_new_fields=metadata.get('pending_new_fields', missing_context_fields),
                manual_values=manual_values,
                status_code=400,
            )

        if missing_context_fields and continue_with_empty:
            for field in missing_context_fields:
                context[field] = '{{' + field + '}}'

        sig_path = None
        if signature is not None and signature.filename:
            sig_dir = os.path.join(outdir, 'assets')
            os.makedirs(sig_dir, exist_ok=True)
            sig_path = os.path.join(sig_dir, signature.filename)
            with open(sig_path, 'wb') as f:
                f.write(await signature.read())
        elif metadata.get('signature_data', {}).get('path'):
            sig_path = metadata['signature_data']['path']

        # Preparar documento
        doc = DocxTemplate(new_path)
        if signature_action == 'yes' and sig_path:
            try:
                size = metadata.get('signature_data', {}).get('size', 'mediano')
                width = {'pequeño': 30, 'mediano': 40, 'grande': 55}.get(size, 40)
                context['signature'] = InlineImage(doc, sig_path, width=Mm(width))
            except Exception as e:
                print(f"Advertencia: No se pudo insertar firma personalizada: {e}")
        elif signature_action == 'no':
            old_images = metadata.get('old_images', [])
            if old_images:
                first_image = old_images[0]
                if os.path.exists(first_image['path']):
                    try:
                        context['signature'] = InlineImage(doc, first_image['path'], width=Mm(40))
                    except Exception as e:
                        print(f"Advertencia: No se pudo insertar firma existente: {e}")

        # Crear respaldos
        backup_dir = os.path.join(OUTPUT_DIR, uid)
        os.makedirs(backup_dir, exist_ok=True)
        shutil.copy(new_path, os.path.join(backup_dir, 'new.original.docx'))
        shutil.copy(os.path.join(outdir, 'old.docx'), os.path.join(backup_dir, 'old.original.docx'))
        shutil.copy(review_path, os.path.join(backup_dir, 'review.json'))

        # Renderizar documento
        output_info = utils.build_versioned_output_info(
            metadata.get('original_filename') or metadata.get('output_info', {}).get('nombre_original') or 'documento.docx',
            backup_dir,
            'CAMBIO_COMPLETO_MOLDE',
            search_dir=OUTPUT_DIR,
            status='generado',
        )
        output_path = output_info['output_path']
        doc.render(context)
        doc.save(output_path)
        utils.save_json(os.path.join(backup_dir, 'generation_result.json'), {
            'operation_type': 'CAMBIO_COMPLETO_MOLDE',
            'output_path': output_path,
            'trazabilidad': output_info,
        })

        return templates.TemplateResponse(request, 'operation_result.html', {
            'request': request,
            'uid': uid,
            'operation_label': 'Cambio completo de molde',
            'download': output_info,
            'logs': ['Documento final generado correctamente.'],
        })

    except Exception as e:
        return templates.TemplateResponse(request, 'index.html', {
            'request': request,
            **visible_operations_context(),
            'errors': [f'Error al generar documento: {str(e)}'],
        }, status_code=500)
