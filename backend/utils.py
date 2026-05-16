import json
import os
import re
import shutil
import zipfile
import tempfile
from copy import deepcopy
from datetime import datetime
from difflib import SequenceMatcher
from io import BytesIO
from uuid import uuid4
try:
    from PIL import Image
except ImportError:
    Image = None

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph
from docx.opc.constants import RELATIONSHIP_TYPE as RT


PLACEHOLDER_RE = re.compile(r"\{\{([^}]+)\}\}")
LABEL_VALUE_RE = re.compile(r"^(?P<label>[\w\s\-\_\.\u00C0-\u017F]+?)\s*[:\-]\s*(?P<value>.+)$")
IMAGE_REL_RE = re.compile(r'(?:r:embed|r:link)="([^"]+)"')
IMAGE_EXTENT_RE = re.compile(r'<wp:extent[^>]*cx="(?P<cx>\d+)"[^>]*cy="(?P<cy>\d+)"')
INVALID_WINDOWS_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
VERSION_SUFFIX_RE = re.compile(r'^(?P<base>.+)_v(?P<version>\d+)$', re.IGNORECASE)
RESERVED_WINDOWS_NAMES = {
    'CON', 'PRN', 'AUX', 'NUL',
    'COM1', 'COM2', 'COM3', 'COM4', 'COM5', 'COM6', 'COM7', 'COM8', 'COM9',
    'LPT1', 'LPT2', 'LPT3', 'LPT4', 'LPT5', 'LPT6', 'LPT7', 'LPT8', 'LPT9',
}
SIGNATURE_WORDS = (
    'firma',
    'signature',
    'firmante',
    'autorizado',
    'autoridad',
    'director',
    'directora',
    'jefe',
    'delegado',
    'delegada',
    'acuerdo',
    'suscrito',
)
SIGNATURE_PLACEHOLDERS = (
    'FIRMA_AUTORIDAD',
    'NOMBRE_AUTORIDAD',
    'CARGO_AUTORIDAD',
    'ACUERDO_DELEGACION',
)
LEGAL_PLACEHOLDER = 'BLOQUE_LEGAL_DOCUMENTO_ELECTRONICO'
SIGNATURE_REPLACEMENT_MODES = {
    'automatico_reemplazar_firma_detectada',
    'reemplazar_ultima_imagen_del_cuerpo',
    'reemplazar_ultima_imagen_del_body',
    'reemplazar_imagen_por_indice',
}

OPERATION_TYPES = {
    'CAMBIO_DISENO': {
        'label': 'Cambio de diseño',
        'design': True,
        'signature_updated': False,
        'signature_inserted': False,
        'delegation': False,
        'legal': False,
        'content': False,
    },
    'CAMBIO_FIRMA': {
        'label': 'Cambio de firma',
        'design': False,
        'signature_updated': True,
        'signature_inserted': False,
        'delegation': False,
        'legal': False,
        'content': False,
    },
    'CAMBIO_DISENO_FIRMA': {
        'label': 'Cambio de diseño + firma',
        'design': True,
        'signature_updated': True,
        'signature_inserted': False,
        'delegation': False,
        'legal': False,
        'content': False,
    },
    'SOLO_CAMBIO_DISENO': {
        'label': 'Solo cambio de diseno visual institucional',
        'design': True,
        'signature_updated': False,
        'signature_inserted': False,
        'delegation': False,
        'legal': False,
        'content': False,
    },
    'SOLO_CAMBIO_FIRMA': {
        'label': 'Solo cambio de firma',
        'design': False,
        'signature_updated': True,
        'signature_inserted': False,
        'delegation': True,
        'legal': False,
        'content': False,
    },
    'SOLO_INSERTAR_FIRMA': {
        'label': 'Solo insertar firma',
        'design': False,
        'signature_updated': False,
        'signature_inserted': True,
        'delegation': True,
        'legal': False,
        'content': False,
    },
    'SOLO_ACTUALIZAR_DELEGACION': {
        'label': 'Solo actualizar acuerdo/delegacion',
        'design': False,
        'signature_updated': False,
        'signature_inserted': False,
        'delegation': True,
        'legal': False,
        'content': False,
    },
    'SOLO_BLOQUE_LEGAL': {
        'label': 'Solo bloque legal',
        'design': False,
        'signature_updated': False,
        'signature_inserted': False,
        'delegation': False,
        'legal': True,
        'content': False,
    },
    'DISENO_FIRMA': {
        'label': 'Diseno + firma',
        'design': True,
        'signature_updated': True,
        'signature_inserted': False,
        'delegation': True,
        'legal': False,
        'content': False,
    },
    'DISENO_FIRMA_BLOQUE_LEGAL': {
        'label': 'Diseno + firma + bloque legal',
        'design': True,
        'signature_updated': True,
        'signature_inserted': False,
        'delegation': True,
        'legal': True,
        'content': False,
    },
    'CAMBIO_COMPLETO_MOLDE': {
        'label': 'Cambio completo de molde',
        'design': True,
        'signature_updated': True,
        'signature_inserted': True,
        'delegation': True,
        'legal': True,
        'content': True,
    },
}

VISIBLE_OPERATION_TYPES = {
    key: OPERATION_TYPES[key]
    for key in ('CAMBIO_DISENO', 'CAMBIO_FIRMA', 'CAMBIO_DISENO_FIRMA')
}


def normalize_name(name):
    if not name:
        return ''
    return re.sub(r'[^a-z0-9]', '', name.lower())


def extract_placeholders_from_text(text):
    return [match.group(1).strip() for match in PLACEHOLDER_RE.finditer(text or '')]


def merge_field(fields, name, value, source):
    if not name:
        return
    key = normalize_name(name)
    if not key:
        return
    if key not in fields:
        fields[key] = {
            'name': name.strip(),
            'value': value.strip() if value else '',
            'sources': [source],
        }
        return

    entry = fields[key]
    if value and not entry['value']:
        entry['value'] = value.strip()
    if source not in entry['sources']:
        entry['sources'].append(source)


def extract_text_fields(fields, text, source):
    text = (text or '').strip()
    if not text:
        return

    for placeholder in extract_placeholders_from_text(text):
        merge_field(fields, placeholder, '', source)

    label_match = LABEL_VALUE_RE.match(text)
    if label_match:
        merge_field(fields, label_match.group('label'), label_match.group('value'), source)


def extract_fields_from_paragraphs(fields, paragraphs, source):
    for paragraph in paragraphs:
        extract_text_fields(fields, paragraph.text, source)


def extract_fields_from_tables(fields, tables, source):
    for table_index, table in enumerate(tables, start=1):
        for row in table.rows:
            cell_texts = [cell.text.strip() for cell in row.cells]

            if len(cell_texts) >= 2 and cell_texts[0] and cell_texts[1]:
                merge_field(fields, cell_texts[0], cell_texts[1], f'{source} tabla {table_index}')

            for cell_index, text in enumerate(cell_texts, start=1):
                extract_text_fields(fields, text, f'{source} tabla {table_index} celda {cell_index}')


def extract_fields_from_docx(path):
    """Extrae campos de parrafos, tablas, encabezados y pies de pagina."""
    document = Document(path)
    fields = {}

    extract_fields_from_paragraphs(fields, document.paragraphs, 'cuerpo')
    extract_fields_from_tables(fields, document.tables, 'cuerpo')

    for section_index, section in enumerate(document.sections, start=1):
        try:
            source = f'encabezado seccion {section_index}'
            extract_fields_from_paragraphs(fields, section.header.paragraphs, source)
            extract_fields_from_tables(fields, section.header.tables, source)
        except Exception:
            pass

        try:
            source = f'pie de pagina seccion {section_index}'
            extract_fields_from_paragraphs(fields, section.footer.paragraphs, source)
            extract_fields_from_tables(fields, section.footer.tables, source)
        except Exception:
            pass

    return list(fields.values())


def extract_template_fields_from_paragraphs(fields, paragraphs):
    for paragraph in paragraphs:
        for placeholder in extract_placeholders_from_text(paragraph.text):
            fields.add(placeholder.strip())


def extract_template_fields_from_tables(fields, tables):
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                for placeholder in extract_placeholders_from_text(cell.text):
                    fields.add(placeholder.strip())


def extract_template_fields(path):
    """Extrae nombres de variables del molde nuevo de todas las secciones."""
    document = Document(path)
    fields = set()

    extract_template_fields_from_paragraphs(fields, document.paragraphs)
    extract_template_fields_from_tables(fields, document.tables)

    for section in document.sections:
        try:
            extract_template_fields_from_paragraphs(fields, section.header.paragraphs)
            extract_template_fields_from_tables(fields, section.header.tables)
        except Exception:
            pass

        try:
            extract_template_fields_from_paragraphs(fields, section.footer.paragraphs)
            extract_template_fields_from_tables(fields, section.footer.tables)
        except Exception:
            pass

    return sorted(fields)


def image_rel_ids(element):
    return IMAGE_REL_RE.findall(element.xml)


def image_extent_dimensions(element):
    match = IMAGE_EXTENT_RE.search(element.xml)
    if not match:
        return None, None
    return round(int(match.group('cx')) / 36000, 2), round(int(match.group('cy')) / 36000, 2)


def is_signature_image(filename, location, nearby_text=''):
    hint_text = f'{filename} {location} {nearby_text}'.lower()
    return any(word in hint_text for word in SIGNATURE_WORDS)


def save_image(image_part, outdir):
    filename = os.path.basename(image_part.partname)
    saved_path = os.path.join(outdir, filename)
    if not os.path.exists(saved_path):
        with open(saved_path, 'wb') as image_file:
            image_file.write(image_part.blob)
    return filename, saved_path


def append_image(images, seen, rel, outdir, location, nearby_text=''):
    image_part = rel.target_part
    identity = str(image_part.partname)
    if (identity, location) in seen:
        return
    seen.add((identity, location))

    filename, saved_path = save_image(image_part, outdir)
    signature_hint = is_signature_image(filename, location, nearby_text)
    images.append({
        'filename': filename,
        'path': saved_path,
        'hint': 'firma' if signature_hint else 'imagen',
        'signature': signature_hint,
        'location': location,
        'nearby_text': nearby_text.strip(),
    })


def collect_images_from_paragraphs(images, seen, part, paragraphs, outdir, source):
    for paragraph_index, paragraph in enumerate(paragraphs, start=1):
        rel_ids = image_rel_ids(paragraph._element)
        if not rel_ids:
            continue
        location = f'{source}, parrafo {paragraph_index}'
        for rel_id in rel_ids:
            rel = part.rels.get(rel_id)
            if rel and rel.reltype == RT.IMAGE:
                append_image(images, seen, rel, outdir, location, paragraph.text)


def collect_images_from_tables(images, seen, part, tables, outdir, source):
    for table_index, table in enumerate(tables, start=1):
        for row_index, row in enumerate(table.rows, start=1):
            for cell_index, cell in enumerate(row.cells, start=1):
                location = f'{source}, tabla {table_index}, fila {row_index}, celda {cell_index}'
                collect_images_from_paragraphs(images, seen, part, cell.paragraphs, outdir, location)


def collect_unlocated_part_images(images, seen, part, outdir, source):
    for rel in part.rels.values():
        if rel.reltype == RT.IMAGE:
            identity = str(rel.target_part.partname)
            if any(item[0] == identity for item in seen):
                continue
            append_image(images, seen, rel, outdir, f'{source}, ubicacion no determinada')


def collect_images_from_part(images, seen, part, paragraphs, tables, outdir, source):
    collect_images_from_paragraphs(images, seen, part, paragraphs, outdir, source)
    collect_images_from_tables(images, seen, part, tables, outdir, source)
    collect_unlocated_part_images(images, seen, part, outdir, source)


def extract_images_from_docx(path, outdir):
    """Extrae imagenes del documento con informacion de ubicacion aproximada."""
    os.makedirs(outdir, exist_ok=True)
    document = Document(path)
    images = []
    seen = set()

    collect_images_from_part(
        images,
        seen,
        document.part,
        document.paragraphs,
        document.tables,
        outdir,
        'cuerpo',
    )

    for section_index, section in enumerate(document.sections, start=1):
        try:
            collect_images_from_part(
                images,
                seen,
                section.header.part,
                section.header.paragraphs,
                section.header.tables,
                outdir,
                f'encabezado seccion {section_index}',
            )
        except Exception:
            pass

        try:
            collect_images_from_part(
                images,
                seen,
                section.footer.part,
                section.footer.paragraphs,
                section.footer.tables,
                outdir,
                f'pie de pagina seccion {section_index}',
            )
        except Exception:
            pass

    return images


def suggest_mapping(old_fields, new_field_names):
    """Sugiere mapeos entre campos del molde viejo y nuevo."""
    mappings = []
    for field in old_fields:
        old_name = field.get('name', '')
        old_value = field.get('value', '')
        normalized_old = normalize_name(old_name)
        best_match = ''
        best_score = 0.0

        for candidate in new_field_names:
            score = SequenceMatcher(None, normalized_old, normalize_name(candidate)).ratio()
            if score > best_score:
                best_score = score
                best_match = candidate
                if score == 1.0:
                    break

        status = 'coincidente' if best_score > 0.9 else 'requiere revision'
        suggested = best_match if best_score > 0.8 else ''

        mappings.append({
            'old_name': old_name,
            'old_value': old_value,
            'new_name': suggested,
            'status': status,
            'confidence': round(best_score, 2),
            'sources': field.get('sources', []),
        })

    return mappings


def validate_mapping(mappings, new_fields):
    """Valida el mapeo y genera advertencias."""
    warnings = []
    mapped_new = {mapping['new_name'] for mapping in mappings if mapping['new_name']}
    unmatched_old_fields = [mapping for mapping in mappings if not mapping['new_name']]
    pending_new_fields = sorted(set(new_fields) - mapped_new)

    if unmatched_old_fields:
        warnings.append({
            'level': 'advertencia',
            'message': f"{len(unmatched_old_fields)} campos del molde viejo no tienen coincidencia sugerida.",
        })

    if pending_new_fields:
        warnings.append({
            'level': 'advertencia',
            'message': f"Campos pendientes en molde nuevo: {', '.join(pending_new_fields)}",
        })

    uncertain = [m for m in mappings if m['status'] == 'requiere revision' and m['new_name']]
    if uncertain:
        warnings.append({
            'level': 'info',
            'message': f"{len(uncertain)} mapeos requieren revision manual.",
        })

    return {
        'warnings': warnings,
        'unmatched_old_fields': unmatched_old_fields,
        'pending_new_fields': pending_new_fields,
    }


def save_json(path, payload):
    with open(path, 'w', encoding='utf-8') as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)


def load_json(path):
    with open(path, 'r', encoding='utf-8') as handle:
        return json.load(handle)


def sanitize_windows_filename(filename):
    name = INVALID_WINDOWS_FILENAME_RE.sub('_', filename or '')
    name = re.sub(r'\s+', ' ', name).strip().strip('.')
    if not name:
        name = 'documento'
    stem, extension = os.path.splitext(name)
    if stem.upper() in RESERVED_WINDOWS_NAMES:
        stem = f'{stem}_archivo'
    return f'{stem}{extension}'


def strip_version_suffix(filename):
    safe_name = sanitize_windows_filename(filename)
    stem, extension = os.path.splitext(safe_name)
    if extension.lower() != '.docx':
        extension = '.docx'
    match = VERSION_SUFFIX_RE.match(stem)
    if match:
        stem = match.group('base')
    return f'{stem}{extension}'


def split_versioned_docx_name(filename):
    stripped = strip_version_suffix(filename)
    stem, extension = os.path.splitext(stripped)
    if extension.lower() != '.docx':
        extension = '.docx'
    return stem, extension


def iter_existing_filenames(search_dir):
    if not search_dir or not os.path.isdir(search_dir):
        return
    for root, _, files in os.walk(search_dir):
        for filename in files:
            yield filename


def version_from_filename(filename):
    stem, _ = os.path.splitext(sanitize_windows_filename(filename))
    match = VERSION_SUFFIX_RE.match(stem)
    return int(match.group('version')) if match else 0


def get_existing_versions_for_base(base_name, extension, search_dir):
    versions = []
    for filename in iter_existing_filenames(search_dir):
        stem, current_extension = os.path.splitext(sanitize_windows_filename(filename))
        if current_extension.lower() != extension.lower():
            continue
        match = VERSION_SUFFIX_RE.match(stem)
        if match and match.group('base').lower() == base_name.lower():
            versions.append(int(match.group('version')))
    return sorted(set(versions))


def get_next_versioned_output_path(original_filename, output_dir, input_path=None, search_dir=None):
    os.makedirs(output_dir, exist_ok=True)
    base_name, extension = split_versioned_docx_name(original_filename)
    version_search_dir = search_dir or output_dir
    versions_found = get_existing_versions_for_base(base_name, extension, version_search_dir)
    max_version = max(versions_found) if versions_found else 0

    if version_search_dir != output_dir:
        versions_found = sorted(set(versions_found + get_existing_versions_for_base(base_name, extension, output_dir)))
        max_version = max(versions_found) if versions_found else 0

    if input_path:
        input_name = os.path.basename(input_path)
        input_base, _ = split_versioned_docx_name(input_name)
        if input_base.lower() == base_name.lower():
            input_version = version_from_filename(input_name)
            if input_version:
                versions_found = sorted(set(versions_found + [input_version]))
            max_version = max(max_version, input_version)

    version = max_version + 1
    while True:
        generated_name = f'{base_name}_v{version}{extension}'
        output_path = os.path.abspath(os.path.join(output_dir, generated_name))
        if input_path and os.path.abspath(input_path) == output_path:
            version += 1
            continue
        if not os.path.exists(output_path):
            return output_path, generated_name, version, base_name, versions_found
        version += 1


def build_versioned_output_info(original_filename, target_dir, operation_type, search_dir=None, status='estimado', input_path=None):
    output_path, generated_name, version, base_name, versions_found = get_next_versioned_output_path(
        original_filename,
        target_dir,
        input_path=input_path,
        search_dir=search_dir or target_dir,
    )
    return {
        'nombre_original': sanitize_windows_filename(original_filename),
        'nombre_generado': generated_name,
        'nombre_base_limpio': base_name,
        'nombre_base_detectado': base_name,
        'versiones_encontradas': versions_found,
        'version_detectada': version_from_filename(original_filename),
        'version': version,
        'version_generada': version,
        'tipo_operacion': operation_type,
        'fecha_hora_generacion': datetime.now().isoformat(timespec='seconds'),
        'estado': status,
        'output_path': output_path,
    }


def get_operation_config(operation_type):
    return OPERATION_TYPES.get(operation_type, OPERATION_TYPES['CAMBIO_DISENO'])


def operation_uses_signature(config):
    return bool(
        config.get('signature_updated')
        or config.get('signature_inserted')
    )


def build_signature_data(
    filename='',
    path='',
    authority_name='',
    authority_title='',
    delegation_text='',
    size='mediano',
    location='automatico_reemplazar_firma_detectada',
    placeholder='{{FIRMA_AUTORIDAD}}',
):
    size = size if size in ('pequeño', 'mediano', 'grande') else 'mediano'
    location_options = SIGNATURE_REPLACEMENT_MODES
    if location == 'reemplazar_ultima_imagen_del_cuerpo':
        location = 'reemplazar_ultima_imagen_del_body'
    if location not in location_options:
        location = 'automatico_reemplazar_firma_detectada'
    return {
        'filename': filename or '',
        'path': path or '',
        'uploaded': bool(path),
        'authority_name': authority_name or '',
        'authority_title': authority_title or '',
        'delegation_text': delegation_text or '',
        'size': size,
        'location': location,
        'placeholder': placeholder or '{{FIRMA_AUTORIDAD}}',
        'authority_complete': bool(authority_name and authority_title and delegation_text),
    }


def build_operation_summary(operation_type, document_count, warnings=None):
    config = get_operation_config(operation_type)
    modified_layers = []
    untouched_layers = []

    layer_labels = {
        'design': 'Diseno visual institucional: logo, encabezado, pie, margenes y marca visual',
        'signature_updated': 'Firma existente',
        'signature_inserted': 'Bloque de firma de autoridad',
        'delegation': 'Nombre, cargo y acuerdo/delegacion',
        'legal': 'Bloque legal de documento electronico',
        'content': 'Campos de contenido del molde',
    }

    for key, label in layer_labels.items():
        if config[key]:
            modified_layers.append(label)
        else:
            untouched_layers.append(label)

    protected_layers = [
        'Texto tecnico o administrativo existente',
        'Variables y placeholders no relacionados con la operacion',
        'Tablas existentes',
        'QR existentes',
    ]
    if not config['design']:
        protected_layers.append('Diseno visual actual')
    if not config['signature_updated'] and not config['signature_inserted']:
        protected_layers.append('Firma actual')
    if not config['legal']:
        protected_layers.append('Bloque legal existente')

    return {
        'document_count': document_count,
        'operation_type': operation_type,
        'operation_label': config['label'],
        'design_applied': config['design'],
        'signature_updated': config['signature_updated'],
        'signature_inserted': config['signature_inserted'],
        'delegation_updated': config['delegation'],
        'legal_applied': config['legal'],
        'content_modified': config['content'],
        'modified_layers': modified_layers,
        'untouched_layers': untouched_layers,
        'protected_layers': protected_layers,
        'warnings': warnings or [],
    }


def clear_part_content(part):
    element = part._element
    for child in list(element):
        element.remove(child)


def copy_part_content(source_part, target_part):
    rel_map = {}
    for rel_id, rel in source_part.part.rels.items():
        if rel.reltype == RT.IMAGE:
            rel_map[rel_id] = target_part.part.relate_to(rel.target_part, rel.reltype)

    clear_part_content(target_part)
    for child in source_part._element:
        copied_child = deepcopy(child)
        for element in copied_child.iter():
            for attr_name in (qn('r:embed'), qn('r:link'), qn('r:id')):
                rel_id = element.get(attr_name)
                if rel_id in rel_map:
                    element.set(attr_name, rel_map[rel_id])
        target_part._element.append(copied_child)


def copy_section_page_setup(source_section, target_section):
    target_section.page_width = source_section.page_width
    target_section.page_height = source_section.page_height
    target_section.orientation = source_section.orientation
    target_section.start_type = source_section.start_type
    target_section.different_first_page_header_footer = source_section.different_first_page_header_footer
    target_section.top_margin = source_section.top_margin
    target_section.bottom_margin = source_section.bottom_margin
    target_section.left_margin = source_section.left_margin
    target_section.right_margin = source_section.right_margin
    target_section.gutter = source_section.gutter
    target_section.header_distance = source_section.header_distance
    target_section.footer_distance = source_section.footer_distance


def replace_section_headers_and_footers(source_section, target_section):
    header_footer_pairs = (
        ('header', 'header'),
        ('first_page_header', 'first_page_header'),
        ('even_page_header', 'even_page_header'),
        ('footer', 'footer'),
        ('first_page_footer', 'first_page_footer'),
        ('even_page_footer', 'even_page_footer'),
    )

    for source_name, target_name in header_footer_pairs:
        source_part = getattr(source_section, source_name)
        target_part = getattr(target_section, target_name)
        target_part.is_linked_to_previous = False
        copy_part_content(source_part, target_part)


def length_to_cm(value):
    if value is None:
        return None
    return round(value.cm, 2)


def orientation_label(value):
    return getattr(value, 'name', str(value)).lower()


def classify_page_format(width_cm, height_cm):
    if width_cm is None or height_cm is None:
        return 'Desconocido'
    short_side = min(width_cm, height_cm)
    long_side = max(width_cm, height_cm)
    if abs(short_side - 21.59) <= 0.8 and abs(long_side - 27.94) <= 0.8:
        return 'Carta'
    if abs(short_side - 21.59) <= 0.8 and abs(long_side - 35.56) <= 1.0:
        return 'Oficio'
    return 'Desconocido'


def section_setup_summary(section):
    page_width = length_to_cm(section.page_width)
    page_height = length_to_cm(section.page_height)
    left_margin = length_to_cm(section.left_margin) or 0
    right_margin = length_to_cm(section.right_margin) or 0
    return {
        'page_width_cm': page_width,
        'page_height_cm': page_height,
        'page_format': classify_page_format(page_width, page_height),
        'orientation': orientation_label(section.orientation),
        'top_margin_cm': length_to_cm(section.top_margin),
        'bottom_margin_cm': length_to_cm(section.bottom_margin),
        'left_margin_cm': length_to_cm(section.left_margin),
        'right_margin_cm': length_to_cm(section.right_margin),
        'header_distance_cm': length_to_cm(section.header_distance),
        'footer_distance_cm': length_to_cm(section.footer_distance),
        'usable_width_cm': round(page_width - left_margin - right_margin, 2) if page_width is not None else None,
    }


def build_visual_setup_report(document_path, visual_template_path):
    document = Document(document_path)
    visual = Document(visual_template_path)
    document_setup = section_setup_summary(document.sections[0])
    visual_setup = section_setup_summary(visual.sections[0])
    compared_keys = (
        'page_width_cm',
        'page_height_cm',
        'orientation',
        'top_margin_cm',
        'bottom_margin_cm',
        'left_margin_cm',
        'right_margin_cm',
        'header_distance_cm',
        'footer_distance_cm',
        'usable_width_cm',
    )
    differences = [
        key for key in compared_keys
        if document_setup.get(key) != visual_setup.get(key)
    ]
    return {
        'document': document_setup,
        'visual_template': visual_setup,
        'differences': differences,
        'has_differences': bool(differences),
        'page_size_differs': any(key in differences for key in ('page_width_cm', 'page_height_cm')),
        'orientation_differs': 'orientation' in differences,
    }


def detect_document_page_format(document_path):
    document = Document(document_path)
    return section_setup_summary(document.sections[0]).get('page_format', 'Desconocido')


def build_applied_visual_summary(document, visual_template, mode):
    source_section = visual_template.sections[0] if mode == 'completo' else document.sections[0]
    summary = section_setup_summary(source_section)
    summary.update({
        'mode': mode,
        'margins_applied': {
            'top_cm': summary['top_margin_cm'],
            'bottom_cm': summary['bottom_margin_cm'],
            'left_cm': summary['left_margin_cm'],
            'right_cm': summary['right_margin_cm'],
        },
        'page_size_applied': {
            'width_cm': summary['page_width_cm'],
            'height_cm': summary['page_height_cm'],
        },
        'orientation_applied': summary['orientation'],
        'header_copied': 'si',
        'footer_copied': 'si',
        'body_modified': 'no',
    })
    return summary


def apply_visual_layer(document_path, visual_template_path, output_path, mode='completo'):
    """Copia encabezados y pies del diseno base sin tocar el cuerpo."""
    if os.path.abspath(document_path) != os.path.abspath(output_path):
        shutil.copy(document_path, output_path)
    document = Document(output_path)
    visual = Document(visual_template_path)

    visual_sections = list(visual.sections)
    last_visual_index = len(visual_sections) - 1
    for index, section in enumerate(document.sections):
        visual_section = visual_sections[min(index, last_visual_index)]
        if mode == 'completo':
            copy_section_page_setup(visual_section, section)
        replace_section_headers_and_footers(visual_section, section)

    technical_summary = build_applied_visual_summary(document, visual, mode)
    document.save(output_path)
    return technical_summary


def replace_text_in_paragraph(paragraph, replacements):
    original = paragraph.text
    updated = original
    for placeholder, value in replacements.items():
        updated = updated.replace('{{' + placeholder + '}}', value)
    if updated == original:
        return False

    for run in paragraph.runs:
        run.text = ''
    if paragraph.runs:
        paragraph.runs[0].text = updated
    else:
        paragraph.add_run(updated)
    return True


def replace_text_placeholders(document, replacements):
    changed = False
    for paragraph in document.paragraphs:
        changed = replace_text_in_paragraph(paragraph, replacements) or changed
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    changed = replace_text_in_paragraph(paragraph, replacements) or changed
    for section in document.sections:
        for part in (section.header, section.footer):
            for paragraph in part.paragraphs:
                changed = replace_text_in_paragraph(paragraph, replacements) or changed
            for table in part.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            changed = replace_text_in_paragraph(paragraph, replacements) or changed
    return changed


def signature_width(size):
    widths = {
        'pequeño': Cm(3.0),
        'mediano': Cm(4.5),
        'grande': Cm(6.0),
    }
    return widths.get(size, widths['mediano'])


def add_authority_lines(paragraph, authority_name='', authority_title='', delegation_text=''):
    if not any((authority_name, authority_title, delegation_text)):
        return
    for value in (authority_name, authority_title, delegation_text):
        if value:
            paragraph.add_run().add_break()
            paragraph.add_run(value)


def append_signature_to_paragraph(paragraph, signature_path, authority_name='', authority_title='', delegation_text='', size='mediano'):
    run = paragraph.add_run()
    run.add_picture(signature_path, width=signature_width(size))
    add_authority_lines(paragraph, authority_name, authority_title, delegation_text)


def insert_paragraph_after(paragraph, text=''):
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    inserted = Paragraph(new_p, paragraph._parent)
    if text:
        inserted.add_run(text)
    return inserted


def insert_signature_after_paragraph(paragraph, signature_path, authority_name='', authority_title='', delegation_text='', size='mediano'):
    new_paragraph = insert_paragraph_after(paragraph)
    for run in new_paragraph.runs:
        run.text = ''
    append_signature_to_paragraph(new_paragraph, signature_path, authority_name, authority_title, delegation_text, size)
    return True


def normalize_placeholder(placeholder):
    value = (placeholder or '{{FIRMA_AUTORIDAD}}').strip()
    if value.startswith('{{') and value.endswith('}}'):
        return value
    return '{{' + value.strip('{} ') + '}}'


def insert_signature_at_placeholder(
    document,
    signature_path,
    authority_name='',
    authority_title='',
    delegation_text='',
    size='mediano',
    placeholder='{{FIRMA_AUTORIDAD}}',
):
    placeholder = normalize_placeholder(placeholder)
    for paragraph in document.paragraphs:
        if placeholder in paragraph.text:
            for run in paragraph.runs:
                run.text = ''
            append_signature_to_paragraph(paragraph, signature_path, authority_name, authority_title, delegation_text, size)
            return True
    return False


def replace_signature_image_in_paragraphs(
    part,
    paragraphs,
    signature_path,
    authority_name='',
    authority_title='',
    delegation_text='',
    size='mediano',
):
    with open(signature_path, 'rb') as handle:
        signature_blob = handle.read()

    for index, paragraph in enumerate(paragraphs):
        rel_ids = image_rel_ids(paragraph._element)
        if not rel_ids:
            continue
        nearby_parts = [paragraph.text]
        if index > 0:
            nearby_parts.append(paragraphs[index - 1].text)
        if index + 1 < len(paragraphs):
            nearby_parts.append(paragraphs[index + 1].text)
        nearby_text = ' '.join(nearby_parts)
        for rel_id in rel_ids:
            rel = part.rels.get(rel_id)
            if rel and rel.reltype == RT.IMAGE and is_signature_image(rel.target_part.partname, '', nearby_text):
                rel.target_part._blob = signature_blob
                add_authority_lines(paragraph, authority_name, authority_title, delegation_text)
                return True
    return False


def replace_signature_image_in_tables(part, tables, signature_path, authority_name='', authority_title='', delegation_text='', size='mediano'):
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                if replace_signature_image_in_paragraphs(
                    part,
                    cell.paragraphs,
                    signature_path,
                    authority_name,
                    authority_title,
                    delegation_text,
                    size,
                ):
                    return True
    return False


def replace_existing_signature_image(document, signature_path, authority_name='', authority_title='', delegation_text='', size='mediano'):
    if replace_signature_image_in_paragraphs(
        document.part,
        document.paragraphs,
        signature_path,
        authority_name,
        authority_title,
        delegation_text,
        size,
    ):
        return True
    if replace_signature_image_in_tables(document.part, document.tables, signature_path, authority_name, authority_title, delegation_text, size):
        return True

    for section in document.sections:
        for container in (section.header, section.footer):
            if replace_signature_image_in_paragraphs(
                container.part,
                container.paragraphs,
                signature_path,
                authority_name,
                authority_title,
                delegation_text,
                size,
            ):
                return True
            if replace_signature_image_in_tables(container.part, container.tables, signature_path, authority_name, authority_title, delegation_text, size):
                return True
    return False


def append_signature_block(document, signature_path, authority_name, authority_title, delegation_text, size='mediano', include_heading=True):
    document.add_paragraph('')
    paragraph = document.add_paragraph('Firma de autoridad' if include_heading else '')
    if signature_path:
        paragraph.add_run().add_break()
        append_signature_to_paragraph(paragraph, signature_path, authority_name, authority_title, delegation_text, size)


def insert_signature_after_qr(document, signature_path, authority_name='', authority_title='', delegation_text='', size='mediano'):
    for paragraph in document.paragraphs:
        nearby = paragraph.text.lower()
        rel_ids = image_rel_ids(paragraph._element)
        if 'qr' in nearby or rel_ids:
            for rel_id in rel_ids:
                rel = document.part.rels.get(rel_id)
                if rel and 'qr' in str(rel.target_part.partname).lower():
                    return insert_signature_after_paragraph(paragraph, signature_path, authority_name, authority_title, delegation_text, size)
            if 'qr' in nearby:
                return insert_signature_after_paragraph(paragraph, signature_path, authority_name, authority_title, delegation_text, size)
    return False


def append_legal_block(document, legal_text):
    if legal_text:
        document.add_paragraph('')
        document.add_paragraph(legal_text)


# ============ NUEVAS FUNCIONES PARA REEMPLAZO DE IMAGEN CON LAYOUT PRESERVADO ============

def replace_existing_image_keep_layout(docx_path, new_image_path, output_path, image_index_or_candidate='auto_detect'):
    """
    Reemplaza una imagen dentro de un .docx manteniendo intacto su layout, posición, tamaño y propiedades.
    
    Argumento:
        docx_path: ruta del documento .docx original
        new_image_path: ruta de la nueva imagen a insertar
        output_path: ruta del documento de salida
        image_index_or_candidate: 'auto_detect' o número de Índice (0, 1, 2...)
    
    Retorna:
        dict con resultado de operación: {
            'success': bool,
            'message': str,
            'image_replaced': int o None (Índice reemplazado),
            'image_type': str (type detectado si auto_detect)
        }
    """
    result = {
        'success': False,
        'message': '',
        'image_replaced': None,
        'image_type': None,
        'logs': [],
    }
    
    try:
        same_file = os.path.abspath(docx_path) == os.path.abspath(output_path)
        final_output_path = output_path
        if same_file:
            output_path = os.path.join(os.path.dirname(final_output_path), f'__tmp_replace_{uuid4().hex}.docx')
            result['logs'].append('output_path coincidia con input_path; se uso archivo temporal interno.')
        # Obtener diagnóstico de imágenes
        diagnostics = get_image_diagnostics(docx_path)
        
        if not diagnostics:
            result['message'] = 'No se encontraron imágenes en el documento.'
            return result
        
        # Determinar qué imagen reemplazar
        target_index = None
        if image_index_or_candidate == 'auto_detect':
            candidate = detect_signature_image_candidate(diagnostics)
            if candidate is not None:
                target_index = candidate
                result['image_type'] = diagnostics[candidate].get('probable_type')
            else:
                result['message'] = 'No se detectó automáticamente una imagen de firma candidata.'
                return result
        else:
            try:
                idx = int(image_index_or_candidate)
                if 0 <= idx < len(diagnostics):
                    target_index = idx
                else:
                    result['message'] = f'Índice {idx} fuera de rango. Total de imágenes: {len(diagnostics)}'
                    return result
            except (ValueError, TypeError):
                result['message'] = f'Índice inválido: {image_index_or_candidate}'
                return result
        
        if target_index is None:
            result['message'] = 'No se pudo determinar la imagen a reemplazar.'
            return result
        
        target_info = diagnostics[target_index]
        result['logs'].extend([
            f'input_path={os.path.abspath(docx_path)}',
            f'output_path={os.path.abspath(final_output_path)}',
            f'imagen_reemplazada={target_info.get("media_file")}',
            f'indice_imagen={target_index}',
        ])
        
        # Crear archivo temporal para manipular el .docx como ZIP
        with tempfile.TemporaryDirectory() as tmpdir:
            extract_dir = os.path.join(tmpdir, 'docx_content')
            
            # Extraer el .docx (que es un ZIP)
            with zipfile.ZipFile(docx_path, 'r') as zip_ref:
                zip_ref.extractall(extract_dir)
            
            # Leer la nueva imagen
            with open(new_image_path, 'rb') as img_file:
                new_image_data = img_file.read()
            
            # Obtener la ruta media del archivo a reemplazar
            # target_info['media_file'] contiene la ruta dentro del ZIP (e.g., 'word/media/image1.png')
            # Necesitamos convertir a ruta del filesystem
            old_media_relative = target_info['media_file'].lstrip('/').replace('/', os.sep)
            old_media_path = os.path.join(extract_dir, old_media_relative)
            
            # Reemplazar el archivo de imagen
            if os.path.exists(old_media_path):
                with open(old_media_path, 'wb') as media_file:
                    media_file.write(new_image_data)
            else:
                result['message'] = f'Archivo de media {target_info["media_file"]} no encontrado en {old_media_path}.'
                return result
            
            # Recrear el .docx con el nuevo contenido
            with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
                for root, dirs, files in os.walk(extract_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        # Calcular el path relativo desde extract_dir
                        arcname = os.path.relpath(file_path, extract_dir)
                        # Convertir backslashes a forward slashes para el ZIP
                        arcname = arcname.replace(os.sep, '/')
                        zip_out.write(file_path, arcname)
        
        if same_file:
            shutil.move(output_path, final_output_path)

        result['success'] = True
        result['message'] = f'Imagen {target_index} reemplazada exitosamente.'
        result['image_replaced'] = target_index
        result['media_file'] = target_info.get('media_file')
        return result
        
    except Exception as e:
        result['message'] = f'Error al reemplazar imagen: {str(e)}'
        import traceback
        print(f"Error detallado: {traceback.format_exc()}")
        return result


def get_image_diagnostics(docx_path):
    """Lista todas las imagenes del documento y calcula una heuristica de firma."""
    images_list = []
    seen = set()
    image_index = 0

    def add_image(container, rel_id, location, nearby_text, order_index, source, element=None):
        nonlocal image_index
        rel = container.part.rels.get(rel_id)
        if not rel or rel.reltype != RT.IMAGE:
            return
        image_part = rel.target_part
        partname = str(image_part.partname)
        identity = (location, partname, rel_id, order_index)
        if identity in seen:
            return
        seen.add(identity)
        filename = os.path.basename(partname)
        width_mm, height_mm = _get_image_dimensions(image_part.blob)
        if (width_mm is None or height_mm is None) and element is not None:
            width_mm, height_mm = image_extent_dimensions(element)
        probable_type = _classify_image_type(filename, location, nearby_text, width_mm, height_mm, order_index)
        score, reason, is_candidate = _signature_candidate_score(location, nearby_text, probable_type, width_mm, height_mm, order_index)
        images_list.append({
            'index': image_index,
            'filename': filename,
            'media_file': partname,
            'location': location,
            'source': source,
            'width_mm': width_mm,
            'height_mm': height_mm,
            'nearby_text': (nearby_text or '')[:140],
            'probable_type': probable_type,
            'is_candidate': is_candidate,
            'candidate_score': score,
            'reason': reason,
            'order_index': order_index,
        })
        image_index += 1

    def walk_table(container, table, location, order_seed):
        order = order_seed
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    order += 1
                    for rel_id in image_rel_ids(paragraph._element):
                        add_image(container, rel_id, location, paragraph.text, order, 'tabla', paragraph._element)
                for nested in cell.tables:
                    order = walk_table(container, nested, location, order)
        return order

    def extract_images_from_container(container, location):
        order = 0
        paragraphs = container.paragraphs if hasattr(container, 'paragraphs') else []
        for para_idx, paragraph in enumerate(paragraphs):
            nearby_parts = []
            if para_idx > 0:
                nearby_parts.append(paragraphs[para_idx - 1].text)
            nearby_parts.append(paragraph.text)
            if para_idx < len(paragraphs) - 1:
                nearby_parts.append(paragraphs[para_idx + 1].text)
            nearby_text = ' '.join(nearby_parts)
            order += 1
            for rel_id in image_rel_ids(paragraph._element):
                add_image(container, rel_id, location, nearby_text, order, 'parrafo', paragraph._element)
        for table in (container.tables if hasattr(container, 'tables') else []):
            order = walk_table(container, table, location, order)

    try:
        doc = Document(docx_path)
        extract_images_from_container(doc, 'body')
        for section_idx, section in enumerate(doc.sections):
            for container, location in ((section.header, f'header-{section_idx}'), (section.footer, f'footer-{section_idx}')):
                try:
                    extract_images_from_container(container, location)
                except Exception:
                    pass
    except Exception as e:
        print(f"Error al obtener diagnostico de imagenes: {str(e)}")

    return images_list


def _signature_candidate_score(location, nearby_text, probable_type, width_mm, height_mm, order_index):
    if probable_type in ('qr', 'logo', 'fondo'):
        return 0, f'Excluida por tipo probable: {probable_type}.', False
    if location != 'body':
        return 0, 'Excluida por estar en header/footer.', False

    score = 0
    reasons = []
    nearby_lower = (nearby_text or '').lower()
    signature_keywords = SIGNATURE_WORDS + ('responsable', 'evaluador', 'autorizacion', 'autorización', 'técnico evaluador', 'tecnico evaluador')
    if any(word in nearby_lower for word in signature_keywords):
        score += 4
        reasons.append('texto cercano asociado a firma o autoridad')
    if width_mm and height_mm:
        ratio = width_mm / max(height_mm, 1)
        area = width_mm * height_mm
        if 1.4 <= ratio <= 8.0:
            score += 2
            reasons.append('proporción horizontal compatible con firma')
        if 15 <= width_mm <= 120 and 5 <= height_mm <= 70 and 100 <= area <= 5000:
            score += 2
            reasons.append('tamaño mediano compatible con firma')
        if width_mm > 150 or height_mm > 180:
            score -= 4
            reasons.append('demasiado grande para firma')
        if width_mm < 8 or height_mm < 8:
            score -= 2
            reasons.append('demasiado pequeña')
    if order_index >= 3:
        score += 1
        reasons.append('ubicada después del inicio del documento')
    if probable_type == 'firma':
        score += 3
        reasons.append('clasificada como firma por contexto')
    if probable_type == 'desconocido' and score >= 2:
        probable_label = 'posible firma'
    else:
        probable_label = probable_type
    is_candidate = score >= 2
    if not reasons:
        reasons.append('imagen del cuerpo sin señales suficientes')
    return score, '; '.join(reasons), is_candidate


def detect_signature_image_candidate(diagnostics):
    """Devuelve una candidata clara. Si hay empate o ambiguedad, exige revisión manual."""
    body_candidates = [
        img for img in diagnostics
        if img.get('location') == 'body'
        and img.get('is_candidate')
        and img.get('probable_type') not in ('qr', 'logo', 'fondo')
    ]
    if not body_candidates:
        return None
    ordered = sorted(body_candidates, key=lambda img: (img.get('candidate_score') or 0, img.get('order_index') or 0), reverse=True)
    best = ordered[0]
    if len(ordered) > 1 and (best.get('candidate_score') or 0) - (ordered[1].get('candidate_score') or 0) < 2:
        return None
    return best.get('index')


def extract_docx_image_preview(docx_path, diagnostics, image_index, preview_dir, prefix='firma_detectada'):
    """Extrae una imagen interna del DOCX a una carpeta de preview sin modificar el documento."""
    if image_index is None:
        return None
    try:
        index = int(image_index)
    except (TypeError, ValueError):
        return None
    if index < 0 or index >= len(diagnostics):
        return None
    media_file = diagnostics[index].get('media_file', '').lstrip('/')
    if not media_file:
        return None
    os.makedirs(preview_dir, exist_ok=True)
    extension = os.path.splitext(media_file)[1] or '.png'
    safe_name = sanitize_windows_filename(f'{prefix}_{index}{extension}')
    output_path = os.path.join(preview_dir, safe_name)
    try:
        with zipfile.ZipFile(docx_path, 'r') as docx_zip:
            with docx_zip.open(media_file) as source, open(output_path, 'wb') as target:
                shutil.copyfileobj(source, target)
        return output_path
    except Exception:
        return None
def _get_image_dimensions(image_blob):
    """
    Obtiene las dimensiones de una imagen (ancho, alto) en mm.
    Retorna tupla (width_mm, height_mm) o (None, None) si falla.
    """
    if Image is None:
        return None, None
    
    try:
        image = Image.open(BytesIO(image_blob))
        width_px, height_px = image.size
        # Asumir 96 DPI (estándar en pantallas)
        width_mm = (width_px / 96) * 25.4
        height_mm = (height_px / 96) * 25.4
        return width_mm, height_mm
    except Exception:
        return None, None


def _classify_image_type(filename, location, nearby_text, width_mm, height_mm, order_index=0):
    """
    Clasifica el tipo probable de una imagen basado en:
    - nombre de archivo
    - ubicación en documento
    - texto cercano
    - dimensiones
    """
    filename_lower = filename.lower()
    nearby_lower = nearby_text.lower()
    
    # Detectar QR
    if 'qr' in filename_lower or 'qr' in nearby_lower:
        return 'qr'
    
    # Detectar logos por tamaño grande
    if width_mm and height_mm:
        # Un logo típicamente es muy grande (>100mm en alguna dimensión)
        if width_mm > 150 or height_mm > 150:
            return 'fondo'
        # Un fondo típicamente es muy pequeño o muy grande en una dimensión
        if width_mm < 10 and height_mm < 10:
            return 'fondo'
    
    # Detectar por nombre
    if any(word in filename_lower for word in ('logo', 'brand', 'marca', 'icon', 'header', 'footer')):
        return 'logo'
    
    # Detectar por palabras clave cercanas
    signature_keywords = SIGNATURE_WORDS + ('responsable', 'evaluador', 'autorizacion', 'autorización')
    if any(word in nearby_lower for word in signature_keywords):
        return 'firma'
    if location == 'body' and width_mm and height_mm:
        ratio = width_mm / max(height_mm, 1)
        if 1.4 <= ratio <= 8.0 and 15 <= width_mm <= 120 and 5 <= height_mm <= 70:
            return 'posible firma'
    
    # Default: desconocido
    return 'desconocido'


def apply_layer_operation(
    document_path,
    output_path,
    operation_type,
    visual_template_path=None,
    signature_path=None,
    authority_name='',
    authority_title='',
    delegation_text='',
    legal_text='',
    insertion_mode='append',
    visual_mode='completo',
    signature_size='mediano',
    signature_location='insertar_en_placeholder',
    signature_placeholder='{{FIRMA_AUTORIDAD}}',
):
    config = get_operation_config(operation_type)
    logs = []
    if os.path.abspath(document_path) == os.path.abspath(output_path):
        raise ValueError(f'input_path y output_path no pueden ser el mismo archivo: {output_path}')
    if operation_type in ('CAMBIO_FIRMA', 'CAMBIO_DISENO_FIRMA'):
        authority_name = ''
        authority_title = ''
        delegation_text = ''

    if os.path.abspath(document_path) != os.path.abspath(output_path):
        shutil.copy(document_path, output_path)
        logs.append('Se creo una copia de trabajo del documento original.')
    else:
        logs.append('Usando el mismo archivo de entrada como salida; no se copió el documento.')

    if config['design'] and visual_template_path:
        if operation_type in ('SOLO_CAMBIO_DISENO', 'CAMBIO_DISENO'): 
            if visual_mode not in ('seguro', 'completo'):
                visual_mode = 'seguro'
            logs.append('Aplicando solo capa visual: headers, footers, margenes y configuracion de pagina.')
            if visual_mode == 'seguro':
                logs.append('Modo seguro: se copiaron header/footer/fondo y se conservaron margenes, tamano y orientacion del original.')
            else:
                logs.append('Modo completo: se copiaron header/footer/fondo, margenes, tamano y orientacion desde la plantilla visual.')
            technical_summary = apply_visual_layer(
                output_path,
                visual_template_path,
                output_path,
                mode=visual_mode,
            )
            logs.append('No se modifico el cuerpo del documento.')
            logs.append(
                'Resumen tecnico: margenes aplicados={margins}; tamano de pagina aplicado={page_size}; '
                'orientacion aplicada={orientation}; header copiado={header}; footer copiado={footer}; body modificado={body}.'.format(
                    margins=technical_summary['margins_applied'],
                    page_size=technical_summary['page_size_applied'],
                    orientation=technical_summary['orientation_applied'],
                    header=technical_summary['header_copied'],
                    footer=technical_summary['footer_copied'],
                    body=technical_summary['body_modified'],
                )
            )
            logs.append('Documento final guardado.')
            return {
                'output_path': output_path,
                'logs': logs,
                'technical_summary': technical_summary,
                'signature_updated': 'no',
                'legal_applied': 'no',
                'content_modified': 'no',
            }
        if visual_mode not in ('seguro', 'completo'):
            visual_mode = 'completo'
        apply_visual_layer(output_path, visual_template_path, output_path, mode=visual_mode)
        logs.append('Capa modificada: diseno visual institucional.')

    document = Document(output_path)

    if config['delegation'] and not (config['signature_updated'] or config['signature_inserted']):
        replacements = {
            'NOMBRE_AUTORIDAD': authority_name,
            'CARGO_AUTORIDAD': authority_title,
            'ACUERDO_DELEGACION': delegation_text,
        }
        replacements = {key: value for key, value in replacements.items() if value}
        if replacements and replace_text_placeholders(document, replacements):
            logs.append('Capa modificada: datos de autoridad/acuerdo/delegacion.')
        elif replacements:
            logs.append('Advertencia: no se encontraron placeholders de autoridad/delegacion para reemplazar.')

    if config['signature_updated'] or config['signature_inserted']:
        # Para CAMBIO_FIRMA, el reemplazo ya fue hecho en /apply-operation usando replace_existing_image_keep_layout()
        # Así que saltamos esta lógica completamente
        if operation_type == 'CAMBIO_FIRMA':
            logs.append('Nota: reemplazo de firma completado en fase anterior (ZIP-based).')
        else:
            inserted = False
            if signature_path:
                if signature_location == 'insertar_en_placeholder':
                    inserted = insert_signature_at_placeholder(
                        document,
                        signature_path,
                        authority_name,
                        authority_title,
                        delegation_text,
                        signature_size,
                        signature_placeholder,
                    )
                if inserted:
                    logs.append('Capa modificada: firma en placeholder FIRMA_AUTORIDAD.')
            if (
                config['signature_updated']
                and signature_path
                and not inserted
                and signature_location == 'reemplazar_firma_existente'
            ):
                inserted = replace_existing_signature_image(
                    document,
                    signature_path,
                    authority_name,
                    authority_title,
                    delegation_text,
                    signature_size,
                )
                if inserted:
                    logs.append('Capa modificada: imagen de firma existente reemplazada por ubicacion cercana a firma.')
            if signature_path and not inserted and signature_location == 'insertar_despues_qr':
                inserted = insert_signature_after_qr(
                    document,
                    signature_path,
                    authority_name,
                    authority_title,
                    delegation_text,
                    signature_size,
                )
                if inserted:
                    logs.append('Capa modificada: firma insertada despues del QR.')
            if signature_path and not inserted and signature_location in ('insertar_al_final', 'insertar_en_placeholder', 'reemplazar_firma_existente'):
                append_signature_block(
                    document,
                    signature_path,
                    authority_name,
                    authority_title,
                    delegation_text,
                    signature_size,
                    include_heading=operation_type not in ('CAMBIO_FIRMA', 'CAMBIO_DISENO_FIRMA'),
                )
                inserted = True
                logs.append('Capa modificada: bloque de firma agregado al final del documento.')
            if signature_path and not inserted:
                logs.append('Advertencia: no se encontro una ubicacion valida para insertar o reemplazar la firma.')

    if config['legal'] and legal_text:
        replaced = replace_text_placeholders(document, {
            LEGAL_PLACEHOLDER: legal_text,
        })
        if not replaced and legal_text:
            append_legal_block(document, legal_text)
            logs.append('Capa modificada: bloque legal agregado al final del documento.')
        elif replaced:
            logs.append('Capa modificada: bloque legal reemplazado en placeholder.')

    document.save(output_path)
    logs.append('Documento final guardado.')
    return {
        'output_path': output_path,
        'logs': logs,
        'signature_updated': 'si' if config['signature_updated'] else 'no',
        'legal_applied': 'si' if config['legal'] else 'no',
        'content_modified': 'si' if config['content'] else 'no',
    }
