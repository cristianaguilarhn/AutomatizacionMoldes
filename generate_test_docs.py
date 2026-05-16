"""
Script para generar documentos Word de prueba.

Genera:
1. molde_viejo.docx - Documento con datos y firmas
2. molde_nuevo.docx - Documento con placeholders {{variable}}

Uso:
  python generate_test_docs.py
"""

from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import base64
import os


SIGNATURE_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGA"
    "WjR9awAAAABJRU5ErkJggg=="
)


def create_signature_image(filename):
    with open(filename, 'wb') as handle:
        handle.write(base64.b64decode(SIGNATURE_PNG))


def create_old_document(filename):
    """Crea un documento viejo con datos y una imagen de prueba."""
    doc = Document()
    signature_path = "firma_prueba.png"
    create_signature_image(signature_path)
    
    # Encabezado
    section = doc.sections[0]
    header_para = section.header.paragraphs[0]
    header_para.text = "Documento Original - Año 2025"
    
    # Título
    title = doc.add_paragraph("CONTRATO DE SERVICIOS", style='Heading 1')
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Párrafo de introducción
    doc.add_paragraph(
        "Este documento contiene la información de un contrato anterior que será "
        "migrado a una nueva plantilla."
    )
    
    # Sección de datos
    doc.add_heading("Datos del cliente", level=2)
    doc.add_paragraph("Nombre: Juan Pérez García")
    doc.add_paragraph("Empresa: Acme Corporation")
    doc.add_paragraph("Email: juan@acme.com")
    doc.add_paragraph("Teléfono: +34 91 234 5678")
    
    # Tabla de información
    doc.add_heading("Detalles del contrato", level=2)
    table = doc.add_table(rows=5, cols=2)
    table.style = 'Light Grid Accent 1'
    
    rows = table.rows
    rows[0].cells[0].text = "Concepto"
    rows[0].cells[1].text = "Valor"
    
    rows[1].cells[0].text = "Fecha de inicio"
    rows[1].cells[1].text = "01/03/2025"
    
    rows[2].cells[0].text = "Fecha de fin"
    rows[2].cells[1].text = "01/03/2026"
    
    rows[3].cells[0].text = "Monto"
    rows[3].cells[1].text = "$5,000 USD"
    
    rows[4].cells[0].text = "Estado"
    rows[4].cells[1].text = "Activo"
    
    # Sección de firma
    doc.add_heading("Firma del cliente", level=2)
    doc.add_paragraph("Autorizado por: María López")
    doc.add_paragraph("Cargo: Gerenta de Operaciones")
    doc.add_paragraph("Fecha: 01/02/2025")
    doc.add_paragraph("Firma:")
    doc.add_picture(signature_path, width=Mm(35))
    
    # Pie de página
    footer_para = section.footer.paragraphs[0]
    footer_para.text = "Documento confidencial - Año 2025"
    
    doc.save(filename)
    print(f"✓ Documento viejo creado: {filename}")


def create_new_template(filename):
    """Crea un documento nuevo con placeholders."""
    doc = Document()
    
    # Encabezado con placeholder
    section = doc.sections[0]
    header_para = section.header.paragraphs[0]
    header_para.text = "Documento Actualizado - {{año_actual}}"
    
    # Título
    title = doc.add_paragraph("{{titulo_documento}}", style='Heading 1')
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Párrafo introductorio
    intro = doc.add_paragraph()
    intro.add_run("Estimado ").font.size = Pt(11)
    intro.add_run("{{nombre_cliente}}").font.bold = True
    intro.add_run(",\n\nEste documento ha sido actualizado según el nuevo formato corporativo.")
    
    # Sección de datos
    doc.add_heading("Información de contacto", level=2)
    doc.add_paragraph(f"Nombre: {{{{nombre_cliente}}}}")
    doc.add_paragraph(f"Empresa: {{{{empresa}}}}")
    doc.add_paragraph(f"Email: {{{{email_cliente}}}}")
    doc.add_paragraph(f"Teléfono: {{{{telefono_cliente}}}}")
    
    # Tabla con placeholders
    doc.add_heading("Resumen del contrato", level=2)
    table = doc.add_table(rows=5, cols=2)
    table.style = 'Light Grid Accent 1'
    
    rows = table.rows
    rows[0].cells[0].text = "Concepto"
    rows[0].cells[1].text = "Valor"
    
    rows[1].cells[0].text = "Fecha de inicio"
    rows[1].cells[1].text = "{{fecha_inicio}}"
    
    rows[2].cells[0].text = "Fecha de fin"
    rows[2].cells[1].text = "{{fecha_fin}}"
    
    rows[3].cells[0].text = "Monto"
    rows[3].cells[1].text = "{{monto_contrato}}"
    
    rows[4].cells[0].text = "Estado"
    rows[4].cells[1].text = "{{estado_contrato}}"
    
    # Sección de firma
    doc.add_heading("Autorización", level=2)
    doc.add_paragraph("Autorizado por: {{nombre_autorizador}}")
    doc.add_paragraph("Cargo: {{cargo_autorizador}}")
    doc.add_paragraph("Fecha: {{fecha_autorizacion}}")
    doc.add_paragraph("Firma: {{signature}}")
    
    # Pie con placeholder
    footer_para = section.footer.paragraphs[0]
    footer_para.text = "Documento confidencial - {{año_actual}}"
    
    doc.save(filename)
    print(f"✓ Documento nuevo creado: {filename}")


def main():
    old_doc = "molde_viejo.docx"
    new_doc = "molde_nuevo.docx"
    
    print("Generando documentos de prueba...\n")
    
    create_old_document(old_doc)
    create_new_template(new_doc)
    
    print("\n✓ Documentos generados exitosamente!")
    print(f"\nPara probar la herramienta:")
    print(f"1. Sube {old_doc} como 'molde viejo'")
    print(f"2. Sube {new_doc} como 'molde nuevo'")
    print(f"3. Revisa el mapeo sugerido")
    print(f"4. Genera el documento final\n")


if __name__ == "__main__":
    main()
