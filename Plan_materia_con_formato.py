"""
Plan_materia_con_formato
"""

#!/usr/bin/env python
# coding: utf-8

# In[1]:


from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def format_heading(paragraph, level):
    """Aplica estilo de título al párrafo según el nivel."""
    paragraph.style = f'Heading {level}'
    run = paragraph.runs[0]
    run.font.size = Pt(14 if level == 1 else 12)
    run.font.bold = True
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

def format_text(paragraph, alignment='justify'):
    """Aplica estilo de texto normal al párrafo."""
    paragraph.style = 'Normal'
    for run in paragraph.runs:
        run.font.size = Pt(11)
    if alignment == 'justify':
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    elif alignment == 'center':
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

def add_line_spacing(paragraph, spacing):
    """Añade espaciado entre líneas al párrafo."""
    p = paragraph._element
    pPr = p.get_or_add_pPr()
    spacing_elem = OxmlElement('w:spacing')
    spacing_elem.set(qn('w:line'), str(spacing))
    pPr.append(spacing_elem)

def process_document(input_path, output_path):
    # Abrir el documento de entrada
    doc = Document(input_path)

    # Crear un nuevo documento con formato
    formatted_doc = Document()

    # Formatear el documento según el estilo deseado
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()

        if text.startswith("SECCIÓN"):
            # Formato de título para secciones
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 1)

        elif text.startswith("NOMBRE DE LA ASIGNATURA") or text.startswith("ÁREA A LA QUE CORRESPONDE") or text.startswith("SIGLA Y CÓDIGO"):
            # Formato para la información de identificación
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        elif text.startswith("JUSTIFICACIÓN DE LA ASIGNATURA"):
            # Formato de título para justificación
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        elif text.startswith("COMPETENCIA"):
            # Formato de título para competencias
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        elif text.startswith("SABERES"):
            # Formato de título para saberes
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        elif text.startswith("UNIDADES DIDÁCTICAS"):
            # Formato de título para unidades didácticas
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        elif text.startswith("SUGERENCIAS DE ESTRATEGIAS"):
            # Formato de título para sugerencias de estrategias
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        elif text.startswith("REFERENCIAS BIBLIOGRÁFICAS"):
            # Formato de título para referencias bibliográficas
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_heading(formatted_paragraph, 2)

        else:
            # Texto normal
            formatted_paragraph = formatted_doc.add_paragraph(text)
            format_text(formatted_paragraph, alignment='justify')

        # Añadir espaciado entre líneas
        add_line_spacing(formatted_paragraph, 240)  # 1.5 line spacing

    # Guardar el documento formateado
    formatted_doc.save(output_path)
    print(f"Documento formateado guardado en {output_path}")

# Rutas del documento de entrada y salida
input_path = r"C:\Users\HP\Desktop\PROPUESTAS DE DIPLOMADO\PROPUESTAS DE DIPLOMADO A POS-GRADO\PROPUESTAS\DIPLOMADO EXCEL Y POWER BOI APLICADO A LA GESTION DE VENTAS\PLANES DE MATERIA\Introducción al Excel.docx"
output_path = r"C:\Users\HP\Desktop\PROPUESTAS DE DIPLOMADO\PROPUESTAS DE DIPLOMADO A POS-GRADO\PROPUESTAS\DIPLOMADO EXCEL Y POWER BOI APLICADO A LA GESTION DE VENTAS\PLANES DE MATERIA\Introducción al Excel con Format.docx"

# Procesar el documento
process_document(input_path, output_path)


# In[ ]:






if __name__ == "__main__":
    pass
