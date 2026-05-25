import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx2pdf import convert
import os


def aplicar_formato_celda(cell, bold=False):
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.name = 'Source Sans Pro'
            run.font.size = Pt(6)
            run.font.bold = bold
            r = run._element.get_or_add_rPr()
            rFonts = OxmlElement('w:rFonts')
            rFonts.set(qn('w:ascii'), 'Source Sans Pro')
            rFonts.set(qn('w:hAnsi'), 'Source Sans Pro')
            r.append(rFonts)


MAPEO_FORMATO = {
    "INGENIERIA EN CIENCIAS DE LA COMPUTACION": "Ingeniería en Ciencias de la Computación",
    "LICENCIATURA EN CIENCIAS DE LA COMPUTACION": "Licenciatura en Ciencias de la Computación",
    "INGENIERIA EN TECNOLOGIAS DE LA INFORMACION": "Ingeniería en Tecnologías de la Información",
    "INGENIERIA EN CIENCIA DE DATOS": "Ingeniería en Ciencia de Datos",
    "INGENIERIA EN CIBERSEGURIDAD": "Ingeniería en Ciberseguridad"
}

DATOS_PROG = {
    "Ingeniería en Ciencias de la Computación": ["04/11/2022", "27/02/2026", "Actualización de programas de asignatura"],
    "Licenciatura en Ciencias de la Computación": ["04/11/2022", "27/02/2026", "Actualización de programas de asignatura"],
    "Ingeniería en Tecnologías de la Información": ["04/11/2022", "27/02/2026", "Actualización de programas de asignatura"],
    "Ingeniería en Ciencia de Datos": ["01/01/2023", "27/02/2026", "Creación de programas de asignatura"],
    "Ingeniería en Ciberseguridad": ["01/01/2023", "27/02/2026", "Creación de programas de asignatura"]
}

archivo_excel = 'BD PLAN 2016.xlsx'
nombre_plantilla = 'CONSTANCIA Programas de Asignatura SNI PERFIL PRODEP CUERPOS ACADÉMICOS.docx'

df = pd.read_excel(archivo_excel, sheet_name='Hoja1')
df['NOMBRE - PA'] = df['NOMBRE - PA'].astype(str).str.strip()

df['PROGRAMA EDUCATIVO'] = df['PROGRAMA EDUCATIVO'].astype(str).str.replace('|', ',', regex=False)
df = df.assign(**{'PROGRAMA EDUCATIVO': df['PROGRAMA EDUCATIVO'].str.split(',')}).explode('PROGRAMA EDUCATIVO')
df['PROG_BUSQUEDA'] = df['PROGRAMA EDUCATIVO'].str.strip().str.upper()

df_final = df.drop_duplicates(subset=['NOMBRE - PA', 'PROG_BUSQUEDA'])

folder_docx = 'Constancias_DOCX'
folder_pdf = 'Constancias_PDF'

for folder in [folder_docx, folder_pdf]:
    if not os.path.exists(folder):
        os.makedirs(folder)

print(f"Iniciando proceso para {len(df_final.groupby('NOMBRE - PA'))} docentes...")

for docente, datos in df_final.groupby('NOMBRE - PA'):
    if docente.lower() in ['nan', 'none', '']:
        continue

    doc = Document(nombre_plantilla)

    for p in doc.paragraphs:
        if '{{NOMBRE_DOCENTE}}' in p.text:
            p.text = p.text.replace('{{NOMBRE_DOCENTE}}', docente)
            for run in p.runs:
                run.font.bold = True

    tabla = doc.tables[0]

    while len(tabla.rows) > 1:
        row = tabla.rows[-1]
        row._element.getparent().remove(row._element)

    for cell in tabla.rows[0].cells:
        aplicar_formato_celda(cell, bold=True)

    filas_validas = 0

    for _, fila in datos.iterrows():
        prog = fila['PROG_BUSQUEDA']

        if prog in MAPEO_FORMATO:
            nombre_bonito = MAPEO_FORMATO[prog]
            info = DATOS_PROG[nombre_bonito]

            new_row = tabla.add_row()
            new_row.cells[0].text = nombre_bonito
            new_row.cells[1].text = info[0]
            new_row.cells[2].text = info[1]
            new_row.cells[3].text = info[2]

            for cell in new_row.cells:
                aplicar_formato_celda(cell, bold=False)

            filas_validas += 1

    if filas_validas > 0:
        nombre_safe = "".join([c for c in docente if c.isalnum() or c in (' ', '_')]).strip()

        path_docx = os.path.join(folder_docx, f"Constancia_{nombre_safe}.docx")
        path_pdf = os.path.join(folder_pdf, f"Constancia_{nombre_safe}.pdf")

        doc.save(path_docx)
        convert(path_docx, path_pdf)

        print(f"✓ DOCX y PDF generados: {docente}")

print("Proceso finalizado.")