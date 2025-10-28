# -*- coding: utf-8 -*-

from odoo import models, api
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import base64
import logging
import os

_logger = logging.getLogger(__name__)


class ReporteIngreso02(models.Model):
    _inherit = 'hr.employee'

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'nombre_empleado': str(self.name or '_______________'),
            'cedula': str(self.identification_id or '_______________'),
        }

        texto_reemplazado = text
        for var_name, var_value in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{var_name}}}', var_value)

        return {
            'texto': texto_reemplazado,
            'variables': variables
        }

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """Procesa palabras en negrita después de la sustitución de variables."""
        if not bold_words_str:
            return []

        bold_words_raw = [w.strip() for w in bold_words_str.split(',') if w.strip()]
        bold_words_final = []

        for word in bold_words_raw:
            if word.startswith('{') and word.endswith('}'):
                var_name = word[1:-1]
                if var_name in variables:
                    bold_words_final.append(variables[var_name])
            else:
                bold_words_final.append(word)

        return bold_words_final

    def _set_cell_border(self, cell, **kwargs):
        """Establecer bordes de celda en tabla Word."""
        tc = cell._element
        tcPr = tc.get_or_add_tcPr()

        for edge in ('top', 'left', 'bottom', 'right'):
            edge_data = kwargs.get(edge)
            if edge_data:
                tag = f'w:{edge}'
                element = OxmlElement(tag)
                element.set(qn('w:val'), 'single')
                element.set(qn('w:sz'), '4')
                element.set(qn('w:space'), '0')
                element.set(qn('w:color'), '000000')
                tcPr.append(element)

    def _set_cell_background(self, cell, fill):
        """Establecer color de fondo de celda."""
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), fill)
        cell._element.get_or_add_tcPr().append(shading_elm)

    def _add_header_ingreso_02(self, section, title):
        """Agregar encabezado con logo y título."""
        header = section.header
        header_table = header.add_table(rows=1, cols=3, width=Inches(7.7))
        header_table.autofit = False

        # Logo izquierda
        left_cell = header_table.rows[0].cells[0]
        left_cell.width = Inches(1.8)
        logo_paragraph = left_cell.paragraphs[0]

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(1.3))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                run = logo_paragraph.add_run(self.company_id.name or 'EMPRESA')
                run.font.name = 'Gisha'
                run.font.size = Pt(10)
                run.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPRESA')
            run.font.name = 'Gisha'
            run.font.size = Pt(10)
            run.bold = True

        # Título centro
        center_cell = header_table.rows[0].cells[1]
        center_cell.width = Inches(4.0)
        center_paragraph = center_cell.paragraphs[0]
        center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = center_paragraph.add_run(title)
        run.bold = True
        run.font.name = 'Gisha'
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0, 0, 0)

        # Código derecha
        right_cell = header_table.rows[0].cells[2]
        right_cell.width = Inches(1.9)
        right_paragraph = right_cell.paragraphs[0]
        right_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = right_paragraph.add_run('Código: FGH-17\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = True
        run = right_paragraph.add_run('Fecha Vigencia: 20 de Febrero de 2023')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_reporte_ingreso_02_docx(self):
        """Genera el documento Word de Reporte de Ingreso."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.1)
        section.bottom_margin = Inches(0.3)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.header_distance = Inches(0.2)

        self._add_header_ingreso_02(section, 'REPORTE DE INGRESOS')

        # Párrafo introductorio
        self._add_templated_paragraph(
            document,
            'reporte_ingreso_intro',
            default_text='Este reporte será diligenciado una vez se identifique la necesidad de ingreso de un empleado nuevo a la compañía y a su vez el candidato esté listo para la vinculación cumpliendo con todos los requisitos de la compañía, se realiza con el fin de adelantar dichos procesos de vinculación en aspectos generales de requisitos contractuales y el ingreso al sistema general de riesgos profesionales y al sistema de nómina.\nPor favor ingresar la información de acuerdo a la información del cargo y los soportes de la hoja de vida pertinentes y envíelo vía email al departamento de gestión humana, adicionalmente como Anexo Copia de cédula de ciudadanía.',
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name='Gisha',
            font_size=8,
            space_before=0,
            space_after=4
        )

        # Tabla "La vacante responde a" y "En el caso de reemplazo especificar"
        main_table = document.add_table(rows=1, cols=2)
        main_table.style = 'Table Grid'

        # Columna izquierda: La vacante responde a
        left_cell = main_table.rows[0].cells[0]
        left_title = left_cell.add_paragraph()
        run = left_title.add_run('La vacante responde a:')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.bold = True
        self._set_cell_background(left_cell, 'D9D9D9')

        # Tabla con 4 columnas: texto | checkbox | texto | checkbox
        # Fila 0 será especial: texto | checkbox | "Reemplazo Temporal por:" (combinado) |
        vacante_table = left_cell.add_table(rows=8, cols=4)
        vacante_table.style = 'Table Grid'

        # FILA 0 ESPECIAL: Creación de Cargo | checkbox | "Reemplazo Temporal por:" (combinado con checkbox)
        # Columna 1: Creación de Cargo
        cell = vacante_table.rows[0].cells[0]
        para = cell.paragraphs[0]
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        run = para.add_run('Creación de Cargo')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # Columna 2: Checkbox
        cell = vacante_table.rows[0].cells[1]
        cell.width = Inches(0.3)

        # Columna 3 y 4: Combinar para "Reemplazo Temporal por:"
        cell_merged = vacante_table.rows[0].cells[2].merge(vacante_table.rows[0].cells[3])
        para = cell_merged.paragraphs[0]
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Reemplazo Temporal por:')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.bold = True

        # FILAS 1-5: Estructura normal con 4 columnas
        vacantes_normales = [
            ('Cupo nuevo de cargo ya existente', '1- Licencia'),
            ('Traslado del titular', '2- Incapacidad'),
            ('Promoción del titular', '3- Maternidad'),
            ('Reemplazo por retiro de empleado', '4- Vacaciones'),
            ('Aprendiz', '5- Otro:'),
        ]

        for idx, (col1, col2) in enumerate(vacantes_normales, start=1):
            # Columna 1: Texto izquierda
            cell1 = vacante_table.rows[idx].cells[0]
            para1 = cell1.paragraphs[0]
            para1.space_before = Pt(0)
            para1.space_after = Pt(0)
            run1 = para1.add_run(col1)
            run1.font.name = 'Gisha'
            run1.font.size = Pt(7)

            # Columna 2: Checkbox vacío
            cell2 = vacante_table.rows[idx].cells[1]
            cell2.width = Inches(0.3)
            para2 = cell2.paragraphs[0]
            para2.space_before = Pt(0)
            para2.space_after = Pt(0)
            para2.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Columna 3: Texto derecha
            cell3 = vacante_table.rows[idx].cells[2]
            para3 = cell3.paragraphs[0]
            para3.space_before = Pt(0)
            para3.space_after = Pt(0)
            run3 = para3.add_run(col2)
            run3.font.name = 'Gisha'
            run3.font.size = Pt(7)

            # Columna 4: Checkbox vacío
            cell4 = vacante_table.rows[idx].cells[3]
            cell4.width = Inches(0.3)
            para4 = cell4.paragraphs[0]
            para4.space_before = Pt(0)
            para4.space_after = Pt(0)
            para4.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # FILA 6: Cambio de área del titular | checkbox | Cual: (últimas 2 columnas combinadas para escribir)
        # Columna 1: Cambio de área del titular
        cell = vacante_table.rows[6].cells[0]
        para = cell.paragraphs[0]
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        run = para.add_run('Cambio de área del titular')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # Columna 2: Checkbox
        cell = vacante_table.rows[6].cells[1]
        cell.width = Inches(0.3)

        # Columna 3 y 4: Combinar para campo "Cual:" (espacio para escribir)
        cell_merged = vacante_table.rows[6].cells[2].merge(vacante_table.rows[6].cells[3])
        para = cell_merged.paragraphs[0]
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        run = para.add_run('Cual:')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # FILA 7: Cambio de titular mismo nivel de ventas | checkbox | (últimas 2 columnas combinadas vacías)
        cell = vacante_table.rows[7].cells[0]
        para = cell.paragraphs[0]
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        run = para.add_run('Cambio de titular mismo nivel de ventas')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # Checkbox
        vacante_table.rows[7].cells[1].width = Inches(0.3)

        # Columnas 3 y 4: Combinar (campo vacío para escribir)
        cell_merged = vacante_table.rows[7].cells[2].merge(vacante_table.rows[7].cells[3])
        cell_merged.text = ''

        # Columna derecha: En el caso de reemplazo especificar
        right_cell = main_table.rows[0].cells[1]
        right_title = right_cell.add_paragraph()
        run = right_title.add_run('En el caso de reemplazo especificar:')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.bold = True
        self._set_cell_background(right_cell, 'D9D9D9')

        reemplazo_table = right_cell.add_table(rows=3, cols=2)
        reemplazo_table.style = 'Table Grid'

        labels_reemplazo = ['Nombre de la persona a ser reemplazada', 'Cargo', 'Observaciones:']
        for idx, label in enumerate(labels_reemplazo):
            cell = reemplazo_table.rows[idx].cells[0]
            para = cell.paragraphs[0]
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            run = para.add_run(label)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)
            run.bold = True
            self._set_cell_background(cell, 'E7E6E6')

        # Fila de firmas: Quien solicita, Fecha, Autorización Gerencia (sin tabla, solo texto)
        firma_para = document.add_paragraph()
        firma_para.space_after = Pt(0)
        firma_para.space_before = Pt(2)

        # Crear tabla invisible para organizar las 3 columnas de firmas
        firma_table = document.add_table(rows=3, cols=3)
        # Quitar bordes de la tabla
        for row in firma_table.rows:
            for cell in row.cells:
                tc = cell._element
                tcPr = tc.get_or_add_tcPr()
                tcBorders = OxmlElement('w:tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                    border = OxmlElement(f'w:{border_name}')
                    border.set(qn('w:val'), 'none')
                    tcBorders.append(border)
                tcPr.append(tcBorders)

        # Fila 1: Textos de las firmas
        firmas_texts = ['Quien solicita el Ingreso', 'Fecha:', 'Autorización Gerencia']
        for idx, texto in enumerate(firmas_texts):
            cell = firma_table.rows[0].cells[idx]
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            run = para.add_run(texto)
            run.font.name = 'Gisha'
            run.font.size = Pt(8)
            run.bold = True

        # Fila 2: Espacios para firmar (reducido)
        for idx in range(3):
            cell = firma_table.rows[1].cells[idx]
            para = cell.paragraphs[0]
            para.space_before = Pt(0)
            para.space_after = Pt(0)

        # Fila 3: Líneas
        for idx in range(3):
            cell = firma_table.rows[2].cells[idx]
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            run = para.add_run('_' * 30)
            run.font.name = 'Gisha'
            run.font.size = Pt(8)

        # INFORMACIÓN DEL EMPLEADO - Como tabla para poder poner fondo
        info_header_table = document.add_table(rows=1, cols=1)
        info_header_table.style = 'Table Grid'
        info_header_cell = info_header_table.rows[0].cells[0]
        info_title = info_header_cell.paragraphs[0]
        info_title.space_before = Pt(0)
        info_title.space_after = Pt(0)
        run = info_title.add_run('INFORMACIÓN DEL EMPLEADO')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.bold = True
        info_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._set_cell_background(info_header_cell, 'D9D9D9')

        # Tabla de información del empleado
        campos = [
            'CIUDAD:', 'CARGO :', 'FECHA DE INGRESO:', 'SALARIO:',
            'MANTENIMIENTO DE VEHICULO', 'CEDULA:', 'EXPEDIDA EN:',
            'NOMBRE COMPLETO:', 'FECHA DE NACIMIENTO :', 'LUGAR DE NACIMIENTO:',
            'DIRECCIÓN:', 'BARRIO:', 'CIUDAD:', 'CELULAR:',
            'TELEFONO FIJO:', 'NUMERO ADICIONAL DE CONTACTO', 'EPS :',
            'PENSIÓN:', 'CESANTIAS:', 'CAJA DE COMPENSACIÓN:',
            'N° DE PERSONAS A CARGO :', 'N° HIJOS:', 'ESTADO CIVIL :',
            'CORREO ELECTRÓNICO:', 'FORMACIÓN ACADÉMICA'
        ]

        for campo in campos:
            row_table = document.add_table(rows=1, cols=2)
            row_table.style = 'Table Grid'

            label_cell = row_table.rows[0].cells[0]
            label_para = label_cell.paragraphs[0]
            label_para.space_before = Pt(0)
            label_para.space_after = Pt(0)
            label_run = label_para.add_run(campo)
            label_run.font.name = 'Gisha'
            label_run.font.size = Pt(7)
            label_run.bold = True
            label_cell.width = Inches(2.5)

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Reporte_Ingreso_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename
