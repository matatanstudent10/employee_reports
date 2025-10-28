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


class ReporteSalida01(models.Model):
    _inherit = 'hr.employee'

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

    def _add_header_salida_01(self, section):
        """Agregar encabezado con logo, titulo y codigo."""
        header = section.header
        header_table = header.add_table(rows=1, cols=3, width=Inches(7.5))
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
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Gisha'
                run.font.size = Pt(8)
                run.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Gisha'
            run.font.size = Pt(8)
            run.bold = True

        # Titulo centro
        center_cell = header_table.rows[0].cells[1]
        center_cell.width = Inches(4.0)
        center_paragraph = center_cell.paragraphs[0]
        center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = center_paragraph.add_run("LISTA DE CHEQUEO DE RETIRO  DE\nEMPRESA")
        run.bold = True
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)

        # Codigo derecha
        right_cell = header_table.rows[0].cells[2]
        right_cell.width = Inches(1.7)
        right_paragraph = right_cell.paragraphs[0]
        right_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = right_paragraph.add_run('Codigo: FGH-24\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = False
        run = right_paragraph.add_run('Fecha Vigencia: 20 de septiembre de 2023.')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_reporte_salida_01_docx(self):
        """Genera el documento Word de Lista de Chequeo de Retiro de Empresa."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        # Margenes tipo estrecho (narrow)
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.header_distance = Inches(0.2)

        self._add_header_salida_01(section)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # TABLA DE INFORMACION DEL EMPLEADO
        info_table = document.add_table(rows=4, cols=2)
        info_table.style = 'Table Grid'

        # Ajustar anchos de columnas: label pequeño, valor grande
        for row in info_table.rows:
            row.cells[0].width = Inches(1.2)  # Label mas pequeño
            row.cells[1].width = Inches(6.3)  # Valor mas grande

        labels = ['Nombre :', 'Cedula:', 'Ciudad:', 'Cargo:']
        values = [
            self.name or '',
            self.identification_id or '',
            self.work_location_id.name or '',
            self.job_id.name if self.job_id else ''
        ]

        for idx, (label, value) in enumerate(zip(labels, values)):
            cell_label = info_table.rows[idx].cells[0]
            p = cell_label.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(label)
            run.font.name = 'Gisha'
            run.font.size = Pt(10)
            run.font.bold = True

            cell_value = info_table.rows[idx].cells[1]
            cell_value.text = value

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # TABLA DE DOCUMENTOS
        doc_table = document.add_table(rows=15, cols=3)
        doc_table.style = 'Table Grid'

        # Ajustar anchos de columnas: documento grande, checkbox y N/A pequeños
        for row in doc_table.rows:
            row.cells[0].width = Inches(6.2)  # Documento mas grande
            row.cells[1].width = Inches(0.5)  # Checkbox pequeño
            row.cells[2].width = Inches(0.8)  # N/A pequeño

        # Header de la tabla
        header_cells = doc_table.rows[0].cells
        header_cells[0].text = 'Documento'
        header_cells[1].text = chr(0x2611)  # Checkbox symbol
        header_cells[2].text = 'N/A'

        for cell in header_cells:
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            if cell.paragraphs[0].runs:
                cell.paragraphs[0].runs[0].font.name = 'Gisha'
                cell.paragraphs[0].runs[0].font.size = Pt(10)
                cell.paragraphs[0].runs[0].font.bold = True

        # Items de documentos
        documentos = [
            "Documento de finalizacion relacion laboral (Carta de renuncia, terminacion de contrato: u otro)",
            "Retiro de la ARL",
            "Paz y Salvo debidamente diligenciado",
            "Pago de los ultimos tres meses de seguridad social",
            "Carta para examenes de retiro",
            "Carta para subsidio al desempleo",
            "Carta para retiro de cesantias",
            "Carta laboral de retiro",
            "Liquidacion de contrato",
            "Soporte de pagos realizados por la empresa de las deducciones de la liquidacion (cuota de banco, embargos, fondo de empleados, etc.)",
            "Hoja de salario",
            "Formato de entrega de dotacion",
            "Soporte de retiro EPS",
            "Entrevista de retiros, si aplica"
        ]

        for idx, doc in enumerate(documentos):
            row = doc_table.rows[idx + 1]

            # Columna de documento
            cell_doc = row.cells[0]
            p = cell_doc.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(doc)
            run.font.name = 'Gisha'
            run.font.size = Pt(10)

            # Columna checkbox (vacia)
            cell_check = row.cells[1]
            cell_check.text = ''

            # Columna N/A (vacia)
            cell_na = row.cells[2]
            cell_na.text = ''

        # Espaciado
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(4)
        p_space.paragraph_format.space_after = Pt(4)

        # SECCION VALIDA
        p_valida = document.add_paragraph()
        run = p_valida.add_run("Valida")
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.font.bold = True

        # Linea para firma
        p_linea = document.add_paragraph()
        p_linea.paragraph_format.space_before = Pt(20)
        run = p_linea.add_run("_" * 50)
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Espaciado
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(4)
        p_space.paragraph_format.space_after = Pt(4)

        # SECCION OBSERVACIONES
        p_obs = document.add_paragraph()
        run = p_obs.add_run("Observaciones:")
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.font.bold = True

        # Bullet 1
        p_bullet1 = document.add_paragraph()
        p_bullet1.paragraph_format.space_before = Pt(2)
        p_bullet1.paragraph_format.space_after = Pt(2)
        run = p_bullet1.add_run("• El personal que se desempeno como Aprendiz no le aplica los siguientes documentos: Carta para retiro de cesantias, hoja de salario, Carta de subsidio al desempleo y la liquidacion definitiva se entendera como pagos pendientes del aprendiz la hora de su finalizacion de practica o retiro.")
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Bullet 2
        p_bullet2 = document.add_paragraph()
        p_bullet2.paragraph_format.space_before = Pt(2)
        p_bullet2.paragraph_format.space_after = Pt(2)
        run = p_bullet2.add_run("• Todos los anteriormente descritos deben estar debidamente firmados con numero de documento de identidad.")
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Espaciado para version
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(6)
        p_space.paragraph_format.space_after = Pt(2)

        # VERSION 06 en esquina inferior derecha
        p_version = document.add_paragraph()
        p_version.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = p_version.add_run("Version 06")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Lista_Chequeo_Retiro_{safe_name}.docx"
        return buffer.read(), filename

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'employee_name': str(self.name or ''),
            'employee_id': str(self.identification_id or ''),
            'company_name': str(self.company_id.name or ''),
            'work_location': str(self.work_location_id.name or '') if self.work_location_id else '',
            'job_title': str(self.job_id.name or '') if self.job_id else '',
        }
        texto_reemplazado = text
        for variable, valor in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{{{variable}}}}}', valor)
        return {'texto': texto_reemplazado, 'variables': variables}

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """Procesa palabras en negrita después de la sustitución de variables."""
        if not bold_words_str:
            return []
        bold_words_list = [word.strip() for word in bold_words_str.split(',')]
        processed_bold = []
        for word in bold_words_list:
            if word.startswith('{{') and word.endswith('}}'):
                var_name = word[2:-2]
                if var_name in variables:
                    processed_bold.append(variables[var_name])
            else:
                processed_bold.append(word)
        return processed_bold

    def _add_formatted_paragraph(self, document, text, bold_words=None,
                                alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                font_name='Gisha', font_size=10,
                                space_before=0, space_after=6, bold=False):
        """Agregar párrafo con formato."""
        p = document.add_paragraph()
        p.alignment = alignment
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)

        if bold_words is None:
            bold_words = []

        if not text:
            return

        bold_words_lower = [word.lower() for word in bold_words] if bold_words else []
        import re
        parts = re.split(r'(\s+)', text)

        for part in parts:
            if not part:
                continue
            is_bold = any(word.lower() in part.lower() for word in bold_words_lower) if bold_words else False
            run = p.add_run(part)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = is_bold or bold

        return p
