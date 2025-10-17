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


class ReporteIngreso13(models.Model):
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

    def _add_header_ingreso_13(self, section, title):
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
        run = right_paragraph.add_run('Código: FGH-25\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = True
        run = right_paragraph.add_run('Fecha de vigencia:\n04/08/2025')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_reporte_ingreso_13_docx(self):
        """Genera el documento Word de Carta Reserva Confidencialidad."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.2)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.header_distance = Inches(0.25)

        self._add_header_ingreso_13(section, 'CARTA RESERVA CONFIDENCIALIDAD')

        # Información del empleado
        info_table = document.add_table(rows=4, cols=2)
        info_table.style = 'Table Grid'

        labels = ['Nombre:', 'Identificación:', 'Cargo:', 'Fecha de Ingreso:']
        values = [
            self.name or '',
            self.identification_id or '',
            self.job_id.name if self.job_id else '',
            self.contract_id.date_start.strftime('%d/%m/%Y') if self.contract_id and self.contract_id.date_start else ''
        ]

        for idx, (label, value) in enumerate(zip(labels, values)):
            cell = info_table.rows[idx].cells[0]
            cell.text = label
            cell.paragraphs[0].runs[0].font.bold = True
            cell.paragraphs[0].runs[0].font.size = Pt(10)
            cell.paragraphs[0].runs[0].font.name = 'Gisha'
            self._set_cell_background(cell, 'D9D9D9')

            info_table.rows[idx].cells[1].text = value
            info_table.rows[idx].cells[1].paragraphs[0].runs[0].font.size = Pt(8)
            info_table.rows[idx].cells[1].paragraphs[0].runs[0].font.name = 'Gisha'

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Carta_Reserva_Confidencialidad_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename
