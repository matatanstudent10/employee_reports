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
import tempfile
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso06(models.Model):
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

    def _add_header_ingreso_06(self, section, title):
        """Agregar encabezado con logo y título."""
        header = section.header
        # Crear tabla con 3 columnas (logo / centro / código)
        header_table = header.add_table(rows=1, cols=3, width=Inches(7.7))
        header_table.autofit = False

        # Logo izquierda
        left_cell = header_table.rows[0].cells[0]
        left_cell.width = Inches(1.8)
        logo_paragraph = left_cell.paragraphs[0]

        try:
            if self.company_id and self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                # usar tempfile para evitar colisiones
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
                try:
                    tmp.write(logo_data)
                    tmp.flush()
                    run = logo_paragraph.add_run()
                    run.add_picture(tmp.name, width=Inches(1.3))
                finally:
                    tmp.close()
                    try:
                        os.remove(tmp.name)
                    except Exception:
                        pass
            else:
                run = logo_paragraph.add_run(self.company_id.name or 'EMPRESA')
                run.font.name = 'Gisha'
                run.font.size = Pt(10)
                run.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo en encabezado: {e}')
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

        # Código / info derecha
        # right_cell = header_table.rows[0].cells[2]
        # right_cell.width = Inches(1.5)
        # right_paragraph = right_cell.paragraphs[0]
        # right_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        # run = right_paragraph.add_run('Código: FGH-18\n')
        # run.font.name = 'Gisha'
        # run.font.size = Pt(8)
        # run.bold = True

        # Aquí colocamos la fecha de vigencia o info adicional; la dejamos dinámica:
        # run = right_paragraph.add_run(f'Fecha de vigencia:\n{datetime.now().strftime("%d/%m/%Y")}')
        # run.font.name = 'Gisha'
        # run.font.size = Pt(7)

    def _add_footer_ingreso_06(self, section):
        """Agregar pie de página con versión y fecha de impresión (actual)."""
        footer = section.footer
        # Asegurarnos de que exista al menos un párrafo
        if not footer.paragraphs:
            footer_para = footer.add_paragraph()
        else:
            footer_para = footer.paragraphs[0]
        footer_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        # fecha_impresion = datetime.now().strftime("%d/%m/%Y")
        # texto_footer = f"Versión 04 - Fecha: {fecha_impresion}"
        texto_footer = f"Versión 04"
        run = footer_para.add_run(texto_footer)
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

    @api.model
    def _meses_dict(self):
        return {
            1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
            5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
            9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
        }

    def generate_reporte_ingreso_06_docx(self):
        """Genera el documento Word de Solicitud de Afiliación a AFP."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        # Tamaño carta y márgenes similares a la imagen
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.2)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        section.header_distance = Inches(0.25)
        section.footer_distance = Inches(0.5)

        # Header y Footer
        self._add_header_ingreso_06(section, 'AFILIACIÓN PENSIÓN')
        self._add_footer_ingreso_06(section)

        # Fecha en Español arriba a la izquierda (en rojo)
        fecha_hoy = datetime.now()
        meses = self._meses_dict()
        fecha_formateada = f"Ciudad, {fecha_hoy.day:02d} de {meses[fecha_hoy.month]} de {fecha_hoy.year}"

        fecha_para = document.add_paragraph()
        run = fecha_para.add_run(fecha_formateada)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)  # Rojo

        # Espaciado
        document.add_paragraph()
        document.add_paragraph()

        # Señores / Empresa / Ciudad
        senores_para = document.add_paragraph()
        run = senores_para.add_run('Señores')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        empresa_para = document.add_paragraph()
        run = empresa_para.add_run('EMPAQUETADURAS Y EMPAQUES S.A.')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        ciudad_para = document.add_paragraph()
        run = ciudad_para.add_run('La ciudad')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()
        document.add_paragraph()

        # Asunto
        asunto_para = document.add_paragraph()
        run1 = asunto_para.add_run('Asunto: ')
        run1.font.name = 'Gisha'
        run1.font.size = Pt(11)
        run1.bold = True
        run2 = asunto_para.add_run('Solicitud afiliación a AFP')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(11)

        document.add_paragraph()

        # Saludo
        saludo_para = document.add_paragraph()
        run = saludo_para.add_run('Cordial saludo.')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()
        document.add_paragraph()

        # Cuerpo de la carta (nombre, cedula y AFP — con espacios subrayados simulados con guiones bajos)
        cuerpo_para = document.add_paragraph()
        run1 = cuerpo_para.add_run('Yo ')
        run1.font.name = 'Gisha'
        run1.font.size = Pt(11)

        # Si tienes datos reales los puedes insertar en lugar de los guiones bajos
        run2 = cuerpo_para.add_run('_' * 50)
        run2.font.name = 'Gisha'
        run2.font.size = Pt(11)

        run3 = cuerpo_para.add_run(' con cédula de ciudadanía ')
        run3.font.name = 'Gisha'
        run3.font.size = Pt(11)

        run4 = cuerpo_para.add_run('_' * 20)
        run4.font.name = 'Gisha'
        run4.font.size = Pt(11)

        run5 = cuerpo_para.add_run(' certifico que no tengo AFP y deseo afiliarme en la AFP ')
        run5.font.name = 'Gisha'
        run5.font.size = Pt(11)

        run6 = cuerpo_para.add_run('_' * 25)
        run6.font.name = 'Gisha'
        run6.font.size = Pt(11)

        run7 = cuerpo_para.add_run('.')
        run7.font.name = 'Gisha'
        run7.font.size = Pt(11)

        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # Despedida
        despedida_para = document.add_paragraph()
        run = despedida_para.add_run('Cordialmente.')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # Línea de firma
        firma_para = document.add_paragraph()
        run = firma_para.add_run('_' * 25)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # C.C
        cc_para = document.add_paragraph()
        run = cc_para.add_run('C.C')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        # Guardar en memoria y retornar bytes + filename
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Solicitud_Afiliacion_AFP_{safe_name}.docx"
        return buffer.read(), filename
