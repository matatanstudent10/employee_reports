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
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso09(models.Model):
    _inherit = 'hr.employee'

    @api.model
    def _meses_dict(self):
        return {
            1: 'enero', 2: 'febrero', 3: 'marzo', 4: 'abril',
            5: 'mayo', 6: 'junio', 7: 'julio', 8: 'agosto',
            9: 'septiembre', 10: 'octubre', 11: 'noviembre', 12: 'diciembre'
        }

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        fecha_terminacion = ""
        meses = self._meses_dict()
        if self.contract_id and self.contract_id.date_end:
            fecha_fin = self.contract_id.date_end
            fecha_terminacion = f"{fecha_fin.day} de {meses[fecha_fin.month]} de {fecha_fin.year}"
        else:
            fecha_terminacion = "próximamente"

        variables = {
            'fecha_terminacion': fecha_terminacion,
        }

        texto_reemplazado = text
        for var_name, var_value in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{var_name}}}', var_value)

        return {
            'texto': texto_reemplazado,
            'variables': variables
        }

    def _add_formatted_paragraph(self, document, text, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                  font_name='Gisha', font_size=12, space_before=0, space_after=12,
                                  bold=False, italic=False):
        """Agregar párrafo con formato."""
        paragraph = document.add_paragraph()
        paragraph.alignment = alignment
        paragraph.paragraph_format.space_before = Pt(space_before)
        paragraph.paragraph_format.space_after = Pt(space_after)
        run = paragraph.add_run(text)
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.bold = bold
        run.italic = italic

    def _add_logo_header(self, document):
        """Agregar logo en la parte superior del documento."""
        logo_paragraph = document.add_paragraph()
        logo_paragraph.paragraph_format.space_before = Pt(0)
        logo_paragraph.paragraph_format.space_after = Pt(24)

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(2.5))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                # Si no hay logo, mostrar nombre de la empresa
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Gisha'
                run.font.size = Pt(14)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Gisha'
            run.font.size = Pt(14)
            run.font.bold = True

    def generate_reporte_ingreso_09_docx(self):
        """Genera el documento Word de Carta de Prorroga."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.2)
        section.right_margin = Inches(1.2)

        # ===== LOGO =====
        self._add_logo_header(document)

        # ===== FECHA =====
        fecha_actual = datetime.now()
        meses = self._meses_dict()
        ciudad = self.company_id.city or 'Medellín'
        fecha_texto = f"{ciudad}, {fecha_actual.day} de {meses[fecha_actual.month]} de {fecha_actual.year}"
        self._add_formatted_paragraph(document, fecha_texto, space_after=24)

        # ===== SEÑOR (A) Y NOMBRE EMPLEADO =====
        self._add_formatted_paragraph(document, "Señor (a):", font_size=15, space_before=24, space_after=0)
        self._add_formatted_paragraph(document, self.name or 'NOMBRE EMPLEADO', font_size=15,
                                      space_before=0, space_after=0, bold=True, italic=True)
        self._add_formatted_paragraph(document, "Ciudad", font_size=15, space_before=0, space_after=24)

        document.add_paragraph()

        # ===== RESPETADO SEÑOR =====
        template_respetado = self.env['employee.report.template'].get_template_config(
            'ingreso_cartas_prorroga_respetado',
            default_text='Respetado Señor:',
            default_font='Gisha',
            default_size=12
        )
        self._add_formatted_paragraph(document, template_respetado['text'],
                                      font_name=template_respetado['font_name'],
                                      font_size=template_respetado['font_size'],
                                      space_before=24, space_after=12)

        document.add_paragraph()

        # ===== MENSAJE PRINCIPAL CON FECHA DE TERMINACIÓN =====
        template_mensaje = self.env['employee.report.template'].get_template_config(
            'ingreso_cartas_prorroga_mensaje',
            default_text='Se le informa que su contrato de trabajo se le termina el próximo {fecha_terminacion}.',
            default_font='Gisha',
            default_size=12
        )

        mensaje_reemplazado = self._replace_variables_in_text(template_mensaje['text'])
        self._add_formatted_paragraph(document, mensaje_reemplazado['texto'],
                                      alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                                      font_name=template_mensaje['font_name'],
                                      font_size=template_mensaje['font_size'],
                                      space_before=0, space_after=24)

        document.add_paragraph()
        document.add_paragraph()

        # ===== GRACIAS =====
        template_gracias = self.env['employee.report.template'].get_template_config(
            'ingreso_cartas_prorroga_gracias',
            default_text='Por sus servicios, gracias.',
            default_font='Gisha',
            default_size=12
        )

        self._add_formatted_paragraph(document, template_gracias['text'],
                                      font_name=template_gracias['font_name'],
                                      font_size=template_gracias['font_size'],
                                      space_before=0, space_after=72)

        document.add_paragraph()

        # ===== FIRMA: NOMBRE =====
        template_firma_nombre = self.env['employee.report.template'].get_template_config(
            'ingreso_cartas_prorroga_firma_nombre',
            default_text='LAURA RODRIGUEZ PADILLA',
            default_bold_words=['LAURA RODRIGUEZ PADILLA'],
            default_font='Gisha',
            default_size=12
        )

        self._add_formatted_paragraph(document, template_firma_nombre['text'],
                                      font_name=template_firma_nombre['font_name'],
                                      font_size=template_firma_nombre['font_size'],
                                      space_before=48, space_after=0, bold=True, italic=True)

        # ===== FIRMA: CARGO =====
        template_firma_cargo = self.env['employee.report.template'].get_template_config(
            'ingreso_cartas_prorroga_firma_cargo',
            default_text='Directora de Gestión Humana',
            default_font='Gisha',
            default_size=12
        )

        self._add_formatted_paragraph(document, template_firma_cargo['text'],
                                      font_name=template_firma_cargo['font_name'],
                                      font_size=template_firma_cargo['font_size'],
                                      space_before=0, space_after=0, italic=True)

        # Guardar en memoria y retornar
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Carta_Prorroga_{safe_name}.docx"
        return buffer.read(), filename
