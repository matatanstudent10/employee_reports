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

    def _replace_variables_in_text(self, text):
        """
        Reemplaza variables de plantilla con valores reales del empleado.

        Variables soportadas:
        - {nombre}: Nombre del empleado
        - {cedula}: Cédula del empleado
        - {empresa_nombre}: Nombre de la empresa
        - {ciudad_nombre}: Ciudad del empleado

        Args:
            text (str): Texto con placeholders

        Returns:
            dict: {
                'texto': Texto con variables reemplazadas,
                'variables': {variable: valor} para identificar qué fue reemplazado
            }
        """
        variables = {
            'nombre': str(self.name or '_______________'),
            'cedula': str(self.identification_id or '_______________'),
            'empresa_nombre': str(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.'),
            'ciudad_nombre': str(self.address_id.city or 'La ciudad')
        }

        texto_reemplazado = text
        for var_name, var_value in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{var_name}}}', var_value)

        return {
            'texto': texto_reemplazado,
            'variables': variables
        }

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """
        Procesa palabras en negrita después de la sustitución de variables.

        Si una palabra en negrita era un placeholder como {nombre}, la convierte
        al valor real. Si es un valor estático, la mantiene igual.

        Args:
            bold_words_str (str): Cadena separada por comas de palabras a negrita
            variables (dict): Diccionario de variable_name -> variable_value

        Returns:
            list: Lista de palabras que deben estar en negrita
        """
        if not bold_words_str:
            return []

        bold_words_raw = [w.strip() for w in bold_words_str.split(',') if w.strip()]
        bold_words_final = []

        for word in bold_words_raw:
            # Si la palabra es un placeholder, reemplazarlo con el valor real
            if word.startswith('{') and word.endswith('}'):
                var_name = word[1:-1]
                if var_name in variables:
                    bold_words_final.append(variables[var_name])
                else:
                    bold_words_final.append(word)
            else:
                # Es una palabra estática, mantenerla igual
                bold_words_final.append(word)

        return bold_words_final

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

        # Header y Footer - obtener desde plantilla
        template_header = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_encabezado',
            default_text='AFILIACIÓN PENSIÓN',
            default_font='Gisha',
            default_size=14
        )
        self._add_header_ingreso_06(section, template_header['text'])
        self._add_footer_ingreso_06(section)

        # Fecha en Español arriba a la izquierda (en rojo)
        fecha_hoy = datetime.now()
        meses = self._meses_dict()
        ciudad = self.address_id.city or 'La ciudad'
        fecha_formateada = f"{ciudad}, {fecha_hoy.day:02d} de {meses[fecha_hoy.month]} de {fecha_hoy.year}"

        fecha_para = document.add_paragraph()
        run = fecha_para.add_run(fecha_formateada)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)  # Rojo

        # Espaciado
        document.add_paragraph()
        document.add_paragraph()

        # ===== SECCIÓN 2: DESTINATARIO (TODO JUNTO) =====
        template_dest = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_destinatario',
            default_text='Señores\n{empresa_nombre}\n{ciudad_nombre}',
            default_bold_words=['{empresa_nombre}'],
            default_font='Gisha',
            default_size=11
        )

        # Reemplazar variables en el texto
        dest_reemplazado = self._replace_variables_in_text(template_dest['text'])

        # Procesar palabras en negrita
        bold_words_dest = self._process_bold_words_after_substitution(
            template_dest['bold_words'][0] if template_dest['bold_words'] else '',
            dest_reemplazado['variables']
        )

        # Agregar sección destinatario como bloque único
        self._add_formatted_paragraph(
            document,
            dest_reemplazado['texto'],
            bold_words=bold_words_dest,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            font_name=template_dest['font_name'],
            font_size=template_dest['font_size'],
            space_before=0,
            space_after=12
        )

        # Espacios
        document.add_paragraph()
        document.add_paragraph()

        # ===== SECCIÓN 3: ASUNTO =====
        template_asunto = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_asunto',
            default_text='Asunto: Solicitud afiliación a AFP',
            default_bold_words=['Asunto:', 'AFP'],
            default_font='Gisha',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_asunto['text'],
            bold_words=template_asunto['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            font_name=template_asunto['font_name'],
            font_size=template_asunto['font_size'],
            space_before=0,
            space_after=12
        )

        # Espacio
        document.add_paragraph()

        # ===== SECCIÓN 4: SALUDO INICIAL =====
        template_saludo = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_saludo',
            default_text='Cordial saludo.',
            default_font='Gisha',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_saludo['text'],
            bold_words=template_saludo['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            font_name=template_saludo['font_name'],
            font_size=template_saludo['font_size'],
            space_before=0,
            space_after=12
        )

        # Espacios
        document.add_paragraph()
        document.add_paragraph()

        # ===== SECCIÓN 5: PÁRRAFO PRINCIPAL - CERTIFICACIÓN =====
        template_cert = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_certificacion',
            default_text='Yo {nombre} con cédula de ciudadanía {cedula} certifico que no tengo AFP y deseo afiliarme en la AFP ___________________________________',
            default_bold_words=['{nombre}', '{cedula}', 'AFP'],
            default_font='Gisha',
            default_size=11
        )

        # Reemplazar variables
        cert_reemplazado = self._replace_variables_in_text(template_cert['text'])

        # Procesar palabras en negrita
        bold_words_cert = []
        if template_cert['bold_words']:
            for palabra in template_cert['bold_words']:
                bold_words_cert.extend(
                    self._process_bold_words_after_substitution(palabra, cert_reemplazado['variables'])
                )

        # Agregar párrafo formateado
        self._add_formatted_paragraph(
            document,
            cert_reemplazado['texto'],
            bold_words=bold_words_cert,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_cert['font_name'],
            font_size=template_cert['font_size'],
            space_before=0,
            space_after=12
        )

        # Espacios
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # ===== SECCIÓN 6: DESPEDIDA =====
        template_despedida = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_despedida',
            default_text='Cordialmente.',
            default_font='Gisha',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_despedida['text'],
            bold_words=template_despedida['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            font_name=template_despedida['font_name'],
            font_size=template_despedida['font_size'],
            space_before=0,
            space_after=12
        )

        # Espacios
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # ===== SECCIÓN 7: FIRMA (LÍNEA + C.C) =====
        template_firma = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_pension_firma',
            default_text='_________________________\n\nC.C',
            default_bold_words=['C.C'],
            default_font='Gisha',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_firma['text'],
            bold_words=template_firma['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            font_name=template_firma['font_name'],
            font_size=template_firma['font_size'],
            space_before=0,
            space_after=0
        )

        # Guardar en memoria y retornar bytes + filename
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Solicitud_Afiliacion_AFP_{safe_name}.docx"
        return buffer.read(), filename
