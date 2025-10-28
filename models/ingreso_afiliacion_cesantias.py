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


class HrEmployeeAfiliacionCesantias(models.Model):
    _inherit = 'hr.employee'

    def _get_meses_dict(self):
        """Retorna diccionario de meses en español."""
        return {
            1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
            5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
            9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
        }

    def _add_header_afiliacion_cesantias(self, section):
        """Agregar encabezado al documento usando plantilla escalable."""
        header = section.header
        header_para = header.paragraphs[0]

        # Obtener configuración de plantilla para el encabezado
        template_config = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_cesantias_header',
            default_text='Solicitud afiliacion AFC',
            default_font='Gisha',
            default_size=12
        )

        # Agregar el encabezado al documento
        header_run = header_para.add_run(template_config['text'])
        header_run.font.name = template_config['font_name']
        header_run.font.size = Pt(template_config['font_size'])
        header_run.font.color.rgb = RGBColor(0, 0, 0)
        header_run.font.bold = True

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

    def generate_reporte_ingreso_07_docx(self):
        """
        Genera el documento Word de Solicitud de Afiliación a AFC (Administradora de Fondos de Cesantía).

        Utiliza plantillas escalables agrupadas por secciones lógicas.
        Cada sección mantiene su estructura visual mientras permite personalización desde Odoo.

        Returns:
            tuple: (bytes del documento, nombre del archivo)
        """
        self.ensure_one()

        # Crear documento
        document = Document()
        section = document.sections[0]

        # Configurar márgenes
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

        # Agregar encabezado
        self._add_header_afiliacion_cesantias(section)

        # ===== FECHA =====
        fecha_hoy = datetime.now()
        meses = self._get_meses_dict()
        ciudad = self.address_id.city or 'Medellín'
        fecha_formateada = f'{ciudad}, {fecha_hoy.day:02d} de {meses[fecha_hoy.month]} del {fecha_hoy.year}'

        p_fecha = document.add_paragraph()
        run = p_fecha.add_run(fecha_formateada)
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(255, 0, 0)

        # Espacios
        document.add_paragraph()
        document.add_paragraph()

        # ===== SECCIÓN 2: DESTINATARIO (TODO JUNTO) =====
        template_dest = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_cesantias_destinatario',
            default_text='Señores\n{empresa_nombre}\n{ciudad_nombre}',
            default_bold_words=['{empresa_nombre}'],
            default_font='Gisha',
            default_size=12
        )

        # Reemplazar variables en el texto
        dest_reemplazado = self._replace_variables_in_text(template_dest['text'])

        # Procesar palabras en negrita (reemplazar placeholders por valores reales)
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
            'ingreso_afiliacion_cesantias_asunto',
            default_text='Asunto: Solicitud afiliacion a AFC',
            default_bold_words=['Asunto:', 'AFC'],
            default_font='Gisha',
            default_size=12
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
            'ingreso_afiliacion_cesantias_saludo',
            default_text='Cordial saludo',
            default_font='Gisha',
            default_size=12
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
            'ingreso_afiliacion_cesantias_certificacion',
            default_text='Yo {nombre} con cédula de ciudadanía {cedula} certifico que no tengo AFC y deseo afiliarme en la AFC ___________________________________',
            default_bold_words=['{nombre}', '{cedula}', 'AFC'],
            default_font='Gisha',
            default_size=12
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

        # ===== SECCIÓN 6: DESPEDIDA =====
        template_despedida = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_cesantias_despedida',
            default_text='Cordial saludo',
            default_font='Gisha',
            default_size=12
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

        # ===== SECCIÓN 7: FIRMA (LÍNEA + C.C) =====
        template_firma = self.env['employee.report.template'].get_template_config(
            'ingreso_afiliacion_cesantias_firma',
            default_text='__________________________________________________________________\n\nC.C',
            default_bold_words=['C.C'],
            default_font='Gisha',
            default_size=12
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

        # ===== GUARDAR DOCUMENTO =====
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Solicitud_Afiliacion_AFC_{safe_name}.docx"

        return buffer.read(), filename
