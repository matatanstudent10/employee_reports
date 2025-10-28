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
import re
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso11(models.Model):
    _inherit = 'hr.employee'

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
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Arial'
                run.font.size = Pt(14)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Arial'
            run.font.size = Pt(14)
            run.font.bold = True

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
        - {nombre_empleado}: Nombre del empleado
        - {fecha_dia}: Día actual
        - {fecha_mes}: Mes actual en texto
        - {fecha_anio}: Año actual

        Args:
            text (str): Texto con placeholders

        Returns:
            dict: {
                'texto': Texto con variables reemplazadas,
                'variables': {variable: valor} para identificar qué fue reemplazado
            }
        """
        fecha_hoy = datetime.now()
        meses = self._meses_dict()

        variables = {
            'nombre_empleado': str(self.name or '_______________'),
            'fecha_dia': str(fecha_hoy.day),
            'fecha_mes': meses[fecha_hoy.month],
            'fecha_anio': str(fecha_hoy.year)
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

        Si una palabra en negrita era un placeholder como {nombre_empleado}, la convierte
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

    def _add_formatted_paragraph(self, document, text, bold_words=None, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                  font_name='Arial', font_size=11, space_before=0, space_after=12):
        """
        Agregar párrafo con formato y palabras en negrita.

        Args:
            document: Documento Word
            text (str): Texto del párrafo
            bold_words (list): Lista de palabras que deben estar en negrita
            alignment: Alineación del párrafo
            font_name (str): Nombre de la fuente
            font_size (int): Tamaño de la fuente en puntos
            space_before (int): Espacio antes del párrafo
            space_after (int): Espacio después del párrafo
        """
        if bold_words is None:
            bold_words = []

        paragraph = document.add_paragraph()
        paragraph.alignment = alignment
        paragraph.paragraph_format.space_before = Pt(space_before)
        paragraph.paragraph_format.space_after = Pt(space_after)

        # Si no hay palabras en negrita, agregar todo el texto normal
        if not bold_words:
            run = paragraph.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            return

        # Dividir el texto por palabras en negrita
        remaining_text = text
        for bold_word in bold_words:
            if bold_word in remaining_text:
                # Encontrar la posición de la palabra
                idx = remaining_text.find(bold_word)
                # Agregar texto antes de la palabra (normal)
                if idx > 0:
                    run = paragraph.add_run(remaining_text[:idx])
                    run.font.name = font_name
                    run.font.size = Pt(font_size)
                # Agregar la palabra (negrita)
                run = paragraph.add_run(bold_word)
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.bold = True
                # Actualizar texto restante
                remaining_text = remaining_text[idx + len(bold_word):]

        # Agregar texto restante
        if remaining_text:
            run = paragraph.add_run(remaining_text)
            run.font.name = font_name
            run.font.size = Pt(font_size)

    def generate_reporte_ingreso_11_docx(self):
        """Genera el documento Word de Condiciones de Uso de Computadores."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

        # ===== LOGO =====
        self._add_logo_header(document)

        # ===== SECCIÓN 1: TÍTULO PRINCIPAL =====
        template_titulo = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_titulo',
            default_text='CONDICIONES DE USO DE LOS COMPUTADORES DE LA EMPRESA',
            default_bold_words=['CONDICIONES DE USO DE LOS COMPUTADORES DE LA EMPRESA'],
            default_font='Arial',
            default_size=12
        )

        titulo_paragraph = document.add_paragraph()
        titulo_paragraph.paragraph_format.space_before = Pt(24)
        titulo_paragraph.paragraph_format.space_after = Pt(24)
        titulo_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_titulo = titulo_paragraph.add_run(template_titulo['text'])
        run_titulo.font.name = template_titulo['font_name']
        run_titulo.font.size = Pt(template_titulo['font_size'])
        run_titulo.font.bold = True

        # ===== SECCIÓN 2: PÁRRAFO USO DE EQUIPOS =====
        template_uso = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_uso_equipos',
            default_text='El empleado ha recibido como herramienta de trabajo un equipo de computo el cual contiene un SOFTWARE que pertenece a la empresa y que cumple con las disposiciones de ley. El empleado no esta autorizado para incorporar a los equipos de la empresa, ningun SOFTWARE diferente a los que ya ha incorporado la compania, debidamente autorizados y bajo las normas vigentes.',
            default_bold_words=['SOFTWARE'],
            default_font='Arial',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_uso['text'],
            bold_words=template_uso['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_uso['font_name'],
            font_size=template_uso['font_size'],
            space_before=0,
            space_after=12
        )

        # ===== SECCIÓN 3: PÁRRAFO INVESTIGACIÓN =====
        template_invest = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_investigacion',
            default_text='Si se presentare una investigacion administrativa a la empresa y se encontrare en dicho equipo irregularidades que conduzcan a que sea la empresa la investigada, esta podra:',
            default_font='Arial',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_invest['text'],
            bold_words=template_invest['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_invest['font_name'],
            font_size=template_invest['font_size'],
            space_before=0,
            space_after=12
        )

        # ===== SECCIÓN 4: PUNTO 1 (BULLET) =====
        template_punto1 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_punto1',
            default_text='Repetir contra el empleado todos los costos que tuviere que asumir en virtud del mal manejo dado por el empleado a la herramienta de trabajo.',
            default_font='Arial',
            default_size=11
        )

        p1 = document.add_paragraph(template_punto1['text'], style='List Bullet')
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        if p1.runs:
            p1.runs[0].font.name = template_punto1['font_name']
            p1.runs[0].font.size = Pt(template_punto1['font_size'])

        # ===== SECCIÓN 5: PUNTO 2 (BULLET) =====
        template_punto2 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_punto2',
            default_text='Sera causal de despido que el empleado incorporare SOFTWARE no autorizado en el equipo de la empresa con el cual trabaja.',
            default_bold_words=['SOFTWARE'],
            default_font='Arial',
            default_size=11
        )

        p2 = document.add_paragraph(template_punto2['text'], style='List Bullet')
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        if p2.runs:
            p2.runs[0].font.name = template_punto2['font_name']
            p2.runs[0].font.size = Pt(template_punto2['font_size'])

        # ===== SECCIÓN 6: FECHA DE FIRMA =====
        template_fecha = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_fecha_firma',
            default_text='Firman las partes interesadas a los {fecha_dia} dias del mes de {fecha_mes} de {fecha_anio}',
            default_bold_words=['{fecha_dia}', '{fecha_mes}', '{fecha_anio}'],
            default_font='Arial',
            default_size=11
        )

        # Reemplazar variables de fecha
        fecha_reemplazada = self._replace_variables_in_text(template_fecha['text'])

        # Procesar palabras en negrita
        bold_words_fecha = self._process_bold_words_after_substitution(
            ','.join(template_fecha['bold_words']) if template_fecha['bold_words'] else '',
            fecha_reemplazada['variables']
        )

        fecha_paragraph = document.add_paragraph()
        fecha_paragraph.paragraph_format.space_before = Pt(48)
        fecha_paragraph.paragraph_format.space_after = Pt(48)

        remaining_text = fecha_reemplazada['texto']
        for bold_word in bold_words_fecha:
            if bold_word in remaining_text:
                idx = remaining_text.find(bold_word)
                if idx > 0:
                    run = fecha_paragraph.add_run(remaining_text[:idx])
                    run.font.name = template_fecha['font_name']
                    run.font.size = Pt(template_fecha['font_size'])
                    run.font.color.rgb = RGBColor(255, 0, 0)
                run = fecha_paragraph.add_run(bold_word)
                run.font.name = template_fecha['font_name']
                run.font.size = Pt(template_fecha['font_size'])
                run.bold = True
                run.font.color.rgb = RGBColor(255, 0, 0)
                remaining_text = remaining_text[idx + len(bold_word):]

        if remaining_text:
            run = fecha_paragraph.add_run(remaining_text)
            run.font.name = template_fecha['font_name']
            run.font.size = Pt(template_fecha['font_size'])
            run.font.color.rgb = RGBColor(255, 0, 0)

        # ===== TABLA DE FIRMAS (2 COLUMNAS, SIN BORDES) =====
        tabla_firmas = document.add_table(rows=2, cols=2)

        # ===== FIRMA IZQUIERDA: GERENTE =====
        template_firma_gerente = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_firma_gerente',
            default_text='YOJAN MARIA QUINTERO MEJIA\nGEREANTE ADMINISTRATIVA',
            default_bold_words=['YOJAN MARIA QUINTERO MEJIA'],
            default_font='Arial',
            default_size=11
        )

        cell_gerente = tabla_firmas.rows[0].cells[0]
        p_gerente = cell_gerente.paragraphs[0]
        lineas_gerente = template_firma_gerente['text'].split('\n')
        for i, linea in enumerate(lineas_gerente):
            if i > 0:
                p_gerente.add_run('\n')
            run = p_gerente.add_run(linea)
            run.font.name = template_firma_gerente['font_name']
            run.font.size = Pt(template_firma_gerente['font_size'])
            if linea in template_firma_gerente['bold_words']:
                run.bold = True
            run.font.color.rgb = RGBColor(255, 0, 0)

        # ===== FIRMA DERECHA: EMPLEADO =====
        template_firma_emp = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_software_firma_empleado',
            default_text='{nombre_empleado}\nEMPLEADO',
            default_bold_words=['{nombre_empleado}'],
            default_font='Arial',
            default_size=11
        )

        # Reemplazar variables
        firma_emp_reemplazada = self._replace_variables_in_text(template_firma_emp['text'])

        # Procesar palabras en negrita
        bold_words_emp = self._process_bold_words_after_substitution(
            template_firma_emp['bold_words'][0] if template_firma_emp['bold_words'] else '',
            firma_emp_reemplazada['variables']
        )

        cell_emp = tabla_firmas.rows[0].cells[1]
        p_emp = cell_emp.paragraphs[0]
        lineas_emp = firma_emp_reemplazada['texto'].split('\n')
        for i, linea in enumerate(lineas_emp):
            if i > 0:
                p_emp.add_run('\n')
            run = p_emp.add_run(linea)
            run.font.name = template_firma_emp['font_name']
            run.font.size = Pt(template_firma_emp['font_size'])
            if linea in bold_words_emp:
                run.bold = True
            run.font.color.rgb = RGBColor(255, 0, 0)

        # ===== QUITAR BORDES DE LA TABLA =====
        for row in tabla_firmas.rows:
            for cell in row.cells:
                tc = cell._element
                tcPr = tc.get_or_add_tcPr()
                tcBorders = OxmlElement('w:tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                    border = OxmlElement(f'w:{border_name}')
                    border.set(qn('w:val'), 'none')
                    tcBorders.append(border)
                tcPr.append(tcBorders)

        # Guardar en memoria y retornar bytes + filename
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Condiciones_Uso_Computadores_{safe_name}.docx"
        return buffer.read(), filename
