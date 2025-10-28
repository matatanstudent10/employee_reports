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


class ReporteIngreso09(models.Model):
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

    def _add_logo_header(self, document):
        """Agregar logo en la parte superior del documento."""
        logo_paragraph = document.add_paragraph()
        logo_paragraph.paragraph_format.space_before = Pt(0)
        logo_paragraph.paragraph_format.space_after = Pt(12)

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(2.0))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                # Si no hay logo, mostrar nombre de la empresa
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Arial'
                run.font.size = Pt(12)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Arial'
            run.font.size = Pt(12)
            run.font.bold = True

    def _replace_variables_in_text(self, text):
        """
        Reemplaza variables de plantilla con valores reales del empleado.

        Variables soportadas:
        - {nombre_empleado}: Nombre del empleado
        - {cedula}: Cédula del empleado
        - {nombre_representante}: Nombre del representante legal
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
            'nombre_empleado': str(self.name or '_______________'),
            'cedula': str(self.identification_id or '_______________'),
            'nombre_representante': 'YOJAN MARIA QUINTERO MEJIA',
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

    def generate_reporte_ingreso_12_docx(self):
        """Genera el documento Word de Circular - Beneficios no constitutivos de salario."""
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

        # ===== FECHA EN ROJO =====
        fecha_hoy = datetime.now()
        meses = self._meses_dict()
        ciudad = self.address_id.city or 'Medellín'
        fecha_formateada = f"{ciudad}, {fecha_hoy.day:02d} de {meses[fecha_hoy.month]} de {fecha_hoy.year}"

        fecha_para = document.add_paragraph()
        run = fecha_para.add_run(fecha_formateada)
        run.font.name = 'Arial'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)

        document.add_paragraph()

        # ===== SECCIÓN 1: PÁRRAFO INTRODUCTORIO =====
        template_intro = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_no_constitutivo_salario_intro',
            default_text='Los suscritos {nombre_empleado} actuando como empleado y {nombre_representante} actuando como empleador, hemos convenido que de conformidad con el Art. 15 de la Ley 50 de 1990, que subroga el Art. 128 del Código Sustantivo de Trabajo, será considerada para las partes como ingreso no constitutivo de salario, los siguientes beneficios que el patrono otorgue o llegase a otorgar al trabajador a saber:',
            default_bold_words=['{nombre_empleado}', '{nombre_representante}'],
            default_font='Arial',
            default_size=11
        )

        # Reemplazar variables
        intro_reemplazado = self._replace_variables_in_text(template_intro['text'])

        # Procesar palabras en negrita
        bold_words_intro = []
        if template_intro['bold_words']:
            for palabra in template_intro['bold_words']:
                bold_words_intro.extend(
                    self._process_bold_words_after_substitution(palabra, intro_reemplazado['variables'])
                )

        # Agregar párrafo formateado
        self._add_formatted_paragraph(
            document,
            intro_reemplazado['texto'],
            bold_words=bold_words_intro,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_intro['font_name'],
            font_size=template_intro['font_size'],
            space_before=12,
            space_after=12
        )

        document.add_paragraph()

        # ===== SECCIÓN 2: BENEFICIOS (LISTA) =====
        template_beneficios = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_no_constitutivo_salario_beneficios',
            default_text='Alimentación\nAlojamiento\nAguinaldo\nBonificación - periódicas u ocasionales\nMantenimiento de vehículos\nAuxilios generales',
            default_font='Arial',
            default_size=11
        )

        # Procesar beneficios como lista con bullets
        beneficios_lista = [b.strip() for b in template_beneficios['text'].split('\n') if b.strip()]
        for beneficio in beneficios_lista:
            p = document.add_paragraph(beneficio, style='List Bullet')
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if p.runs:
                p.runs[0].font.name = template_beneficios['font_name']
                p.runs[0].font.size = Pt(template_beneficios['font_size'])

        # ===== SECCIÓN 3: PÁRRAFO FINAL =====
        template_final = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_no_constitutivo_salario_final',
            default_text='Y en general todo beneficio distinto al salario que al trabajador se le llegare a reconocer.',
            default_font='Arial',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_final['text'],
            bold_words=template_final['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_final['font_name'],
            font_size=template_final['font_size'],
            space_before=12,
            space_after=24
        )

        # ===== SECCIÓN 4: CONSTANCIA DE FIRMA =====
        template_constancia = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_no_constitutivo_salario_constancia',
            default_text='En constancia, firman las partes',
            default_font='Arial',
            default_size=11
        )

        self._add_formatted_paragraph(
            document,
            template_constancia['text'],
            bold_words=template_constancia['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            font_name=template_constancia['font_name'],
            font_size=template_constancia['font_size'],
            space_before=12,
            space_after=48
        )

        document.add_paragraph()

        # ===== TABLA DE FIRMAS (2 COLUMNAS, SIN BORDES) =====
        tabla_firmas = document.add_table(rows=2, cols=2)

        # ===== FIRMA IZQUIERDA: REPRESENTANTE LEGAL =====
        template_firma_rep = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_no_constitutivo_salario_firma_representante',
            default_text='{nombre_representante}\nRepresentante Legal',
            default_bold_words=['{nombre_representante}'],
            default_font='Arial',
            default_size=11
        )

        # Reemplazar variables
        firma_rep_reemplazado = self._replace_variables_in_text(template_firma_rep['text'])

        # Procesar palabras en negrita
        bold_words_firma_rep = self._process_bold_words_after_substitution(
            template_firma_rep['bold_words'][0] if template_firma_rep['bold_words'] else '',
            firma_rep_reemplazado['variables']
        )

        cell_rep = tabla_firmas.rows[0].cells[0]
        p_rep = cell_rep.paragraphs[0]
        lineas_rep = firma_rep_reemplazado['texto'].split('\n')
        for i, linea in enumerate(lineas_rep):
            if i > 0:
                p_rep.add_run('\n')
            run = p_rep.add_run(linea)
            run.font.name = template_firma_rep['font_name']
            run.font.size = Pt(template_firma_rep['font_size'])
            # Aplicar negrita si es nombre del representante
            if linea in bold_words_firma_rep:
                run.bold = True
            run.font.color.rgb = RGBColor(255, 0, 0)

        # ===== FIRMA DERECHA: EMPLEADO =====
        template_firma_emp = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_no_constitutivo_salario_firma_empleado',
            default_text='{nombre_empleado}\nC.C {cedula}',
            default_bold_words=['{nombre_empleado}', '{cedula}'],
            default_font='Arial',
            default_size=11
        )

        # Reemplazar variables
        firma_emp_reemplazado = self._replace_variables_in_text(template_firma_emp['text'])

        # Procesar palabras en negrita
        bold_words_firma_emp = []
        if template_firma_emp['bold_words']:
            for palabra in template_firma_emp['bold_words']:
                bold_words_firma_emp.extend(
                    self._process_bold_words_after_substitution(palabra, firma_emp_reemplazado['variables'])
                )

        cell_emp = tabla_firmas.rows[0].cells[1]
        p_emp = cell_emp.paragraphs[0]
        lineas_emp = firma_emp_reemplazado['texto'].split('\n')
        for i, linea in enumerate(lineas_emp):
            if i > 0:
                p_emp.add_run('\n')
            run = p_emp.add_run(linea)
            run.font.name = template_firma_emp['font_name']
            run.font.size = Pt(template_firma_emp['font_size'])
            # Aplicar negrita si está en la lista
            if linea in bold_words_firma_emp:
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
        filename = f"Carta_No_Constitutivo_{safe_name}.docx"
        return buffer.read(), filename
