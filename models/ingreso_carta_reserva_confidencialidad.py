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


class ReporteIngreso13(models.Model):
    _inherit = 'hr.employee'

    @api.model
    def _meses_dict(self):
        return {
            1: 'enero', 2: 'febrero', 3: 'marzo', 4: 'abril',
            5: 'mayo', 6: 'junio', 7: 'julio', 8: 'agosto',
            9: 'septiembre', 10: 'octubre', 11: 'noviembre', 12: 'diciembre'
        }

    def _replace_variables_in_text(self, text):
        """
        Reemplaza variables de plantilla con valores reales del empleado.

        Variables soportadas:
        - {nombre_empleado}: Nombre del empleado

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

        Si una palabra en negrita era un placeholder, la convierte al valor real.
        Si es un valor estático, la mantiene igual.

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
                                  font_name='Gisha', font_size=9, space_before=0, space_after=0, is_bold=False):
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
            is_bold (bool): Si todo el párrafo debe estar en negrita
        """
        if bold_words is None:
            bold_words = []

        paragraph = document.add_paragraph()
        paragraph.alignment = alignment
        paragraph.paragraph_format.space_before = Pt(space_before)
        paragraph.paragraph_format.space_after = Pt(space_after)

        # Si no hay palabras en negrita y todo debe ser normal
        if not bold_words and not is_bold:
            run = paragraph.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            return

        # Si todo el párrafo debe estar en negrita
        if is_bold:
            run = paragraph.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.bold = True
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

    def _add_header_ingreso_13(self, section):
        """Agregar encabezado con logo."""
        header = section.header
        header_paragraph = header.paragraphs[0]
        header_paragraph.paragraph_format.space_before = Pt(0)
        header_paragraph.paragraph_format.space_after = Pt(0)

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = header_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(1.8))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                run = header_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Gisha'
                run.font.size = Pt(10)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = header_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Gisha'
            run.font.size = Pt(10)
            run.font.bold = True

    def generate_reporte_ingreso_13_docx(self):
        """Genera el documento Word de Circular General - Reserva de Información y/o Confidencialidad."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.2)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        section.header_distance = Inches(0.3)

        # ===== ENCABEZADO CON LOGO =====
        self._add_header_ingreso_13(section)

        # ===== FECHA =====
        fecha_actual = datetime.now()
        meses = self._meses_dict()
        ciudad = self.company_id.city or 'Medellín'
        texto_fecha = f"{ciudad}, {fecha_actual.day} de {meses[fecha_actual.month]} de {fecha_actual.year}"

        p_fecha = document.add_paragraph()
        p_fecha.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_fecha.paragraph_format.space_before = Pt(0)
        p_fecha.paragraph_format.space_after = Pt(3)
        run = p_fecha.add_run(texto_fecha)
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # ===== SEÑOR (A) =====
        p_senor = document.add_paragraph()
        p_senor.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_senor.paragraph_format.space_before = Pt(6)
        p_senor.paragraph_format.space_after = Pt(0)
        run = p_senor.add_run("Señor (a):")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # ===== NOMBRE DEL EMPLEADO =====
        p_nombre = document.add_paragraph()
        p_nombre.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_nombre.paragraph_format.space_before = Pt(0)
        p_nombre.paragraph_format.space_after = Pt(6)
        run = p_nombre.add_run(self.name or 'NOMBRE EMPLEADO')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # ===== TÍTULOS PRINCIPALES =====
        template_titulo1 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_titulo1',
            default_text='CIRCULAR GENERAL',
            default_font='Gisha',
            default_size=9
        )

        p_titulo1 = document.add_paragraph()
        p_titulo1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo1.paragraph_format.space_before = Pt(6)
        p_titulo1.paragraph_format.space_after = Pt(0)
        run = p_titulo1.add_run(template_titulo1['text'])
        run.font.name = template_titulo1['font_name']
        run.font.size = Pt(template_titulo1['font_size'])
        run.font.bold = True

        template_titulo2 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_titulo2',
            default_text='RESERVA DE INFORMACIÓN Y/O CONFIDENCIALIDAD',
            default_font='Gisha',
            default_size=9
        )

        p_titulo2 = document.add_paragraph()
        p_titulo2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo2.paragraph_format.space_before = Pt(0)
        p_titulo2.paragraph_format.space_after = Pt(6)
        run = p_titulo2.add_run(template_titulo2['text'])
        run.font.name = template_titulo2['font_name']
        run.font.size = Pt(template_titulo2['font_size'])
        run.font.bold = True

        # ===== PÁRRAFO 1 =====
        template_p1 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo1',
            default_text='Uno de los asuntos que más preocupan a las empresas hoy día es el tema de la confidencialidad de la información y en nuestro caso, que no es la excepción. En las empresas como la nuestra, la información supremamente delicada que en manos de nuestros competidores o personas inescrupulosas podrían llegar a causar mucho daño. Es por lo anterior que acudimos a todos nuestros empleados para que estén relacionados con actividades que ameriten reserva y confidencialidad para que sean cautos en el manejo de la información que tienen de la empresa.',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p1['text'],
            bold_words=template_p1['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p1['font_name'],
            font_size=template_p1['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== PÁRRAFO 2 =====
        template_p2 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo2',
            default_text='Téngase en cuenta que revelar asuntos de naturaleza confidencial, puede generar daños a la organización, tal es el caso de dar a conocer descuentos que se ofrecen o no a clientes, proveedores, procesos que manejamos, técnicas que utilizamos, productos que proyectamos producir y mercadear, avances tecnológicos que hemos logrado y algunos aspectos de relevancia como:',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p2['text'],
            bold_words=template_p2['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p2['font_name'],
            font_size=template_p2['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== LISTA CON VIÑETAS =====
        template_lista = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_lista',
            default_text='Materias primas, proveedores, marcas, referencias, códigos y formulaciones\nInformación sobre clientes\nInformación de proyectos y nuevos contactos\nMaquinaria y equipos\nInformación de tipo administrativo y contable, entre otros.',
            default_font='Gisha',
            default_size=9
        )

        lista_items = [item.strip() for item in template_lista['text'].split('\n') if item.strip()]
        for item in lista_items:
            p = document.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(f"➤    {item}")
            run.font.name = template_lista['font_name']
            run.font.size = Pt(template_lista['font_size'])

        # ===== PÁRRAFO 3 - LEALTAD =====
        template_p3 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo3',
            default_text='La LEALTAD hace parte de nuestros principios rectores y cualquier violación de este principio puede llegar a generar inconsistencias en el contrato de trabajo como también hasta convertirse en justa causa para dar por terminada la relación laboral.',
            default_bold_words=['LEALTAD'],
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p3['text'],
            bold_words=template_p3['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p3['font_name'],
            font_size=template_p3['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== PÁRRAFO 4 =====
        template_p4 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo4',
            default_text='Así mismo, les recordamos que aunque no se tenga establecida una cláusula específica al respecto, en el contrato de trabajo, el Reglamento Interno de Trabajo sustantivo del trabajo, si se tiene estipulado el ítem de confidencialidad como una responsabilidad y/o obligación especial del trabajador, así:',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p4['text'],
            bold_words=template_p4['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p4['font_name'],
            font_size=template_p4['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== PÁRRAFO 5 - CÓDIGO SUSTANTIVO =====
        template_p5 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo5',
            default_text='El código sustantivo de trabajo establece como justa causa para dar por terminado el contrato de trabajo:',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p5['text'],
            bold_words=template_p5['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p5['font_name'],
            font_size=template_p5['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== CITA EN NEGRITA =====
        template_cita = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_cita',
            default_text='"El que el trabajador revele los secretos técnicos o comerciales o dé a conocer asuntos de carácter reservado con perjuicio de la empresa"',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_cita['text'],
            bold_words=template_cita['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_cita['font_name'],
            font_size=template_cita['font_size'],
            space_before=0,
            space_after=6,
            is_bold=True
        )

        # ===== PÁRRAFO 6 =====
        template_p6 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo6',
            default_text='Es del caso anotar que seremos muy celosos en la protección de nuestros asuntos reservados y no nos limitaremos a tomar medidas disciplinarias contra aquellos empleados que sean infidentes, sino que, de ser el caso, formularemos las acciones judiciales pertinentes, ya sean laborales, civiles o penales contra el empleado o ex empleado, o la empresa que se beneficie de dicha divulgación de información.',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p6['text'],
            bold_words=template_p6['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p6['font_name'],
            font_size=template_p6['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== PÁRRAFO 7 - RETIRO DE INFORMACIÓN =====
        template_p7 = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo7',
            default_text='Igualmente, al terminar la relación laboral, Usted debe retirar de su PC todos los asuntos que sean de naturaleza reservada, tales como listas de clientes, listas de precios, descuentos permitidos, etc.',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_p7['text'],
            bold_words=template_p7['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_p7['font_name'],
            font_size=template_p7['font_size'],
            space_before=0,
            space_after=6,
            is_bold=True
        )

        # ===== PÁRRAFO FINAL =====
        template_final = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_parrafo_final',
            default_text='Esperamos contar con la colaboración y apoyo de todos ustedes en este tipo de situaciones.',
            default_font='Gisha',
            default_size=9
        )

        self._add_formatted_paragraph(
            document,
            template_final['text'],
            bold_words=template_final['bold_words'],
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name=template_final['font_name'],
            font_size=template_final['font_size'],
            space_before=0,
            space_after=6
        )

        # ===== CORDIALMENTE =====
        p_cordial = document.add_paragraph()
        p_cordial.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_cordial.paragraph_format.space_before = Pt(6)
        p_cordial.paragraph_format.space_after = Pt(12)
        run = p_cordial.add_run("Cordialmente,")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # ===== TABLA DE FIRMAS =====
        tabla_firmas = document.add_table(rows=1, cols=2)

        # ===== FIRMA IZQUIERDA: GERENTE =====
        template_firma_gerente = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_firma_gerente',
            default_text='YOJAN MARIA QUINTERO MEJIA\nGerente Administrativa',
            default_bold_words=['YOJAN MARIA QUINTERO MEJIA'],
            default_font='Gisha',
            default_size=9
        )

        cell_left = tabla_firmas.rows[0].cells[0]
        p_left = cell_left.paragraphs[0]
        p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
        lineas_gerente = template_firma_gerente['text'].split('\n')
        for i, linea in enumerate(lineas_gerente):
            if i > 0:
                p_left.add_run('\n')
            run = p_left.add_run(linea)
            run.font.name = template_firma_gerente['font_name']
            run.font.size = Pt(template_firma_gerente['font_size'])
            if linea in template_firma_gerente['bold_words']:
                run.bold = True

        # ===== FIRMA DERECHA: EMPLEADO =====
        template_firma_emp = self.env['employee.report.template'].get_template_config(
            'ingreso_carta_reserva_confidencialidad_firma_empleado',
            default_text='{nombre_empleado}\nEmpleado',
            default_bold_words=['{nombre_empleado}'],
            default_font='Gisha',
            default_size=9
        )

        # Reemplazar variables
        firma_emp_reemplazada = self._replace_variables_in_text(template_firma_emp['text'])

        # Procesar palabras en negrita
        bold_words_emp = self._process_bold_words_after_substitution(
            template_firma_emp['bold_words'][0] if template_firma_emp['bold_words'] else '',
            firma_emp_reemplazada['variables']
        )

        cell_right = tabla_firmas.rows[0].cells[1]
        p_right = cell_right.paragraphs[0]
        p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        lineas_emp = firma_emp_reemplazada['texto'].split('\n')
        for i, linea in enumerate(lineas_emp):
            if i > 0:
                p_right.add_run('\n')
            run = p_right.add_run(linea)
            run.font.name = template_firma_emp['font_name']
            run.font.size = Pt(template_firma_emp['font_size'])
            if linea in bold_words_emp:
                run.bold = True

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
        filename = f"Circular_Confidencialidad_{safe_name}.docx"
        return buffer.read(), filename
