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


class ReporteIngreso04(models.Model):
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

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'employee_name': str(self.name or ''),
            'job_title': str(self.job_id.name if self.job_id else ''),
        }
        texto_reemplazado = text
        for variable, valor in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{variable}}}', valor)
        return {'texto': texto_reemplazado, 'variables': variables}

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """Procesa palabras en negrita después de la sustitución de variables."""
        if not bold_words_str:
            return []
        bold_words_list = [word.strip() for word in bold_words_str.split(',')]
        processed_bold = []
        for word in bold_words_list:
            if word.startswith('{') and word.endswith('}'):
                var_name = word[1:-1]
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

        # Crear lista de palabras para buscar
        bold_words_lower = [word.lower() for word in bold_words] if bold_words else []

        # Dividir texto en palabras manteniendo espacios
        import re
        parts = re.split(r'(\s+)', text)

        for part in parts:
            if not part:
                continue

            # Verificar si esta palabra debe estar en negrita
            is_bold = any(word.lower() in part.lower() for word in bold_words_lower) if bold_words else False

            run = p.add_run(part)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = is_bold or bold

        return p

    def _add_header_ingreso_04(self, section, title):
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
        run = right_paragraph.add_run('Código: FGH-03\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = True
        run = right_paragraph.add_run('Fecha Vigencia: 9 de Abril de 2025')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_reporte_ingreso_04_docx(self):
        """Genera el documento Word de Evaluación de Inducción."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(0.9)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.header_distance = Inches(0.2)

        self._add_header_ingreso_04(section, 'EVALUACIÓN INDUCCIÓN')

        # Tabla de información básica
        basic_table = document.add_table(rows=4, cols=2)
        basic_table.style = 'Table Grid'

        # Obtener datos del empleado
        fecha_hoy = datetime.now().strftime('%d de %B de %Y')
        # Traducir mes al español
        meses = {
            'January': 'Enero', 'February': 'Febrero', 'March': 'Marzo',
            'April': 'Abril', 'May': 'Mayo', 'June': 'Junio',
            'July': 'Julio', 'August': 'Agosto', 'September': 'Septiembre',
            'October': 'Octubre', 'November': 'Noviembre', 'December': 'Diciembre'
        }
        for eng, esp in meses.items():
            fecha_hoy = fecha_hoy.replace(eng, esp)

        nombre_empleado = self.name or ''
        cargo_empleado = self.job_id.name if self.job_id else ''
        # Intentar obtener regional de diferentes campos posibles
        regional_empleado = ''
        if hasattr(self, 'x_regional'):
            regional_empleado = self.x_regional or ''
        elif hasattr(self, 'address_id') and self.address_id:
            regional_empleado = self.address_id.city or ''
        elif hasattr(self, 'work_location'):
            regional_empleado = self.work_location or ''

        # Fila 1: FECHA DE EVALUACIÓN
        cell = basic_table.rows[0].cells[0].merge(basic_table.rows[0].cells[1])
        para = cell.paragraphs[0]
        run = para.add_run('FECHA DE EVALUACIÓN: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True
        run = para.add_run(fecha_hoy)
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = False

        # Fila 2: NOMBRE DEL EMPLEADO
        cell = basic_table.rows[1].cells[0].merge(basic_table.rows[1].cells[1])
        para = cell.paragraphs[0]
        run = para.add_run('NOMBRE DEL EMPLEADO: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True
        run = para.add_run(nombre_empleado)
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = False

        # Fila 3: CARGO | REGIONAL:
        cell_cargo = basic_table.rows[2].cells[0]
        para = cell_cargo.paragraphs[0]
        run = para.add_run('CARGO: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True
        run = para.add_run(cargo_empleado)
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = False

        cell_regional = basic_table.rows[2].cells[1]
        para = cell_regional.paragraphs[0]
        run = para.add_run('REGIONAL: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True
        run = para.add_run(regional_empleado)
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = False

        # Fila 4: TIPO | INDUCCIÓN:___ REINDUCCIÓN:___
        cell_tipo = basic_table.rows[3].cells[0]
        para = cell_tipo.paragraphs[0]
        run = para.add_run('TIPO')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        cell_induc = basic_table.rows[3].cells[1]
        para = cell_induc.paragraphs[0]
        run1 = para.add_run('INDUCCIÓN:______')
        run1.font.name = 'Gisha'
        run1.font.size = Pt(10)
        run1.bold = True
        run2 = para.add_run('          REINDUCCIÓN:______')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(10)
        run2.bold = True

        # Espacio después de la tabla
        document.add_paragraph()

        # Función auxiliar para agregar pregunta
        def add_question(num, text, font_size=10):
            para = document.add_paragraph()
            para.space_before = Pt(4)
            para.space_after = Pt(2)
            run = para.add_run(f'{num}. {text}')
            run.font.name = 'Gisha'
            run.font.size = Pt(font_size)
            run.bold = True

        def add_option(letter, text, indent=0.3):
            para = document.add_paragraph()
            para.left_indent = Inches(indent)
            para.space_before = Pt(1)
            para.space_after = Pt(1)
            run = para.add_run(f'{letter}. {text}')
            run.font.name = 'Gisha'
            run.font.size = Pt(9)

        def add_response_line(text='R//'):
            para = document.add_paragraph()
            para.space_before = Pt(2)
            para.space_after = Pt(4)
            run = para.add_run(text)
            run.font.name = 'Gisha'
            run.font.size = Pt(10)

        # PREGUNTA 1
        add_question(1, '¿En qué año fue fundada Empaquetaduras y Empaques S.A?')
        para = document.add_paragraph()
        para.left_indent = Inches(0.5)
        para.space_before = Pt(2)
        para.space_after = Pt(2)
        run = para.add_run('a.  2017 ____         b. 1975____         c. 1972____         d. 1983 ____')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # PREGUNTA 2
        add_question(2, 'Seleccione la opción que corresponde a los 3 valores corporativos de la organización.')
        add_option('a', 'Innovación, Orientación al cliente, Calidad del trabajo         ____')
        add_option('b', 'Amor, compromiso, solidaridad         ____')
        add_option('c', 'Respeto, lealtad, solidaridad         ____')

        # PREGUNTA 3
        add_question(3, 'Nuestra compañía cuenta con varios convenios interinstitucionales para tu bienestar, enuncia alguno de ellos.')
        add_response_line()

        # PREGUNTA 4
        add_question(4, '¿Cuáles son los conceptos por los cuales se puede solicitar un préstamo a la organización?')
        add_option('a', 'Educativo, calamidad domestica ___    c. Compra de vehículo, calamidad domestica ___')
        add_option('b', 'Educativo, ir de paseo ____           d. Ir de paseo, compra de ropa ____')

        # PREGUNTA 5
        add_question(5, '¿Dónde se encuentra publicada toda la documentación de nuestro Sistema de Gestión Integral?')
        add_response_line()

        # PREGUNTA 6
        add_question(6, 'Seleccione la opción que corresponde al nombre de la mascota de Seguridad y Salud en el Trabajo.')
        para = document.add_paragraph()
        para.left_indent = Inches(0.5)
        para.space_before = Pt(2)
        para.space_after = Pt(2)
        run = para.add_run('a.  Singoteo ___    b. Ahorrito ____    c. Goteo ____    d. No hay mascota___')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # PREGUNTA 7
        add_question(7, '¿Qué es Encontacto?')
        add_response_line()

        # PREGUNTA 8
        add_question(8, '¿Qué procedimientos en cuanto a sistemas de información no están autorizados para realizar en nuestra compañía?')
        add_response_line()

        # NUEVA PÁGINA - PREGUNTA 9
        document.add_page_break()

        # PREGUNTA 9
        add_question(9, 'Seleccione la única regional que tiene la Unidad de Producción')
        para = document.add_paragraph()
        para.left_indent = Inches(0.5)
        para.space_before = Pt(2)
        para.space_after = Pt(2)
        run = para.add_run('a.  Cali: ___   b. Bogotá: ___   c. Medellín: ___   d. Cartagena___   e. Barranquilla: ___')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # PREGUNTA 10
        add_question(10, 'Seleccione las opciones que corresponde al programa de bienestar que tiene estipulado la compañía.')
        add_option('a', 'Afiliaciones a EPS, pensión, Cesantías  ____')
        add_option('b', 'Auxilio de lentes, auxilio educativo, convenios interinstitucionales  ____')
        add_option('c', 'Préstamo de vivienda, pensión, auxilio de transporte  ____')

        # PREGUNTA 11
        add_question(11, '¿En caso de accidente de trabajo a quien debe dirigirse para realizar el reporte a la ARL?')
        add_response_line()

        # PREGUNTA 12
        add_question(12, 'Mencione 3 responsabilidades que tiene usted como trabajador dentro del sistema de gestión de seguridad y salud en el trabajo:')
        for i in range(1, 4):
            para = document.add_paragraph()
            para.left_indent = Inches(0.3)
            para.space_before = Pt(2)
            para.space_after = Pt(2)
            run = para.add_run(f'{i}. _________________________________________________________________')
            run.font.name = 'Gisha'
            run.font.size = Pt(9)

        # PREGUNTA 13
        add_question(13, 'Mencione un (1) aspecto y un (1) impacto ambiental que generaría su puesto de trabajo.')
        para = document.add_paragraph()
        para.left_indent = Inches(0.3)
        para.space_before = Pt(2)
        para.space_after = Pt(2)
        run = para.add_run('Aspecto: _________________________________________________________')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        para = document.add_paragraph()
        para.left_indent = Inches(0.3)
        para.space_before = Pt(2)
        para.space_after = Pt(2)
        run = para.add_run('Impacto: _________________________________________________________')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # PREGUNTA 14
        add_question(14, 'Mencione los riesgos a los que va estar expuesto en su puesto de trabajo.')
        add_response_line()

        # PREGUNTA 15
        add_question(15, 'Mencione el punto de encuentro ante una emergencia de acuerdo a su lugar de trabajo.')
        add_response_line()

        # PREGUNTA 16
        add_question(16, 'Mencione 2 beneficios de tener un sistema de gestión de la Calidad.')
        for i in range(1, 3):
            para = document.add_paragraph()
            para.left_indent = Inches(0.3)
            para.space_before = Pt(2)
            para.space_after = Pt(2)
            run = para.add_run(f'{i}._________________________________________________________________')
            run.font.name = 'Gisha'
            run.font.size = Pt(9)

        # NUEVA PÁGINA - PREGUNTA 17
        document.add_page_break()

        # PREGUNTA 17
        add_question(17, 'Marque con una x cual es la norma por la cual está certificado nuestro Sistema de Gestión de Calidad.')
        add_option('a', 'NTC-ISO 45000  ___')
        add_option('b', 'NTC-ISO 9001   ___')
        add_option('c', 'NTC- ISO 14000 ___')

        # PREGUNTA 18
        add_question(18, 'Mencione 2 partes interesadas importantes para la organización.')
        for i in range(1, 3):
            para = document.add_paragraph()
            para.left_indent = Inches(0.3)
            para.space_before = Pt(2)
            para.space_after = Pt(2)
            run = para.add_run(f'{i}._________________________________________________________________')
            run.font.name = 'Gisha'
            run.font.size = Pt(9)

        # PREGUNTA 19
        add_question(19, 'Marque con una x el año en que fue otorgado por primera vez la certificación de calidad')
        add_option('a', 'Año 2008  ___')
        add_option('b', 'Año 2003  ___')
        add_option('c', 'Año 2000  ___')

        # PREGUNTA 20
        add_question(20, 'Cuales hacen parte de nuestros principios de calidad')
        add_option('a', 'Enfoque al cliente      ____')
        add_option('b', 'Compromiso de las personas      ____')
        add_option('c', 'Mejora      ____')
        add_option('d', 'Todas las anteriores      ____')

        # PREGUNTA 21
        add_question(21, 'Indique verdadero (V) o falso (F). Nuestros objetivos son:')
        add_option('a', 'Lograr el presupuesto de ventas nacional      ____')
        add_option('b', 'Disminuir la tasa de accidentalidad a nivel nacional      ____')
        add_option('c', 'Disminuir la satisfacción del cliente      ____')

        # PREGUNTA 22
        add_question(22, '¿Mencione una responsabilidad que tiene usted como trabajador dentro del Plan Estratégico de Seguridad Vial-PESV?')
        add_response_line()

        # PREGUNTA 23
        add_question(23, 'Indique 2 beneficios de la leche materna:')
        for i in range(1, 3):
            para = document.add_paragraph()
            para.left_indent = Inches(0.3)
            para.space_before = Pt(2)
            para.space_after = Pt(2)
            run = para.add_run(f'{i}._________________________________________________________________')
            run.font.name = 'Gisha'
            run.font.size = Pt(9)

        # PREGUNTA 24
        add_question(24, 'Encierre la respuesta verdadera. ¿Lavado de activos es?')
        add_option('a', 'Hacer uso de recursos ilícitos')
        add_option('b', 'hacer ver que el dinero sucio parezca limpio.')
        add_option('c', 'Todas las anteriores')

        # NUEVA PÁGINA - PREGUNTA 25
        document.add_page_break()

        # PREGUNTA 25
        add_question(25, 'Señale las políticas con las que cuenta la compañía:')
        add_option('a', 'Política de Gestión integral y Política Anticorrupción.')
        add_option('b', 'Política de Desconexión laboral y Política de tratamiento de datos')
        add_option('c', 'Política de prevención de acoso laboral y sexual.')
        add_option('d', 'Todas las anteriores.')

        # PREGUNTA 26
        add_question(26, 'Mencione una de las etapas para la implementación del SAGRILAFT:')
        para = document.add_paragraph()
        para.space_before = Pt(2)
        para.space_after = Pt(8)
        run = para.add_run('___________________________________')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # OBSERVACIONES
        para = document.add_paragraph()
        para.space_before = Pt(10)
        para.space_after = Pt(4)
        run = para.add_run('OBSERVACIONES DE LOS RESULTADOS:')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        # Líneas para observaciones
        for _ in range(5):
            para = document.add_paragraph()
            para.space_before = Pt(0)
            para.space_after = Pt(2)
            run = para.add_run('_' * 100)
            run.font.name = 'Gisha'
            run.font.size = Pt(10)

        # FIRMAS
        document.add_paragraph()
        firma_table = document.add_table(rows=2, cols=2)

        # Fila 1: Textos
        cell1 = firma_table.rows[0].cells[0]
        para1 = cell1.paragraphs[0]
        para1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run1 = para1.add_run('FIRMA EVALUADOR')
        run1.font.name = 'Gisha'
        run1.font.size = Pt(10)
        run1.bold = True

        cell2 = firma_table.rows[0].cells[1]
        para2 = cell2.paragraphs[0]
        para2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run2 = para2.add_run('FIRMA EMPLEADO')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(10)
        run2.bold = True

        # Fila 2: Líneas
        cell3 = firma_table.rows[1].cells[0]
        para3 = cell3.paragraphs[0]
        para3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run3 = para3.add_run('_' * 25)
        run3.font.name = 'Gisha'
        run3.font.size = Pt(10)

        cell4 = firma_table.rows[1].cells[1]
        para4 = cell4.paragraphs[0]
        para4.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run4 = para4.add_run('_' * 25)
        run4.font.name = 'Gisha'
        run4.font.size = Pt(10)

        # Quitar bordes de tabla de firmas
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

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Evaluacion_Induccion_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename
