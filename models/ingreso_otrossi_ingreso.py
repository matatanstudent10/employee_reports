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

class ReporteIngreso10(models.Model):
    _inherit = 'hr.employee'

    def _set_cell_background(self, cell, color_hex):
        """
        Establece el color de fondo de una celda.

        Args:
            cell: Celda de la tabla
            color_hex: Color en hexadecimal (ej: 'D9D9D9' para gris)
        """
        from docx.oxml import parse_xml
        shading_elm = parse_xml(f'<w:shd {{{qn("w")}}} w:fill="{color_hex}"/>')
        cell._element.get_or_add_tcPr().append(shading_elm)

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'employee_name': str(self.name or 'JEFFERSON STEVE CARDENAS GIRALDO'),
            'employee_id': str(self.identification_id or '1.000.748.248'),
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

    def _add_section_table(self, document, titulo, items, font_size=8):
        """
        Agrega una sección con título en tabla (fondo gris) y items con viñetas.

        Args:
            document: Documento Word
            titulo: Título de la sección
            items: Lista de textos para la tabla
            font_size: Tamaño de fuente para los items
        """
        # Crear tabla: 1 fila para título + N filas para items
        tabla = document.add_table(rows=len(items) + 1, cols=1)
        tabla.style = 'Table Grid'

        # Primera fila: TÍTULO con fondo gris
        cell_titulo = tabla.rows[0].cells[0]
        self._set_cell_background(cell_titulo, 'D9D9D9')  # Gris
        p_titulo = cell_titulo.paragraphs[0]
        p_titulo.space_before = Pt(4)
        p_titulo.space_after = Pt(4)
        run_titulo = p_titulo.add_run(titulo)
        run_titulo.font.name = 'Gisha'
        run_titulo.font.size = Pt(11)
        run_titulo.font.bold = True

        # Siguientes filas: ITEMS con viñetas
        for i, item in enumerate(items):
            cell = tabla.rows[i + 1].cells[0]
            p = cell.paragraphs[0]
            p.space_before = Pt(3)
            p.space_after = Pt(3)
            # Agregar viñeta
            run = p.add_run(f"• {item}")
            run.font.name = 'Gisha'
            run.font.size = Pt(font_size)

        document.add_paragraph()  # Espacio después de la tabla
        return tabla

    def generate_reporte_ingreso_10_docx(self):
        """Genera el documento Word de Otrosí Ingreso."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        # Márgenes personalizadas similares a las imágenes
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

        # TÍTULO PRINCIPAL
        default_titulo = f"OTROSÍ # 01 AL CONTRATO DE TRABAJO SUSCRITO ENTRE EMPAQUETADURAS Y EMPAQUES S.A Y\n{{employee_name}}"
        template_titulo = self.env['employee.report.template'].get_template_config(
            'ingreso_otrosi_ingreso_titulo',
            default_text=default_titulo,
            default_bold_words=['employee_name'],
            default_font='Calibri',
            default_size=11
        )

        titulo_result = self._replace_variables_in_text(template_titulo['content'])
        titulo_principal = document.add_paragraph()
        titulo_principal.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_titulo = titulo_principal.add_run(titulo_result['texto'])
        run_titulo.font.name = 'Calibri'
        run_titulo.font.size = Pt(11)
        run_titulo.font.bold = True
        run_titulo.font.underline = True

        document.add_paragraph()

        # PÁRRAFO INTRODUCTORIO
        default_intro = "Entre los suscritos, YOJAN MARIA QUINTERO MEJÍA, mayor de edad, identificada con la cédula de ciudadanía No. 43.161.260, actuando en nombre y representación de EMPAQUETADURAS Y EMPAQUES S.A, con domicilio principal en la ciudad de Medellín, quien para los efectos del presente contrato se denominará EL EMPLEADOR, y {{employee_name}} mayor de edad, identificado con la cédula de ciudadanía {{employee_id}} quien obra en nombre propio, con domicilio en la ciudad de Medellín y quien para los efectos del presente contrato se denominará EL EMPLEADO, hemos acordado modificar el contrato de trabajo suscrito entre las partes, así:"

        template_intro = self.env['employee.report.template'].get_template_config(
            'ingreso_otrosi_ingreso_intro',
            default_text=default_intro,
            default_bold_words=['YOJAN MARIA QUINTERO MEJÍA', 'EL EMPLEADOR', 'employee_name', 'EL EMPLEADO'],
            default_font='Calibri',
            default_size=11
        )

        intro_result = self._replace_variables_in_text(template_intro['content'])
        intro_bold = self._process_bold_words_after_substitution(
            template_intro.get('bold_words', ''),
            intro_result['variables']
        )

        self._add_formatted_paragraph(
            document,
            intro_result['texto'],
            bold_words=intro_bold,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name='Calibri',
            font_size=11
        )

        document.add_paragraph()

        # PÁRRAFO SOBRE FUNCIONES
        default_funciones = "A partir de la fecha en la cual se firma el presente documento EL EMPLEADO desempeñará el cargo y las funciones de AUXILIAR DE ALMACÉN conformidad con el reglamento de trabajo, órdenes e instrucciones de \"EL EMPLEADOR\" y a observar en su desempeño todo el cuidado y diligencias necesarios, desde lo anterior usted tendrá las siguientes funciones y responsabilidades:"

        template_funciones = self.env['employee.report.template'].get_template_config(
            'ingreso_otrosi_ingreso_funciones',
            default_text=default_funciones,
            default_bold_words=['EL EMPLEADO', 'AUXILIAR DE ALMACÉN', 'EL EMPLEADOR'],
            default_font='Calibri',
            default_size=11
        )

        funciones_result = self._replace_variables_in_text(template_funciones['content'])
        funciones_bold = self._process_bold_words_after_substitution(
            template_funciones.get('bold_words', ''),
            funciones_result['variables']
        )

        self._add_formatted_paragraph(
            document,
            funciones_result['texto'],
            bold_words=funciones_bold,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name='Calibri',
            font_size=11
        )

        document.add_paragraph()

        # TABLA RESPONSABILIDADES DEL CARGO - CON TÍTULO DENTRO
        # Crear tabla: 1 fila título + 8 filas vacías
        tabla_resp = document.add_table(rows=9, cols=1)
        tabla_resp.style = 'Table Grid'

        # Fila 0: Título con fondo gris
        cell_titulo_resp = tabla_resp.rows[0].cells[0]
        self._set_cell_background(cell_titulo_resp, 'D9D9D9')
        p_titulo_resp = cell_titulo_resp.paragraphs[0]
        p_titulo_resp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo_resp.space_before = Pt(4)
        p_titulo_resp.space_after = Pt(4)
        run_titulo_resp = p_titulo_resp.add_run("7-RESPONSABILIDADES DEL CARGO")
        run_titulo_resp.font.name = 'Gisha'
        run_titulo_resp.font.size = Pt(11)
        run_titulo_resp.font.bold = True

        # Filas 1-8: Vacías para llenar manualmente
        for i in range(1, 9):
            p = tabla_resp.rows[i].cells[0].paragraphs[0]
            p.space_before = Pt(3)
            p.space_after = Pt(3)
            tabla_resp.rows[i].cells[0].text = ""  # Dejar vacío

        # Tabla de SÍ/NO
        tabla_sino = document.add_table(rows=3, cols=3)
        tabla_sino.style = 'Table Grid'

        # Headers
        tabla_sino.rows[0].cells[0].text = ""
        tabla_sino.rows[0].cells[1].text = "SÍ"
        tabla_sino.rows[0].cells[2].text = "NO"

        # Configurar formato de headers
        for i in range(1, 3):
            cell = tabla_sino.rows[0].cells[i]
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.paragraphs[0].runs[0].font.bold = True
            cell.paragraphs[0].runs[0].font.name = 'Gisha'
            cell.paragraphs[0].runs[0].font.size = Pt(8)

        # Fila de contenido
        tabla_sino.rows[1].cells[0].text = "Responsabilidades"
        tabla_sino.rows[1].cells[1].text = ""
        tabla_sino.rows[1].cells[2].text = ""

        # Observaciones Generales
        tabla_sino.rows[2].cells[0].text = "Observaciones Generales"
        tabla_sino.rows[2].cells[1].text = ""
        tabla_sino.rows[2].cells[2].text = ""

        document.add_paragraph()

        # 8- RESPONSABILIDADES FRENTE A SEGURIDAD - TABLA CON TÍTULO DENTRO
        responsabilidades_seg_1 = [
            "Procurar el cuidado integral de su salud.",
            "Suministrar información clara, completa y veraz sobre su estado de salud.",
            "Conocer y tener clara la política de Seguridad, Salud en el Trabajo, Ambiente y PESV."
        ]

        # Crear tabla con título dentro (fondo gris) y viñetas
        tabla_seg1 = document.add_table(rows=len(responsabilidades_seg_1) + 1, cols=1)
        tabla_seg1.style = 'Table Grid'

        # Fila 0: Título con fondo gris
        cell_titulo = tabla_seg1.rows[0].cells[0]
        self._set_cell_background(cell_titulo, 'D9D9D9')
        p_titulo = cell_titulo.paragraphs[0]
        p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo.space_before = Pt(4)
        p_titulo.space_after = Pt(4)
        run_titulo = p_titulo.add_run("8- RESPONSABILIDADES FRENTE A SEGURIDAD, SALUD EN EL TRABAJO, AMBIENTE Y PESV")
        run_titulo.font.name = 'Gisha'
        run_titulo.font.size = Pt(11)
        run_titulo.font.bold = True

        # Filas 1-3: Items con viñetas
        for i, resp in enumerate(responsabilidades_seg_1):
            cell = tabla_seg1.rows[i + 1].cells[0]
            p = cell.paragraphs[0]
            p.space_before = Pt(3)
            p.space_after = Pt(3)
            run = p.add_run(f"• {resp}")
            run.font.name = 'Gisha'
            run.font.size = Pt(8)

        # =================== PÁGINA 2 ===================


        # Continuación de responsabilidades de seguridad - Página 2
        responsabilidades_seg_2 = [
            "Participar y contribuir al cumplimiento de los objetivos del Sistema de Gestión de la Seguridad, Salud en el Trabajo, ambiente SG-SSTA y PESV.",
            "Cumplir las normas de seguridad y salud y PESV, estándares, procedimientos y programas médicos de la empresa.",
            "Participar en la prevención de riesgos laborales mediante las actividades que se realicen en la empresa.",
            "Participar en las actividades de capacitación en seguridad y salud en el trabajo, ambiente y PESV.",
            "Informar oportunamente las deficiencias de riesgos especiales a las inmediato y diligenciar las autoridades de condiciones inseguras.",
            "Reportar inmediatamente todo incidente o accidente de trabajo o ambiental.",
            "Practicar la cultura del cuidado proporcionando a la reducción de la accidentalidad.",
            "Participar y contribuir al cumplimiento de los objetivos del Sistema de Gestión de la Seguridad, Salud en el Trabajo, Ambiente y Plan estratégico de seguridad vial SG-SSTA-PESV.",
            "Participar en las actividades de capacitación en seguridad, salud en el trabajo, ambiente y Plan estratégico de seguridad vial (PESV).",
            "Reportar inmediatamente todo tipo de siniestro vial que se presente mientras esté al servicio de la organización.",
            "Reportar de manera oportuna y veraz cualquier condición de salud que pueda afectar la conducción.",
            "Cumplir con las normas viales, legales, obligaciones contractuales y demás normas viales convenentes, renovación de licencias de conducción, mantenimiento de su vehículo, renovación de documentos SOAT, Tecnomecánica, entre otros.",
            "En caso de utilizar vehículo automotor de la empresa (EMPAQUETADURAS Y EMPAQUES), debe mantener al día las condiciones de seguridad del vehículo (mecánica y documentos vigentes), realizar inspección preoperacional de vehículo, operar el vehículo de forma segura de acuerdo con las reglas y normatividad vigentes.",
            "Promover en el autocuidado y la prevención ambiental a través de su aporte al control de los impactos ambientales.",
            "Disponer adecuadamente los residuos de acuerdo a sus características en los lugares establecidos."
        ]

        # Tabla responsabilidades página 2 - CON VIÑETAS
        tabla_seg2 = document.add_table(rows=len(responsabilidades_seg_2), cols=1)
        tabla_seg2.style = 'Table Grid'
        for i, resp in enumerate(responsabilidades_seg_2):
            cell = tabla_seg2.rows[i].cells[0]
            p = cell.paragraphs[0]
            p.space_before = Pt(3)
            p.space_after = Pt(3)
            run = p.add_run(f"• {resp}")  # Agregar viñeta
            run.font.name = 'Gisha'
            run.font.size = Pt(8)

        document.add_paragraph()

        # Condiciones del Sitio de Trabajo - CON TABLA
        condiciones_trabajo = [
            "Requiere esfuerzo físico",
            "Requiere condiciones ambientales de trabajo, debido a que en el área se presenta ruido, polvo y calor.",
            "Requiere condiciones ergonómicas de trabajo."
        ]

        self._add_section_table(
            document,
            "Condiciones del Sitio de Trabajo (Seguridad y Salud en el Trabajo)",
            condiciones_trabajo,
            font_size=8
        )

        # 9- RESPONSABILIDADES FRENTE A CALIDAD - TABLA CON TÍTULO DENTRO
        responsabilidades_calidad = [
            "Ayudar a mantener las actividades necesarias para el sistema de gestión de calidad.",
            "Cumplir todas las disposiciones del SGC establecidas.",
            "Realizar las actividades siguiendo los estándares de calidad establecidos en la organización.",
            "Apoyar, atender y colaborar permanentemente en las capacitaciones y demás actividades programadas por el líder de calidad.",
            "Detectar oportunidades de mejoramiento y asegurar que sean implantadas, mantenidas y eficaces.",
            "Participar activamente en los ciclos de auditorías."
        ]

        # Tabla con título dentro (fondo gris) y viñetas
        tabla_calidad = document.add_table(rows=len(responsabilidades_calidad) + 1, cols=1)
        tabla_calidad.style = 'Table Grid'

        # Fila 0: Título con fondo gris
        cell_titulo_cal = tabla_calidad.rows[0].cells[0]
        self._set_cell_background(cell_titulo_cal, 'D9D9D9')
        p_titulo_cal = cell_titulo_cal.paragraphs[0]
        p_titulo_cal.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo_cal.space_before = Pt(4)
        p_titulo_cal.space_after = Pt(4)
        run_titulo_cal = p_titulo_cal.add_run("9- RESPONSABILIDADES FRENTE A CALIDAD")
        run_titulo_cal.font.name = 'Gisha'
        run_titulo_cal.font.size = Pt(11)
        run_titulo_cal.font.bold = True

        # Filas 1-6: Items con viñetas
        for i, resp in enumerate(responsabilidades_calidad):
            cell = tabla_calidad.rows[i + 1].cells[0]
            p = cell.paragraphs[0]
            p.space_before = Pt(3)
            p.space_after = Pt(3)
            run = p.add_run(f"• {resp}")
            run.font.name = 'Gisha'
            run.font.size = Pt(8)

        document.add_paragraph()

        # 10. Resultados Esperados del Cargo - CON TABLA
        resultados_esperados = [
            "Proactividad en el mejoramiento continuo de su desempeño.",
            "Comprometerse con los objetivos y metas establecidas por la organización.",
            "Cumplir a cabalidad con todas las funciones asignadas, garantizando el correcto funcionamiento del proceso en la ejecución de las tareas de su competencia.",
            "Aportar ideas de mejoras al proceso que ayuden a la optimización de funciones y procedimiento bajo los lineamientos y directrices.",
            "Entregas efectivas y oportunas.",
            "Exactitud del inventario.",
            "Mantener en completo orden y aseo el lugar de trabajo.",
            "Comprometerse de cantidades físicas vs sistemas.",
            "Identificación de producto No Conforme."
        ]

        self._add_section_table(
            document,
            "10. Resultados Esperados del Cargo:",
            resultados_esperados,
            font_size=8
        )

        # 11. Principales decisiones - CON TABLA
        decisiones = [
            "Rutas de transporte.",
            "Despachos y traslados adecuados entre regionales"
        ]

        self._add_section_table(
            document,
            "11. Principales decisiones",
            decisiones,
            font_size=8
        )


        # 12. Observaciones generales del sistema de información - CON TABLA
        observaciones = [
            "No se deben de enviar correos electrónicos masivos",
            "Es responsabilidad dar buen uso a las herramientas informáticas suministradas para ejecutar la labor encomendada."
        ]

        self._add_section_table(
            document,
            "12. Observaciones generales del sistema de información",
            observaciones,
            font_size=8
        )

        # =================== PÁGINA 3 ===================

        # 13. Responsabilidades frente a SARLAFT - CON TABLA
        responsabilidades_sarlaft = [
            "La información siempre debe ser guardada en la unidad D del equipo.",
            "Siempre que el sistema esté realizando la copia de seguridad se debe esperar a que esta finalice.",
            "Siempre que el sistema se encuentre realizando el respaldo o cierre de mes o año, no utilizar el sistema hasta que este no haya finalizado.",
            "Siempre utilizar el sistema de información utilizando el usuario y contraseña autorizados para tal fin por el administrador del sistema.",
            "No revelar los usuarios y contraseñas a otras personas.",
            "Realizar copias de seguridad de la información con la cual trabaja.",
            "Comunicar al líder inmediato el problema que se presente en el sistema de información.",
            "No utilizar el sistema de información para fines diferentes a los laborales.",
            "No enviar correos electrónicos masivos. No realizar auto respuestas."
        ]

        self._add_section_table(
            document,
            "13. Responsabilidades frente a SAGRILAFT",
            responsabilidades_sarlaft,
            font_size=8
        )

        document.add_page_break()

        # PÁRRAFO DE CIERRE
        template_cierre = self.env['employee.report.template'].get_template_config(
            'ingreso_otrosi_ingreso_cierre',
            default_text="Lo anterior sin que se modifiquen los demás términos y condiciones pactadas y vigentes en el contrato de trabajo.",
            default_font='Calibri',
            default_size=11
        )

        p_cierre = document.add_paragraph()
        p_cierre.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run_cierre = p_cierre.add_run(template_cierre['content'])
        run_cierre.font.name = 'Calibri'
        run_cierre.font.size = Pt(11)

        document.add_paragraph()

        # FECHA Y LUGAR
        template_fecha = self.env['employee.report.template'].get_template_config(
            'ingreso_otrosi_ingreso_fecha',
            default_text="En constancia de lo anterior y señal de aceptación, se firma en la ciudad de Medellín a los diecisiete (17) días del mes de marzo de 2025, en dos (2) ejemplares del mismo tenor.",
            default_font='Calibri',
            default_size=11
        )

        p_fecha = document.add_paragraph()
        p_fecha.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run_fecha = p_fecha.add_run(template_fecha['content'])
        run_fecha.font.name = 'Calibri'
        run_fecha.font.size = Pt(11)

        # Espacios para firmas
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # TABLA DE FIRMAS
        tabla_firmas = document.add_table(rows=2, cols=2)

        # Fila 1: Nombres
        tabla_firmas.rows[0].cells[0].text = "YOJAN MARIA QUINTERO MEJÍA\nC.C. 43.161. 260\nEL EMPLEADOR"
        tabla_firmas.rows[0].cells[1].text = f"{self.name or 'JEFFERSON STEVE CARDENAS GIRALDO'}\nC.C {self.identification_id or '1.000.748.248'}\nEL EMPLEADO"

        # Configurar formato de firmas
        for row in tabla_firmas.rows:
            for cell in row.cells:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in cell.paragraphs[0].runs:
                    run.font.name = 'Gisha'
                    run.font.size = Pt(10)
                    run.font.bold = True

        # Quitar bordes de la tabla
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

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Otrosi_Ingreso_{safe_name}.docx"
        return buffer.read(), filename