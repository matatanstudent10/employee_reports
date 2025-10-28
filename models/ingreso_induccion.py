# -*- coding: utf-8 -*-

from odoo import models, api
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import base64
import logging
import os
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso03(models.Model):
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

    def _set_cell_margins(self, cell, top=None, bottom=None, left=None, right=None):
        """Establecer márgenes internos de celda."""
        tc = cell._element
        tcPr = tc.get_or_add_tcPr()
        tcMar = OxmlElement('w:tcMar')

        if top is not None:
            node = OxmlElement('w:top')
            node.set(qn('w:w'), str(top))
            node.set(qn('w:type'), 'dxa')
            tcMar.append(node)

        if bottom is not None:
            node = OxmlElement('w:bottom')
            node.set(qn('w:w'), str(bottom))
            node.set(qn('w:type'), 'dxa')
            tcMar.append(node)

        if left is not None:
            node = OxmlElement('w:left')
            node.set(qn('w:w'), str(left))
            node.set(qn('w:type'), 'dxa')
            tcMar.append(node)

        if right is not None:
            node = OxmlElement('w:right')
            node.set(qn('w:w'), str(right))
            node.set(qn('w:type'), 'dxa')
            tcMar.append(node)

        tcPr.append(tcMar)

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

    def _add_header_ingreso_03(self, section, title):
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
        run = right_paragraph.add_run('Código: FGH-09\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = True
        run = right_paragraph.add_run('Fecha de vigencia: 27 de\njunio de 2025')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_reporte_ingreso_03_docx(self):
        """Genera el documento Word de Inducción Corporativa."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(0.9)
        section.bottom_margin = Inches(0.3)
        section.left_margin = Inches(0.4)
        section.right_margin = Inches(0.4)
        section.header_distance = Inches(0.2)

        self._add_header_ingreso_03(section, 'INDUCCIÓN CORPORATIVA')

        # Tabla de información básica (3 filas)
        basic_table = document.add_table(rows=3, cols=2)
        basic_table.style = 'Table Grid'

        # Datos del empleado
        fecha_hoy = datetime.now().strftime('%d/%m/%Y')
        nombre_empleado = self.name or ''
        cargo_empleado = self.job_id.name if self.job_id else ''

        fields = ['FECHA DE INDUCCIÓN', 'NOMBRE DEL EMPLEADO', 'CARGO']
        values = [fecha_hoy, nombre_empleado, cargo_empleado]

        for idx, (field, value) in enumerate(zip(fields, values)):
            cell = basic_table.rows[idx].cells[0]
            para = cell.paragraphs[0]
            run = para.add_run(field)
            run.font.name = 'Gisha'
            run.font.size = Pt(8)
            run.bold = True

            # Agregar valor en columna 2
            cell_value = basic_table.rows[idx].cells[1]
            para_value = cell_value.paragraphs[0]
            run_value = para_value.add_run(value)
            run_value.font.name = 'Gisha'
            run_value.font.size = Pt(8)

        # Títulos INDUCCIÓN y REINDUCCIÓN
        title_para = document.add_paragraph()
        title_para.space_before = Pt(4)
        title_para.space_after = Pt(2)
        run1 = title_para.add_run('INDUCCIÓN: ____')
        run1.font.name = 'Gisha'
        run1.font.size = Pt(9)
        run1.bold = True
        run2 = title_para.add_run('\t\t\t\t\tREINDUCCIÓN: ____')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(9)
        run2.bold = True

        # Tabla principal de inducción
        # Header con fondo verde
        main_table = document.add_table(rows=1, cols=6)
        main_table.style = 'Table Grid'

        headers = ['Área', 'Tema a tratar', 'Responsable', 'Fecha', 'Firma', '☑']
        widths = [Inches(1.3), Inches(3.25), Inches(1.4), Inches(0.6), Inches(0.6), Inches(0.1)]

        for idx, (header, width) in enumerate(zip(headers, widths)):
            cell = main_table.rows[0].cells[idx]
            cell.width = width
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run(header)
            run.font.name = 'Gisha'
            run.font.size = Pt(8)
            run.bold = True
            self._set_cell_background(cell, '92D050')  # Verde claro

        # Marcar la fila de encabezado para que se repita en cada página
        header_row = main_table.rows[0]
        tr = header_row._element
        trPr = tr.get_or_add_trPr()
        tblHeader = OxmlElement('w:tblHeader')
        tblHeader.set(qn('w:val'), 'true')
        trPr.append(tblHeader)

        # Método auxiliar para agregar área completa con rowspan
        def add_area(area_text, temas_list, responsable_text, keep_together=True, page_break_before=False):
            start_row_idx = len(main_table.rows)
            num_temas = len(temas_list)

            # Agregar todas las filas de temas
            for idx, tema in enumerate(temas_list):
                row = main_table.add_row()

                # Evitar que las filas del área se dividan entre páginas
                tr = row._element
                trPr = tr.get_or_add_trPr()

                # Forzar salto de página antes del área (solo en la primera fila)
                if page_break_before and idx == 0:
                    pageBreak = OxmlElement('w:pageBreakBefore')
                    pageBreak.set(qn('w:val'), 'true')
                    trPr.append(pageBreak)

                # CantSplit evita que cada fila individual se divida
                cantSplit = OxmlElement('w:cantSplit')
                trPr.append(cantSplit)

                # KeepNext mantiene TODAS las filas del área juntas
                if keep_together and idx < num_temas - 1:
                    keepNext = OxmlElement('w:keepNext')
                    trPr.append(keepNext)

                # Tema
                cell = row.cells[1]
                # Reducir márgenes de celda (en twips: 1pt = 20 twips)
                self._set_cell_margins(cell, top=20, bottom=20, left=40, right=40)

                para = cell.paragraphs[0]
                para.space_before = Pt(0)
                para.space_after = Pt(0)
                para.line_spacing = 1.0

                # KeepLines para el párrafo
                pPr = para._element.get_or_add_pPr()
                keepLines = OxmlElement('w:keepLines')
                pPr.append(keepLines)

                run = para.add_run(tema)
                run.font.name = 'Gisha'
                run.font.size = Pt(7)

            # Combinar celdas verticalmente para Área (columna 0)
            if num_temas > 1:
                first_cell = main_table.rows[start_row_idx].cells[0]
                last_cell = main_table.rows[start_row_idx + num_temas - 1].cells[0]
                first_cell.merge(last_cell)

            # Escribir texto en Área y centrar verticalmente
            area_cell = main_table.rows[start_row_idx].cells[0]
            area_cell.width = widths[0]
            area_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            self._set_cell_margins(area_cell, top=20, bottom=20, left=40, right=40)
            para = area_cell.paragraphs[0]
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.line_spacing = 1.0
            run = para.add_run(area_text)
            run.font.name = 'Gisha'
            run.font.size = Pt(7.5)
            run.bold = True

            # Combinar celdas verticalmente para Responsable (columna 2)
            if num_temas > 1:
                first_cell_resp = main_table.rows[start_row_idx].cells[2]
                last_cell_resp = main_table.rows[start_row_idx + num_temas - 1].cells[2]
                first_cell_resp.merge(last_cell_resp)

            # Escribir texto en Responsable y centrar vertical y horizontalmente
            resp_cell = main_table.rows[start_row_idx].cells[2]
            resp_cell.width = widths[2]
            resp_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            self._set_cell_margins(resp_cell, top=20, bottom=20, left=40, right=40)
            para = resp_cell.paragraphs[0]
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.line_spacing = 1.0
            run = para.add_run(responsable_text)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)

            # Combinar Fecha (columna 3) y centrar verticalmente
            if num_temas > 1:
                first_cell_fecha = main_table.rows[start_row_idx].cells[3]
                last_cell_fecha = main_table.rows[start_row_idx + num_temas - 1].cells[3]
                first_cell_fecha.merge(last_cell_fecha)

            fecha_cell = main_table.rows[start_row_idx].cells[3]
            fecha_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            self._set_cell_margins(fecha_cell, top=20, bottom=20, left=40, right=40)

            # Combinar Firma (columna 4) y centrar verticalmente
            if num_temas > 1:
                first_cell_firma = main_table.rows[start_row_idx].cells[4]
                last_cell_firma = main_table.rows[start_row_idx + num_temas - 1].cells[4]
                first_cell_firma.merge(last_cell_firma)

            firma_cell = main_table.rows[start_row_idx].cells[4]
            firma_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            self._set_cell_margins(firma_cell, top=20, bottom=20, left=40, right=40)

            # Aplicar márgenes a la columna de checkbox (columna 5) en todas las filas
            for row_idx in range(start_row_idx, start_row_idx + num_temas):
                checkbox_cell = main_table.rows[row_idx].cells[5]
                self._set_cell_margins(checkbox_cell, top=20, bottom=20, left=20, right=20)

        # 1.0 Bienvenida e Información general
        temas_1 = [
            'Bienvenida a EMPAQUETADURAS EMPAQUES S.A. y Presentación del Área de Gestión humana',
            'Reseña Histórica',
            'Estructura Organizacional',
            'Políticas Organizacionales',
            'Cultura Organizacional',
            'Nuestro sueño, razón de ser y Valores',
            'Manual de Presentación Personal',
            'Programa de Bienestar',
            'Condiciones Nómina',
            'Video Institucional',
            'Recorrido por las Instalaciones'
        ]
        add_area('1.0. Bienvenida e\nInformación\ngeneral de la\nempresa', temas_1, 'Directora de Gestión\nHumana / Responsable\nen la regional')

        # 2.0 Portafolio de Productos
        temas_2 = [
            'Información genera de los productos que fabrica y comercializa la empresa.'
        ]
        add_area('2.0 Portafolio de\nProductos', temas_2, 'Persona asignada por\ncada regional')

        # 3.0 Sistema de Gestión de Calidad
        temas_3 = [
            'Introducción y conceptos básicos de un SGC',
            'Qué es calidad',
            'Qué es un sistema de gestión',
            'Nuestra trayectoria',
            'Alcance del sistema de gestión de calidad',
            'Nuestros certificados',
            'Beneficios del sistema de gestión de calidad',
            'Principios de calidad',
            'Nuestros procesos',
            'Nuestras partes interesadas',
            'Nuestros objetivos de calidad',
            'Política de gestión Integral',
            'Código de ética',
            'Nuestra estructura documental',
            'Medición de nuestra gestión'
        ]
        add_area('3.0. Sistema de\nGestión de\nCalidad', temas_3, 'Coordinador de SGC /\nAsistente de SGC /\nResponsable en la\nregional')

        # 4.0 Comunicaciones (INICIO PÁGINA 2)
        temas_4 = [
            'Medios de Comunicación Internos',
            'Campañas de Sensibilización',
            'Modelos de la comunicación',
            'Comunicación efectiva',
            'Imagen Corporativa'
        ]
        add_area('4.0. Comunicaciones', temas_4, 'Directora de\nComunicaciones /\nResponsable de\nComunicaciones /\nResponsable en la\nregional', page_break_before=True)

        # 5.0 Sistemas de información
        temas_5 = [
            'Manejo de Correo Electrónico',
            'Funcionamiento del servidor, permisos para ingresar al servidor y acceso a páginas de internet',
            'Funcionamiento del teléfono y del correo',
            'Manejo para la atención de requerimientos internos',
            'Manejo del software aplicativo de acuerdo al requerimiento del cargo',
            'Políticas de manejo de la información en el sistema',
            'Entrega de claves solicitadas para el proceso',
            'Procedimiento de Copias de Seguridad'
        ]
        add_area('5.0. Sistemas de\ninformación', temas_5, 'Responsable de Sistemas\n/ Responsable en la\nregional')

        # 6.0 Seguridad y Salud en el trabajo-Medio Ambiente
        temas_6 = [
            'Aspectos legales y conceptos básicos de seguridad y Salud en el trabajo y ambiente',
            'Política de gestión Integral, objetivos del SGSSTA',
            'Reglamento de higiene y seguridad industrial',
            'Mapa de peligros, riesgos prioritarios de la compañía y PVE (ruido, químicos, psicosocial y osteomuscular)',
            'Selección, uso adecuado de elementos de protección personal, mantenimiento y disposición',
            'Funcionamiento del COPASST y Comité de convivencia',
            'Reporte de incidentes y accidentes de trabajo, accidentes, enfermedades laborales y Auto reporte de condiciones de trabajo y salud',
            'Prevención y control de fuego',
            'Responsabilidades SSTA',
            'Plan de prevención y respuesta ante emergencias',
            'Plan de Gestión Ambiental',
            'Identificación de Aspectos e Impactos Ambientales en el puesto de trabajo',
            'Programas ambientales',
            'Plan Estratégico de Seguridad Vial -PESV, siniestro vial y reporte',
            'Promoción, protección y apoyo a la práctica de la lactancia materna'
        ]
        add_area('6.0. Seguridad y\nSalud en el trabajo-\nMedio Ambiente', temas_6, 'Coordinadora de SSTA /\nAsistente de Seguridad y\nSalud en el trabajo /\nResponsable en la\nregional')

        # 7.0 Presentación del área a ingresar (INICIO PÁGINA 3)
        temas_7 = [
            '(Misión, Objetivo, Roles y Servicios ofrecidos)'
        ]
        add_area('7.0. Presentación\ndel área a ingresar', temas_7, 'Encargado por el área', page_break_before=True)

        # 8.0 Control Calidad
        temas_8 = [
            'Trazabilidad de la producción',
            'Parámetros de aceptación',
            'Tablas de tolerancias'
        ]
        add_area('8.0. Control Calidad', temas_8, 'Coordinador Control\nCalidad')

        # 9.0 Diligenciamiento tiempos
        temas_9 = [
            'Definición de órdenes de producción',
            'Ingreso de tiempos en órdenes físicas',
            'Ingreso de tiempos en el sistema'
        ]
        add_area('9.0.\nDiligenciamiento\ntiempos', temas_9, 'Analista de Costos\nProducción')

        # 10. Metrología
        temas_10 = [
            'Identificación y manejo de equipos de medición',
            'Unidades de medida'
        ]
        add_area('10. Metrología', temas_10, 'Asistente de Materiales y\nMetrología')

        # 11. Interpretación de planos
        temas_11 = [
            'Interpretación de planos'
        ]
        add_area('11. Interpretación de\nplanos', temas_11, 'Persona asignada')

        # 12.BPM
        temas_12 = [
            'Buenas prácticas higiénicas y de manufactura en el proceso productivo de Planta 4.'
        ]
        add_area('12.BPM', temas_12, 'Supervisor de planta')

        # 13. SAGRILAFT
        temas_13 = [
            'Definición de Sagrilaft',
            'Definición de lavado de activos',
            'Definición de Financiación del terrorismo',
            'Definición de financiación de la proliferación de armas de destrucción masiva',
            'Etapas del SAGRILAFT',
            'Política Anticorrupción'
        ]
        add_area('13. SAGRILAFT', temas_13, 'Oficial de Cumplimiento')

        # 14. Evaluación de la Inducción
        temas_14 = [
            'Evaluación de la Inducción'
        ]
        add_area('14. Evaluación de la\nInducción', temas_14, 'Asistente Gestión\nHumana/Responsable en\nla regional')

        # Nota al final
        template_nota = self.env['employee.report.template'].get_template_config(
            'ingreso_induccion_nota_operarios',
            default_text='* Los puntos 8.0, 9.0, 10 y 11 aplican solo para operarios de producción y el punto 12 aplica solo para operarios de producción que vayan a laborar en planta 4.',
            default_font='Gisha',
            default_size=7
        )

        p_nota = document.add_paragraph()
        p_nota.paragraph_format.space_before = Pt(4)
        run_nota = p_nota.add_run(template_nota['content'])
        run_nota.font.name = 'Gisha'
        run_nota.font.size = Pt(7)

        # Confirmación
        template_confirmacion = self.env['employee.report.template'].get_template_config(
            'ingreso_induccion_confirmacion',
            default_text='Confirmo que los ítems señalados con ☑ fueron recibidos y comprendidos en su totalidad',
            default_font='Gisha',
            default_size=8
        )

        p_confirmacion = document.add_paragraph()
        p_confirmacion.paragraph_format.space_before = Pt(8)
        run_confirmacion = p_confirmacion.add_run(template_confirmacion['content'])
        run_confirmacion.font.name = 'Gisha'
        run_confirmacion.font.size = Pt(8)

        # Firma
        document.add_paragraph()
        firma_para = document.add_paragraph()
        run = firma_para.add_run('FIRMA EMPLEADO: ____________________________')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Induccion_Corporativa_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename
