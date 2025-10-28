# -*- coding: utf-8 -*-

from odoo import models, api
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import base64
import logging
import os

_logger = logging.getLogger(__name__)


class HrEmployeeReportsDocx(models.Model):
    _inherit = 'hr.employee'

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'nombre_empleado': str(self.name or '_______________'),
            'cedula': str(self.identification_id or '_______________'),
        }

        texto_reemplazado = text
        for var_name, var_value in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{var_name}}}', var_value)

        return {
            'texto': texto_reemplazado,
            'variables': variables
        }

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """Procesa palabras en negrita después de la sustitución de variables."""
        if not bold_words_str:
            return []

        bold_words_raw = [w.strip() for w in bold_words_str.split(',') if w.strip()]
        bold_words_final = []

        for word in bold_words_raw:
            if word.startswith('{') and word.endswith('}'):
                var_name = word[1:-1]
                if var_name in variables:
                    bold_words_final.append(variables[var_name])
            else:
                bold_words_final.append(word)

        return bold_words_final

    def _add_formatted_paragraph(self, document, text, bold_words=None,
                                 alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                 font_name='Gisha', font_size=10,
                                 space_before=0, space_after=6, bold=False):
        """Agregar párrafo con formato."""
        if bold_words is None:
            bold_words = []

        paragraph = document.add_paragraph()
        paragraph.alignment = alignment
        paragraph.paragraph_format.space_before = Pt(space_before)
        paragraph.paragraph_format.space_after = Pt(space_after)
        run = paragraph.add_run(text)
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.bold = bold or bool(bold_words)

    def _set_cell_border(self, cell, **kwargs):
        """
        Establecer bordes de celda en tabla Word.
        """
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
        """
        Establecer color de fondo de celda.
        """
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), fill)
        cell._element.get_or_add_tcPr().append(shading_elm)

    def _add_header_with_logo(self, section):
        """
        Agregar encabezado con logo a la izquierda, título en el centro y código a la derecha (como @pie.jpg)
        """
        header = section.header

        # Crear tabla para encabezado con 3 columnas (logo | título | código/fecha)
        header_table = header.add_table(rows=1, cols=3, width=Inches(7.7))
        header_table.autofit = False

        # Columna 1 (Izquierda): Logo
        left_cell = header_table.rows[0].cells[0]
        left_cell.width = Inches(1.8)
        logo_paragraph = left_cell.paragraphs[0]

        # Intentar agregar logo de la empresa
        try:
            if self.company_id.logo:
                # Guardar logo temporalmente
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)

                # Agregar imagen
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(1.3))

                # Limpiar archivo temporal
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                # Si no hay logo, poner nombre de la empresa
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

        # Columna 2 (Centro): Título "LISTA DE CHEQUEO HOJA DE VIDA"
        center_cell = header_table.rows[0].cells[1]
        center_cell.width = Inches(4.0)
        center_paragraph = center_cell.paragraphs[0]
        center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        run = center_paragraph.add_run('LISTA DE CHEQUEO\nHOJA DE VIDA')
        run.bold = True
        run.font.name = 'Gisha'
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0, 0, 0)

        # Columna 3 (Derecha): Código y fecha de vigencia
        right_cell = header_table.rows[0].cells[2]
        right_cell.width = Inches(1.9)
        right_paragraph = right_cell.paragraphs[0]
        right_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Código y fecha
        run = right_paragraph.add_run('Código: FGH-13\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = True

        run = right_paragraph.add_run('Fecha de vigencia:\n04/08/2025')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_lista_chequeo_docx(self):
        """
        Genera el documento Word de Lista de Chequeo.

        Returns:
            tuple: (bytes del documento, nombre del archivo)
        """
        self.ensure_one()

        document = Document()

        # Configurar sección (márgenes, encabezado)
        section = document.sections[0]
        section.page_height = Inches(11)  # Carta
        section.page_width = Inches(8.5)  # Carta
        section.top_margin = Inches(1.2)  # Espacio para encabezado
        section.bottom_margin = Inches(0.3)  # Mínimo
        section.left_margin = Inches(0.4)  # Estrecho
        section.right_margin = Inches(0.4)  # Estrecho
        section.header_distance = Inches(0.25)
        section.footer_distance = Inches(0.0)  # Sin footer

        # Agregar encabezado
        self._add_header_with_logo(section)

        # Información del empleado - Tabla compacta
        info_table = document.add_table(rows=3, cols=4)
        info_table.style = 'Table Grid'

        # Fila 1: Nombre
        cell = info_table.rows[0].cells[0]
        cell.text = 'Nombre:'
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = 'Gisha'
        self._set_cell_background(cell, 'D9D9D9')
        info_table.rows[0].cells[1].merge(info_table.rows[0].cells[3])
        info_table.rows[0].cells[1].text = self.name or ''
        info_table.rows[0].cells[1].paragraphs[0].runs[0].font.size = Pt(8)
        info_table.rows[0].cells[1].paragraphs[0].runs[0].font.name = 'Gisha'

        # Fila 2: Fecha de ingreso y Cédula
        cell = info_table.rows[1].cells[0]
        cell.text = 'Fecha de ingreso:'
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = 'Gisha'
        self._set_cell_background(cell, 'D9D9D9')

        fecha_ingreso = ''
        if self.contract_id and self.contract_id.date_start:
            fecha_ingreso = self.contract_id.date_start.strftime('%d/%m/%Y')
        info_table.rows[1].cells[1].text = fecha_ingreso
        info_table.rows[1].cells[1].paragraphs[0].runs[0].font.size = Pt(8)
        info_table.rows[1].cells[1].paragraphs[0].runs[0].font.name = 'Gisha'

        cell = info_table.rows[1].cells[2]
        cell.text = 'Cédula:'
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = 'Gisha'
        self._set_cell_background(cell, 'D9D9D9')
        info_table.rows[1].cells[3].text = self.identification_id or ''
        info_table.rows[1].cells[3].paragraphs[0].runs[0].font.size = Pt(8)
        info_table.rows[1].cells[3].paragraphs[0].runs[0].font.name = 'Gisha'

        # Fila 3: Cargo a ocupar
        cell = info_table.rows[2].cells[0]
        cell.text = 'Cargo a ocupar:'
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = 'Gisha'
        self._set_cell_background(cell, 'D9D9D9')
        info_table.rows[2].cells[1].merge(info_table.rows[2].cells[3])
        info_table.rows[2].cells[1].text = self.job_id.name if self.job_id else ''
        info_table.rows[2].cells[1].paragraphs[0].runs[0].font.size = Pt(8)
        info_table.rows[2].cells[1].paragraphs[0].runs[0].font.name = 'Gisha'

        # Lista de documentos
        documentos = [
            'Autorización proceso de Selección',
            'Planilla Documentos de vinculación de personal seleccionado',
            'Hoja de vida',
            'Pasado Judicial, Antecedentes policía y consulta SARLAFT',
            'Ficha Resultado examen Médico Ocupacional',
            'Certificado de cuenta Bancaria',
            'Certificados de Afiliación a EPS, AFP Y Fondo de Cesantías',
            'Documentos de Cónyuge: hijos o padres',
            'Afiliación a la ARL',
            'Afiliación EPS',
            'Afiliación AFP (Fondo de Pensiones)',
            'Afiliación AFC',
            'Afiliación a la caja de compensación familiar',
            'Solicitud o renuncia de afiliación del grupo familiar a seguridad social',
            'Contrato laboral',
            'Cartas de prorroga',
            'Perfil del cargo',
            'Otrosí de perfil de cargo',
            'Cartas de Confidencialidad',
            'Carta No constitutivo de salario',
            'Carta Manejo de Software',
            'Otrosí Mantenimiento de vehículo',
            'Carta de entrega de premios y bonificaciones',
            'Carta Autorización Consignación Salario',
            'Consentimiento Pruebas Psicoactivas',
            'Autorización de tratamiento de datos',
            'Carta de presentación aprendices (Con tutor y representante legal)',
            'Hoja de vida corporativa',
            '2 fotocopias de la cédula',
            'Documentos de vehículos (soat, licencia de conducción, tecnomecánica, matrícula)',
            'Pruebas psicosensométrica y técnico-práctica',
            'Evaluación periodo de prueba',
            'Entrenamiento',
            'Evaluación a la inducción',
            'Inducción',
            'Informe de entrevista',
            'Validación de referencias laborales',
            'Cartas laborales',
            'Validación de estudios',
            'Diploma o acta de grado de bachiller',
            'Diploma o acta de grado de técnica, tecnología y/o profesional, especialización',
            'Fotocopia de la tarjeta profesional o en su defecto acabo de trámite',
            'Fotocopia/formación complementarios (diplomados, seminarios y cursos)',
            'Reporte de ingreso',
        ]

        # Crear tabla contenedora para checklist (izquierda) y firmas (derecha)
        main_table = document.add_table(rows=1, cols=2)
        main_table.autofit = False

        # Agregar bordes a la tabla principal
        for row in main_table.rows:
            for cell in row.cells:
                self._set_cell_border(
                    cell,
                    top={'val': 'single'},
                    bottom={'val': 'single'},
                    left={'val': 'single'},
                    right={'val': 'single'}
                )

        # Celda izquierda: Tabla de checklist
        left_cell = main_table.rows[0].cells[0]
        left_cell.width = Inches(6.2)

        # Crear tabla de checklist dentro de la celda izquierda
        checklist_table = left_cell.add_table(rows=len(documentos) + 1, cols=3)
        checklist_table.style = 'Table Grid'

        # Asegurar que la tabla tenga todos los bordes
        for row in checklist_table.rows:
            for cell in row.cells:
                self._set_cell_border(
                    cell,
                    top={'val': 'single'},
                    bottom={'val': 'single'},
                    left={'val': 'single'},
                    right={'val': 'single'}
                )

        # Encabezados
        headers = ['DOCUMENTO', '✓', 'N/A']
        for i, header in enumerate(headers):
            cell = checklist_table.rows[0].cells[i]
            cell.text = header
            para = cell.paragraphs[0]
            run = para.runs[0]
            run.font.bold = True
            run.font.size = Pt(10)
            run.font.name = 'Gisha'
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self._set_cell_background(cell, 'BFBFBF')

        # Documentos
        for idx, doc in enumerate(documentos, start=1):
            row = checklist_table.rows[idx]

            # Columna de documento
            cell = row.cells[0]
            cell.text = doc
            para = cell.paragraphs[0]
            para.runs[0].font.size = Pt(7)
            para.runs[0].font.name = 'Gisha'
            para.space_before = Pt(0)
            para.space_after = Pt(0)

            # Columnas de check (vacías para marcar manualmente)
            row.cells[1].text = ''
            row.cells[2].text = ''

            # Centrar columnas de check
            row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            row.cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Ajustar ancho de columnas del checklist
        widths = (Inches(5.2), Inches(0.5), Inches(0.5))
        for row in checklist_table.rows:
            for idx, width in enumerate(widths):
                row.cells[idx].width = width

        # Celda derecha: Firmas (compactas en caja)
        right_cell = main_table.rows[0].cells[1]
        right_cell.width = Inches(1.5)

        # Quitar párrafo por defecto
        right_cell._element.clear_content()

        # Agregar espaciado superior para bajar las firmas
        for _ in range(8):
            right_cell.add_paragraph()

        # Firma 1: Término del contrato
        para1 = right_cell.add_paragraph()
        para1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para1.space_after = Pt(2)
        run = para1.add_run('Término del\ncontrato:')
        run.font.size = Pt(8)
        run.font.name = 'Gisha'
        run.bold = True

        # Línea de firma inmediatamente después
        line1 = right_cell.add_paragraph('_' * 20)
        line1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        line1.space_after = Pt(20)
        line1.runs[0].font.size = Pt(8)
        line1.runs[0].font.name = 'Gisha'

        # Firma 2: Válida (espaciado moderado)
        para2 = right_cell.add_paragraph()
        para2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para2.space_after = Pt(2)
        run = para2.add_run('Válida:')
        run.font.size = Pt(8)
        run.font.name = 'Gisha'
        run.bold = True

        # Línea de firma inmediatamente después
        line2 = right_cell.add_paragraph('_' * 20)
        line2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        line2.runs[0].font.size = Pt(8)
        line2.runs[0].font.name = 'Gisha'

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Lista_de_Chequeo_{self.name.replace(' ', '_')}.docx"

        return buffer.read(), filename
