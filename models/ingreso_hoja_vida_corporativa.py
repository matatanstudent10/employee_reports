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


class ReporteIngreso05(models.Model):
    _inherit = 'hr.employee'

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'employee_name': str(self.name or ''),
            'employee_id': str(self.identification_id or ''),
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

    def _merge_cells_horizontal(self, table, row_idx, start_col, end_col):
        """Fusionar celdas horizontalmente."""
        cell = table.rows[row_idx].cells[start_col]
        for col_idx in range(start_col + 1, end_col + 1):
            cell.merge(table.rows[row_idx].cells[col_idx])
        return cell

    def _add_header_ingreso_05(self, section, title):
        """Agregar encabezado con logo y título."""
        header = section.header
        header_table = header.add_table(rows=1, cols=2, width=Inches(7.5))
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
        center_cell.width = Inches(5.7)
        center_paragraph = center_cell.paragraphs[0]
        center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = center_paragraph.add_run(title)
        run.bold = True
        run.font.name = 'Gisha'
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0, 0, 0)

    def generate_reporte_ingreso_05_docx(self):
        """Genera el documento Word de Hoja de Vida Corporativa."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.header_distance = Inches(0.2)

        self._add_header_ingreso_05(section, 'HOJA DE VIDA CORPORATIVA')

        # Espacio para foto - tabla simple alineada a la derecha
        foto_table = document.add_table(rows=1, cols=1)
        foto_table.style = 'Table Grid'
        foto_table.alignment = 2  # Right align (0=left, 1=center, 2=right)

        cell = foto_table.rows[0].cells[0]
        cell.width = Inches(1.5)

        # Establecer altura de la celda (un poco más alta)
        tr = cell._element.getparent()
        trPr = tr.get_or_add_trPr()
        trHeight = OxmlElement('w:trHeight')
        trHeight.set(qn('w:val'), str(2160))  # 2160 twips = 1.5 pulgadas
        trHeight.set(qn('w:hRule'), 'exact')
        trPr.append(trHeight)

        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.space_before = Pt(25)
        para.space_after = Pt(0)
        run = para.add_run('FOTO')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        document.add_paragraph()  # Espacio después de la foto

        # ============ INFORMACIÓN PERSONAL ============
        # Fondo verde para el título
        title_table = document.add_table(rows=1, cols=1)
        title_table.style = 'Table Grid'
        cell = title_table.rows[0].cells[0]
        self._set_cell_background(cell, '92D050')
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('INFORMACIÓN PERSONAL')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        # Tabla de información personal
        info_personal = document.add_table(rows=6, cols=10)
        info_personal.style = 'Table Grid'

        # Fila 1: Nombre completo | Fecha de nacimiento
        cell = self._merge_cells_horizontal(info_personal, 0, 0, 5)
        para = cell.paragraphs[0]
        run = para.add_run('Nombre completo: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        cell = self._merge_cells_horizontal(info_personal, 0, 6, 9)
        para = cell.paragraphs[0]
        run = para.add_run('Fecha de nacimiento: Día ____ Mes ____ Año ____')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Fila 2: Lugar de Nacimiento | RH | Correo electrónico
        cell = self._merge_cells_horizontal(info_personal, 1, 0, 3)
        para = cell.paragraphs[0]
        run = para.add_run('Lugar de Nacimiento: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = info_personal.rows[1].cells[4]
        para = cell.paragraphs[0]
        run = para.add_run('RH:')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 1, 5, 9)
        para = cell.paragraphs[0]
        run = para.add_run('Correo electrónico personal: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Fila 3: Tipo de documento | N° de documento | Celular
        cell = self._merge_cells_horizontal(info_personal, 2, 0, 2)
        para = cell.paragraphs[0]
        run = para.add_run('Tipo de documento: C.C___ C.E___ T.I___')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 2, 3, 6)
        para = cell.paragraphs[0]
        run = para.add_run('N° de documento: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 2, 7, 9)
        para = cell.paragraphs[0]
        run = para.add_run('Celular: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Fila 4: Estado Civil
        cell = self._merge_cells_horizontal(info_personal, 3, 0, 9)
        para = cell.paragraphs[0]
        run = para.add_run('Estado Civil: Soltero___ Casado___ Separado___ Divorciado___ Unión libre___ Viudo___')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Fila 5: Dirección | Barrio | Ciudad
        cell = self._merge_cells_horizontal(info_personal, 4, 0, 5)
        para = cell.paragraphs[0]
        run = para.add_run('Dirección: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 4, 6, 7)
        para = cell.paragraphs[0]
        run = para.add_run('Barrio: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 4, 8, 9)
        para = cell.paragraphs[0]
        run = para.add_run('Ciudad: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Fila 6: Vivienda | Estrato | Teléfono fijo
        cell = self._merge_cells_horizontal(info_personal, 5, 0, 3)
        para = cell.paragraphs[0]
        run = para.add_run('Vivienda: Arrendada___ Propia___ Familiar___ Otro___')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 5, 4, 5)
        para = cell.paragraphs[0]
        run = para.add_run('Estrato: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(info_personal, 5, 6, 9)
        para = cell.paragraphs[0]
        run = para.add_run('Teléfono fijo: ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        document.add_paragraph()

        # ============ INFORMACIÓN FAMILIAR ============
        # Título
        title_table = document.add_table(rows=1, cols=1)
        title_table.style = 'Table Grid'
        cell = title_table.rows[0].cells[0]
        self._set_cell_background(cell, '92D050')
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('INFORMACIÓN FAMILIAR')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        # Preguntas sobre hijos
        preguntas_table = document.add_table(rows=1, cols=6)
        preguntas_table.style = 'Table Grid'

        cell = preguntas_table.rows[0].cells[0]
        para = cell.paragraphs[0]
        run = para.add_run('¿Tiene hijos? SI__ NO__')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(preguntas_table, 0, 1, 3)
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('¿Cuántos hijos tiene: ____')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        cell = self._merge_cells_horizontal(preguntas_table, 0, 4, 5)
        para = cell.paragraphs[0]
        run = para.add_run('¿Convive con ellos? SI__ NO__')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Nota usando plantilla
        self._add_templated_paragraph(
            document,
            'hoja_vida_nota_hijos',
            default_text='Nota: si no vive con sus hijos, por favor relacionarlos igualmente en la parte inferior.',
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            font_name='Gisha',
            font_size=9
        )

        self._add_templated_paragraph(
            document,
            'hoja_vida_nota_conyuge',
            default_text='En el campo del nombre del Cónyuge, hijos y/o personas con las que vive',
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            font_name='Gisha',
            font_size=9
        )

        # Tabla de familiares
        familiares_table = document.add_table(rows=5, cols=5)
        familiares_table.style = 'Table Grid'

        # Establecer anchos de columnas
        col_widths = [Inches(2.5), Inches(0.8), Inches(1.3), Inches(1.3), Inches(1.6)]
        for idx, width in enumerate(col_widths):
            for row in familiares_table.rows:
                row.cells[idx].width = width

        # Headers
        headers = ['Nombre Completo', 'Edad', 'Parentesco', 'Ocupación', 'Observaciones']
        for idx, header in enumerate(headers):
            cell = familiares_table.rows[0].cells[idx]
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run(header)
            run.font.name = 'Gisha'
            run.font.size = Pt(10)
            run.bold = True

        # Filas vacías para completar
        for row_idx in range(1, 5):
            for col_idx in range(5):
                cell = familiares_table.rows[row_idx].cells[col_idx]
                para = cell.paragraphs[0]
                run = para.add_run(' ')
                run.font.name = 'Gisha'
                run.font.size = Pt(10)

        document.add_paragraph()

        # ============ INFORMACIÓN ACADÉMICA ============
        # Título
        title_table = document.add_table(rows=1, cols=1)
        title_table.style = 'Table Grid'
        cell = title_table.rows[0].cells[0]
        self._set_cell_background(cell, '92D050')
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('INFORMACIÓN ACADÉMICA')
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.bold = True

        # Instrucción
        instruccion_table = document.add_table(rows=1, cols=1)
        instruccion_table.style = 'Table Grid'
        cell = instruccion_table.rows[0].cells[0]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Marque con una X su nivel de escolaridad')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        # Niveles de educación
        niveles_table = document.add_table(rows=2, cols=2)
        niveles_table.style = 'Table Grid'

        # Primaria
        cell = niveles_table.rows[0].cells[0]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('1°__ 2°__ ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run = para.add_run('Primaria')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True
        run = para.add_run(' 3°__ 4°__ 5°__')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Bachillerato
        cell = niveles_table.rows[0].cells[1]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('6°__ 7°__ ')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run = para.add_run('Bachillerato')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True
        run = para.add_run(' 8°__ 9°__ 10°__ 11°__')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Educación superior
        cell = self._merge_cells_horizontal(niveles_table, 1, 0, 1)
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('TC: Técnica       TL:Tecnología       UN: Universitaria       ES: Especialización       MG: Maestría       DOC: Doctorado')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        # Tabla de modalidad académica
        modalidad_table = document.add_table(rows=5, cols=4)
        modalidad_table.style = 'Table Grid'

        # Establecer anchos de columnas
        col_widths_modalidad = [Inches(1.2), Inches(1.5), Inches(2.5), Inches(2.3)]
        for idx, width in enumerate(col_widths_modalidad):
            for row in modalidad_table.rows:
                row.cells[idx].width = width

        # Headers
        cell = modalidad_table.rows[0].cells[0]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Modalidad\nAcadémica')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        # Sub-headers para Graduado
        cell = modalidad_table.rows[1].cells[0]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Graduado')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.bold = True

        # Columnas Si/No
        for row_idx in range(2, 5):
            cell = modalidad_table.rows[row_idx].cells[0]
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run1 = para.add_run('Si')
            run1.font.name = 'Gisha'
            run1.font.size = Pt(9)
            run2 = para.add_run('     ')
            run3 = para.add_run('No')
            run3.font.name = 'Gisha'
            run3.font.size = Pt(9)

        # Estudia actualmente
        cell = modalidad_table.rows[0].cells[1]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Estudia\nactualmente/\nSemestre')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        # Carrera
        cell = modalidad_table.rows[0].cells[2]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Carrera')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        # Institución
        cell = modalidad_table.rows[0].cells[3]
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run('Institución')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        # Mensaje para diligenciar datos en la parte posterior
        document.add_paragraph()
        self._add_templated_paragraph(
            document,
            'hoja_vida_mensaje_posterior',
            default_text='Por favor diligencie los datos de la parte posterior',
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            font_name='Gisha',
            font_size=10
        )

        # ============ PÁGINA 2: TÍTULOS, EMERGENCIA Y FIRMA ============
        document.add_page_break()

        # Títulos obtenidos
        for i in range(1, 4):
            para = document.add_paragraph()
            run = para.add_run(f'Título obtenido {i}: __________________________________________________')
            run.font.name = 'Gisha'
            run.font.size = Pt(10)

        document.add_paragraph()
        document.add_paragraph()

        # Contacto de emergencia
        emergencia_para = document.add_paragraph()
        run = emergencia_para.add_run('En caso de emergencia avisar: ___________________________________________________')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        contacto_para = document.add_paragraph()
        run1 = contacto_para.add_run('Teléfono: _________________    ')
        run1.font.name = 'Gisha'
        run1.font.size = Pt(10)
        run2 = contacto_para.add_run('Celular: _________________    ')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(10)
        run3 = contacto_para.add_run('Parentesco: _________________')
        run3.font.name = 'Gisha'
        run3.font.size = Pt(10)

        document.add_paragraph()
        document.add_paragraph()

        # Nota final
        nota_final = document.add_paragraph()
        self._add_templated_paragraph(
            document,
            'hoja_vida_nota_final',
            default_text='Nota: El suministrar esta información en su totalidad es de carácter obligatorio para todos los empleados, de igual forma aclaramos que los datos aquí registrados gozarán de absoluta reserva y confidencialidad.',
            bold_words=['Nota:'],
            font_name='Gisha',
            font_size=9
        )

        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # Firma
        firma_para = document.add_paragraph()
        firma_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = firma_para.add_run('_________________________________')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)

        firma_label = document.add_paragraph()
        firma_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = firma_label.add_run('Firma del empleado')
        run.font.name = 'Gisha'
        run.font.size = Pt(10)
        run.bold = True

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Hoja_Vida_Corporativa_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename
