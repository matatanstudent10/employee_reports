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


class ReporteSalida02(models.Model):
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

    def _add_header_salida_02(self, section):
        """Agregar encabezado con logo, titulo y codigo."""
        header = section.header
        header_table = header.add_table(rows=1, cols=3, width=Inches(7.5))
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
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Gisha'
                run.font.size = Pt(8)
                run.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Gisha'
            run.font.size = Pt(8)
            run.bold = True

        # Titulo centro
        center_cell = header_table.rows[0].cells[1]
        center_cell.width = Inches(4.0)
        center_paragraph = center_cell.paragraphs[0]
        center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = center_paragraph.add_run("PAZ Y SALVO PARA LIQUIDACION DE CONTRATO")
        run.bold = True
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)

        # Codigo derecha
        right_cell = header_table.rows[0].cells[2]
        right_cell.width = Inches(1.7)
        right_paragraph = right_cell.paragraphs[0]
        right_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = right_paragraph.add_run('Codigo: FGH-14\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = False
        run = right_paragraph.add_run('Fecha Vigencia: 01 de Marzo de 2022')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def generate_reporte_salida_02_docx(self):
        """Genera el documento Word de Paz y Salvo para Liquidacion de Contrato."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        # Margenes tipo estrecho
        section.top_margin = Inches(0.4)
        section.bottom_margin = Inches(0.3)
        section.left_margin = Inches(0.4)
        section.right_margin = Inches(0.4)
        section.header_distance = Inches(0.15)

        self._add_header_salida_02(section)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(1)
        p_space.paragraph_format.space_after = Pt(1)

        # TABLA PRINCIPAL: Info del empleado y fecha
        tabla_container = document.add_table(rows=1, cols=2)
        tabla_container.style = 'Table Grid'

        # TABLA IZQUIERDA: Cargo, Proceso, Nombre, Ciudad
        cell_izq = tabla_container.rows[0].cells[0]
        tabla_info = cell_izq.add_table(rows=4, cols=2)
        tabla_info.style = 'Table Grid'

        labels_info = ['Cargo:', 'Proceso / Area:', 'Nombre del Empleado:', 'Ciudad:']

        for idx, label in enumerate(labels_info):
            # Celda label con fondo verde
            cell_label = tabla_info.rows[idx].cells[0]
            cell_label.width = Inches(1.5)
            self._set_cell_background(cell_label, 'C4D79B')  # Verde claro
            p = cell_label.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(label)
            run.font.name = 'Gisha'
            run.font.size = Pt(9)
            run.font.bold = True

            # Celda valor (blanca)
            cell_valor = tabla_info.rows[idx].cells[1]
            cell_valor.width = Inches(4.0)
            cell_valor.text = ""

        # TABLA DERECHA: Fecha de realizacion
        cell_der = tabla_container.rows[0].cells[1]
        tabla_fecha = cell_der.add_table(rows=2, cols=1)
        tabla_fecha.style = 'Table Grid'

        # Header "Fecha de realizacion"
        cell_fecha_header = tabla_fecha.rows[0].cells[0]
        self._set_cell_background(cell_fecha_header, 'C4D79B')  # Verde claro
        p = cell_fecha_header.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run("Fecha de realizacion")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        # Subtabla Dia/Mes/Ano
        cell_fecha_valores = tabla_fecha.rows[1].cells[0]
        subtabla_fecha = cell_fecha_valores.add_table(rows=2, cols=3)
        subtabla_fecha.style = 'Table Grid'

        # Headers
        for idx, label_fecha in enumerate(["Dia", "Mes", "Ano"]):
            cell_h = subtabla_fecha.rows[0].cells[idx]
            p = cell_h.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(label_fecha)
            run.font.name = 'Gisha'
            run.font.size = Pt(8)

        # Valores vacios
        for i in range(3):
            subtabla_fecha.rows[1].cells[i].text = ""

        # Quitar bordes del contenedor principal
        for row in tabla_container.rows:
            for cell in row.cells:
                tc = cell._element
                tcPr = tc.get_or_add_tcPr()
                tcBorders = OxmlElement('w:tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                    border = OxmlElement(f'w:{border_name}')
                    border.set(qn('w:val'), 'none')
                    tcBorders.append(border)
                tcPr.append(tcBorders)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(1)
        p_space.paragraph_format.space_after = Pt(1)

        # TEXTO DE CERTIFICACION (con fondo beige)
        tabla_certifica = document.add_table(rows=1, cols=1)
        tabla_certifica.style = 'Table Grid'
        cell_certifica = tabla_certifica.rows[0].cells[0]
        self._set_cell_background(cell_certifica, 'D9C9A3')  # Color beige/dorado
        p = cell_certifica.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Este documento al ser firmado certifica que el empleado queda a paz y salvo con la compania al momento de su liquidacion.")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True



        # TABLA DE APROBACIONES (10 aprobaciones)
        aprobaciones = [
            "Aprobacion del Superior Inmediato\n(Aplica para todas las regionales)",
            "Aprobacion de Contabilidad\n(Aplica para todas las regionales - Se firma en Medellin)",
            "Aprobacion de Gerencia Financiera\n(Aplica para todas las regionales - Se firma en Medellin)",
            "Aprobacion de Sistemas de Informacion (aplica para todas las regionales) Nota: debe validar la entrega en optimas condiciones de las herramientas entregadas inicialmente)",
            "Aprobacion de Almacen (aplica para todas las regionales)",
            "Aprobacion de la Gerencia de la Unidad de Produccion",
            "Aprobacion de Ingenieria (aplica solo para Unidad de Produccion)",
            "Aprobacion de Laboratorio (aplica solo para Unidad de Produccion)",
            "Aprobacion de Coordinador Administrativo de Produccion (aplica solo para Unidad de Produccion)",
            "Aprobacion del Coordinador SST (aplica solo para Unidad de Produccion)"
        ]

        for aprobacion in aprobaciones:
            # Tabla principal con 4 columnas: texto | checkbox | nombre | firma
            tabla_aprob = document.add_table(rows=1, cols=4)
            tabla_aprob.style = 'Table Grid'

            # Columna 1: Texto de aprobacion
            cell_texto = tabla_aprob.rows[0].cells[0]
            cell_texto.width = Inches(3.5)
            p = cell_texto.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(aprobacion)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)

            # Columna 2: Checkbox con fondo beige
            cell_check = tabla_aprob.rows[0].cells[1]
            cell_check.width = Inches(0.5)
            self._set_cell_background(cell_check, 'D9C9A3')  # Beige
            cell_check.text = ""

            # Columna 3: Nombre (espacio vacio con label abajo)
            cell_nombre = tabla_aprob.rows[0].cells[2]
            cell_nombre.width = Inches(1.75)

            # Espacio vacio arriba
            p = cell_nombre.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)

            # Parrafo vacio para espacio minimo
            p_space = cell_nombre.add_paragraph()
            p_space.paragraph_format.space_before = Pt(1)
            p_space.paragraph_format.space_after = Pt(1)

            # Label "Nombre" abajo
            p_label = cell_nombre.add_paragraph()
            p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_label.paragraph_format.space_before = Pt(0)
            p_label.paragraph_format.space_after = Pt(0)
            run = p_label.add_run("Nombre")
            run.font.name = 'Gisha'
            run.font.size = Pt(7)

            # Columna 4: Firma (espacio vacio con label abajo)
            cell_firma = tabla_aprob.rows[0].cells[3]
            cell_firma.width = Inches(1.75)

            # Espacio vacio arriba
            p = cell_firma.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)

            # Parrafo vacio para espacio minimo
            p_space = cell_firma.add_paragraph()
            p_space.paragraph_format.space_before = Pt(1)
            p_space.paragraph_format.space_after = Pt(1)

            # Label "Firma" abajo
            p_label = cell_firma.add_paragraph()
            p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_label.paragraph_format.space_before = Pt(0)
            p_label.paragraph_format.space_after = Pt(0)
            run = p_label.add_run("Firma")
            run.font.name = 'Gisha'
            run.font.size = Pt(7)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # OBSERVACIONES
        tabla_obs = document.add_table(rows=1, cols=1)
        tabla_obs.style = 'Table Grid'
        cell_obs = tabla_obs.rows[0].cells[0]
        p = cell_obs.paragraphs[0]
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run("Observaciones:")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        # Agregar espacio para observaciones (cuadro vacio compacto)
        p_empty = cell_obs.add_paragraph()
        p_empty.paragraph_format.space_before = Pt(3)
        p_empty.paragraph_format.space_after = Pt(3)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # NOTA
        p_nota = document.add_paragraph()
        p_nota.paragraph_format.space_before = Pt(0)
        p_nota.paragraph_format.space_after = Pt(2)
        run = p_nota.add_run("Nota: En las regionales el Gerente de cada una de estas debe garantizar al firmar este paz y salvo que el empleado no deja ningun pendiente con la compania.")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # APROBADO POR
        p_aprobado = document.add_paragraph()
        p_aprobado.paragraph_format.space_before = Pt(0)
        p_aprobado.paragraph_format.space_after = Pt(1)
        run = p_aprobado.add_run("* Aprobado Por:")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)

        # Tabla de Aprobado Por (2 columnas: Nombre y Cargo)
        tabla_aprobado = document.add_table(rows=1, cols=2)
        tabla_aprobado.style = 'Table Grid'

        # Celda Nombre (espacio vacio con fondo verde y label abajo)
        cell_nombre_aprob = tabla_aprobado.rows[0].cells[0]
        cell_nombre_aprob.width = Inches(4.0)
        self._set_cell_background(cell_nombre_aprob, 'C4D79B')  # Verde claro

        # Espacio vacio arriba
        p = cell_nombre_aprob.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

        # Parrafo vacio para espacio
        p_space = cell_nombre_aprob.add_paragraph()
        p_space.paragraph_format.space_before = Pt(3)
        p_space.paragraph_format.space_after = Pt(3)

        # Label "Nombre" abajo
        p_label = cell_nombre_aprob.add_paragraph()
        p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_label.paragraph_format.space_before = Pt(0)
        p_label.paragraph_format.space_after = Pt(0)
        run = p_label.add_run("Nombre")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True

        # Celda Cargo (espacio vacio con fondo beige y label abajo)
        cell_cargo_aprob = tabla_aprobado.rows[0].cells[1]
        cell_cargo_aprob.width = Inches(3.0)
        self._set_cell_background(cell_cargo_aprob, 'D9C9A3')  # Beige

        # Espacio vacio arriba
        p = cell_cargo_aprob.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

        # Parrafo vacio para espacio
        p_space = cell_cargo_aprob.add_paragraph()
        p_space.paragraph_format.space_before = Pt(3)
        p_space.paragraph_format.space_after = Pt(3)

        # Label "Cargo" abajo
        p_label = cell_cargo_aprob.add_paragraph()
        p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_label.paragraph_format.space_before = Pt(0)
        p_label.paragraph_format.space_after = Pt(0)
        run = p_label.add_run("Cargo")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True



        # NOTA FINAL (pequeña)
        p_nota_final = document.add_paragraph()
        p_nota_final.paragraph_format.space_before = Pt(0)
        p_nota_final.paragraph_format.space_after = Pt(2)
        run = p_nota_final.add_run("* Para el caso de las regionales quien aprueba es la Gerencia de la Regional y para la regional Medellin es la Gerente Administrativa.")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(0)

        # VERSION 07 en esquina inferior derecha
        p_version = document.add_paragraph()
        p_version.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_version.paragraph_format.space_before = Pt(0)
        p_version.paragraph_format.space_after = Pt(0)
        run = p_version.add_run("Version 07")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Paz_y_Salvo_Liquidacion_{safe_name}.docx"
        return buffer.read(), filename

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'employee_name': str(self.name or ''),
            'employee_id': str(self.identification_id or ''),
            'company_name': str(self.company_id.name or ''),
            'job_title': str(self.job_id.name or '') if self.job_id else '',
            'work_location': str(self.work_location_id.name or '') if self.work_location_id else '',
        }
        texto_reemplazado = text
        for variable, valor in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{{{variable}}}}}', valor)
        return {'texto': texto_reemplazado, 'variables': variables}

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """Procesa palabras en negrita después de la sustitución de variables."""
        if not bold_words_str:
            return []
        bold_words_list = [word.strip() for word in bold_words_str.split(',')]
        processed_bold = []
        for word in bold_words_list:
            if word.startswith('{{') and word.endswith('}}'):
                var_name = word[2:-2]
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

        bold_words_lower = [word.lower() for word in bold_words] if bold_words else []
        import re
        parts = re.split(r'(\s+)', text)

        for part in parts:
            if not part:
                continue
            is_bold = any(word.lower() in part.lower() for word in bold_words_lower) if bold_words else False
            run = p.add_run(part)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = is_bold or bold

        return p
