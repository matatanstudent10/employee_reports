# -*- coding: utf-8 -*-

from odoo import models, api
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.table import WD_ALIGN_VERTICAL
import io
import base64
import logging
import os
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso15(models.Model):
    _inherit = 'hr.employee'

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

    def _set_cell_background(self, cell, fill):
        """Establecer color de fondo de celda."""
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), fill)
        cell._element.get_or_add_tcPr().append(shading_elm)

    def _add_header_ingreso_15(self, section):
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

        # Titulo centro
        center_cell = header_table.rows[0].cells[1]
        center_cell.width = Inches(4.0)
        center_paragraph = center_cell.paragraphs[0]
        center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = center_paragraph.add_run("REGISTRO DE ENTRENAMIENTO")
        run.bold = True
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)

        # Codigo derecha
        right_cell = header_table.rows[0].cells[2]
        right_cell.width = Inches(1.7)
        right_paragraph = right_cell.paragraphs[0]
        right_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = right_paragraph.add_run('Codigo: FGH-45\n')
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.bold = True
        run = right_paragraph.add_run('Fecha Version: 04-06-2021')
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

    def _add_footer_ingreso_15(self, section):
        """Agregar footer con paginacion dinamica."""
        footer = section.footer
        footer_paragraph = footer.paragraphs[0]
        footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer_paragraph.paragraph_format.space_before = Pt(0)
        footer_paragraph.paragraph_format.space_after = Pt(0)

        run = footer_paragraph.add_run("Pagina ")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # Agregar numero de pagina actual
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')

        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = "PAGE"

        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')

        run._r.append(fldChar1)
        run._r.append(instrText)
        run._r.append(fldChar2)

        run = footer_paragraph.add_run(" de ")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # Agregar numero total de paginas
        fldChar3 = OxmlElement('w:fldChar')
        fldChar3.set(qn('w:fldCharType'), 'begin')

        instrText2 = OxmlElement('w:instrText')
        instrText2.set(qn('xml:space'), 'preserve')
        instrText2.text = "NUMPAGES"

        fldChar4 = OxmlElement('w:fldChar')
        fldChar4.set(qn('w:fldCharType'), 'end')

        run._r.append(fldChar3)
        run._r.append(instrText2)
        run._r.append(fldChar4)

    def generate_reporte_ingreso_15_docx(self):
        """Genera el documento Word de Registro de Entrenamiento."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(0.3)
        section.left_margin = Inches(0.4)
        section.right_margin = Inches(0.4)
        section.header_distance = Inches(0.2)

        self._add_header_ingreso_15(section)
        self._add_footer_ingreso_15(section)

        # ========== PRIMERA PARTE: Dos tablas lado a lado ==========
        tabla_container_primera = document.add_table(rows=1, cols=2)

        # TABLA IZQUIERDA: Nombre y Cargo
        cell_izq = tabla_container_primera.rows[0].cells[0]
        tabla_info = cell_izq.add_table(rows=2, cols=1)
        tabla_info.style = 'Table Grid'

        # Nombre del Empleado
        cell = tabla_info.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Nombre del Empleado")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True

        # Cargo
        cell = tabla_info.rows[1].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Cargo")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True

        # TABLA DERECHA: Entrenamiento Por
        cell_der = tabla_container_primera.rows[0].cells[1]
        tabla_entrenamiento = cell_der.add_table(rows=6, cols=2)
        tabla_entrenamiento.style = 'Table Grid'

        # Titulo: Entrenamiento Por
        cell_titulo = tabla_entrenamiento.rows[0].cells[0]
        cell_titulo.merge(tabla_entrenamiento.rows[0].cells[1])
        p = cell_titulo.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Entrenamiento Por")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True
        self._set_cell_background(cell_titulo, 'D9D9D9')

        # Opciones
        opciones = ["Ingreso", "Cambio de Cargo", "Cambio de funciones (mismo cargo)", "Reemplazo temporal", "Re- Entrenamiento"]
        for idx, opcion in enumerate(opciones):
            cell_texto = tabla_entrenamiento.rows[idx + 1].cells[0]
            p = cell_texto.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(opcion)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)

            # Celda vacia para marcar
            tabla_entrenamiento.rows[idx + 1].cells[1].text = ""

        # Quitar bordes del contenedor principal
        for row in tabla_container_primera.rows:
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
        # p_space = document.add_paragraph()
        # p_space.paragraph_format.space_before = Pt(2)
        # p_space.paragraph_format.space_after = Pt(2)

        # ========== SEGUNDA PARTE: 3 Tablas de fechas horizontales ==========
        tabla_fechas_container = document.add_table(rows=1, cols=3)

        # TABLA 1: Fecha de ingreso a la compania
        cell_fecha1 = tabla_fechas_container.rows[0].cells[0]
        tabla_fecha1 = cell_fecha1.add_table(rows=3, cols=1)
        tabla_fecha1.style = 'Table Grid'

        # Titulo
        cell = tabla_fecha1.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run("Fecha de ingreso a la\ncompania")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        # Subcabeceras Dia/Mes/Ano
        cell = tabla_fecha1.rows[1].cells[0]
        subtabla1 = cell.add_table(rows=1, cols=3)
        subtabla1.style = 'Table Grid'
        for idx, label in enumerate(["Dia", "Mes", "Ano"]):
            subcell = subtabla1.rows[0].cells[idx]
            p = subcell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(label)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)
            self._set_cell_background(subcell, '92D050')

        # Fila vacia para datos
        cell = tabla_fecha1.rows[2].cells[0]
        subtabla1_data = cell.add_table(rows=1, cols=3)
        subtabla1_data.style = 'Table Grid'
        for i in range(3):
            subtabla1_data.rows[0].cells[i].text = ""

        # TABLA 2: Fecha de diligenciamiento
        cell_fecha2 = tabla_fechas_container.rows[0].cells[1]
        tabla_fecha2 = cell_fecha2.add_table(rows=3, cols=1)
        tabla_fecha2.style = 'Table Grid'

        # Titulo
        cell = tabla_fecha2.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run("Fecha de\ndiligenciamiento")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        # Subcabeceras Dia/Mes/Ano
        cell = tabla_fecha2.rows[1].cells[0]
        subtabla2 = cell.add_table(rows=1, cols=3)
        subtabla2.style = 'Table Grid'
        for idx, label in enumerate(["Dia", "Mes", "Ano"]):
            subcell = subtabla2.rows[0].cells[idx]
            p = subcell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(label)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)
            self._set_cell_background(subcell, '92D050')

        # Fila vacia para datos
        cell = tabla_fecha2.rows[2].cells[0]
        subtabla2_data = cell.add_table(rows=1, cols=3)
        subtabla2_data.style = 'Table Grid'
        for i in range(3):
            subtabla2_data.rows[0].cells[i].text = ""

        # TABLA 3: Fecha del cambio de cargo
        cell_fecha3 = tabla_fechas_container.rows[0].cells[2]
        tabla_fecha3 = cell_fecha3.add_table(rows=3, cols=1)
        tabla_fecha3.style = 'Table Grid'

        # Titulo
        cell = tabla_fecha3.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run("Fecha del\ncambio de cargo")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        # Subcabeceras Dia/Mes/Ano
        cell = tabla_fecha3.rows[1].cells[0]
        subtabla3 = cell.add_table(rows=1, cols=3)
        subtabla3.style = 'Table Grid'
        for idx, label in enumerate(["Dia", "Mes", "Ano"]):
            subcell = subtabla3.rows[0].cells[idx]
            p = subcell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(label)
            run.font.name = 'Gisha'
            run.font.size = Pt(7)
            self._set_cell_background(subcell, '92D050')

        # Fila vacia para datos
        cell = tabla_fecha3.rows[2].cells[0]
        subtabla3_data = cell.add_table(rows=1, cols=3)
        subtabla3_data.style = 'Table Grid'
        for i in range(3):
            subtabla3_data.rows[0].cells[i].text = ""

        # Quitar bordes del contenedor de fechas
        for row in tabla_fechas_container.rows:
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
        # p_space = document.add_paragraph()
        # p_space.paragraph_format.space_before = Pt(2)
        # p_space.paragraph_format.space_after = Pt(2)
        document.add_paragraph()
        # RECUADRO DE TEXTO con borde negro
        tabla_texto = document.add_table(rows=1, cols=1)
        tabla_texto.style = 'Table Grid'
        cell = tabla_texto.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        texto = "El jefe inmediato es el encargado de programar y garantizar el entrenamiento sobre los diferentes temas que deben ser conocidos por el empleado, en el momento que este registro es firmado mostrara la responsabilidad y el entendimiento de los mismos."
        run = p.add_run(texto)
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # TITULO VERDE: Programa de Entrenamiento
        tabla_titulo = document.add_table(rows=2, cols=1)
        tabla_titulo.style = 'Table Grid'

        # Fila 1: Titulo principal
        cell = tabla_titulo.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Programa de Entrenamiento en el puesto de trabajo")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True
        self._set_cell_background(cell, '92D050')

        # Fila 2: Subtitulo
        cell = tabla_titulo.rows[1].cells[0]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Marque con una 'x' el cumplimiento del programa de entrenamiento")
        run.font.name = 'Gisha'
        run.font.size = Pt(6)
        self._set_cell_background(cell, '92D050')

        # Espaciado minimo
        # p_space = document.add_paragraph()
        # p_space.paragraph_format.space_before = Pt(2)
        # p_space.paragraph_format.space_after = Pt(2)

        # ========== TERCERA PARTE: Tablas GENERALES y DEL CARGO lado a lado ==========
        tabla_generales_cargo = document.add_table(rows=1, cols=2)

        # TABLA GENERALES (izquierda)
        cell_gen = tabla_generales_cargo.rows[0].cells[0]
        tabla_gen = cell_gen.add_table(rows=11, cols=2)
        tabla_gen.style = 'Table Grid'

        # Titulo GENERALES
        cell_titulo_gen = tabla_gen.rows[0].cells[0]
        cell_titulo_gen.merge(tabla_gen.rows[0].cells[1])
        p = cell_titulo_gen.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("GENERALES")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True
        self._set_cell_background(cell_titulo_gen, '92D050')

        # Items GENERALES
        items_generales = [
            "Presentacion al grupo de trabajo",
            "Entrega del perfil del cargo",
            "Conocimiento especifico del cargo a desempenar (descripcion del cargo y competencias)",
            "Entrega de puesto de trabajo",
            "Conocimiento de los documentos del sistema de gestion relacionados con el cargo.",
            "Entrega y manejo de activos (maquinas, equipos de oficina y/o herramientas)",
            "Entrega de claves de los sistemas de informacion",
            "Horarios de desayuno y almuerzo.",
            "Manejo de politicas del area (fechas de entrega de informes, vacaciones, recibo de cartera, cierres de mes, entre otros aplicables al area respectiva).",
            "Peligros y riesgos especificos para el cargo."
        ]

        for idx, item in enumerate(items_generales):
            # Checkbox
            cell_check = tabla_gen.rows[idx + 1].cells[0]
            cell_check.text = ""
            self._set_cell_background(cell_check, 'D3F8DC')
            cell_check.width = Inches(0.3)

            # Texto
            cell_texto = tabla_gen.rows[idx + 1].cells[1]
            p = cell_texto.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(item)
            run.font.name = 'Gisha'
            run.font.size = Pt(6.5)

        # TABLA DEL CARGO (derecha)
        cell_cargo = tabla_generales_cargo.rows[0].cells[1]
        tabla_car = cell_cargo.add_table(rows=11, cols=2)
        tabla_car.style = 'Table Grid'

        # Titulo DEL CARGO
        cell_titulo_car = tabla_car.rows[0].cells[0]
        cell_titulo_car.merge(tabla_car.rows[0].cells[1])
        p = cell_titulo_car.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("DEL CARGO")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True
        self._set_cell_background(cell_titulo_car, '92D050')

        # 10 filas vacias con checkbox verde
        for i in range(1, 11):
            # Checkbox
            cell_check = tabla_car.rows[i].cells[0]
            cell_check.text = ""
            self._set_cell_background(cell_check, 'D3F8DC')
            cell_check.width = Inches(0.3)

            # Celda vacia para texto
            tabla_car.rows[i].cells[1].text = ""

        # Quitar bordes del contenedor
        for row in tabla_generales_cargo.rows:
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
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # Nota: De quien realiza el entrenamiento
        p_nota = document.add_paragraph()
        p_nota.paragraph_format.space_before = Pt(0)
        p_nota.paragraph_format.space_after = Pt(1)
        run = p_nota.add_run("* De quien (es) realiza el entrenamiento")
        run.font.name = 'Gisha'
        run.font.size = Pt(6.5)

        # TABLA FIRMAS: De quien realiza el entrenamiento (izquierda)
        tabla_firma_izq = document.add_table(rows=2, cols=1)
        tabla_firma_izq.style = 'Table Grid'

        cell = tabla_firma_izq.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Nombre :")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        cell = tabla_firma_izq.rows[1].cells[0]
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Cargo:")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # ========== CUARTA PARTE: Firma derecha + linea de firma + version ==========
        # Nota: Del superior inmediato
        p_nota2 = document.add_paragraph()
        p_nota2.paragraph_format.space_before = Pt(0)
        p_nota2.paragraph_format.space_after = Pt(1)
        run = p_nota2.add_run("* Del superior inmediato")
        run.font.name = 'Gisha'
        run.font.size = Pt(6.5)

        # TABLA FIRMAS: Del superior inmediato (derecha)
        tabla_firma_der = document.add_table(rows=2, cols=1)
        tabla_firma_der.style = 'Table Grid'

        cell = tabla_firma_der.rows[0].cells[0]
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Nombre :")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        cell = tabla_firma_der.rows[1].cells[0]
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("Cargo:")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(3)
        p_space.paragraph_format.space_after = Pt(3)

        # LINEA DE FIRMA CENTRADA
        p_firma = document.add_paragraph()
        p_firma.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_firma.paragraph_format.space_before = Pt(0)
        p_firma.paragraph_format.space_after = Pt(1)
        run = p_firma.add_run("_" * 70)
        run.font.name = 'Gisha'
        run.font.size = Pt(7)

        p_firma_texto = document.add_paragraph()
        p_firma_texto.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_firma_texto.paragraph_format.space_before = Pt(0)
        p_firma_texto.paragraph_format.space_after = Pt(1)
        run = p_firma_texto.add_run("Firma del Empleado *")
        run.font.name = 'Gisha'
        run.font.size = Pt(7)
        run.font.bold = True

        # Texto pequeño centrado
        p_acepto = document.add_paragraph()
        p_acepto.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_acepto.paragraph_format.space_before = Pt(0)
        p_acepto.paragraph_format.space_after = Pt(2)
        run = p_acepto.add_run("* Acepto haber recibido entrenamiento en los temas aqui descritos.")
        run.font.name = 'Gisha'
        run.font.size = Pt(6)

        # Espaciado minimo
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(2)
        p_space.paragraph_format.space_after = Pt(2)

        # VERSION 07 en la esquina inferior derecha
        p_version = document.add_paragraph()
        p_version.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_version.paragraph_format.space_before = Pt(0)
        p_version.paragraph_format.space_after = Pt(0)
        run = p_version.add_run("Version 07")
        run.font.name = 'Gisha'
        run.font.size = Pt(8)
        run.font.bold = True

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Registro_Entrenamiento_{safe_name}.docx"
        return buffer.read(), filename
