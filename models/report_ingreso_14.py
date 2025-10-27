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


class ReporteIngreso14(models.Model):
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

    def _add_header_ingreso_14(self, section):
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
                run.add_picture(logo_path, width=Inches(1.5))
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

    def _add_footer_ingreso_14(self, section):
        """Agregar footer con paginación dinámica."""
        footer = section.footer
        footer_paragraph = footer.paragraphs[0]
        footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer_paragraph.paragraph_format.space_before = Pt(0)
        footer_paragraph.paragraph_format.space_after = Pt(0)

        run = footer_paragraph.add_run("Página ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # Agregar número de página actual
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
        run.font.size = Pt(11)

        # Agregar número total de páginas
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

    def generate_reporte_ingreso_14_docx(self):
        """Genera el documento Word de Otrosí Vehículos."""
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

        self._add_header_ingreso_14(section)
        self._add_footer_ingreso_14(section)

        # TÍTULO EN RECUADRO
        titulo_table = document.add_table(rows=1, cols=1)
        titulo_table.style = 'Table Grid'
        titulo_cell = titulo_table.rows[0].cells[0]
        p_titulo = titulo_cell.paragraphs[0]
        p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo.paragraph_format.space_before = Pt(3)
        p_titulo.paragraph_format.space_after = Pt(3)
        company_name = self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.'
        run = p_titulo.add_run(f"OTROSÍ AL CONTRATO DE TRABAJO CELEBRADO ENTRE {company_name.upper()}\nY {self.name or 'ANDREA VALENCIA RUIZ'}")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.bold = True

        document.add_paragraph()

        # PÁRRAFO INTRODUCTORIO
        company_name = self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.'
        company_vat = self.company_id.company_registry or '890915475-1'
        texto_intro = f"Las partes, por un lado la sociedad {company_name.upper()}, identificada con el N.I.T. {company_vat}, con domicilio principal en la ciudad de Medellín, Antioquia. Persona jurídica representada legalmente por la señora YOJAN MARIA QUINTERO MEJIA, identificada con la cédula de ciudadanía No. 43.161.260, quien para los efectos del contrato laboral y las presentes cláusulas se denominará EL EMPLEADOR y {self.name or 'ANDREA VALENCIA RUIZ'}, identificado(a) con la cédula de ciudadanía No. {self.identification_id or '1128468413'} quien se desempeña en el cargo de {self.job_id.name if self.job_id else 'ASESOR DE TELEMERCADEO'} o labores propias del contrato principal y de las presentes cláusulas se denominará EL TRABAJADOR, hemos decidido de libre y mutuo acuerdo, modificar el contrato de trabajo suscrito entre las partes, como a continuación se expresa, previo las siguientes"

        self._add_templated_paragraph(
            document,
            'otrosi_vehiculos_intro',
            default_text=texto_intro,
            bold_words=[company_name.upper(), 'YOJAN MARIA QUINTERO MEJIA', 'EL EMPLEADOR', 'EL TRABAJADOR'],
            font_name='Gisha',
            font_size=11,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        document.add_paragraph()

        # ACUERDO
        p_acuerdo = document.add_paragraph()
        p_acuerdo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_acuerdo.paragraph_format.space_before = Pt(6)
        p_acuerdo.paragraph_format.space_after = Pt(6)
        run = p_acuerdo.add_run("ACUERDO")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.bold = True

        document.add_paragraph()

        # PUNTO 1
        texto_p1 = "El empleador pagará al empleado, los siguientes porcentajes de dinero, a título de auxilio de mantenimiento de vehículo, en razón a los costos de rodamiento que debe asumir el trabajador para el cabal desempeño de su cargo:"

        p1 = document.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p1.paragraph_format.space_before = Pt(6)
        p1.paragraph_format.space_after = Pt(6)
        run = p1.add_run("1.  ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run = p1.add_run(texto_p1)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()

        # PUNTO 2
        texto_p2 = 'Para realizar el cálculo se tiene en cuenta el número de visitas realizadas y registradas en el mes y se divide por el número de días hábiles del mes, y se obtiene el promedio que ubica en los rangos que se encuentran en la columna de "Promedio de visitas mes".'

        p2 = document.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p2.paragraph_format.space_before = Pt(6)
        p2.paragraph_format.space_after = Pt(6)
        run = p2.add_run("2.  ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run = p2.add_run(texto_p2)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()

        # TABLA ESCALAS
        p_ejemplo = document.add_paragraph()
        p_ejemplo.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_ejemplo.paragraph_format.space_before = Pt(6)
        p_ejemplo.paragraph_format.space_after = Pt(3)
        run = p_ejemplo.add_run("Ejemplo:")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.bold = True

        tabla_escalas = document.add_table(rows=6, cols=3)
        tabla_escalas.style = 'Table Grid'

        # Headers
        headers = ["Si un mes tiene 21 días hábiles", "Promedio visitas mes", "% pago"]
        for i, header in enumerate(headers):
            cell = tabla_escalas.rows[0].cells[i]
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(header)
            run.font.name = 'Gisha'
            run.font.size = Pt(10)
            run.font.bold = True

        # Datos
        escalas = [
            ("Escala 1 - Visitas x día", "0,7 y 1,2", "20"),
            ("Escala 2 - Visitas x día", "1,3 y 1,9", "30"),
            ("Escala 3 - Visitas x día", "2 y 2,9", "50"),
            ("Escala 4 - Visitas x día", "3 y 3,9", "70"),
            ("Escala 5 - Visitas x día", "4 o más", "100")
        ]

        for idx, (col1, col2, col3) in enumerate(escalas):
            tabla_escalas.rows[idx + 1].cells[0].text = col1
            tabla_escalas.rows[idx + 1].cells[1].text = col2
            tabla_escalas.rows[idx + 1].cells[2].text = col3

            for i in range(3):
                cell = tabla_escalas.rows[idx + 1].cells[i]
                cell.paragraphs[0].runs[0].font.name = 'Gisha'
                cell.paragraphs[0].runs[0].font.size = Pt(10)
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.paragraphs[0].paragraph_format.space_before = Pt(2)
                cell.paragraphs[0].paragraph_format.space_after = Pt(2)

        document.add_paragraph()

        # PUNTO 3
        texto_p3 = "Las partes dejan constancia que, por expreso acuerdo de éstas, el auxilio de movilidad antes mencionado es de naturaleza salarial, en los términos del artículo 128 del Código Sustantivo del Trabajo, y del Acuerdo 1035 de 2015 de la UGPP, pues procura darle al trabajador un soporte para el cabal desarrollo de sus funciones laborales al facilitarle sus desplazamientos, pues no incrementa su patrimonio. En este orden de ideas, no hará parte de la base de aportes de salud ni de la base de aportes parafiscales (Sena, ICBF, cajas de compensación familiar), ni será tenido en cuenta, para la liquidación de vacaciones, prestaciones sociales y/o recargos por trabajo suplementario o dominical."

        p3 = document.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p3.paragraph_format.space_before = Pt(6)
        p3.paragraph_format.space_after = Pt(6)
        run = p3.add_run("3.  ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run = p3.add_run(texto_p3)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()




        # ========== PÁGINA 2 ==========

        # PUNTO 4
        texto_p4 = "Estos pagos se causarán mes vencido, es decir, que el 15 de cada mes se pagará el valor correspondiente al mes inmediatamente anterior."

        p4 = document.add_paragraph()
        p4.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p4.paragraph_format.space_before = Pt(6)
        p4.paragraph_format.space_after = Pt(6)
        run = p4.add_run("4.  ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run = p4.add_run(texto_p4)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()

        # PUNTO 5
        texto_p5 = "Este nuevo esquema comienza a regir a partir del primero (1) de febrero de 2024."

        p5 = document.add_paragraph()
        p5.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p5.paragraph_format.space_before = Pt(6)
        p5.paragraph_format.space_after = Pt(6)
        run = p5.add_run("5.  ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run = p5.add_run(texto_p5)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()

        # PUNTO 6
        texto_p6 = "El presente otrosí hace parte íntegra del contrato de trabajo suscrito entre el Empleador y el Empleado, y se entiende que conforma el resto del clausulado del referido contrato."

        p6 = document.add_paragraph()
        p6.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p6.paragraph_format.space_before = Pt(6)
        p6.paragraph_format.space_after = Pt(6)
        run = p6.add_run("6.  ")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run = p6.add_run(texto_p6)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        document.add_paragraph()
        document.add_paragraph()

        # FIRMA
        from datetime import datetime
        fecha_actual = datetime.now()
        meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
                 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']

        texto_firma = f"Se firma en la ciudad de Medellín, a los 01 días del mes de SEPTIEMBRE de 2025."

        self._add_templated_paragraph(
            document,
            'otrosi_vehiculos_firma',
            default_text=texto_firma,
            font_name='Gisha',
            font_size=11,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()

        # TABLA DE FIRMAS
        tabla_firmas = document.add_table(rows=2, cols=2)

        # Firma izquierda - Empleador
        company_name = self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.'
        company_vat = self.company_id.company_registry or '890915475-1'
        cell_left = tabla_firmas.rows[0].cells[0]
        p_left = cell_left.paragraphs[0]
        p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p_left.add_run(f"{company_name.upper()}\nN.I.T. {company_vat}\nEmpleador")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.bold = True

        # Firma derecha - Trabajador
        cell_right = tabla_firmas.rows[0].cells[1]
        p_right = cell_right.paragraphs[0]
        p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = p_right.add_run(f"{self.name or 'ANDREA VALENCIA RUIZ'}\nTrabajador")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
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
        filename = f"Otrosi_Vehiculos_{safe_name}.docx"
        return buffer.read(), filename
