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


class ReporteIngreso13(models.Model):
    _inherit = 'hr.employee'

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

        # Agregar encabezado con logo
        self._add_header_ingreso_13(section)

        # Fecha
        fecha_actual = datetime.now()
        meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
                 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']
        ciudad = self.company_id.city or 'Medellín'
        texto_fecha = f"{ciudad}, {fecha_actual.day} de {meses[fecha_actual.month - 1]} de {fecha_actual.year}"

        p_fecha = document.add_paragraph()
        p_fecha.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_fecha.paragraph_format.space_before = Pt(0)
        p_fecha.paragraph_format.space_after = Pt(3)
        run = p_fecha.add_run(texto_fecha)
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # Señor (a):
        p_senor = document.add_paragraph()
        p_senor.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_senor.paragraph_format.space_before = Pt(6)
        p_senor.paragraph_format.space_after = Pt(0)
        run = p_senor.add_run("Señor (a):")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # Nombre del empleado
        p_nombre = document.add_paragraph()
        p_nombre.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_nombre.paragraph_format.space_before = Pt(0)
        p_nombre.paragraph_format.space_after = Pt(6)
        run = p_nombre.add_run(self.name or 'NOMBRE EMPLEADO')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # TÍTULO PRINCIPAL
        p_titulo1 = document.add_paragraph()
        p_titulo1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo1.paragraph_format.space_before = Pt(6)
        p_titulo1.paragraph_format.space_after = Pt(0)
        run = p_titulo1.add_run("CIRCULAR GENERAL")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        p_titulo2 = document.add_paragraph()
        p_titulo2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_titulo2.paragraph_format.space_before = Pt(0)
        p_titulo2.paragraph_format.space_after = Pt(6)
        run = p_titulo2.add_run("RESERVA DE INFORMACIÓN Y/O CONFIDENCIALIDAD")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        # PÁRRAFO 1
        texto_p1 = "Uno de los asuntos que más preocupan a las empresas hoy día es el tema de la confidencialidad de la información y en nuestro caso, que no es la excepción. En las empresas como la nuestra, la información supremamente delicada que en manos de nuestros competidores o personas inescrupulosas podrían llegar a causar mucho daño. Es por lo anterior que acudimos a todos nuestros empleados para que estén relacionados con actividades que ameriten reserva y confidencialidad para que sean cautos en el manejo de la información que tienen de la empresa."

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_1',
            default_text=texto_p1,
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # PÁRRAFO 2
        texto_p2 = "Téngase en cuenta que revelar asuntos de naturaleza confidencial, puede generar daños a la organización, tal es el caso de dar a conocer descuentos que se ofrecen o no a clientes, proveedores, procesos que manejamos, técnicas que utilizamos, productos que proyectamos producir y mercadear, avances tecnológicos que hemos logrado y algunos aspectos de relevancia como:"

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_2',
            default_text=texto_p2,
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # LISTA CON VIÑETAS
        lista_items = [
            "Materias primas, proveedores, marcas, referencias, códigos y formulaciones",
            "Información sobre clientes",
            "Información de proyectos y nuevos contactos",
            "Maquinaria y equipos",
            "Información de tipo administrativo y contable, entre otros."
        ]

        for item in lista_items:
            p = document.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(f"➤    {item}")
            run.font.name = 'Gisha'
            run.font.size = Pt(9)

        # PÁRRAFO 3 - LEALTAD
        texto_p3 = "La LEALTAD hace parte de nuestros principios rectores y cualquier violación de este principio puede llegar a generar inconsistencias en el contrato de trabajo como también hasta convertirse en justa causa para dar por terminada la relación laboral."

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_3',
            default_text=texto_p3,
            bold_words=['LEALTAD'],
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # PÁRRAFO 4
        texto_p4 = "Así mismo, les recordamos que aunque no se tenga establecida una cláusula específica al respecto, en el contrato de trabajo, el Reglamento Interno de Trabajo sustantivo del trabajo, si se tiene estipulado el ítem de confidencialidad como una responsabilidad y/o obligación especial del trabajador, así:"

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_4',
            default_text=texto_p4,
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # CITA DEL CÓDIGO SUSTANTIVO
        texto_p5 = "El código sustantivo de trabajo establece como justa causa para dar por terminado el contrato de trabajo:"

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_5',
            default_text=texto_p5,
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # TEXTO EN NEGRITA - CITA
        p_cita = document.add_paragraph()
        p_cita.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_cita.paragraph_format.space_before = Pt(0)
        p_cita.paragraph_format.space_after = Pt(0)
        run = p_cita.add_run('"El que el trabajador revele los secretos técnicos o comerciales o dé a conocer asuntos de carácter reservado con perjuicio de la empresa"')
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        # PÁRRAFO 6
        texto_p6 = "Es del caso anotar que seremos muy celosos en la protección de nuestros asuntos reservados y no nos limitaremos a tomar medidas disciplinarias contra aquellos empleados que sean infidentes, sino que, de ser el caso, formularemos las acciones judiciales pertinentes, ya sean laborales, civiles o penales contra el empleado o ex empleado, o la empresa que se beneficie de dicha divulgación de información."

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_6',
            default_text=texto_p6,
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # PÁRRAFO 7 - EN NEGRITA
        p_negrita = document.add_paragraph()
        p_negrita.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_negrita.paragraph_format.space_before = Pt(0)
        p_negrita.paragraph_format.space_after = Pt(0)
        run = p_negrita.add_run("Igualmente, al terminar la relación laboral, Usted debe retirar de su PC todos los asuntos que sean de naturaleza reservada, tales como listas de clientes, listas de precios, descuentos permitidos, etc.")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        # PÁRRAFO FINAL
        texto_final = "Esperamos contar con la colaboración y apoyo de todos ustedes en este tipo de situaciones."

        self._add_templated_paragraph(
            document,
            'confidencialidad_parrafo_final',
            default_text=texto_final,
            font_name='Gisha',
            font_size=9,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        # Cordialmente
        p_cordial = document.add_paragraph()
        p_cordial.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_cordial.paragraph_format.space_before = Pt(6)
        p_cordial.paragraph_format.space_after = Pt(12)
        run = p_cordial.add_run("Cordialmente,")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)

        # TABLA DE FIRMAS
        tabla_firmas = document.add_table(rows=1, cols=2)

        # Firma izquierda - Gerente
        cell_left = tabla_firmas.rows[0].cells[0]
        p_left = cell_left.paragraphs[0]
        p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p_left.add_run("YOJAN MARIA QUINTERO MEJIA\nGerente Administrativa")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
        run.font.bold = True

        # Firma derecha - Empleado
        cell_right = tabla_firmas.rows[0].cells[1]
        p_right = cell_right.paragraphs[0]
        p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = p_right.add_run(f"{self.name or 'NOMBRE EMPLEADO'}\nEmpleado")
        run.font.name = 'Gisha'
        run.font.size = Pt(9)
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
        filename = f"Circular_Confidencialidad_{safe_name}.docx"
        return buffer.read(), filename
