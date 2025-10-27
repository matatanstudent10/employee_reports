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
import re
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso11(models.Model):
    _inherit = 'hr.employee'



    def _add_logo_header(self, document):
        """Agregar logo en la parte superior del documento."""
        logo_paragraph = document.add_paragraph()
        logo_paragraph.paragraph_format.space_before = Pt(0)
        logo_paragraph.paragraph_format.space_after = Pt(24)

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(2.5))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Arial'
                run.font.size = Pt(14)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Arial'
            run.font.size = Pt(14)
            run.font.bold = True

    def generate_reporte_ingreso_11_docx(self):
        """Genera el documento Word de Condiciones de Uso de Computadores."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

        # Agregar logo
        self._add_logo_header(document)

        # Titulo principal centrado
        titulo_paragraph = document.add_paragraph()
        titulo_paragraph.paragraph_format.space_before = Pt(24)
        titulo_paragraph.paragraph_format.space_after = Pt(24)
        titulo_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_titulo = titulo_paragraph.add_run("CONDICIONES DE USO DE LOS COMPUTADORES DE LA EMPRESA")
        run_titulo.font.name = 'Arial'
        run_titulo.font.size = Pt(12)
        run_titulo.font.bold = True

        # Primer parrafo - Usar metodo combinado (plantilla + formato)
        self._add_templated_paragraph(
            document,
            'software_uso_equipos',
            default_text="El empleado ha recibido como herramienta de trabajo un equipo de computo el cual contiene un SOFTWARE que pertenece a la empresa y que cumple con las disposiciones de ley. El empleado no esta autorizado para incorporar a los equipos de la empresa, ningun SOFTWARE diferente a los que ya ha incorporado la compania, debidamente autorizados y bajo las normas vigentes.",
            bold_words=['SOFTWARE']
        )

        # Segundo parrafo - Usar metodo combinado
        self._add_templated_paragraph(
            document,
            'software_investigacion',
            default_text="Si se presentare una investigacion administrativa a la empresa y se encontrare en dicho equipo irregularidades que conduzcan a que sea la empresa la investigada, esta podra:"
        )

        # Lista de puntos - Usar metodo combinado para bullets
        self._add_templated_bullet(
            document,
            'software_punto1',
            default_text="Repetir contra el empleado todos los costos que tuviere que asumir en virtud del mal manejo dado por el empleado a la herramienta de trabajo."
        )

        self._add_templated_bullet(
            document,
            'software_punto2',
            default_text="Sera causal de despido que el empleado incorporare SOFTWARE no autorizado en el equipo de la empresa con el cual trabaja.",
            bold_words=['SOFTWARE']
        )

        # Fecha de firma
        fecha_paragraph = document.add_paragraph()
        fecha_paragraph.paragraph_format.space_before = Pt(48)
        fecha_paragraph.paragraph_format.space_after = Pt(48)
        fecha_actual = datetime.now()
        meses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
                 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']

        run_fecha_1 = fecha_paragraph.add_run("Firman las partes interesadas a los ")
        run_fecha_1.font.name = 'Arial'
        run_fecha_1.font.size = Pt(11)

        fecha_texto = f"{fecha_actual.day} dias del mes de {meses[fecha_actual.month - 1]} de {fecha_actual.year}"
        run_fecha_2 = fecha_paragraph.add_run(fecha_texto)
        run_fecha_2.font.name = 'Arial'
        run_fecha_2.font.size = Pt(11)
        run_fecha_2.font.color.rgb = RGBColor(255, 0, 0)

        # Tabla de firmas (2 columnas, sin bordes)
        tabla_firmas = document.add_table(rows=2, cols=2)

        # Firma izquierda - Gerente
        cell_gerente = tabla_firmas.rows[0].cells[0]
        p_gerente = cell_gerente.paragraphs[0]
        run_gerente_nombre = p_gerente.add_run("YOJAN MARIA QUINTERO MEJIA\n")
        run_gerente_nombre.font.name = 'Arial'
        run_gerente_nombre.font.size = Pt(11)
        run_gerente_nombre.font.color.rgb = RGBColor(255, 0, 0)
        run_gerente_nombre.font.bold = True

        run_gerente_cargo = p_gerente.add_run("GERENTE ADMINISTRATIVA")
        run_gerente_cargo.font.name = 'Arial'
        run_gerente_cargo.font.size = Pt(11)
        run_gerente_cargo.font.color.rgb = RGBColor(255, 0, 0)

        # Firma derecha - Empleado
        cell_emp = tabla_firmas.rows[0].cells[1]
        p_emp = cell_emp.paragraphs[0]
        run_emp_nombre = p_emp.add_run(f"{self.name or 'XXXXXXXXXXXXXXXXXXXXXXXX'}\n")
        run_emp_nombre.font.name = 'Arial'
        run_emp_nombre.font.size = Pt(11)
        run_emp_nombre.font.color.rgb = RGBColor(255, 0, 0)
        run_emp_nombre.font.bold = True

        run_emp_cargo = p_emp.add_run("EMPLEADO")
        run_emp_cargo.font.name = 'Arial'
        run_emp_cargo.font.size = Pt(11)
        run_emp_cargo.font.color.rgb = RGBColor(255, 0, 0)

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
        filename = f"Condiciones_Uso_Computadores_{safe_name}.docx"
        return buffer.read(), filename
