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


class ReporteIngreso09(models.Model):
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

    def _add_logo_header(self, document):
        """Agregar logo en la parte superior del documento."""
        logo_paragraph = document.add_paragraph()
        logo_paragraph.paragraph_format.space_before = Pt(0)
        logo_paragraph.paragraph_format.space_after = Pt(12)

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(2.0))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                # Si no hay logo, mostrar nombre de la empresa
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Arial'
                run.font.size = Pt(12)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Arial'
            run.font.size = Pt(12)
            run.font.bold = True

    def generate_reporte_ingreso_12_docx(self):
        """Genera el documento Word de Circular - Beneficios no constitutivos de salario."""
        self.ensure_one()
        from datetime import datetime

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

        # Fecha en rojo
        fecha_paragraph = document.add_paragraph()
        fecha_paragraph.paragraph_format.space_before = Pt(0)
        fecha_paragraph.paragraph_format.space_after = Pt(12)
        ciudad = self.company_id.city or 'Medellín'
        fecha_actual = datetime.now()
        meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
                 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']
        fecha_texto = f"{ciudad}, {fecha_actual.day} de {meses[fecha_actual.month - 1]} de {fecha_actual.year}"
        run_fecha = fecha_paragraph.add_run(fecha_texto)
        run_fecha.font.color.rgb = RGBColor(255, 0, 0)
        run_fecha.font.name = 'Arial'
        run_fecha.font.size = Pt(11)
        
        document.add_paragraph()

        # Párrafo principal
        parrafo1 = document.add_paragraph()
        parrafo1.paragraph_format.space_before = Pt(12)
        parrafo1.paragraph_format.space_after = Pt(12)
        parrafo1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # Texto normal
        run1 = parrafo1.add_run("Los suscritos ")
        run1.font.name = 'Arial'
        run1.font.size = Pt(11)

        # Nombre del empleado en ROJO y NEGRITA
        run2 = parrafo1.add_run(self.name or 'NOMBRE EMPLEADO')
        run2.font.name = 'Arial'
        run2.font.size = Pt(11)
        run2.font.color.rgb = RGBColor(255, 0, 0)
        run2.font.bold = True

        # Texto normal
        run3 = parrafo1.add_run(" actuando como empleado y ")
        run3.font.name = 'Arial'
        run3.font.size = Pt(11)

        # Representante legal en ROJO y NEGRITA
        run4 = parrafo1.add_run("YOJAN MARIA QUINTERO MEJIA")
        run4.font.name = 'Arial'
        run4.font.size = Pt(11)
        run4.font.color.rgb = RGBColor(255, 0, 0)
        run4.font.bold = True

        # Continuar texto
        run5 = parrafo1.add_run(" actuando como empleador, hemos convenido que de conformidad con el Art. 15 de la Ley 50 de 1990, que subroga el Art. 128 del Código Sustantivo de Trabajo, será considerada para las partes como ingreso no constitutivo de salario, los siguientes beneficios que el patrono otorgue o llegase a otorgar al trabajador a saber:")
        run5.font.name = 'Arial'
        run5.font.size = Pt(11)
        
        document.add_paragraph()

        # Lista de beneficios
        beneficios = [
            'Alimentación',
            'Alojamiento',
            'Aguinaldo',
            'Bonificación- periódicas u ocasionales',
            'Mantenimiento de vehículos',
            'Auxilios generales'
        ]

        for beneficio in beneficios:
            p = document.add_paragraph(beneficio, style='List Bullet')
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.runs[0].font.name = 'Arial'
            p.runs[0].font.size = Pt(11)

        # Párrafo final
        parrafo2 = document.add_paragraph()
        parrafo2.paragraph_format.space_before = Pt(12)
        parrafo2.paragraph_format.space_after = Pt(24)
        parrafo2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run_final = parrafo2.add_run("Y en general todo beneficio distinto al salario que al trabajador se le llegare a reconocer.")
        run_final.font.name = 'Arial'
        run_final.font.size = Pt(11)

        # En constancia, firman las partes
        parrafo3 = document.add_paragraph()
        parrafo3.paragraph_format.space_before = Pt(12)
        parrafo3.paragraph_format.space_after = Pt(48)
        run_constancia = parrafo3.add_run("En constancia, firman las partes")
        run_constancia.font.name = 'Arial'
        run_constancia.font.size = Pt(11)
        
        document.add_paragraph()

        # Tabla de firmas (2 columnas, sin bordes)
        tabla_firmas = document.add_table(rows=2, cols=2)

        # Firma izquierda - Representante Legal
        cell_rep = tabla_firmas.rows[0].cells[0]
        p_rep = cell_rep.paragraphs[0]
        run_rep_nombre = p_rep.add_run("YOJAN MARIA QUINTERO MEJIA\n")
        run_rep_nombre.font.name = 'Arial'
        run_rep_nombre.font.size = Pt(11)
        run_rep_nombre.font.color.rgb = RGBColor(255, 0, 0)
        run_rep_nombre.font.bold = True

        run_rep_cargo = p_rep.add_run("Representante Legal")
        run_rep_cargo.font.name = 'Arial'
        run_rep_cargo.font.size = Pt(11)
        run_rep_cargo.font.color.rgb = RGBColor(255, 0, 0)

        # Firma derecha - Empleado
        cell_emp = tabla_firmas.rows[0].cells[1]
        p_emp = cell_emp.paragraphs[0]
        run_emp_nombre = p_emp.add_run(f"{self.name or 'XXXXXXXXXXXX'}\n")
        run_emp_nombre.font.name = 'Arial'
        run_emp_nombre.font.size = Pt(11)
        run_emp_nombre.font.color.rgb = RGBColor(255, 0, 0)
        run_emp_nombre.font.bold = True

        run_emp_cc = p_emp.add_run(f"C.C {self.identification_id or 'XXXXXXXXXX'}")
        run_emp_cc.font.name = 'Arial'
        run_emp_cc.font.size = Pt(11)
        run_emp_cc.font.color.rgb = RGBColor(255, 0, 0)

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
        filename = f"Circular_Beneficios_{safe_name}.docx"
        return buffer.read(), filename
