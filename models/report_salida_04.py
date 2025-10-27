# -*- coding: utf-8 -*-

from odoo import models, api, fields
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


class ReporteSalida04(models.Model):
    _inherit = 'hr.employee'

    def _set_cell_background(self, cell, fill):
        """Establecer color de fondo de celda."""
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), fill)
        cell._element.get_or_add_tcPr().append(shading_elm)

    def _add_header_salida_04(self, section):
        """Agregar encabezado con logo."""
        header = section.header
        p_header = header.paragraphs[0]

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = p_header.add_run()
                run.add_picture(logo_path, width=Inches(1.8))
                try:
                    os.remove(logo_path)
                except:
                    pass
            else:
                run = p_header.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Gisha'
                run.font.size = Pt(10)
                run.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = p_header.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Gisha'
            run.font.size = Pt(10)
            run.bold = True

    def generate_reporte_salida_04_docx(self):
        """Genera el documento Word de Retiro de Cesantías."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        section.header_distance = Inches(0.3)

        self._add_header_salida_04(section)

        # Fecha actual
        fecha_actual = datetime.now()
        ciudad = self.address_id.city if self.address_id else 'Medellín'
        p_fecha = document.add_paragraph()
        p_fecha.paragraph_format.space_before = Pt(12)
        p_fecha.paragraph_format.space_after = Pt(24)
        run = p_fecha.add_run(f"{ciudad}, {fecha_actual.day} de {self._get_mes_espanol(fecha_actual.month)} de {fecha_actual.year}")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)

        # Espaciado
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(12)
        p_space.paragraph_format.space_after = Pt(12)

        # Señor(a)
        p_senora = document.add_paragraph()
        p_senora.paragraph_format.space_before = Pt(0)
        p_senora.paragraph_format.space_after = Pt(0)
        run = p_senora.add_run("Señor(a):")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # Nombre empleado
        nombre_empleado = self.name or '(nombre empleado)'
        p_nombre = document.add_paragraph()
        p_nombre.paragraph_format.space_before = Pt(0)
        p_nombre.paragraph_format.space_after = Pt(0)
        run = p_nombre.add_run(nombre_empleado)
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)
        run.bold = True

        # La ciudad
        p_ciudad = document.add_paragraph()
        p_ciudad.paragraph_format.space_before = Pt(0)
        p_ciudad.paragraph_format.space_after = Pt(24)
        run = p_ciudad.add_run("La Ciudad")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # Espaciado
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(12)
        p_space.paragraph_format.space_after = Pt(12)

        # Respetado(a) señor(a)
        p_respetado = document.add_paragraph()
        p_respetado.paragraph_format.space_before = Pt(0)
        p_respetado.paragraph_format.space_after = Pt(24)
        run = p_respetado.add_run("Respetado(a) señor(a):")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)

        # Espaciado
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(12)
        p_space.paragraph_format.space_after = Pt(12)

        # Párrafo principal usando plantilla con variables
        template_info = self.env['employee.report.template'].get_template_config(
            'salida_04_informacion_cesantias',
            default_text="Le informamos que de acuerdo a Ley 1636 de 2013 usted podría tener derecho a los beneficios que ofrece el Fondo de Solidaridad de Fomento al Empleo y Protección al Cesante, para verificar el cumplimiento de los requisitos y mayor información comuníquese al teléfono {telefono_comfenalco}, o con la asesora {nombre_asesor} al celular {telefono_asesor}, también puede dirigirse a un centro de servicios de la Caja de Compensación {nombre_caja}.",
            default_font='Gisha',
            default_size=11
        )

        # Reemplazar variables en el texto de la plantilla
        texto_info = template_info['text'].replace('{telefono_comfenalco}', '(4) 444-71-10')
        texto_info = texto_info.replace('{nombre_asesor}', 'Carlos Alberto Pino')
        texto_info = texto_info.replace('{telefono_asesor}', '3164159660')
        texto_info = texto_info.replace('{nombre_caja}', 'Comfenalco')

        p_info = document.add_paragraph()
        p_info.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_info.paragraph_format.space_before = Pt(0)
        p_info.paragraph_format.space_after = Pt(12)

        # Dividir el texto para aplicar colores rojos a variables clave
        partes = texto_info.split('(4) 444-71-10')
        run = p_info.add_run(partes[0])
        run.font.name = template_info['font_name']
        run.font.size = Pt(template_info['font_size'])

        run = p_info.add_run('(4) 444-71-10')
        run.font.name = template_info['font_name']
        run.font.size = Pt(template_info['font_size'])
        run.font.color.rgb = RGBColor(255, 0, 0)

        if len(partes) > 1:
            resto1 = partes[1].split('Carlos Alberto Pino al celular 3164159660')
            run = p_info.add_run(resto1[0])
            run.font.name = template_info['font_name']
            run.font.size = Pt(template_info['font_size'])

            run = p_info.add_run('Carlos Alberto Pino al celular 3164159660')
            run.font.name = template_info['font_name']
            run.font.size = Pt(template_info['font_size'])
            run.font.color.rgb = RGBColor(255, 0, 0)

            if len(resto1) > 1:
                resto2 = resto1[1].split('Comfenalco')
                run = p_info.add_run(resto2[0])
                run.font.name = template_info['font_name']
                run.font.size = Pt(template_info['font_size'])

                run = p_info.add_run('Comfenalco')
                run.font.name = template_info['font_name']
                run.font.size = Pt(template_info['font_size'])
                run.font.color.rgb = RGBColor(255, 0, 0)

                if len(resto2) > 1:
                    run = p_info.add_run(resto2[1])
                    run.font.name = template_info['font_name']
                    run.font.size = Pt(template_info['font_size'])

        # Espaciado
        p_space = document.add_paragraph()
        p_space.paragraph_format.space_before = Pt(12)
        p_space.paragraph_format.space_after = Pt(12)

        # Cordialmente
        p_cordial = document.add_paragraph()
        p_cordial.paragraph_format.space_before = Pt(12)
        p_cordial.paragraph_format.space_after = Pt(36)
        run = p_cordial.add_run("Cordialmente,")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # Tabla para firma y recibido (2 columnas)
        tabla_firmas = document.add_table(rows=1, cols=2)
        tabla_firmas.autofit = False

        # Columna izquierda: Firma
        cell_firma = tabla_firmas.rows[0].cells[0]
        cell_firma.width = Inches(3.5)

        # Espaciado para firma
        p_space = cell_firma.paragraphs[0]
        p_space.paragraph_format.space_before = Pt(24)
        p_space.paragraph_format.space_after = Pt(0)

        # Firma
        p_firma = cell_firma.add_paragraph()
        p_firma.paragraph_format.space_before = Pt(0)
        p_firma.paragraph_format.space_after = Pt(0)
        run = p_firma.add_run("LAURA RODRIGUEZ PADILLA")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)
        run.bold = True

        # Cargo
        p_cargo = cell_firma.add_paragraph()
        p_cargo.paragraph_format.space_before = Pt(0)
        p_cargo.paragraph_format.space_after = Pt(0)
        run = p_cargo.add_run("Directora de Gestión Humana")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)
        run.bold = True

        # Columna derecha: Recibido
        cell_recibido = tabla_firmas.rows[0].cells[1]
        cell_recibido.width = Inches(3.5)
        cell_recibido.vertical_alignment = 1

        # Espaciado
        p_space = cell_recibido.paragraphs[0]
        p_space.paragraph_format.space_before = Pt(24)
        p_space.paragraph_format.space_after = Pt(0)

        # Recibido
        p_recibido = cell_recibido.add_paragraph()
        p_recibido.paragraph_format.space_before = Pt(0)
        p_recibido.paragraph_format.space_after = Pt(0)
        run = p_recibido.add_run("Recibido: ___________________________")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # C.C
        p_cc = cell_recibido.add_paragraph()
        p_cc.paragraph_format.space_before = Pt(0)
        p_cc.paragraph_format.space_after = Pt(0)
        run = p_cc.add_run("C.C")
        run.font.name = 'Gisha'
        run.font.size = Pt(11)

        # Quitar bordes de la tabla
        for row in tabla_firmas.rows:
            for cell in row.cells:
                tc = cell._element
                tcPr = tc.get_or_add_tcPr()
                tcBorders = OxmlElement('w:tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right']:
                    border = OxmlElement(f'w:{border_name}')
                    border.set(qn('w:val'), 'none')
                    tcBorders.append(border)
                tcPr.append(tcBorders)

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Retiro_Cesantias_{safe_name}.docx"
        return buffer.read(), filename

    def _get_mes_espanol(self, mes):
        """Retorna el nombre del mes en español."""
        meses = {
            1: 'enero', 2: 'febrero', 3: 'marzo', 4: 'abril',
            5: 'mayo', 6: 'junio', 7: 'julio', 8: 'agosto',
            9: 'septiembre', 10: 'octubre', 11: 'noviembre', 12: 'diciembre'
        }
        return meses.get(mes, '')
