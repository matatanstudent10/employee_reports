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


class ReporteIngreso09(models.Model):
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
                # Si no hay logo, mostrar nombre de la empresa
                run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
                run.font.name = 'Gisha'
                run.font.size = Pt(14)
                run.font.bold = True
        except Exception as e:
            _logger.warning(f'No se pudo agregar logo: {e}')
            run = logo_paragraph.add_run(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.')
            run.font.name = 'Gisha'
            run.font.size = Pt(14)
            run.font.bold = True

    def generate_reporte_ingreso_09_docx(self):
        """Genera el documento Word de Carta de Prorroga."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.2)
        section.right_margin = Inches(1.2)

        # Agregar logo
        self._add_logo_header(document)

        # Fecha
        fecha_paragraph = document.add_paragraph()
        fecha_paragraph.paragraph_format.space_before = Pt(0)
        fecha_paragraph.paragraph_format.space_after = Pt(24)
        ciudad = self.company_id.city or 'Medellin'
        fecha_actual = datetime.now()
        meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
                 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']
        fecha_texto = f"{ciudad}, {fecha_actual.day} de {meses[fecha_actual.month - 1]} de {fecha_actual.year}"
        run_fecha = fecha_paragraph.add_run(fecha_texto)
        run_fecha.font.name = 'Gisha'
        run_fecha.font.size = Pt(12)

        # Senor (a):
        parrafo_senor = document.add_paragraph()
        parrafo_senor.paragraph_format.space_before = Pt(24)
        parrafo_senor.paragraph_format.space_after = Pt(0)
        run_senor = parrafo_senor.add_run("Senor (a):")
        run_senor.font.name = 'Gisha'
        run_senor.font.size = Pt(15)

        # Nombre del empleado (negrita e italica)
        nombre_paragraph = document.add_paragraph()
        nombre_paragraph.paragraph_format.space_before = Pt(0)
        nombre_paragraph.paragraph_format.space_after = Pt(0)
        run_nombre = nombre_paragraph.add_run(self.name or 'NOMBRE EMPLEADO')
        run_nombre.font.name = 'Gisha'
        run_nombre.font.size = Pt(15)
        run_nombre.font.bold = True
        run_nombre.font.italic = True

        # Ciudad
        ciudad_paragraph = document.add_paragraph()
        ciudad_paragraph.paragraph_format.space_before = Pt(0)
        ciudad_paragraph.paragraph_format.space_after = Pt(24)
        run_ciudad = ciudad_paragraph.add_run("Ciudad")
        run_ciudad.font.name = 'Gisha'
        run_ciudad.font.size = Pt(15)
        # Espacio en blanco
        document.add_paragraph()
        # Respetado Senor:
        respetado_paragraph = document.add_paragraph()
        respetado_paragraph.paragraph_format.space_before = Pt(24)
        respetado_paragraph.paragraph_format.space_after = Pt(12)
        run_respetado = respetado_paragraph.add_run("Respetado Senor:")
        run_respetado.font.name = 'Gisha'
        run_respetado.font.size = Pt(12)
        document.add_paragraph()
        # Cuerpo del mensaje
        # Calcular fecha de terminacion del contrato
        fecha_terminacion = ""
        if self.contract_id and self.contract_id.date_end:
            fecha_fin = self.contract_id.date_end
            fecha_terminacion = f"{fecha_fin.day} de {meses[fecha_fin.month - 1]} de {fecha_fin.year}"
        else:
            fecha_terminacion = "proximamente"

        # Mensaje principal usando plantilla
        self._add_templated_paragraph(
            document,
            'carta_prorroga_mensaje',
            default_text=f"Se le Informa que su contrato de trabajo se le termina el proximo {fecha_terminacion}.",
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            font_name='Gisha',
            font_size=12,
            space_before=0,
            space_after=24
        )
        document.add_paragraph()
        document.add_paragraph()
        # Por sus servicios, gracias
        gracias_paragraph = document.add_paragraph()
        gracias_paragraph.paragraph_format.space_before = Pt(0)
        gracias_paragraph.paragraph_format.space_after = Pt(72)
        run_gracias = gracias_paragraph.add_run("Por sus servicios, gracias.")
        run_gracias.font.name = 'Gisha'
        run_gracias.font.size = Pt(12)
        document.add_paragraph()

        # Firma - Nombre
        firma_nombre_paragraph = document.add_paragraph()
        firma_nombre_paragraph.paragraph_format.space_before = Pt(48)
        firma_nombre_paragraph.paragraph_format.space_after = Pt(0)
        run_firma_nombre = firma_nombre_paragraph.add_run("LAURA RODRIGUEZ PADILLA")
        run_firma_nombre.font.name = 'Gisha'
        run_firma_nombre.font.size = Pt(12)
        run_firma_nombre.font.bold = True
        run_firma_nombre.font.italic = True

        # Firma - Cargo
        firma_cargo_paragraph = document.add_paragraph()
        firma_cargo_paragraph.paragraph_format.space_before = Pt(0)
        firma_cargo_paragraph.paragraph_format.space_after = Pt(0)
        run_firma_cargo = firma_cargo_paragraph.add_run("Directora de Gestion Humana")
        run_firma_cargo.font.name = 'Gisha'
        run_firma_cargo.font.size = Pt(12)
        run_firma_cargo.font.italic = True

        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Carta_Prorroga_{safe_name}.docx"
        return buffer.read(), filename
