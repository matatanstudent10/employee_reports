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
import tempfile
from datetime import datetime

class hr_employee(models.Model):
    _inherit = 'hr.employee'
    
    def _add_header_ingreso_07(self, section):
        header = section.header
        header_ingreso_07 = header.paragraphs[0]
        header_run = header_ingreso_07.add_run()
        header_run.add_text("\t Solicitud afiliacion AFC")
        header_run.font.size = Pt(12)
        header_run.font.color.rgb = RGBColor(0, 0, 0)
        header_run.font.name = ('Gisha')
        header_run.font.bold = True
        
        
    @api.model
    def _meses_dict(self):
        return {
            1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
            5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
            9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
        }
        
        
    def generate_reporte_ingreso_07_docx(self):
        self.ensure_one()
        document = Document()
        section = document.sections[0]
        self._add_header_ingreso_07(section)
        
        fecha_hoy = datetime.now()
        meses = self._meses_dict()
        fecha_formateada = f'Medellín, {fecha_hoy.day:02d} de {meses[fecha_hoy.month]} del {fecha_hoy.year}'
        fecha_para = document.add_paragraph()
        fecha_run = fecha_para.add_run()
        fecha_run.add_text(fecha_formateada)
        fecha_run.font.size = Pt(12)
        fecha_run.font.color.rgb = RGBColor(255, 0, 0)
        fecha_run.font.name = ('Gisha')
        
        document.add_paragraph()
        document.add_paragraph()
        
        entidad = document.add_paragraph()
        run = entidad.add_run()
        run.add_text("Señores")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = ('Gisha')

        
        entidad2 = document.add_paragraph()
        run = entidad2.add_run()
        run.add_text("EMPAQUETADURAS Y EMPAQUES S.A.")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = ('Gisha')
        run.font.bold = True
        
        entidad3 = document.add_paragraph()
        run = entidad3.add_run()
        run.add_text("La ciudad")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = ('Gisha')
        
        document.add_paragraph()
        document.add_paragraph()
        
        asunto = document.add_paragraph()
        run = asunto.add_run()
        run.add_text("Asunto:")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = ('Gisha')
        run.font.bold = True
        run2 = asunto.add_run(" Solicitud afiliacion a AFC")
        run2.font.size = Pt(12)
        run2.font.color.rgb = RGBColor(0, 0, 0)
        run2.font.name = ('Gisha')
        
        document.add_paragraph()
        
        saludo = document.add_paragraph()
        run = saludo.add_run()
        run.add_text("Cordial saludo")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = ('Gisha')
        
        document.add_paragraph()
        document.add_paragraph()
        
        nombre = str(self.name)
        cedula = str(self.identification_id)
        certifi = document.add_paragraph()

        run1 = certifi.add_run("Yo ")
        run1.font.size = Pt(12)
        run1.font.color.rgb = RGBColor(0, 0, 0)
        run1.font.name = 'Gisha'

        run2 = certifi.add_run(nombre)
        run2.font.size = Pt(12)
        run2.font.color.rgb = RGBColor(0, 0, 0)
        run2.font.name = 'Gisha'
        run2.font.underline = True

        run3 = certifi.add_run()
        run3.add_text(f' con cédula de ciudadanía')
        run3.font.size = Pt(12)
        run3.font.color.rgb = RGBColor(0, 0, 0)
        run3.font.name = 'Gisha'
        
        run4 = certifi.add_run(cedula)
        run4.font.size = Pt(12)
        run4.font.color.rgb = RGBColor(0, 0, 0)
        run4.font.name = 'Gisha'
        run4.font.underline = True
        
        run5 = certifi.add_run(" certifico que no tengo AFC y deseo afiliarme en la AFC ___________________________________")
        run5.font.size = Pt(12)
        run5.font.color.rgb = RGBColor(0, 0, 0)
        run5.font.name = 'Gisha'
        
        
        document.add_paragraph()
        document.add_paragraph()

        despedida = document.add_paragraph()
        run = despedida.add_run()
        run.add_text("Cordial saludo")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        
        document.add_paragraph()
        document.add_paragraph()
        
        linea = document.add_paragraph()
        run = linea.add_run()
        run.add_text("__________________________________________________________________")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        
        manual_cc = document.add_paragraph()
        run = manual_cc.add_run()
        run.add_text("C.C")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        run.font.bold = True
        
        
        
        
        
        #al final del maqueteado debo guardar en memoria el archivo y retornar los bytes + el nombre del archivo
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)
        
        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Solicitud_Afiliacion_AFC_{safe_name}.docx"
        return buffer.read(), filename
        
        
