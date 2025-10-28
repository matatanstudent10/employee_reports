# -*- coding: utf-8 -*-

from odoo import models, api
from datetime import datetime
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


class ReporteSalida05(models.Model):
    _inherit = 'hr.employee'

    def _add_header_salida_05(self, section):
        """Agregar encabezado con logo y título."""
        header = section.header
        header_table = header.add_table(rows=1, cols=3, width=Inches(7.7))
        header_table.autofit = False

        # Logo izquierda
        left_cell = header_table.rows[0].cells[0]
        left_cell.width = Inches(4)
        logo_paragraph = left_cell.paragraphs[0]

        try:
            if self.company_id.logo:
                logo_data = base64.b64decode(self.company_id.logo)
                logo_path = f'/tmp/logo_{self.company_id.id}.png'
                with open(logo_path, 'wb') as f:
                    f.write(logo_data)
                run = logo_paragraph.add_run()
                run.add_picture(logo_path, width=Inches(3))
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

    
    def generate_reporte_salida_05_docx(self):
        """Genera el documento Word de Reporte de Salida 05."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        self._add_header_salida_05(section)

        meses = {1:'enero', 2:'febrero', 3:'marzo', 4:'abril', 5:'mayo', 6:'junio', 7:'julio', 8:'agosto', 9:'septiembre', 10:'octubre', 11:'noviembre', 12:'diciembre'}
        fecha_actual = datetime.now()
        fecha_actual_str = f"{fecha_actual.day} de {meses[fecha_actual.month]} de {fecha_actual.year}"
        
        fecha = document.add_paragraph()
        run = fecha.add_run()
        run.add_text(f'Medellín, {fecha_actual_str}')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(255, 0, 0)
        
        document.add_paragraph()
        
        tittle = document.add_paragraph()
        run = tittle.add_run()
        run.add_text('Señores')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.add_break()
        run2 = tittle.add_run()
        run2.add_text('FONDO DE PENSIONES Y CESANTIAS XXXXXXXXXXXXXX')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(12)
        run2.font.bold = True
        run2.add_break()
        run3 = tittle.add_run()
        run3.add_text('Medellín')
        run3.font.name = 'Gisha'
        run3.font.size = Pt(12)
        
        document.add_paragraph()
        
        asunto = document.add_paragraph()
        run = asunto.add_run()
        run.add_text('REF:')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.font.bold = True
        run2 = asunto.add_run()
        run2.add_text(' CERTIFICACIÓN')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(12)
        
        document.add_paragraph()
        document.add_paragraph()
        content = document.add_paragraph()
        content.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run = content.add_run()
        run.add_text('Certificamos que ')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        
        run2 = content.add_run()
        run2.add_text(self.name or "")
        run2.font.name = 'Gisha'
        run2.font.size = Pt(12)
        run2.font.bold = True
        
        run3 = content.add_run()
        run3.add_text(', identificado con la Cédula de Ciudadania No. ')
        run3.font.name = 'Gisha'
        run3.font.size = Pt(12)
        
        run4 = content.add_run()
        run4.add_text(self.identification_id or "")
        run4.font.name = 'Gisha'
        run4.font.size = Pt(12)
        run4.font.bold = True
        
        run5 = content.add_run()
        run5.add_text(', estuvo vinculado a la empresa desde el ')
        run5.font.name = 'Gisha'
        run5.font.size = Pt(12)
        
        run6 = content.add_run()
        run6.add_text(f'{self.first_contract_date.day} de {meses[self.first_contract_date.month]} de {self.first_contract_date.year}')
        run6.font.name = 'Gisha'
        run6.font.size = Pt(12)
        run6.font.bold = True
        run6.font.color.rgb = RGBColor(255, 0, 0)
        
        run7 = content.add_run()
        run7.add_text(' hasta el ')
        run7.font.name = 'Gisha'
        run7.font.size = Pt(12)
        
        run8 = content.add_run()
        run8.add_text(fecha_actual_str or "")
        run8.font.name = 'Gisha'
        run8.font.size = Pt(12)
        run8.font.bold = True
        run8.font.color.rgb = RGBColor(255, 0, 0)
        
        
        document.add_paragraph()
        
        objective = document.add_paragraph()
        run = objective.add_run()
        run.add_text('Este certificado se expide para efectos de entrega de cesantías.')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        
        document.add_paragraph()
        document.add_paragraph()
        
        farawell = document.add_paragraph()
        run = farawell.add_run()
        run.add_text('Cordialmente,')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        
        document.add_paragraph()
        document.add_paragraph()
        document.add_paragraph()
        dir_sig = document.add_paragraph()
        run = dir_sig.add_run()
        run.add_text('LAURA RODRIGUEZ PADILLA')
        run.font.name = 'Gisha'
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 0, 0)

        run3 = dir_sig.add_run()
        run3.add_text('\t\tRecibido: _____________________________')
        run3.font.name = 'Gisha'
        run3.font.size = Pt(12)
        run3.font.bold = True
        
        run3.add_break()
        
        run2 = dir_sig.add_run()
        run2.add_text('Directora de Gestión Humana')
        run2.font.name = 'Gisha'
        run2.font.size = Pt(12)
        run2.font.bold = True
        run2.font.color.rgb = RGBColor(255, 0, 0)
        
        run4 = dir_sig.add_run()
        run4.add_text('\t\tC.C')
        run4.font.name = 'Gisha'
        run4.font.size = Pt(12)
        run4.font.bold = True
        
        
        
        
        
        
        
        # Guardar en memoria
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Reporte_Salida_05_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        fecha_actual = datetime.now()
        meses = {1:'enero', 2:'febrero', 3:'marzo', 4:'abril', 5:'mayo', 6:'junio',
                7:'julio', 8:'agosto', 9:'septiembre', 10:'octubre', 11:'noviembre', 12:'diciembre'}
        fecha_actual_str = f"{fecha_actual.day} de {meses[fecha_actual.month]} de {fecha_actual.year}"

        variables = {
            'employee_name': str(self.name or ''),
            'employee_id': str(self.identification_id or ''),
            'company_name': str(self.company_id.name or ''),
            'nombre_fondo': 'FONDO DE PENSIONES Y CESANTIAS',
            'start_date': f'{self.first_contract_date.day} de {meses[self.first_contract_date.month]} de {self.first_contract_date.year}' if self.first_contract_date else '',
            'end_date': fecha_actual_str,
            'fecha_actual': fecha_actual_str,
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
