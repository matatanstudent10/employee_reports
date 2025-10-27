# -*- coding: utf-8 -*-

from odoo import models, api
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re


class HrEmployeeReportHelper(models.Model):
    """
    Extiende hr.employee con metodos helper para generar reportes con plantillas escalables.

    Estos métodos estarán disponibles en todos los modelos que hereden de hr.employee.
    """
    _inherit = 'hr.employee'

    def _get_template_text(self, code, default=''):
        """
        Obtiene el texto de una plantilla por su codigo.
        Si no existe, retorna el texto por defecto.

        Args:
            code (str): Codigo unico de la plantilla (ej: 'software_uso_equipos')
            default (str): Texto por defecto si no existe la plantilla

        Returns:
            str: Texto de la plantilla o el default

        Ejemplo:
            texto = self._get_template_text('mi_plantilla', 'Texto por defecto')
        """
        ReportTemplate = self.env['employee.report.template']
        return ReportTemplate.get_text(code, default)

    def _add_formatted_paragraph(self, document, text, bold_words=None,
                                 alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                                 font_name='Arial', font_size=11,
                                 space_before=12, space_after=12):
        """
        Agrega un parrafo con formato al documento, resaltando palabras especificas en negrita.

        Args:
            document: Documento Word (Document object)
            text (str): Texto del parrafo
            bold_words (list): Lista de palabras a poner en negrita (ej: ['SOFTWARE', 'IMPORTANTE'])
            alignment: Alineacion del parrafo (LEFT, CENTER, RIGHT, JUSTIFY)
            font_name (str): Nombre de la fuente
            font_size (int): Tamano de la fuente en puntos
            space_before (int): Espacio antes del parrafo en puntos
            space_after (int): Espacio despues del parrafo en puntos

        Returns:
            paragraph: El parrafo creado

        Ejemplo:
            self._add_formatted_paragraph(
                document,
                "El empleado debe usar SOFTWARE autorizado",
                bold_words=['SOFTWARE'],
                alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
            )
        """
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(space_before)
        paragraph.paragraph_format.space_after = Pt(space_after)
        paragraph.alignment = alignment

        if not bold_words:
            # Sin palabras en negrita, solo agregar el texto
            run = paragraph.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
        else:
            # Dividir el texto y aplicar negrita a palabras especificas
            pattern = '|'.join(re.escape(word) for word in bold_words)
            parts = re.split(f'({pattern})', text)

            for part in parts:
                run = paragraph.add_run(part)
                run.font.name = font_name
                run.font.size = Pt(font_size)
                if part in bold_words:
                    run.font.bold = True

        return paragraph

    def _add_bullet_point(self, document, text, bold_words=None,
                         font_name='Arial', font_size=11,
                         space_before=6, space_after=6):
        """
        Agrega un punto de lista con formato al documento.

        Args:
            document: Documento Word
            text (str): Texto del punto
            bold_words (list): Lista de palabras a poner en negrita
            font_name (str): Nombre de la fuente
            font_size (int): Tamano de la fuente en puntos
            space_before (int): Espacio antes del punto
            space_after (int): Espacio despues del punto

        Returns:
            paragraph: El punto de lista creado

        Ejemplo:
            self._add_bullet_point(
                document,
                "No instalar SOFTWARE no autorizado",
                bold_words=['SOFTWARE']
            )
        """
        punto = document.add_paragraph(style='List Bullet')
        punto.paragraph_format.space_before = Pt(space_before)
        punto.paragraph_format.space_after = Pt(space_after)
        punto.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        if not bold_words:
            run = punto.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
        else:
            # Dividir el texto y aplicar negrita a palabras especificas
            pattern = '|'.join(re.escape(word) for word in bold_words)
            parts = re.split(f'({pattern})', text)

            for part in parts:
                run = punto.add_run(part)
                run.font.name = font_name
                run.font.size = Pt(font_size)
                if part in bold_words:
                    run.font.bold = True

        return punto

    def _add_templated_paragraph(self, document, template_code, default_text='',
                                 bold_words=None, **kwargs):
        """
        METODO COMBINADO: Obtiene texto y formato de plantilla y lo agrega al documento.

        Este método obtiene el texto, palabras en negrita, tipo de letra y tamaño desde la plantilla.
        Si no existe la plantilla, usa los valores por defecto.

        Args:
            document: Documento Word
            template_code (str): Codigo de la plantilla
            default_text (str): Texto por defecto si no existe la plantilla
            bold_words (list): Palabras a poner en negrita (fallback)
            **kwargs: Otros parametros de formato (alignment, space_before, space_after, etc.)

        Returns:
            paragraph: El parrafo creado

        Ejemplo:
            self._add_templated_paragraph(
                document,
                'software_uso_equipos',  # codigo de plantilla
                default_text='El empleado recibio un equipo...',
                bold_words=['SOFTWARE'],  # solo si no hay plantilla
                alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
            )
        """
        # Obtener configuración completa de la plantilla
        template_config = self.env['employee.report.template'].get_template_config(
            template_code,
            default_text=default_text,
            default_bold_words=bold_words,
            default_font=kwargs.get('font_name', 'Arial'),
            default_size=kwargs.get('font_size', 11)
        )

        # Usar configuración de la plantilla, permitiendo override por kwargs
        final_kwargs = kwargs.copy()
        final_kwargs.setdefault('font_name', template_config['font_name'])
        final_kwargs.setdefault('font_size', template_config['font_size'])

        # Agregar parrafo con formato usando configuración de plantilla
        return self._add_formatted_paragraph(
            document,
            template_config['text'],
            template_config['bold_words'],
            **final_kwargs
        )

    def _add_templated_bullet(self, document, template_code, default_text='',
                             bold_words=None, **kwargs):
        """
        METODO COMBINADO: Obtiene texto y formato de plantilla y lo agrega como punto de lista.

        Este método obtiene el texto, palabras en negrita, tipo de letra y tamaño desde la plantilla.
        Si no existe la plantilla, usa los valores por defecto.

        Args:
            document: Documento Word
            template_code (str): Codigo de la plantilla
            default_text (str): Texto por defecto si no existe la plantilla
            bold_words (list): Palabras a poner en negrita (fallback)
            **kwargs: Otros parametros de formato (space_before, space_after, etc.)

        Returns:
            paragraph: El punto de lista creado

        Ejemplo:
            self._add_templated_bullet(
                document,
                'software_punto1',
                default_text='Repetir contra el empleado...',
                bold_words=['SOFTWARE']  # solo si no hay plantilla
            )
        """
        # Obtener configuración completa de la plantilla
        template_config = self.env['employee.report.template'].get_template_config(
            template_code,
            default_text=default_text,
            default_bold_words=bold_words,
            default_font=kwargs.get('font_name', 'Arial'),
            default_size=kwargs.get('font_size', 11)
        )

        # Usar configuración de la plantilla, permitiendo override por kwargs
        final_kwargs = kwargs.copy()
        final_kwargs.setdefault('font_name', template_config['font_name'])
        final_kwargs.setdefault('font_size', template_config['font_size'])

        # Agregar punto de lista con formato usando configuración de plantilla
        return self._add_bullet_point(
            document,
            template_config['text'],
            template_config['bold_words'],
            **final_kwargs
        )
