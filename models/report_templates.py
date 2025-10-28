# -*- coding: utf-8 -*-

from odoo import models, fields, api
from odoo.exceptions import ValidationError


class ReportTemplate(models.Model):
    _name = 'employee.report.template'
    _description = 'Plantillas de Textos para Reportes'

    name = fields.Char('Nombre de la Plantilla', required=True)
    code = fields.Char('Codigo', required=True, help='Codigo unico para identificar el texto en el codigo')
    report_code = fields.Selection([
        ('ingreso_lista_chequeo', 'Ingreso - Lista de Chequeo'),
        ('ingreso_reporte_ingreso', 'Ingreso - Reporte de Ingreso'),
        ('ingreso_induccion', 'Ingreso - Inducción'),
        ('ingreso_evaluacion_induccion', 'Ingreso - Evaluación Inducción'),
        ('ingreso_hoja_vida_corporativa', 'Ingreso - Hoja de Vida Corporativa'),
        ('ingreso_afiliacion_pension', 'Ingreso - Afiliación Pensión'),
        ('ingreso_afiliacion_cesantias', 'Ingreso - Afiliación Cesantías'),
        ('ingreso_contrato_laboral', 'Ingreso - Contrato Laboral'),
        ('ingreso_cartas_prorroga', 'Ingreso - Cartas Prórroga'),
        ('ingreso_otrossi_ingreso', 'Ingreso - Otrosí Ingreso'),
        ('ingreso_carta_software', 'Ingreso - Carta Manejo Software'),
        ('ingreso_carta_no_constitutivo_salario', 'Ingreso - Carta No Constitutivo Salario'),
        ('ingreso_carta_reserva_confidencialidad', 'Ingreso - Carta Reserva Confidencialidad'),
        ('ingreso_otrossi_mantenimiento_vehiculo', 'Ingreso - Otrosí Mantenimiento Vehículo'),
        ('ingreso_entrenamiento', 'Ingreso - Entrenamiento'),
        ('salida_lista_chequeo_retiro', 'Salida - Lista Chequeo Retiro'),
        ('salida_paz_salvo_liquidacion', 'Salida - Paz y Salvo Liquidación'),
        ('salida_autorizacion_examenes_retiro', 'Salida - Autorización Exámenes Retiro'),
        ('salida_retiro_caja_compensacion', 'Salida - Retiro Caja Compensación'),
        ('salida_retiro_cesantias_desvinculacion', 'Salida - Retiro Cesantías Desvinculación'),
    ], string='Reporte', required=True, help='Reporte al que pertenece esta plantilla')
    content = fields.Text('Contenido', required=True, help='Texto sin formato HTML')
    active = fields.Boolean('Activo', default=True)

    # Campos de formato
    bold_words = fields.Text(
        'Palabras en Negrita',
        help='Palabras separadas por comas que irán en negrita. Ej: SOFTWARE, EMPRESA, EMPLEADO'
    )

    font_name = fields.Selection([
        ('Arial', 'Arial'),
        ('Times New Roman', 'Times New Roman'),
        ('Calibri', 'Calibri'),
        ('Verdana', 'Verdana'),
        ('Gisha', 'Gisha'),
        ('Comic Sans MS', 'Comic Sans MS'),
        ('Georgia', 'Georgia'),
        ('Trebuchet MS', 'Trebuchet MS'),
        ('Tahoma', 'Tahoma'),
        ('Courier New', 'Courier New'),
        ('Helvetica', 'Helvetica'),
        ('Garamond', 'Garamond'),
        ('Palatino', 'Palatino'),
        ('Book Antiqua', 'Book Antiqua'),
        ('Century Gothic', 'Century Gothic')
    ], string='Tipo de Letra', default='Arial')

    font_size = fields.Integer('Tamaño de Letra', default=11, help='Tamaño en puntos (pt)')


    @api.constrains('code', 'active')
    def _check_code_unique_active(self):
        for record in self:
            if record.active:
                existing = self.search([
                    ('code', '=', record.code),
                    ('active', '=', True),
                    ('id', '!=', record.id)
                ])
                if existing:
                    raise ValidationError(f'Ya existe una plantilla activa con el código "{record.code}". Solo puede haber una plantilla activa por código.')

    @api.model
    def create(self, vals):
        if vals.get('active', True):
            existing = self.search([
                ('code', '=', vals.get('code')),
                ('active', '=', True)
            ])
            if existing:
                raise ValidationError(f'Ya existe una plantilla activa con el código "{vals.get("code")}". Solo puede haber una plantilla activa por código.')
        return super().create(vals)

    @api.model
    def get_text(self, code, default=''):
        """Obtener texto por codigo, retorna default si no existe"""
        template = self.search([('code', '=', code), ('active', '=', True)], limit=1)
        return template.content if template else default

    @api.model
    def get_template_config(self, code, default_text='', default_bold_words=None, default_font='Arial', default_size=11):
        """
        Obtener configuración completa de plantilla por código.

        Returns:
            dict: {
                'text': str,
                'bold_words': list,
                'font_name': str,
                'font_size': int
            }
        """
        template = self.search([('code', '=', code), ('active', '=', True)], limit=1)

        if template:
            bold_words = []
            if template.bold_words:
                bold_words = [word.strip() for word in template.bold_words.split(',') if word.strip()]

            return {
                'text': template.content or default_text,
                'bold_words': bold_words or default_bold_words or [],
                'font_name': template.font_name or default_font,
                'font_size': template.font_size or default_size
            }
        else:
            return {
                'text': default_text,
                'bold_words': default_bold_words or [],
                'font_name': default_font,
                'font_size': default_size
            }
