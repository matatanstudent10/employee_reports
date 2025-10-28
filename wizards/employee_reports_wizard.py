# -*- coding: utf-8 -*-

from odoo import models, fields, api, _
import io
import zipfile
import base64
import logging
import re

_logger = logging.getLogger(__name__)


def _sanitize_filename(name):
    """
    Genera un nombre de archivo seguro (ASCII, sin barras/espacios extra).

    Args:
        name (str): Nombre original del archivo

    Returns:
        str: Nombre sanitizado seguro para usar en archivos
    """
    # Normalizar: quitar saltos, slashes y caracteres peligrosos
    name = (name or '').strip()
    name = re.sub(r"[\\/]+", "-", name)
    name = re.sub(r"\s+", "_", name)
    # Quitar caracteres no imprimibles
    name = re.sub(r"[^0-9A-Za-z\-_.()[\]]+", "", name)
    if not name:
        name = 'file'
    return name


class EmployeeReportsWizard(models.TransientModel):
    _name = 'employee.reports.wizard'
    _description = 'Wizard para seleccionar reportes de empleado'

    employee_id = fields.Many2one('hr.employee', string='Empleado', required=True)
    report_type = fields.Selection([
        ('ingreso', 'Documentos de Ingreso'),
        ('salida', 'Documentos de Salida')
    ], string='Tipo de Reportes', required=True)

    # Reportes de Ingreso (15)
    report_ingreso_01 = fields.Boolean(string='1. Lista de Chequeo', default=False)
    report_ingreso_02 = fields.Boolean(string='2. Reporte de Ingreso', default=False)
    report_ingreso_03 = fields.Boolean(string='3. Inducción', default=False)
    report_ingreso_04 = fields.Boolean(string='4. Evaluación de Inducción', default=False)
    report_ingreso_05 = fields.Boolean(string='5. Hoja de Vida Corporativa', default=False)
    report_ingreso_06 = fields.Boolean(string='6. Afiliación Pensión', default=False)
    report_ingreso_07 = fields.Boolean(string='7. Afiliación Cesantías', default=False)
    report_ingreso_08 = fields.Boolean(string='8. Contrato Laboral', default=False)
    report_ingreso_09 = fields.Boolean(string='9. Cartas Prórroga', default=False)
    report_ingreso_10 = fields.Boolean(string='10. Otrosí Ingreso', default=False)
    report_ingreso_11 = fields.Boolean(string='11. Carta Manejo Software', default=False)
    report_ingreso_12 = fields.Boolean(string='12. Carta No Constitutivo Salario', default=False)
    report_ingreso_13 = fields.Boolean(string='13. Carta Reserva Confidencialidad', default=False)
    report_ingreso_14 = fields.Boolean(string='14. Otrosí Mantenimiento Vehículo', default=False)
    report_ingreso_15 = fields.Boolean(string='15. Entrenamiento', default=False)

    # Reportes de Salida (5)
    report_salida_01 = fields.Boolean(string='1. Lista de chequeo retiro', default=False)
    report_salida_02 = fields.Boolean(string='2. Paz y salvo liquidación', default=False)
    report_salida_03 = fields.Boolean(string='3. Autorizacion examenes retiro', default=False)
    report_salida_04 = fields.Boolean(string='4. Retiro caja de compensación familiar', default=False)
    report_salida_05 = fields.Boolean(string='5. Retiro cesantias desvinculación', default=False)

    @api.model
    def default_get(self, fields_list):
        """Establecer valores por defecto desde el contexto"""
        res = super().default_get(fields_list)
        if self.env.context.get('active_model') == 'hr.employee':
            res['employee_id'] = self.env.context.get('active_id')
        return res

    def _get_selected_reports(self):
        """Obtiene la lista de reportes seleccionados según el tipo"""
        selected_reports = []

        if self.report_type == 'ingreso':
            report_mapping = {
                'report_ingreso_01': 'employee_reports.report_ingreso_01_lista_chequeo',
                'report_ingreso_02': 'employee_reports.report_ingreso_02_reporte_ingreso',
                'report_ingreso_03': 'employee_reports.report_ingreso_03_induccion',
                'report_ingreso_04': 'employee_reports.report_ingreso_04_evaluacion_induccion',
                'report_ingreso_05': 'employee_reports.report_ingreso_05_hoja_vida_corporativa',
                'report_ingreso_06': 'employee_reports.report_ingreso_06_afiliacion_pension',
                'report_ingreso_07': 'employee_reports.report_ingreso_07_afiliacion_cesantias',
                'report_ingreso_08': 'employee_reports.report_ingreso_08_contrato_laboral',
                'report_ingreso_09': 'employee_reports.report_ingreso_09_cartas_prorroga',
                'report_ingreso_10': 'employee_reports.report_ingreso_10_otrosi_ingreso',
                'report_ingreso_11': 'employee_reports.report_ingreso_11_carta_manejo_software',
                'report_ingreso_12': 'employee_reports.report_ingreso_12_carta_no_constitutivo_salario',
                'report_ingreso_13': 'employee_reports.report_ingreso_13_carta_reserva_confidencialidad',
                'report_ingreso_14': 'employee_reports.report_ingreso_14_otrosi_mantenimiento_vehiculo',
                'report_ingreso_15': 'employee_reports.report_ingreso_15_entrenamiento',
            }
        else:  # salida
            report_mapping = {
                'report_salida_01': 'employee_reports.report_salida_01',
                'report_salida_02': 'employee_reports.report_salida_02',
                'report_salida_03': 'employee_reports.report_salida_03',
                'report_salida_04': 'employee_reports.report_salida_04',
                'report_salida_05': 'employee_reports.report_salida_05',
            }

        for field_name, report_xml_id in report_mapping.items():
            if getattr(self, field_name):
                selected_reports.append(report_xml_id)

        return selected_reports

    def _generate_reports_zip(self, report_xml_ids, zip_name_prefix='Documentos'):
        """
        Genera un ZIP en memoria con los reportes especificados.

        Args:
            report_xml_ids (list): Lista de external IDs de reportes
            zip_name_prefix (str): Prefijo para el nombre del archivo ZIP

        Returns:
            dict: Diccionario con 'datas' (base64) y 'filename'
        """
        self.ensure_one()
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            for report_xml_id in report_xml_ids:
                try:
                    # MAPEO DE REPORTES A GENERADORES DOCX
                    docx_generators = {
                        'employee_reports.report_ingreso_01_lista_chequeo': 'generate_lista_chequeo_docx',
                        'employee_reports.report_ingreso_02_reporte_ingreso': 'generate_reporte_ingreso_02_docx',
                        'employee_reports.report_ingreso_03_induccion': 'generate_reporte_ingreso_03_docx',
                        'employee_reports.report_ingreso_04_evaluacion_induccion': 'generate_reporte_ingreso_04_docx',
                        'employee_reports.report_ingreso_05_hoja_vida_corporativa': 'generate_reporte_ingreso_05_docx',
                        'employee_reports.report_ingreso_06_afiliacion_pension': 'generate_reporte_ingreso_06_docx',
                        'employee_reports.report_ingreso_07_afiliacion_cesantias': 'generate_reporte_ingreso_07_docx',
                        'employee_reports.report_ingreso_08_contrato_laboral': 'generate_reporte_ingreso_08_docx',
                        'employee_reports.report_ingreso_09_cartas_prorroga': 'generate_reporte_ingreso_09_docx',
                        'employee_reports.report_ingreso_10_otrosi_ingreso': 'generate_reporte_ingreso_10_docx',
                        'employee_reports.report_ingreso_11_carta_manejo_software': 'generate_reporte_ingreso_11_docx',
                        'employee_reports.report_ingreso_12_carta_no_constitutivo_salario': 'generate_reporte_ingreso_12_docx',
                        'employee_reports.report_ingreso_13_carta_reserva_confidencialidad': 'generate_reporte_ingreso_13_docx',
                        'employee_reports.report_ingreso_14_otrosi_mantenimiento_vehiculo': 'generate_reporte_ingreso_14_docx',
                        'employee_reports.report_ingreso_15_entrenamiento': 'generate_reporte_ingreso_15_docx',
                        'employee_reports.report_salida_01': 'generate_reporte_salida_01_docx',
                        'employee_reports.report_salida_02': 'generate_reporte_salida_02_docx',
                        'employee_reports.report_salida_03': 'generate_reporte_salida_03_docx',
                        'employee_reports.report_salida_04': 'generate_reporte_salida_04_docx',
                        'employee_reports.report_salida_05': 'generate_reporte_salida_05_docx',
                    }

                    # Generar DOCX
                    if report_xml_id in docx_generators:
                        generator_method = docx_generators[report_xml_id]
                        docx_bytes, docx_filename = getattr(self.employee_id, generator_method)()
                        zf.writestr(docx_filename, docx_bytes)
                        _logger.info('Reporte DOCX %s agregado al ZIP para empleado %s', report_xml_id, self.employee_id.name)
                    else:
                        _logger.warning('No hay generador DOCX para: %s', report_xml_id)

                except Exception as e:
                    _logger.exception('Error al procesar reporte %s: %s', report_xml_id, e)
                    continue

        zip_buffer.seek(0)
        zip_bytes = zip_buffer.read()
        zip_b64 = base64.b64encode(zip_bytes)
        filename = f"{zip_name_prefix}_{_sanitize_filename(self.employee_id.name)}.zip"

        return {
            'datas': zip_b64,
            'filename': filename
        }

    def action_generate_reports(self):
        """Genera el ZIP con los reportes seleccionados"""
        self.ensure_one()

        if not self.employee_id:
            return {
                'type': 'ir.actions.client',
                'tag': 'display_notification',
                'params': {
                    'title': _('Error'),
                    'message': _('Debe seleccionar un empleado'),
                    'type': 'danger',
                }
            }

        selected_reports = self._get_selected_reports()

        if not selected_reports:
            return {
                'type': 'ir.actions.client',
                'tag': 'display_notification',
                'params': {
                    'title': _('Error'),
                    'message': _('Debe seleccionar al menos un reporte'),
                    'type': 'warning',
                }
            }

        # Descarga directa sin guardar en ir.attachment
        return {
            'type': 'ir.actions.act_url',
            'url': f'/employee_reports/download_zip_get?wizard_id={self.id}',
            'target': 'new',
        }

