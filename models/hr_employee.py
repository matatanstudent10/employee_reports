# -*- coding: utf-8 -*-

from odoo import models, api, _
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


class HrEmployee(models.Model):
    _inherit = 'hr.employee'

    def _generate_reports_zip(self, report_xml_ids, zip_name_prefix='Documentos'):
        """
        Genera un ZIP en memoria con los reportes especificados.

        Args:
            report_xml_ids (list): Lista de external IDs de reportes (ej: 'module.report_id')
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
                        docx_bytes, docx_filename = getattr(self, generator_method)()
                        zf.writestr(docx_filename, docx_bytes)
                        _logger.info('Reporte DOCX %s agregado al ZIP para empleado %s', report_xml_id, self.name)
                    else:
                        _logger.warning('No hay generador DOCX para: %s', report_xml_id)

                except Exception as e:
                    _logger.exception('Error al procesar reporte %s: %s', report_xml_id, e)
                    continue

        zip_buffer.seek(0)
        zip_bytes = zip_buffer.read()
        zip_b64 = base64.b64encode(zip_bytes)
        filename = f"{zip_name_prefix}_{_sanitize_filename(self.name)}.zip"

        return {
            'datas': zip_b64,
            'filename': filename
        }

    def action_print_ingreso_documents(self):
        """
        Abre wizard para seleccionar documentos de ingreso.

        Returns:
            dict: Acción para abrir el wizard de selección
        """
        self.ensure_one()
        return {
            'name': _('Seleccionar Documentos de Ingreso'),
            'type': 'ir.actions.act_window',
            'res_model': 'employee.reports.wizard',
            'view_mode': 'form',
            'view_id': self.env.ref('employee_reports.view_employee_reports_wizard_ingreso_form').id,
            'target': 'new',
            'context': {
                'default_employee_id': self.id,
                'default_report_type': 'ingreso',
            }
        }

    def action_print_salida_documents(self):
        """
        Abre wizard para seleccionar documentos de salida.

        Returns:
            dict: Acción para abrir el wizard de selección
        """
        self.ensure_one()
        return {
            'name': _('Seleccionar Documentos de Salida'),
            'type': 'ir.actions.act_window',
            'res_model': 'employee.reports.wizard',
            'view_mode': 'form',
            'view_id': self.env.ref('employee_reports.view_employee_reports_wizard_salida_form').id,
            'target': 'new',
            'context': {
                'default_employee_id': self.id,
                'default_report_type': 'salida',
            }
        }
        

