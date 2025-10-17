# -*- coding: utf-8 -*-

import json
import base64
import werkzeug
from odoo import http, _
from odoo.http import request
import logging

_logger = logging.getLogger(__name__)


class EmployeeReportsController(http.Controller):

    @http.route('/employee_reports/download_zip', type='http', auth='user', methods=['POST'])
    def download_zip(self, **kwargs):
        """
        Controlador para descargar ZIP de reportes directamente desde memoria.
        Recibe los datos del wizard y genera la descarga sin guardar en BD.
        """
        try:
            # Obtener datos del POST
            wizard_id = int(kwargs.get('wizard_id'))
            if not wizard_id:
                return werkzeug.exceptions.BadRequest("Missing wizard_id")

            # Obtener wizard
            wizard = request.env['employee.reports.wizard'].browse(wizard_id)
            if not wizard.exists():
                return werkzeug.exceptions.NotFound("Wizard not found")

            # Obtener reportes seleccionados
            selected_reports = wizard._get_selected_reports()
            if not selected_reports:
                return werkzeug.exceptions.BadRequest("No reports selected")

            # Generar ZIP en memoria
            zip_name_prefix = 'Documentos_Ingreso' if wizard.report_type == 'ingreso' else 'Documentos_Salida'
            zip_data = wizard._generate_reports_zip(selected_reports, zip_name_prefix=zip_name_prefix)

            # Decodificar base64 a bytes
            zip_bytes = base64.b64decode(zip_data['datas'])
            filename = zip_data['filename']

            # Crear respuesta HTTP con el archivo
            response = request.make_response(
                zip_bytes,
                headers=[
                    ('Content-Type', 'application/zip'),
                    ('Content-Disposition', f'attachment; filename="{filename}"'),
                    ('Content-Length', len(zip_bytes)),
                    ('Cache-Control', 'no-cache, no-store, must-revalidate'),
                    ('Pragma', 'no-cache'),
                    ('Expires', '0'),
                ]
            )

            _logger.info('ZIP descargado directamente para empleado %s: %s', wizard.employee_id.name, filename)
            return response

        except Exception as e:
            _logger.exception('Error al descargar ZIP: %s', e)
            return werkzeug.exceptions.InternalServerError("Error generating ZIP file")

    @http.route('/employee_reports/download_zip_get', type='http', auth='user', methods=['GET'])
    def download_zip_get(self, wizard_id=None, **kwargs):
        """
        Método GET alternativo para compatibilidad.
        Redirige al wizard si no hay datos suficientes.
        """
        if not wizard_id:
            return werkzeug.exceptions.BadRequest("Missing wizard_id parameter")

        try:
            wizard_id = int(wizard_id)
            # Redirigir al método POST con los datos necesarios
            return self.download_zip(wizard_id=wizard_id, **kwargs)
        except ValueError:
            return werkzeug.exceptions.BadRequest("Invalid wizard_id parameter")