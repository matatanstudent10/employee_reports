# -*- coding: utf-8 -*-
{
    'name': 'Employee Reports',
    'version': '15.0.1.0.0',
    'summary': 'Generar y descargar ZIP con documentos de ingreso/salida del empleado',
    'description': """
        Módulo para generar reportes de empleados en formato DOCX descargables en ZIP.

        Características:
        - Botón para imprimir documentos de ingreso (ZIP con 15 documentos DOCX)
        - Botón para imprimir documentos de salida (ZIP con 5 documentos DOCX)
        - Generación automática de todos los reportes en formato Word editable
        - Wizard para seleccionar qué documentos incluir en el ZIP
    """,
    'category': 'Human Resources',
    'author': 'Jaime León',
    'website': 'https://www.empaquetadurasyempaques.com',
    'license': 'LGPL-3',
    'depends': [
        'hr',
    ],
    'data': [
        # Seguridad
        'security/ir.model.access.csv',
        # Datos - Plantillas por defecto para cada reporte
        # Ingreso - 15 reportes
        'data/ingreso_afiliacion_cesantias_templates.xml',
        'data/ingreso_afiliacion_pension_templates.xml',
        'data/ingreso_carta_no_constitutivo_salario_templates.xml',
        'data/ingreso_carta_software_templates.xml',
        'data/ingreso_carta_reserva_confidencialidad_templates.xml',
        'data/ingreso_cartas_prorroga_templates.xml',
        'data/ingreso_lista_chequeo_templates.xml',
        'data/ingreso_reporte_ingreso_templates.xml',
        'data/ingreso_otrossi_mantenimiento_vehiculo_templates.xml',
        'data/ingreso_otrossi_ingreso_templates.xml',
        'data/ingreso_induccion_templates.xml',
        'data/ingreso_evaluacion_induccion_templates.xml',
        'data/ingreso_hoja_vida_corporativa_templates.xml',
        'data/ingreso_entrenamiento_templates.xml',
        'data/ingreso_contrato_laboral_templates.xml',
        # Salida - 5 reportes
        'data/salida_lista_chequeo_retiro_templates.xml',
        'data/salida_paz_salvo_liquidacion_templates.xml',
        'data/salida_autorizacion_examenes_retiro_templates.xml',
        'data/salida_retiro_caja_compensacion_templates.xml',
        'data/salida_retiro_cesantias_desvinculacion_templates.xml',
        # Vistas
        'views/hr_employee_views.xml',
        'views/report_templates_views.xml',
        # Wizards
        'wizards/employee_reports_wizard_views.xml',
    ],
    'external_dependencies': {
        'python': ['docx'],
    },
    'installable': True,
    'application': False,
    'auto_install': False,
}
