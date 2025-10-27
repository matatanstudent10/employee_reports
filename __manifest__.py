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
        # Datos (comentado temporalmente por permisos - crear plantillas manualmente)
        # 'data/report_templates_data.xml',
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
