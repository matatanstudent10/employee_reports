# -*- coding: utf-8 -*-

# IMPORTANTE: El orden de importación es crítico
# 1. report_templates - Define employee.report.template
# 2. report_base - Define report.base.helper (modelo abstracto)
# 3. hr_employee - Hereda de hr.employee y report.base.helper
# 4. Reportes - Heredan de hr.employee (que ya tiene report.base.helper)

from . import report_templates
from . import report_base
from . import hr_employee

# Reportes de Ingreso
from . import ingreso_lista_chequeo
from . import ingreso_reporte_ingreso
from . import ingreso_induccion
from . import ingreso_evaluacion_induccion
from . import ingreso_hoja_vida_corporativa
from . import ingreso_afiliacion_pension
from . import ingreso_afiliacion_cesantias
from . import ingreso_contrato_laboral
from . import ingreso_cartas_prorroga
from . import ingreso_otrossi_ingreso
from . import ingreso_carta_software
from . import ingreso_carta_no_constitutivo_salario
from . import ingreso_carta_reserva_confidencialidad
from . import ingreso_otrossi_mantenimiento_vehiculo
from . import ingreso_entrenamiento

# Reportes de Salida
from . import salida_lista_chequeo_retiro
from . import salida_paz_salvo_liquidacion
from . import salida_autorizacion_examenes_retiro
from . import salida_retiro_caja_compensacion
from . import salida_retiro_cesantias_desvinculacion
