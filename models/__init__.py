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
from . import report_ingreso_01
from . import report_ingreso_02
from . import report_ingreso_03
from . import report_ingreso_04
from . import report_ingreso_05
from . import report_ingreso_06
from . import report_ingreso_07
from . import report_ingreso_08
from . import report_ingreso_09
from . import report_ingreso_10
from . import report_ingreso_11
from . import report_ingreso_12
from . import report_ingreso_13
from . import report_ingreso_14
from . import report_ingreso_15

# Reportes de Salida
from . import report_salida_01
from . import report_salida_02
from . import report_salida_03
from . import report_salida_04
from . import report_salida_05
