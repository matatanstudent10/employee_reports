# Contexto de Trabajo - Módulo Employee Reports

## Objetivo General
Convertir todos los informes de empleados (ingreso y salida) en **sistemas completamente escalables** donde:
- Los textos, títulos, encabezados se configuren desde Odoo (no desde código Python)
- Todos los párrafos usen el sistema de plantillas (`employee.report.template`)
- Datos como nombres de funcionarios, códigos, teléfonos sean variables configurables
- Al instalar el módulo, vengan plantillas pre-configuradas por defecto

## Entendimiento del Sistema de Plantillas

### Modelo: `employee.report.template`
```python
class ReportTemplate(models.Model):
    _name = 'employee.report.template'

    name = fields.Char('Nombre de la Plantilla')
    code = fields.Char('Codigo')  # Identificador único (ej: 'software_uso_equipos')
    content = fields.Text('Contenido')  # Texto sin formato
    bold_words = fields.Text('Palabras en Negrita')  # Separadas por comas
    font_name = fields.Selection([...], default='Arial')
    font_size = fields.Integer('Tamaño de Letra', default=11)
```

### Métodos Helper (en `report_base.py`)
```python
# Método 1: Obtener solo texto
texto = self._get_template_text('mi_codigo', 'Texto por defecto')

# Método 2: Párrafo con formato (personalizado)
self._add_formatted_paragraph(
    document,
    text="Mi texto aquí",
    bold_words=['PALABRA1', 'PALABRA2'],
    font_name='Gisha',
    font_size=11
)

# Método 3: Párrafo con plantilla (RECOMENDADO)
self._add_templated_paragraph(
    document,
    'codigo_plantilla',
    default_text='Texto por defecto si no existe plantilla',
    bold_words=['PALABRA'],  # Fallback si no hay en plantilla
    font_name='Gisha',
    font_size=11
)

# Método 4: Punto de lista con plantilla
self._add_templated_bullet(
    document,
    'codigo_plantilla',
    default_text='Texto del punto'
)
```

## Nomenclatura de Archivos (YA APLICADA)

### Reportes de Ingreso (15 archivos):
1. `ingreso_lista_chequeo.py` - Lista de chequeo hoja de vida
2. `ingreso_reporte_ingreso.py` - Reporte de ingreso
3. `ingreso_induccion.py` - Inducción
4. `ingreso_evaluacion_induccion.py` - Evaluación a la inducción
5. `ingreso_hoja_vida_corporativa.py` - Hoja de vida corporativa
6. `ingreso_afiliacion_pension.py` - Afiliación a pensión
7. `ingreso_afiliacion_cesantias.py` - Afiliación a cesantías
8. `ingreso_contrato_laboral.py` - Contrato laboral
9. `ingreso_cartas_prorroga.py` - Cartas de prorroga
10. `ingreso_otrossi_ingreso.py` - Otrosí de ingreso
11. `ingreso_carta_software.py` - Carta Manejo de Software
12. `ingreso_carta_no_constitutivo_salario.py` - Carta No constitutivo de salario
13. `ingreso_carta_reserva_confidencialidad.py` - Carta de reserva y confidencialidad
14. `ingreso_otrossi_mantenimiento_vehiculo.py` - Otrosí Mantenimiento de vehículo
15. `ingreso_entrenamiento.py` - Entrenamiento

### Reportes de Salida (5 archivos):
1. `salida_lista_chequeo_retiro.py` - Lista de chequeo retiro
2. `salida_paz_salvo_liquidacion.py` - Paz y salvo liquidación
3. `salida_autorizacion_examenes_retiro.py` - Autorización exámenes de retiro
4. `salida_retiro_caja_compensacion.py` - Retiro caja de compensación familiar
5. `salida_retiro_cesantias_desvinculacion.py` - Retiro de cesantías desvinculación

## Plantillas Variables Necesarias

### Variables Globales (Reutilizables en todos los informes)
```
directora_nombre = 'LAURA RODRIGUEZ PADILLA'
directora_cargo = 'Directora de Gestión Humana'
representante_legal_nombre = '[Nombre Representante Legal]'
representante_legal_cargo = 'Representante Legal'
empresa_nombre = 'EMPAQUETADURAS Y EMPAQUES S.A.'
empresa_nit = '890.915.475-1'
```

### Variables de Encabezado (por reporte)
Cada reporte tiene:
```
codigo_documento = 'FGH-XX' (varía por reporte)
titulo_documento = 'Título específico'
fecha_vigencia = 'dd/mm/yyyy'
```

### Estructura de Códigos de Plantilla
Formato: `{tipo}_{reporte}_{elemento}`
Ejemplos:
- `ingreso_afiliacion_cesantias_titulo` - Título del documento
- `ingreso_afiliacion_cesantias_codigo` - Código FGH
- `ingreso_afiliacion_cesantias_para1` - Primer párrafo
- `ingreso_afiliacion_cesantias_para2` - Segundo párrafo
- etc.

## Estado Actual del Trabajo

### ✅ COMPLETADO:
1. ✅ Renombramiento de todos los archivos (ingreso_* y salida_*)
2. ✅ Actualización de `__init__.py`
3. ✅ Entendimiento del sistema de plantillas
4. ✅ Análisis completo de `ingreso_afiliacion_cesantias.py`
5. ✅ Testing inicial del enfoque por palabra (V1 - no funcionó)
6. ✅ Validación XML y Python syntax
7. ✅ **REFACTORIZACIÓN V2**: Plantillas por SECCIONES LÓGICAS
8. ✅ Creación de 7 plantillas XML agrupadas por sección
9. ✅ Refactorización completa de `ingreso_afiliacion_cesantias.py` con:
   - Método `_replace_variables_in_text()` para sustitución de placeholders
   - Método `_process_bold_words_after_substitution()` para manejo inteligente de negritas
   - 7 secciones usando `_add_formatted_paragraph()` con contenido completo
10. ✅ Actualización de manifest.py

### 🔄 EN PROGRESO:
- Testing de V2 implementation
- Verificar que documento genera correctamente
- Validar que estructura visual coincide con original

### ⏳ PENDIENTE:
1. Instalar módulo y probar generación de documento
2. Verificar visual vs original.jpg
3. Replicar patrón V2 a los otros 19 reportes
4. Crear configuración global de variables (nombres de funcionarios, etc.)
5. Testing e instalación final del módulo

## Anatomía de un Informe Escalable

Cada informe debe tener:

### 1. HEADER (Encabezado)
```
- Logo (desde company_id.logo)
- Título (desde plantilla: 'codigo_titulo')
- Código documento (desde plantilla: 'codigo_documento')
- Fecha vigencia (desde plantilla: 'codigo_fecha_vigencia')
```

### 2. CONTENIDO (Párrafos)
```
- Cada párrafo usa self._add_templated_paragraph()
- Código: 'reporte_elemento'
- Default text como fallback
- Bold words desde plantilla
```

### 3. FIRMA (Footer)
```
- Nombre y cargo de quien firma (variable)
- Línea para recibido/C.C (variable)
- Fecha actual (dinámica)
```

### 4. DATOS DEL EMPLEADO
```
- Nombre: self.name
- Cédula: self.identification_id
- Ciudad: self.address_id.city
- Cargo: self.job_id.name
- Otros datos dinámicos
```

## Próximos Pasos (Sesión Actual)

1. **Revisar `ingreso_afiliacion_cesantias.py` completamente**
   - Entender estructura actual
   - Identificar elementos escalables

2. **Crear plantillas para este reporte**
   - Encabezado (titulo, codigo, fecha)
   - Todos los párrafos
   - Variables dinámicas

3. **Crear archivo de datos por defecto**
   - XML o Python que cree las plantillas automáticamente al instalar

4. **Refactorizar `ingreso_afiliacion_cesantias.py`**
   - Usar `self._add_templated_paragraph()` para todo
   - Eliminar strings hardcodeados
   - Variables configurables

## Referencias Útiles

### Archivo de Documentación de Plantillas
- Ubicación: `/odoo15/custom/addons/employee_reports/models/report_templates.py`
- Modelo: `employee.report.template`

### Archivo Base con Helpers
- Ubicación: `/odoo15/custom/addons/employee_reports/models/report_base.py`
- Métodos: `_add_templated_paragraph()`, `_add_templated_bullet()`, etc.

### Ejemplo de Uso Correcto
```python
# Párrafo con plantilla (RECOMENDADO)
self._add_templated_paragraph(
    document,
    'ingreso_afiliacion_cesantias_certificacion',
    default_text=f'Yo {self.name} con cédula {self.identification_id} certifico...',
    bold_words=['AFC'],
    font_name='Gisha',
    font_size=12,
    alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
    space_before=12,
    space_after=12
)
```

## Notas Importantes

- **NUNCA** dejar strings hardcodeados en el código Python
- **SIEMPRE** usar plantillas como fallback con `default_text`
- **Palabras en negrita** deben venir de la plantilla preferentemente
- **Variables dinámicas** (nombre, cédula) se pueden insertar en el default_text con f-strings
- **Colores** (rojo para variables) se aplican en el código Python
- **Datos por defecto** deben estar en XML/YAML para instalación automática

---

**Última actualización**: 28 de Octubre, 2024
**Estado**: Iniciando análisis de `ingreso_afiliacion_cesantias.py`
