# Employee Reports - Módulo Odoo 15

## 📋 Descripción

Módulo para generar documentos de empleados en formato **DOCX (Microsoft Word)** descargables en **ZIP**.

Este módulo permite generar automáticamente documentos de ingreso y salida para empleados, facilitando el proceso de gestión documental de Recursos Humanos.

## ✨ Características

- ✅ **15 Documentos de Ingreso** en formato DOCX editable
- ✅ **5 Documentos de Salida** en formato DOCX editable
- ✅ **Descarga en ZIP** con múltiples documentos
- ✅ **Wizard de selección** para elegir qué documentos incluir
- ✅ **Generación automática** con datos del empleado
- ✅ **Diseño profesional** con logo de empresa, fuente Gisha, y formato carta
- ✅ **Todos los bordes visibles** en tablas

## 🎯 Documentos Generados

### 📥 Documentos de Ingreso (15)

1. **Lista de Chequeo** - Checklist de 43 documentos requeridos
2. **Reporte de Ingreso** - Información básica del empleado
3. **Inducción** - Documento de inducción corporativa
4. **Evaluación de Inducción** - Formulario de evaluación
5. **Hoja de Vida Corporativa** - CV interno
6. **Afiliación Pensión** - Documento de afiliación a fondo de pensiones
7. **Afiliación Cesantías** - Documento de afiliación a fondo de cesantías
8. **Contrato Laboral** - Plantilla de contrato
9. **Cartas Prórroga** - Cartas de prórroga contractual
10. **Otrosí Ingreso** - Otrosí de ingreso
11. **Carta Manejo Software** - Compromiso de manejo de software
12. **Carta No Constitutivo Salario** - Carta sobre beneficios extralegales
13. **Carta Reserva Confidencialidad** - Acuerdo de confidencialidad
14. **Otrosí Mantenimiento Vehículo** - Otrosí para vehículos
15. **Entrenamiento** - Registro de entrenamientos

### 📤 Documentos de Salida (5)

1. **Reporte de Salida 01**
2. **Reporte de Salida 02**
3. **Reporte de Salida 03**
4. **Reporte de Salida 04**
5. **Reporte de Salida 05**

## 🔧 Requisitos Técnicos

### Versión de Odoo
- **Odoo 15.0**

### Dependencias de Odoo
- `hr` (Recursos Humanos)

### Dependencias de Python

```bash
# Librería principal para generación de documentos Word
python-docx==1.1.2
```

### Instalación de Dependencias

```bash
# En el servidor de producción, ejecutar:
pip3 install python-docx==1.1.2

# O si usas un entorno virtual:
/ruta/a/tu/venv/bin/pip install python-docx==1.1.2
```

## 📦 Instalación del Módulo

### 1. Copiar el módulo
```bash
# Copiar el directorio del módulo a la carpeta de addons
cp -r employee_reports /odoo15/custom/addons/
```

### 2. Instalar dependencias Python
```bash
pip3 install python-docx==1.1.2
```

### 3. Actualizar lista de aplicaciones
- Ir a **Aplicaciones** en Odoo
- Hacer clic en **Actualizar Lista de Aplicaciones**
- Buscar "Employee Reports"
- Hacer clic en **Instalar**

## 🚀 Uso del Módulo

### Generar Documentos de Ingreso

1. Ir a **Empleados**
2. Seleccionar un empleado
3. Hacer clic en el botón **Imprimir Documentos Ingreso**
4. En el wizard, seleccionar los documentos deseados
5. Hacer clic en **Generar Reportes**
6. Se descargará un archivo ZIP con los documentos en formato DOCX

### Generar Documentos de Salida

1. Ir a **Empleados**
2. Seleccionar un empleado
3. Hacer clic en el botón **Imprimir Documentos Salida**
4. En el wizard, seleccionar los documentos deseados
5. Hacer clic en **Generar Reportes**
6. Se descargará un archivo ZIP con los documentos en formato DOCX

## 📁 Estructura del Módulo

```
employee_reports/
├── __init__.py
├── __manifest__.py
├── README.md                          # Este archivo
├── requirements.txt                   # Dependencias Python
├── controllers/
│   ├── __init__.py
│   └── main.py                        # Controlador para descarga de ZIP
├── models/
│   ├── __init__.py
│   ├── hr_employee.py                 # Extensión del modelo hr.employee
│   ├── report_ingreso_01.py          # Lista de Chequeo (DOCX)
│   ├── report_ingreso_02.py          # Reporte de Ingreso (DOCX)
│   ├── report_ingreso_03.py          # Inducción (DOCX)
│   ├── report_ingreso_04.py          # Evaluación de Inducción (DOCX)
│   ├── report_ingreso_05.py          # Hoja de Vida Corporativa (DOCX)
│   ├── report_ingreso_06.py          # Afiliación Pensión (DOCX)
│   ├── report_ingreso_07.py          # Afiliación Cesantías (DOCX)
│   ├── report_ingreso_08.py          # Contrato Laboral (DOCX)
│   ├── report_ingreso_09.py          # Cartas Prórroga (DOCX)
│   ├── report_ingreso_10.py          # Otrosí Ingreso (DOCX)
│   ├── report_ingreso_11.py          # Carta Manejo Software (DOCX)
│   ├── report_ingreso_12.py          # Carta No Constitutivo Salario (DOCX)
│   ├── report_ingreso_13.py          # Carta Reserva Confidencialidad (DOCX)
│   ├── report_ingreso_14.py          # Otrosí Mantenimiento Vehículo (DOCX)
│   ├── report_ingreso_15.py          # Entrenamiento (DOCX)
│   ├── report_salida_01.py           # Reporte de Salida 01 (DOCX)
│   ├── report_salida_02.py           # Reporte de Salida 02 (DOCX)
│   ├── report_salida_03.py           # Reporte de Salida 03 (DOCX)
│   ├── report_salida_04.py           # Reporte de Salida 04 (DOCX)
│   └── report_salida_05.py           # Reporte de Salida 05 (DOCX)
├── wizards/
│   ├── __init__.py
│   ├── employee_reports_wizard.py     # Wizard para selección de reportes
│   └── employee_reports_wizard_views.xml  # Vista del wizard
├── security/
│   └── ir.model.access.csv            # Permisos de acceso
├── views/
│   └── hr_employee_views.xml          # Vista extendida de empleados
└── static/
    └── description/
        └── icon.png                   # Icono del módulo
```

## 🎨 Características de los Documentos DOCX

### Formato General
- **Tamaño de página:** Carta (8.5" x 11")
- **Fuente:** Gisha
- **Tamaño de fuente:**
  - Cuerpo: 8pt
  - Títulos de campo: 10pt
  - Título principal: 14pt
- **Márgenes:**
  - Superior: 1.2"
  - Inferior: 0.3"
  - Izquierdo: 0.4"
  - Derecho: 0.4"

### Encabezado (3 columnas)
1. **Izquierda:** Logo de la empresa (1.3" de ancho)
2. **Centro:** Título del documento (ej: "LISTA DE CHEQUEO HOJA DE VIDA")
3. **Derecha:**
   - Código del documento (ej: FGH-13)
   - Fecha de vigencia (04/08/2025)

### Elementos Comunes
- ✅ Todos los documentos incluyen logo de la empresa (si está configurado)
- ✅ Información del empleado: Nombre, Identificación, Cargo, Fecha de Ingreso
- ✅ Tablas con bordes completos visibles
- ✅ Fondos grises (D9D9D9) para celdas de etiquetas

## 🔐 Seguridad y Permisos

El módulo utiliza los permisos estándar del módulo `hr` de Odoo:
- **Empleados:** Pueden ver sus propios documentos
- **Oficiales de RR.HH.:** Pueden generar documentos para todos los empleados
- **Gerentes de RR.HH.:** Acceso completo

## 📝 Notas de Implementación

### Archivos Temporales
- Los logos de empresa se guardan temporalmente en `/tmp/` durante la generación
- Se eliminan automáticamente después de agregar al documento

### Generación de ZIP
- Los archivos ZIP se generan en memoria (no se guardan en disco)
- Se codifican en base64 para la descarga
- No se crean registros en `ir.attachment` (descarga directa)

### Nombres de Archivo
- Formato: `[Tipo_Documento]_[Nombre_Empleado].docx`
- Los caracteres especiales se sanitizan automáticamente
- Los espacios se reemplazan por guiones bajos

## 🐛 Solución de Problemas

### Error: "ModuleNotFoundError: No module named 'docx'"
**Solución:**
```bash
pip3 install python-docx==1.1.2
```

### Error: "No se pudo agregar logo"
**Causa:** La empresa no tiene logo configurado
**Solución:** El módulo mostrará el nombre de la empresa en su lugar

### Los documentos no se descargan
**Verificar:**
1. Que el empleado tenga datos básicos (nombre, identificación, cargo)
2. Que el navegador permita descargas automáticas
3. Revisar logs de Odoo para errores específicos

## 📊 Versiones

- **1.0.0** (2025-10-15)
  - Versión inicial
  - 20 documentos DOCX (15 ingreso + 5 salida)
  - Wizard de selección
  - Descarga en ZIP

## 👨‍💻 Autor

**Jaime León**
- Empresa: Empaquetaduras y Empaques
- Website: https://www.empaquetadurasyempaques.com

## 📄 Licencia

LGPL-3

---

## 🚀 Checklist para Publicación en Producción

- [ ] Instalar `python-docx==1.1.2` en el servidor de producción
- [ ] Copiar el módulo a `/odoo15/custom/addons/`
- [ ] Actualizar lista de aplicaciones en Odoo
- [ ] Instalar el módulo "Employee Reports"
- [ ] Configurar logo de empresa en Configuración > Compañías
- [ ] Probar generación de documentos con un empleado de prueba
- [ ] Verificar que todos los documentos se generen correctamente
- [ ] Verificar permisos de acceso para diferentes roles de usuario
- [ ] Hacer backup antes de instalar en producción

## 📞 Soporte

Para soporte técnico o reportar bugs, contactar al departamento de TI de la empresa.
