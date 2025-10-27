# 📚 Guía Completa: Sistema de Plantillas Escalables

## 🎯 ¿Qué es este sistema?

Un sistema que te permite **separar el contenido del código**, haciendo que los textos de los reportes sean editables desde Odoo sin tocar código Python.

---

## 🏗️ Arquitectura del Sistema

### **1. Modelo de Plantillas** (`employee.report.template`)

Almacena los textos en la base de datos:
- **code**: Identificador único (ej: `software_uso_equipos`)
- **content**: Texto sin formato HTML (campo TEXT)
- **name**: Nombre descriptivo
- **report_type**: Tipo de reporte

### **2. Clase Base** (`report.base.helper`)

Modelo abstracto con métodos helper reutilizables por todos los reportes.

### **3. Métodos Helper Disponibles**

#### 📝 `_get_template_text(code, default='')`
Obtiene el texto de una plantilla.

```python
texto = self._get_template_text('mi_plantilla', 'Texto por defecto')
```

#### 📝 `_add_formatted_paragraph(...)`
Agrega párrafo con formato y palabras en negrita.

```python
self._add_formatted_paragraph(
    document,
    "El SOFTWARE debe ser autorizado",
    bold_words=['SOFTWARE'],
    alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
)
```

#### 📝 `_add_bullet_point(...)`
Agrega punto de lista con formato.

```python
self._add_bullet_point(
    document,
    "No instalar SOFTWARE no autorizado",
    bold_words=['SOFTWARE']
)
```

#### ⭐ `_add_templated_paragraph(...)` **[MÁS ÚTIL]**
**MÉTODO COMBINADO**: Obtiene texto de plantilla + agrega con formato.

```python
self._add_templated_paragraph(
    document,
    'codigo_plantilla',  # Código de la plantilla en BD
    default_text='Texto por defecto si no existe',
    bold_words=['PALABRA1', 'PALABRA2']
)
```

#### ⭐ `_add_templated_bullet(...)` **[MÁS ÚTIL]**
**MÉTODO COMBINADO**: Obtiene texto de plantilla + agrega como bullet.

```python
self._add_templated_bullet(
    document,
    'codigo_plantilla',
    default_text='Texto por defecto',
    bold_words=['SOFTWARE']
)
```

---

## 🚀 Cómo Aplicar a un Reporte Existente

### **Paso 1: Heredar de la Clase Base**

```python
class MiReporte(models.Model):
    _inherit = ['hr.employee', 'report.base.helper']  # ← Agregar herencia
```

### **Paso 2: Reemplazar Textos Quemados**

#### ❌ ANTES (texto quemado):
```python
parrafo = document.add_paragraph()
run = parrafo.add_run("El empleado debe usar SOFTWARE autorizado")
run.font.name = 'Arial'
run.font.size = Pt(11)
```

#### ✅ DESPUÉS (con plantilla):
```python
self._add_templated_paragraph(
    document,
    'uso_software',  # código único
    default_text="El empleado debe usar SOFTWARE autorizado",
    bold_words=['SOFTWARE']
)
```

---

## 📖 Ejemplo Completo: Crear un Nuevo Reporte

```python
# -*- coding: utf-8 -*-

from odoo import models, api
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io

class MiNuevoReporte(models.Model):
    _inherit = ['hr.employee', 'report.base.helper']  # ← Heredar

    def generate_mi_reporte_docx(self):
        """Genera un reporte con plantillas escalables."""
        self.ensure_one()

        document = Document()
        section = document.sections[0]
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

        # Título
        titulo = document.add_paragraph()
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run("MI NUEVO REPORTE")
        run.font.bold = True
        run.font.size = Pt(14)

        # Párrafo 1 - CON PLANTILLA
        self._add_templated_paragraph(
            document,
            'reporte_intro',  # código de plantilla
            default_text="Este es el texto por defecto del primer párrafo con PALABRAS CLAVE importantes.",
            bold_words=['PALABRAS CLAVE']
        )

        # Párrafo 2 - CON PLANTILLA
        self._add_templated_paragraph(
            document,
            'reporte_condiciones',
            default_text="El empleado debe cumplir con las siguientes condiciones."
        )

        # Lista con bullets - CON PLANTILLA
        self._add_templated_bullet(
            document,
            'reporte_punto1',
            default_text="Primera condición IMPORTANTE del reporte.",
            bold_words=['IMPORTANTE']
        )

        self._add_templated_bullet(
            document,
            'reporte_punto2',
            default_text="Segunda condición del reporte."
        )

        # Guardar
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        filename = f"Mi_Reporte_{self.name.replace(' ', '_')}.docx"
        return buffer.read(), filename
```

---

## 🎨 Parámetros de Personalización

Todos los métodos aceptan parámetros opcionales:

```python
self._add_templated_paragraph(
    document,
    'codigo_plantilla',
    default_text='Texto por defecto',
    bold_words=['PALABRA1', 'PALABRA2'],
    alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,  # LEFT, CENTER, RIGHT, JUSTIFY
    font_name='Arial',  # Cambiar fuente
    font_size=11,  # Tamaño en puntos
    space_before=12,  # Espacio antes en puntos
    space_after=12  # Espacio después en puntos
)
```

---

## 🗄️ Crear Plantillas en Odoo

### **Desde la Interfaz:**
1. Ve a **Empleados → Plantillas de Textos**
2. Clic en **Crear**
3. Llena los campos:
   - **Nombre**: Nombre descriptivo
   - **Código**: `codigo_unico` (debe coincidir con el código en Python)
   - **Tipo de Reporte**: Selecciona el tipo
   - **Contenido**: Escribe el texto SIN formato HTML

### **Desde XML (datos precargados):**
```xml
<record id="template_ejemplo" model="employee.report.template">
    <field name="name">Ejemplo de Plantilla</field>
    <field name="code">codigo_ejemplo</field>
    <field name="report_type">mi_reporte</field>
    <field name="content">Este es el texto de la plantilla con PALABRAS en negrita.</field>
</record>
```

---

## ✅ Ventajas del Sistema

1. ✅ **Editable sin código**: Cambia textos desde Odoo
2. ✅ **Sin HTML**: Textos limpios en campo TEXT
3. ✅ **Fallback seguro**: Si no existe plantilla, usa default
4. ✅ **Formato automático**: Palabras en negrita automáticas
5. ✅ **Reutilizable**: Métodos helper en todos los reportes
6. ✅ **Centralizado**: Todas las plantillas en un lugar

---

## 🔧 Troubleshooting

### **Problema**: El texto no cambia al editar plantilla
**Solución**: Verifica que el **código** de la plantilla coincida exactamente con el del Python.

### **Problema**: No aparecen palabras en negrita
**Solución**: Verifica que las palabras en `bold_words` coincidan EXACTAMENTE (case-sensitive).

### **Problema**: Error "list index out of range"
**Solución**: Usa `add_run()` en lugar de `runs[0]` al crear párrafos.

---

## 📝 Checklist para Nuevos Reportes

- [ ] Heredar de `'report.base.helper'` en `_inherit`
- [ ] Usar `_add_templated_paragraph()` para párrafos
- [ ] Usar `_add_templated_bullet()` para listas
- [ ] Definir `default_text` por si no existe la plantilla
- [ ] Crear plantillas en Odoo con códigos únicos
- [ ] Listar palabras clave en `bold_words` si es necesario
- [ ] Probar editando una plantilla y regenerando el reporte

---

## 🎓 Resumen

**Antes:**
```python
parrafo = document.add_paragraph()
run = parrafo.add_run("Texto quemado en código")
run.font.name = 'Arial'
run.font.size = Pt(11)
```

**Después:**
```python
self._add_templated_paragraph(
    document,
    'codigo_plantilla',
    default_text="Texto quemado en código"
)
```

**Ventaja**: Ahora puedes cambiar el texto desde Odoo sin tocar código! 🎉
