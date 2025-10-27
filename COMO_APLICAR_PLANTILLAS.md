# 🎯 Cómo Aplicar Plantillas a Reportes Existentes

## ✅ Sistema Ya Configurado

Todos los reportes YA tienen acceso a los métodos helper porque `hr.employee` hereda de `report.base.helper`.

**No necesitas agregar herencia múltiple** - solo usa los métodos directamente.

---

## 📊 Análisis de Reportes (del 01 al 10)

### **Reportes con Poco Texto (No requieren plantillas)**

#### ✅ report_ingreso_01 - Lista de Chequeo
- **Contenido**: Tabla con lista de documentos
- **¿Necesita plantillas?**: ❌ No, es solo una lista fija
- **Razón**: Los items de la lista raramente cambian

#### ✅ report_ingreso_02 - Reporte de Ingreso
- **Contenido**: Tabla con información básica del empleado
- **¿Necesita plantillas?**: ❌ No, solo datos tabulares

#### ✅ report_ingreso_03 - Inducción
- **Contenido**: Tabla de temas de inducción
- **¿Necesita plantillas?**: ❌ No, es tabla fija

#### ✅ report_ingreso_05 - Hoja de Vida Corporativa
- **Contenido**: Formulario con campos
- **¿Necesita plantillas?**: ❌ No, es formato de formulario

#### ✅ report_ingreso_10 - Otrosí
- **Contenido**: Solo tabla de información
- **¿Necesita plantillas?**: ❌ No

---

### **Reportes con Texto (SÍ se benefician de plantillas)**

#### ⭐ report_ingreso_04 - Evaluación Inducción
**Contenido**: Preguntas de evaluación
**¿Necesita plantillas?**: ✅ SÍ - Las preguntas pueden cambiar

**Ejemplo de aplicación:**
```python
# ANTES
def add_question(num, text, font_size=10):
    para = document.add_paragraph()
    run = para.add_run(f"{num}. {text}")
    run.font.size = Pt(font_size)
    # ...

add_question(1, "¿Conoce la visión de la empresa?")
add_question(2, "¿Conoce la misión de la empresa?")

# DESPUÉS - Con plantillas
self._add_templated_paragraph(
    document,
    'eval_pregunta_1',
    default_text="1. ¿Conoce la visión de la empresa?",
    font_size=10
)
```

---

#### ⭐ report_ingreso_06 - Afiliación Pensión
**Contenido**: Carta con texto legal
**¿Necesita plantillas?**: ✅ SÍ - Texto puede actualizarse

**Ejemplo de aplicación:**
```python
# Texto del cuerpo de la carta
self._add_templated_paragraph(
    document,
    'afp_cuerpo_carta',
    default_text="Cordial saludo. Por medio de la presente solicitamos...",
    alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
)
```

---

#### ⭐ report_ingreso_07 - Afiliación Cesantías
**Contenido**: Similar al 06
**¿Necesita plantillas?**: ✅ SÍ

---

#### ⭐⭐⭐ report_ingreso_08 - Contrato Laboral
**Contenido**: Contrato completo con 19 cláusulas
**¿Necesita plantillas?**: ✅✅✅ **MUY IMPORTANTE**

**¿Por qué?**:
- Las leyes laborales cambian
- Los términos del contrato pueden necesitar ajustes
- Es el documento más importante

**Ejemplo de aplicación:**
```python
# ANTES - Cláusula quemada en código
self._add_clausula(document, "PRIMERA",
    "OBJETO: El EMPLEADOR contrata al TRABAJADOR para...")

# DESPUÉS - Con plantillas
self._add_templated_paragraph(
    document,
    'contrato_clausula_primera',
    default_text="OBJETO: El EMPLEADOR contrata al TRABAJADOR para...",
    bold_words=['EMPLEADOR', 'TRABAJADOR']
)
```

---

#### ⭐ report_ingreso_09 - Carta Prórroga
**Contenido**: Carta simple
**¿Necesita plantillas?**: ✅ SÍ

**Ejemplo de aplicación:**
```python
# Mensaje de la carta
self._add_templated_paragraph(
    document,
    'prorroga_mensaje',
    default_text=f"Se le Informa que su contrato de trabajo se le termina el próximo {fecha_terminacion}.",
    alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
)
```

---

## 🚀 Guía Rápida de Migración

### **Paso 1: Identificar Texto Candidato**

Busca en el código:
- ✅ Párrafos largos con `add_run()`
- ✅ Texto que dice cosas como "El empleado debe..."
- ✅ Cláusulas legales
- ✅ Instrucciones o condiciones

NO migres:
- ❌ Tablas con datos del empleado
- ❌ Listas fijas de documentos
- ❌ Headers/footers con códigos
- ❌ Datos que vienen de fields del empleado

### **Paso 2: Reemplazar con Método Helper**

```python
# PATRÓN ANTES:
parrafo = document.add_paragraph()
parrafo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
run = parrafo.add_run("Texto largo aquí...")
run.font.name = 'Arial'
run.font.size = Pt(11)

# PATRÓN DESPUÉS:
self._add_templated_paragraph(
    document,
    'codigo_plantilla_unico',
    default_text="Texto largo aquí...",
    alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
)
```

### **Paso 3: Crear Plantilla en Odoo**

1. Ve a **Empleados → Plantillas de Textos**
2. Crea con el código usado en Python (`codigo_plantilla_unico`)
3. Pon el mismo texto del `default_text`
4. ¡Listo! Ahora es editable desde Odoo

---

## 🎯 Prioridades Recomendadas

### **Alta Prioridad** (Hacerlo ya)
1. ✅ **report_ingreso_08** - Contrato (19 cláusulas)
2. ✅ **report_ingreso_11** - Ya está hecho ✨

### **Media Prioridad** (Cuando tengas tiempo)
3. **report_ingreso_06** - AFP
4. **report_ingreso_07** - Cesantías
5. **report_ingreso_09** - Prórroga
6. **report_ingreso_04** - Evaluación (preguntas)

### **Baja Prioridad**
- report_ingreso_12, 13, 14, 15 - Evaluar caso por caso

---

## 📝 Template Completo para report_ingreso_08

El contrato es el más importante. Aquí está cómo quedaría:

```python
# CLÁUSULA PRIMERA
self._add_templated_paragraph(
    document,
    'contrato_clausula_primera',
    default_text="PRIMERA: OBJETO: El EMPLEADOR contrata...",
    bold_words=['EMPLEADOR', 'TRABAJADOR'],
    alignment=WD_ALIGN_PARAGRAPH.LEFT
)

# CLÁUSULA SEGUNDA
self._add_templated_paragraph(
    document,
    'contrato_clausula_segunda',
    default_text="SEGUNDA: DURACIÓN: El presente contrato...",
    bold_words=['EMPLEADOR', 'TRABAJADOR'],
    alignment=WD_ALIGN_PARAGRAPH.LEFT
)

# ... y así para las 19 cláusulas
```

**Ventaja**: Si cambia la ley laboral, solo editas la plantilla en Odoo, no código Python.

---

## ✅ Checklist de Migración

Para cada reporte:

- [ ] Identificar párrafos con texto largo
- [ ] Determinar si el texto puede cambiar
- [ ] Si SÍ → Crear plantilla
- [ ] Reemplazar código con `_add_templated_paragraph()`
- [ ] Probar generando el reporte
- [ ] Editar plantilla y regenerar para verificar

---

## 🎓 Resumen

- **report_ingreso_11**: ✅ YA migrado
- **report_ingreso_08**: ⭐⭐⭐ Alta prioridad (contrato)
- **report_ingreso_04, 06, 07, 09**: ⭐ Media prioridad
- **Resto**: ❌ No necesitan (son tablas)

**Todos los reportes YA tienen los métodos** - solo úsalos donde tenga sentido!
