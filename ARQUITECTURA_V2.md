# Arquitectura V2 - Diagrama Técnico

## Flujo de Generación de Documento

```
┌─────────────────────────────────────────────────────────────────┐
│                    TRIGGER: Generar Reporte                      │
│                  (Usuario en formulario empleado)                 │
└────────────────────────────┬────────────────────────────────────┘
                             │
                             ▼
┌─────────────────────────────────────────────────────────────────┐
│  generate_reporte_ingreso_07_docx()                              │
│  ───────────────────────────────────────────────────────────────│
│  ✅ Crea documento Word                                          │
│  ✅ Configura márgenes                                          │
│  ✅ Agrega encabezado                                           │
└────────────────────────────┬────────────────────────────────────┘
                             │
                    ┌────────┴────────┐
                    │                 │
                    ▼                 ▼
           ┌──────────────┐   ┌──────────────┐
           │ SECCIÓN FIJA │   │ SECCIÓN DINÁMICA │
           │ (Sin vars)   │   │ (Con variables)  │
           └──────────────┘   └──────────────┘
                    │                 │
                    ▼                 ▼
    Secciones:        Secciones:
    - Encabezado      - Destinatario ({empresa}, {ciudad})
    - Asunto          - Certificación ({nombre}, {cedula})
    - Saludo
    - Despedida
    - Firma
```

## Procesamiento de Secciones con Variables

```
┌────────────────────────────────────────────────────────────────────┐
│                   SECCIÓN 5: CERTIFICACIÓN                         │
├────────────────────────────────────────────────────────────────────┤
│                                                                    │
│  PASO 1: Obtener Plantilla de BD                                 │
│  ─────────────────────────────────────────                       │
│                                                                    │
│  Llamada:                                                         │
│  template_cert = get_template_config(                            │
│      'ingreso_afiliacion_cesantias_certificacion'                │
│  )                                                                │
│                                                                    │
│  Resultado (desde XML/BD):                                        │
│  {                                                                │
│      'text': 'Yo {nombre} con cédula {cedula}...',             │
│      'bold_words': ['{nombre}', '{cedula}', 'AFC'],           │
│      'font_name': 'Gisha',                                      │
│      'font_size': 12                                            │
│  }                                                                │
│                                                                    │
│  ──────────────────────────────────────────────────────────────  │
│                                                                    │
│  PASO 2: Reemplazar Variables (Placeholder → Valor Real)         │
│  ─────────────────────────────────────────────────────────       │
│                                                                    │
│  Entrada:                                                         │
│  'Yo {nombre} con cédula {cedula}...'                           │
│  {nombre: 'SANTIAGO LEMA', cedula: '98671042', ...}            │
│                                                                    │
│  Método:                                                          │
│  _replace_variables_in_text(texto)                              │
│                                                                    │
│  Proceso:                                                         │
│  1. Reemplazar {nombre} → SANTIAGO LEMA                         │
│  2. Reemplazar {cedula} → 98671042                              │
│  3. Reemplazar {empresa_nombre} → EMPAQUETADURAS...            │
│  4. Reemplazar {ciudad_nombre} → MEDELLÍN                       │
│                                                                    │
│  Salida:                                                          │
│  {                                                                │
│      'texto': 'Yo SANTIAGO LEMA con cédula 98671042...',       │
│      'variables': {                                              │
│          'nombre': 'SANTIAGO LEMA',                              │
│          'cedula': '98671042',                                   │
│          'empresa_nombre': 'EMPAQUETADURAS...',                 │
│          'ciudad_nombre': 'MEDELLÍN'                             │
│      }                                                            │
│  }                                                                │
│                                                                    │
│  ──────────────────────────────────────────────────────────────  │
│                                                                    │
│  PASO 3: Procesar Palabras en Negrita (Placeholder → Valor)     │
│  ─────────────────────────────────────────────────────────       │
│                                                                    │
│  Entrada:                                                         │
│  bold_words: ['{nombre}', '{cedula}', 'AFC']                  │
│  variables: {nombre: 'SANTIAGO LEMA', cedula: '98671042', ...} │
│                                                                    │
│  Método:                                                          │
│  _process_bold_words_after_substitution(bold_words_str, vars)  │
│                                                                    │
│  Proceso:                                                         │
│  - '{nombre}' es placeholder? SÍ → usar variables['nombre']    │
│    Resultado: 'SANTIAGO LEMA'                                    │
│  - '{cedula}' es placeholder? SÍ → usar variables['cedula']    │
│    Resultado: '98671042'                                         │
│  - 'AFC' es placeholder? NO → mantener igual                    │
│    Resultado: 'AFC'                                              │
│                                                                    │
│  Salida:                                                          │
│  ['SANTIAGO LEMA', '98671042', 'AFC']                           │
│                                                                    │
│  ──────────────────────────────────────────────────────────────  │
│                                                                    │
│  PASO 4: Agregar Párrafo Formateado al Documento               │
│  ─────────────────────────────────────────────────────          │
│                                                                    │
│  Llamada:                                                         │
│  _add_formatted_paragraph(                                       │
│      document,                                                    │
│      'Yo SANTIAGO LEMA con cédula 98671042...',               │
│      bold_words=['SANTIAGO LEMA', '98671042', 'AFC'],        │
│      alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,                      │
│      font_name='Gisha',                                          │
│      font_size=12,                                               │
│      space_before=0,                                             │
│      space_after=12                                              │
│  )                                                                │
│                                                                    │
│  Proceso:                                                         │
│  1. Crear nuevo párrafo en documento                            │
│  2. Usar regex para encontrar palabras en negrita              │
│  3. Agregar texto normal + palabras negrita + más texto        │
│  4. Aplicar formatting (font, size, alineación, espacios)      │
│                                                                    │
│  Resultado Visual:                                                │
│  ┌──────────────────────────────────────────────────┐          │
│  │ Yo SANTIAGO LEMA con cédula 98671042 certifico  │          │
│  │ que no tengo AFC y deseo afiliarme en la AFC... │          │
│  │                                                  │          │
│  │    (SANTIAGO LEMA negrita)                      │          │
│  │    (98671042 negrita)                           │          │
│  │    (AFC negrita)                                │          │
│  │    (resto texto normal)                         │          │
│  └──────────────────────────────────────────────────┘          │
│                                                                    │
└────────────────────────────────────────────────────────────────────┘
```

## Mapeo de Secciones del Documento

```
┌─────────────────────────────────────────────────────────────────┐
│  DOCUMENTO FINAL: Solicitud de Afiliación a AFC                 │
├─────────────────────────────────────────────────────────────────┤
│                                                                 │
│  [HEADER] Encabezado del documento (plantilla)                 │
│                                                                 │
│  Medellín, 28 de Octubre del 2025  [ROJO]                      │
│  (dinámico: ciudad + fecha)                                    │
│                                                                 │
│                                                                 │
│  ┌─ SECCIÓN 2: DESTINATARIO ──────────────────────────────┐   │
│  │                                                        │   │
│  │  Señores                                               │   │
│  │  EMPAQUETADURAS Y EMPAQUES S.A. [NEGRITA]            │   │
│  │  Medellín [DINÁMICO]                                  │   │
│  │                                                        │   │
│  │  (TODO JUNTO en un párrafo - 1 plantilla)            │   │
│  │  Variables reemplazadas: {empresa_nombre}, ...        │   │
│  └────────────────────────────────────────────────────────┘   │
│                                                                 │
│                                                                 │
│  ┌─ SECCIÓN 3: ASUNTO ────────────────────────────────────┐   │
│  │                                                        │   │
│  │  Asunto: [NEGRITA] Solicitud afiliacion a AFC [NEGRITA] │   │
│  │                                                        │   │
│  │  (1 plantilla completa)                              │   │
│  └────────────────────────────────────────────────────────┘   │
│                                                                 │
│                                                                 │
│  ┌─ SECCIÓN 4: SALUDO ────────────────────────────────────┐   │
│  │  Cordial saludo                                        │   │
│  │  (1 plantilla)                                        │   │
│  └────────────────────────────────────────────────────────┘   │
│                                                                 │
│                                                                 │
│  ┌─ SECCIÓN 5: CERTIFICACIÓN (con variables) ────────────┐   │
│  │                                                        │   │
│  │  Yo SANTIAGO LEMA [NEGRITA] con cédula de ciudadanía  │   │
│  │  98671042 [NEGRITA] certifico que no tengo AFC        │   │
│  │  [NEGRITA] y deseo afiliarme en la AFC _______________│   │
│  │                                                        │   │
│  │  (1 plantilla con {nombre}, {cedula})                │   │
│  │  Variables procesadas inteligentemente               │   │
│  └────────────────────────────────────────────────────────┘   │
│                                                                 │
│                                                                 │
│  ┌─ SECCIÓN 6: DESPEDIDA ─────────────────────────────────┐   │
│  │  Cordial saludo                                        │   │
│  │  (1 plantilla)                                        │   │
│  └────────────────────────────────────────────────────────┘   │
│                                                                 │
│                                                                 │
│  ┌─ SECCIÓN 7: FIRMA (TODO JUNTO) ──────────────────────┐   │
│  │                                                        │   │
│  │  ___________________________________________________     │   │
│  │                                                        │   │
│  │  C.C [NEGRITA]                                         │   │
│  │                                                        │   │
│  │  (1 plantilla con 2 elementos + newlines)           │   │
│  └────────────────────────────────────────────────────────┘   │
│                                                                 │
└─────────────────────────────────────────────────────────────────┘
```

## Arquitectura de Plantillas (XML → Python → Documento)

```
┌─────────────────────────┐
│   ODOO DATABASE         │
│   ─────────────────     │
│                         │
│  employee.report.      │
│  template              │
│                         │
│  code: string (PK)      │  ◄──┐
│  content: text          │     │
│  bold_words: text       │     │
│  font_name: string      │     │
│  font_size: integer     │     │
└─────────────────────────┘     │
         ▲                       │
         │                       │
    [LOAD on Install]        [READ at Runtime]
         │                       │
         │                    ┌──┴─────────────────────┐
         │                    │                        │
    ┌────┴──────────┐    ┌────┴──────────┐    ┌────────────────┐
    │ XML DATA FILE │    │ PYTHON CODE    │    │ WORD DOCUMENT  │
    │ ──────────── │    │ ──────────────│    │ ─────────────  │
    │              │    │                │    │                │
    │ 7 Records   │    │ generate_     │    │ Professional   │
    │ (Plantillas) │   │ reporte_     │    │ Document       │
    │              │    │ ingreso_07   │    │                │
    │ Code         │    │              │    │ • Destinatario │
    │ Content      │    │ Helper:      │    │ • Asunto       │
    │ Bold Words   │    │ - _replace_  │    │ • Certificación│
    │ Font/Size    │    │ _variables   │    │ • Firma        │
    │              │    │ - _process_  │    │                │
    └──────────────┘    │ _bold_words  │    └────────────────┘
                        │              │
                        │ _add_        │
                        │ formatted_   │
                        │ paragraph    │
                        └──────────────┘
```

## Ventajas del Diseño V2

```
┌─────────────────────────────────────────────────────────────┐
│  PROBLEMA V1 (Fallido)                                      │
├─────────────────────────────────────────────────────────────┤
│                                                             │
│  • 11 plantillas pequeñas (fragmentación)                  │
│  • Cada elemento en su propio párrafo                      │
│  • Documento ilegible visualmente                          │
│  • Difícil mantener estructura lógica                      │
│  • Variables hardcodeadas parcialmente                     │
│  • Código complejo con múltiples llamadas                  │
│                                                             │
└─────────────────────────────────────────────────────────────┘
                            │
                            ▼
┌─────────────────────────────────────────────────────────────┐
│  SOLUCIÓN V2 (Exitosa)                                      │
├─────────────────────────────────────────────────────────────┤
│                                                             │
│  ✅ 7 plantillas por sección (agrupación inteligente)      │
│  ✅ Multi-line content mantiene estructura                 │
│  ✅ Documento profesional y legible                        │
│  ✅ Secciones lógicas bien organizadas                     │
│  ✅ Variables completamente dinámicas con placeholders    │
│  ✅ Bold words inteligentes (placeholders → valores reales)│
│  ✅ Código limpio con métodos helper reutilizables        │
│  ✅ 100% escalable desde Odoo                             │
│  ✅ Fácil de replicar a otros reportes                    │
│                                                             │
└─────────────────────────────────────────────────────────────┘
```

## Flujo de Substitución de Variables

```
Texto Original (de plantilla):
┌────────────────────────────────────────────────────┐
│ Yo {nombre} con cédula de ciudadanía {cedula}     │
│ certifico que no tengo AFC y deseo afiliarme      │
│ en la AFC ___________________________________      │
└────────────────────────────────────────────────────┘
              │
              │ _replace_variables_in_text()
              ▼
Diccionario de Variables:
┌────────────────────────────────────────────────────┐
│ {                                                  │
│   'nombre': 'SANTIAGO LEMA',                       │
│   'cedula': '98671042',                            │
│   'empresa_nombre': 'EMPAQUETADURAS...',           │
│   'ciudad_nombre': 'MEDELLÍN'                      │
│ }                                                  │
└────────────────────────────────────────────────────┘
              │
              │ Reemplazo iterativo de placeholders
              ▼
Texto Final (en documento):
┌────────────────────────────────────────────────────┐
│ Yo SANTIAGO LEMA con cédula de ciudadanía 98671042│
│ certifico que no tengo AFC y deseo afiliarme      │
│ en la AFC ___________________________________      │
└────────────────────────────────────────────────────┘
              │
              │ _process_bold_words_after_substitution()
              ▼
Bold Words Finales (valores reales, no placeholders):
┌────────────────────────────────────────────────────┐
│ [                                                  │
│   'SANTIAGO LEMA',  (reemplazado desde {nombre})   │
│   '98671042',       (reemplazado desde {cedula})   │
│   'AFC'             (estático)                     │
│ ]                                                  │
└────────────────────────────────────────────────────┘
              │
              │ _add_formatted_paragraph()
              ▼
Resultado en Documento:
┌────────────────────────────────────────────────────┐
│ Yo SANTIAGO LEMA con cédula de ciudadanía 98671042│
│ certifico que no tengo AFC y deseo afiliarme      │
│ en la AFC ___________________________________      │
│    ^^^^^^^^^^^^^^^^    ^^^^^^^^^^^^^^^^    ^^^      │
│    NEGRITA             NEGRITA            NEGRITA   │
└────────────────────────────────────────────────────┘
```

---

**Arquitectura**: V2 - Section-Based Scalable Templates
**Patrón**: XML → Python Processing → Formatted Paragraph
**Estado**: ✅ Completado y Documentado
