# employee_reports — Guía de implementación (Odoo 15)

**Objetivo**

Crear un módulo `employee_reports` que herede `hr.employee` y añada dos botones en el formulario del empleado:

- **Imprimir Documentos Ingreso** — genera todos los reportes de ingreso configurados y los agrupa en un ZIP para descargar.
- **Imprimir Documentos Salida** — igual que el anterior pero para reportes de salida.

El objetivo es evitar reprocesos: generar todos los PDF (QWeb) y devolver un ZIP descargable.

---

## Requisitos y compatibilidad (Odoo 15)

- **Odoo 15** (community/enterprise). Esta guía está pensada para Odoo 15.0.
- **Python:** Odoo 15 requiere **Python 3.7+** (recomendado usar 3.8/3.9 para desarrollo estable).
- **wkhtmltopdf:** Para renderizar QWeb &rarr; PDF es necesario `wkhtmltopdf` (versión recomendada **0.12.5** con Qt parcheado; en algunas distribuciones modernas 0.12.6.x funciona pero puede dar diferencias en renderizado).
- **Dependencias Python / sistema:** instale las dependencias listadas en `requirements.txt` del árbol de Odoo (lxml, Pillow, Babel, psycopg2-binary, ..) y las librerías del sistema (`libxml2-dev libxslt1-dev libjpeg-dev libpq-dev build-essential` etc.).

> Nota: en producción instale `wkhtmltopdf` como paquete `.deb`/binario apropiado para su SO y confirme que Odoo lo detecta (comando `wkhtmltopdf --version`).

---

## Componentes / librerías compatibles y recomendadas para Odoo15

*(componentes que puedes usar en tu módulo para evitar incompatibilidades)*

- **Módulos core de Odoo**: `hr` (hr.employee), `mail` (chatter), `documents` (gestión de archivos), `base` y `report` — son totalmente compatibles y están pensados para integrarse. (usar `depends` en `__manifest__`).
- **QWeb + wkhtmltopdf**: motor estándar para PDF en Odoo 15.
- **Owl (framework JS de Odoo 15)** y sistema de _asset bundles_ (para incluir JS/CSS si extiendes la UI).
- **Bibliotecas Python estándar** que usaremos: `zipfile`, `io`, `base64`, `re` — todas compatibles.
- **Paquetes de terceros** (opcionales): `PyPDF2`/`pikepdf` si necesitas combinar/editar PDFs (no obligatorio para el ZIP simple). Si los instalan, háganlo vía `pip` y añádalos a `requirements.txt`.
- **OCA (Odoo Community Association)** — si buscas addons HR compatibles, usa repositorios OCA/HR en su rama `15.0` como referencia.

---

## Estructura del módulo (sugerida)

```
employee_reports/
├─ __init__.py
├─ __manifest__.py
├─ models/
│  ├─ __init__.py
│  └─ hr_employee.py
├─ views/
│  └─ hr_employee_views.xml
└─ README.md (opcional)
```

---

## Código: `__manifest__.py`

```python
{
    'name': 'Employee Reports (employee_reports)',
    'version': '15.0.1.0.0',
    'summary': 'Generar y descargar ZIP con documentos de ingreso/salida del empleado',
    'category': 'Human Resources',
    'author': 'Tu Empresa',
    'license': 'AGPL-3',
    'depends': ['hr', 'report', 'mail'],
    'data': [
        'views/hr_employee_views.xml',
    ],
    'installable': True,
    'application': False,
}
```

> Si vas a incluir JS/CSS en el backend usa la clave `assets` en el `__manifest__` (web.assets_backend) — ejemplo: `'assets': {'web.assets_backend': ['employee_reports/static/src/js/my.js']}`. Esto es el mecanismo oficial para Odoo 15.

---

## Código: `models/hr_employee.py` (implementación robusta)

```python
# -*- coding: utf-8 -*-
from odoo import models, api, fields, _
import io
import zipfile
import base64
import logging
import re

_logger = logging.getLogger(__name__)


def _sanitize_filename(name):
    """Genera un nombre de archivo seguro (ASCII, sin barras/espacios extra)."""
    # Normalizar: quitar saltos, slashes y caracteres peligrosos
    name = (name or '').strip()
    name = re.sub(r"[\\/]+", "-", name)
    name = re.sub(r"\s+", "_", name)
    # Quitar caracteres no imprimibles
    name = re.sub(r"[^0-9A-Za-z\-_.()\[\]]+", "", name)
    if not name:
        name = 'file'
    return name


class HrEmployee(models.Model):
    _inherit = 'hr.employee'

    @api.multi
    def _generate_reports_zip(self, report_xml_ids, zip_name_prefix='Documentos'):
        """
        Genera un ZIP en memoria con los reportes (report_xml_ids: lista de external ids)
        Retorna un dic con 'datas' (base64) y 'filename'
        """
        self.ensure_one()
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            for report_xml_id in report_xml_ids:
                try:
                    report = self.env.ref(report_xml_id, raise_if_not_found=False)
                    if not report:
                        _logger.warning('Report not found: %s', report_xml_id)
                        continue

                    # Algunos reportes devuelven (pdf, header) y otros pueden variar.
                    # Probar los métodos más comunes con fallback.
                    try:
                        rendered = report.sudo()._render_qweb_pdf([self.id])
                        pdf_content = rendered[0] if isinstance(rendered, (list, tuple)) else rendered
                    except Exception:
                        # Fallback si el objeto de report no tiene _render_qweb_pdf
                        try:
                            rendered = report.sudo().render_qweb_pdf(self.ids)
                            pdf_content = rendered[0] if isinstance(rendered, (list, tuple)) else rendered
                        except Exception as e:
                            _logger.exception('No se pudo renderizar reporte %s para employee %s: %s', report_xml_id, self.id, e)
                            continue

                    if not pdf_content:
                        _logger.warning('Reporte %s generado vacío para empleado %s', report_xml_id, self.id)
                        continue

                    # Nombre de archivo: usar report.name si existe, sino el xml id
                    base_name = report.name or report_xml_id
                    filename = f"{_sanitize_filename(base_name)}_{_sanitize_filename(self.name)}.pdf"

                    # Asegurarse de que pdf_content es bytes
                    if isinstance(pdf_content, str):
                        pdf_bytes = pdf_content.encode('utf-8')
                    else:
                        pdf_bytes = pdf_content

                    zf.writestr(filename, pdf_bytes)
                except Exception as e:
                    _logger.exception('Error al procesar %s: %s', report_xml_id, e)
                    continue

        zip_buffer.seek(0)
        zip_bytes = zip_buffer.read()
        zip_b64 = base64.b64encode(zip_bytes)
        filename = f"{zip_name_prefix}_{_sanitize_filename(self.name)}.zip"
        return {'datas': zip_b64, 'filename': filename}

    def action_print_ingreso_documents(self):
        """Genera ZIP con todos los documentos de ingreso y retorna acción de descarga"""
        self.ensure_one()
        reportes_ingreso = [
            'mi_modulo.reporte_lista_chequeo',
            'mi_modulo.reporte_ingreso',
            'mi_modulo.reporte_induccion',
            'mi_modulo.reporte_evaluacion_induccion',
            'mi_modulo.reporte_hoja_vida_corporativa',
            'mi_modulo.reporte_afiliacion_pension',
        ]
        data = self._generate_reports_zip(reportes_ingreso, zip_name_prefix='Documentos_Ingreso')

        attachment = self.env['ir.attachment'].create({
            'name': data['filename'],
            'datas': data['datas'],
            'datas_fname': data['filename'],
            'res_model': 'hr.employee',
            'res_id': self.id,
            'mimetype': 'application/zip',
            'type': 'binary',
        })

        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{attachment.id}?download=true',
            'target': 'new',
        }

    def action_print_salida_documents(self):
        """Genera ZIP con todos los documentos de salida y retorna acción de descarga"""
        self.ensure_one()
        reportes_salida = [
            'mi_modulo.reporte_baja_certificado',
            'mi_modulo.reporte_finiquito',
            # agregar los ids que correspondan
        ]
        data = self._generate_reports_zip(reportes_salida, zip_name_prefix='Documentos_Salida')

        attachment = self.env['ir.attachment'].create({
            'name': data['filename'],
            'datas': data['datas'],
            'datas_fname': data['filename'],
            'res_model': 'hr.employee',
            'res_id': self.id,
            'mimetype': 'application/zip',
            'type': 'binary',
        })

        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{attachment.id}?download=true',
            'target': 'new',
        }
```

**Comentarios de implementación**
- Uso `sudo()` al renderizar reportes para evitar problemas de permisos. Si deseas respetar permisos estrictos, ajusta `with_user(...)` según tu lógica.
- Si un `report_xml_id` no existe se salta y se registra una advertencia. Asegúrate de usar `external ids` correctos.
- Para archivos muy grandes o lotes masivos, considera crear un *controller* que haga streaming del ZIP (evita guardar adjuntos muy grandes en la base de datos).

---

## Vistas: `views/hr_employee_views.xml`

```xml
<odoo>
  <record id="view_employee_form_inherit_employee_reports" model="ir.ui.view">
    <field name="name">hr.employee.form.employee_reports.inherit</field>
    <field name="model">hr.employee</field>
    <field name="inherit_id" ref="hr.view_employee_form"/>
    <field name="arch" type="xml">
      <xpath expr="//header" position="inside">
        <button name="action_print_ingreso_documents" type="object" string="Imprimir Documentos Ingreso" class="btn-primary" icon="fa-file-archive-o"/>
        <button name="action_print_salida_documents" type="object" string="Imprimir Documentos Salida" class="btn-secondary" icon="fa-file-archive-o"/>
      </xpath>
    </field>
  </record>
</odoo>
```

---

## Seguridad

No creamos nuevos modelos persistentes, sólo extendemos `hr.employee`. Por tanto no es estrictamente necesario añadir `ir.model.access.csv`. Si añades modelos nuevos (p. ej. settings, wizards), asegúrate de incluir su `ir.model.access.csv`.

---

## Pruebas y despliegue

1. Copia el módulo en tu `addons_path` y actualiza la lista de apps (Apps -> Update Apps List).
2. Instala `employee_reports` desde `Apps` (activar modo desarrollador si no ves el módulo).
3. Abre un `Empleado` y prueba los botones.
4. Revisa `Settings -> Technical -> Attachments` para ver el archivo ZIP creado si todo funcionó.

---

## Puntos críticos y soluciones conocidas

- **wkhtmltopdf**: incompatibilidades pueden romper estilos o quitar header/footer. Use la versión recomendada y pruebe en su OS antes de producción.
- **Estilos CSS faltantes al generar desde cron**: cuando no existe `request` la generación puede perder assets. Hay issues conocidos y la solución implica asegurar `report.url` (parámetro `web.base.url`) o render con una sesión temporal.
- **Tamaño del ZIP / memoria**: para muchos PDFs es mejor crear un controller que haga streaming del ZIP en lugar de mantener todo en memoria o guardar un adjunto grande.

---

## Mejoras recomendadas (futuras)

- Interfaz para configurar la lista de reportes (modelo many2many con `ir.actions.report`) en vez de tener IDs hardcodeados.
- Wizard que permita elegir qué documentos incluir antes de generar.
- Opción para enviar el ZIP por email al empleado o a RRHH.

---

## Checklist final (antes de entregar a otra IA / desarrollador)

- [ ] Confirmar lista de `external ids` de reports (ej.: `mi_modulo.reporte_ingreso`) y que existen.
- [ ] Verificar `wkhtmltopdf` instalado y versión.
- [ ] Revisar permisos de archivos y espacio en disco para adjuntos grandes.
- [ ] Probar con varios empleados y en una BD de test para capturar errores de templates QWeb.

---

Si quieres, puedo generarte también:
- Un *wizard* para elegir qué reportes incluir antes de generar el ZIP.
- Un *controller* para streaming (recomendado para lotes grandes).



