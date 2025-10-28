# -*- coding: utf-8 -*-

from odoo import models, api
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import base64
import logging
import re
from datetime import datetime

_logger = logging.getLogger(__name__)


class ReporteIngreso08(models.Model):
    _inherit = 'hr.employee'

    def _numero_a_letras(self, numero):
        """Convierte un número a su representación en letras en español"""
        unidades = ['', 'UN', 'DOS', 'TRES', 'CUATRO', 'CINCO', 'SEIS', 'SIETE', 'OCHO', 'NUEVE']
        decenas = ['', '', 'VEINTE', 'TREINTA', 'CUARENTA', 'CINCUENTA', 'SESENTA', 'SETENTA', 'OCHENTA', 'NOVENTA']
        especiales = ['DIEZ', 'ONCE', 'DOCE', 'TRECE', 'CATORCE', 'QUINCE', 'DIECISÉIS', 'DIECISIETE', 'DIECIOCHO', 'DIECINUEVE']
        centenas = ['', 'CIENTO', 'DOSCIENTOS', 'TRESCIENTOS', 'CUATROCIENTOS', 'QUINIENTOS', 'SEISCIENTOS', 'SETECIENTOS', 'OCHOCIENTOS', 'NOVECIENTOS']

        def convertir_grupo(n):
            """Convierte un grupo de 3 dígitos"""
            if n == 0:
                return ''
            elif n == 100:
                return 'CIEN'

            resultado = ''
            c = n // 100
            d = (n % 100) // 10
            u = n % 10

            if c > 0:
                resultado = centenas[c]

            if d == 1 and u > 0:
                if resultado:
                    resultado += ' '
                resultado += especiales[u]
            else:
                if d == 2 and u > 0:
                    if resultado:
                        resultado += ' '
                    resultado += 'VEINTI' + unidades[u]
                else:
                    if d > 0:
                        if resultado:
                            resultado += ' '
                        resultado += decenas[d]
                    if u > 0:
                        if d > 2:
                            resultado += ' Y '
                        elif d > 0:
                            resultado += ''
                        elif resultado:
                            resultado += ' '
                        resultado += unidades[u]

            return resultado

        if numero == 0:
            return 'CERO'

        numero = int(numero)
        millones = numero // 1000000
        miles = (numero % 1000000) // 1000
        unidades_grupo = numero % 1000

        resultado = ''

        if millones > 0:
            if millones == 1:
                resultado = 'UN MILLÓN'
            else:
                resultado = convertir_grupo(millones) + ' MILLONES'

        if miles > 0:
            if resultado:
                resultado += ' '
            if miles == 1:
                resultado += 'MIL'
            else:
                resultado += convertir_grupo(miles) + ' MIL'

        if unidades_grupo > 0:
            if resultado:
                resultado += ' '
            resultado += convertir_grupo(unidades_grupo)

        return resultado

    def _replace_variables_in_text(self, text):
        """Reemplaza variables en el texto."""
        variables = {
            'company_name': str(self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A.').upper(),
            'company_vat': str(self.company_id.company_registry or '890915475-1'),
            'representative_name': 'YOJAN MARIA QUINTERO MEJIA',
            'representative_id': '43.161.260',
            'employee_name': str(self.name or ''),
            'employee_id': str(self.identification_id or ''),
            'job_title': str(self.job_id.name if self.job_id else ''),
            'start_date': str(datetime.now().strftime('%d de %B de %Y')),
            'workplace': 'Medellín, Antioquia',
            'working_hours': '8',
            'start_time': '08:00 AM',
            'end_time': '05:00 PM',
            'salary': '0',
            'notice_days': '30',
            'contract_day': str(datetime.now().day),
            'contract_month': str(datetime.now().strftime('%B')),
            'contract_year': str(datetime.now().year),
        }
        texto_reemplazado = text
        for variable, valor in variables.items():
            texto_reemplazado = texto_reemplazado.replace(f'{{{{{variable}}}}}', valor)
        return {'texto': texto_reemplazado, 'variables': variables}

    def _process_bold_words_after_substitution(self, bold_words_str, variables):
        """Procesa palabras en negrita después de la sustitución de variables."""
        if not bold_words_str:
            return []
        bold_words_list = [word.strip() for word in bold_words_str.split(',')]
        processed_bold = []
        for word in bold_words_list:
            if word.startswith('{') and word.endswith('}'):
                var_name = word[1:-1]
                if var_name in variables:
                    processed_bold.append(variables[var_name])
            else:
                processed_bold.append(word)
        return processed_bold

    def _add_formatted_paragraph(self, document, text, bold_words=None,
                                alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                font_name='Gisha', font_size=10,
                                space_before=0, space_after=6, bold=False):
        """Agregar párrafo con formato."""
        p = document.add_paragraph()
        p.alignment = alignment
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)

        if bold_words is None:
            bold_words = []

        if not text:
            return

        # Crear lista de palabras para buscar
        bold_words_lower = [word.lower() for word in bold_words] if bold_words else []

        # Dividir texto en palabras manteniendo espacios
        parts = re.split(r'(\s+)', text)

        for part in parts:
            if not part:
                continue

            # Verificar si esta palabra debe estar en negrita
            is_bold = any(word.lower() in part.lower() for word in bold_words_lower) if bold_words else False

            run = p.add_run(part)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = is_bold or bold

        return p

    def generate_reporte_ingreso_08_docx(self):
        self.ensure_one()
        document = Document()
        section = document.sections[0]

        # Configurar márgenes moderadas
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

        # Título principal
        tittle = document.add_paragraph()
        tittle.paragraph_format.space_before = Pt(0)
        tittle.paragraph_format.space_after = Pt(0)
        run = tittle.add_run("CONTRATO DE TRABAJO A TÉRMINO FIJO")
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        run.font.bold = True
        run.font.underline = True
        tittle.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Identificación de las partes
        identi = document.add_paragraph()
        identi.paragraph_format.space_before = Pt(0)
        identi.paragraph_format.space_after = Pt(0)
        run = identi.add_run("IDENTIFICACIÓN DE LAS PARTES")
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        run.font.bold = True
        run.font.underline = True

        # Título Empleador
        tittle_data = document.add_paragraph()
        tittle_data.paragraph_format.space_before = Pt(0)
        tittle_data.paragraph_format.space_after = Pt(0)
        run = tittle_data.add_run("EMPLEADOR")
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        run.font.bold = True
        run.font.underline = True
        
        # Tabla Empleador
        table_one = document.add_table(rows=6, cols=2)
        table_one.style = 'Table Grid'

        cells_data_employer = [
            ("DENOMINACIÓN SOCIAL: ", self.company_id.name or ""),
            ("NOMBRE REPRESENTANTE LEGAL: ", "YOJAN MARIA QUINTERO MEJIA"),
            ("CÉDULA DE CIUDADANÍA NÚMERO: ", "43.161.260"),
            ("NIT: ", self.company_id.company_registry or ""),
            ("DIRECCIÓN: ", self.company_id.street or ""),
            ("TELÉFONO: ", self.company_id.phone or "")
        ]

        for i, (label, value) in enumerate(cells_data_employer):
            cell_label = table_one.cell(i, 0)
            # Fondo gris para la columna de etiquetas
            self._set_cell_background(cell_label, 'D9D9D9')
            p_label = cell_label.paragraphs[0]
            r_label = p_label.add_run(label)
            r_label.font.size = Pt(11)
            r_label.font.color.rgb = RGBColor(0, 0, 0)
            r_label.font.name = 'Gisha'
            r_label.font.bold = True

            cell_value = table_one.cell(i, 1)
            p_value = cell_value.paragraphs[0]
            r_value = p_value.add_run(value)
            r_value.font.size = Pt(11)
            r_value.font.color.rgb = RGBColor(0, 0, 0)
            r_value.font.name = 'Gisha'

        # Título Trabajador
        tittle_employee = document.add_paragraph()
        tittle_employee.paragraph_format.space_before = Pt(0)
        tittle_employee.paragraph_format.space_after = Pt(0)
        run = tittle_employee.add_run("TRABAJADOR")
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = 'Gisha'
        run.font.bold = True
        run.font.underline = True

        # Tabla Trabajador
        table_two = document.add_table(rows=8, cols=2)
        table_two.style = 'Table Grid'

        salario = self.contract_id.wage if self.contract_id else 0
        fecha_inicio = self.contract_id.date_start.strftime("%d %B DE %Y").upper() if self.contract_id and self.contract_id.date_start else ""

        cells_data_employee = [
            ("NOMBRE: ", self.name or ""),
            ("CÉDULA DE CIUDADANÍA NÚMERO: ", self.identification_id or ""),
            ("DIRECCIÓN: ", self.address_home_id.street if self.address_home_id else ""),
            ("TELÉFONO: ", self.mobile_phone or self.work_phone or ""),
            ("SALARIO: ", f"$ {salario:,.0f}".replace(",", ".")),
            ("CARGO: ", self.job_id.name.upper() if self.job_id else ""),
            ("INICIO DE LABORES: ", fecha_inicio),
            ("LUGAR DONDE DESEMPEÑA LA LABOR", self.company_id.city.upper() if self.company_id.city else "MEDELLÍN")
        ]

        for i, (label, value) in enumerate(cells_data_employee):
            cell_label = table_two.cell(i, 0)
            # Fondo gris para la columna de etiquetas
            self._set_cell_background(cell_label, 'D9D9D9')
            p_label = cell_label.paragraphs[0]
            r_label = p_label.add_run(label)
            r_label.font.size = Pt(11)
            r_label.font.color.rgb = RGBColor(0, 0, 0)
            r_label.font.name = 'Gisha'
            r_label.font.bold = True

            cell_value = table_two.cell(i, 1)
            p_value = cell_value.paragraphs[0]
            r_value = p_value.add_run(value)
            r_value.font.size = Pt(11)
            # Valores del trabajador en ROJO
            r_value.font.color.rgb = RGBColor(255, 0, 0)
            r_value.font.name = 'Gisha'

            # Resaltar en amarillo: salario, cargo, inicio de labores, lugar
            # if label in ["SALARIO: ", "CARGO: ", "INICIO DE LABORES: ", "LUGAR DONDE DESEMPEÑA LA LABOR"]:
            #     r_value.font.highlight_color = WD_COLOR_INDEX.YELLOW

        # Calcular fecha de terminación (asumiendo 4 meses de duración)
        fecha_fin = ""
        if self.contract_id and self.contract_id.date_end:
            fecha_fin = self.contract_id.date_end.strftime("%d de %B de %Y").upper()

        # Texto introductorio del contrato usando plantilla
        texto_intro = f"Entre los suscritos, a saber: {self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES'} quien en adelante se denominará el EMPLEADOR, y {self.name or ''} mayor de edad, de nacionalidad colombiana, identificado como aparece anteriormente, plenamente capaz quien obra en nombre y representación propia, quien en adelante se denominará el TRABAJADOR, se ha decidido celebrar el presente contrato individual de trabajo a término fijo iniciando el día {fecha_inicio} y terminando el día {fecha_fin} el cual se regulará por la legislación colombiana aplicable a la materia y por lo previsto en las siguientes cláusulas:"

        self._add_templated_paragraph(
            document,
            'contrato_texto_introductorio',
            default_text=texto_intro,
            bold_words=[self.name or '', fecha_inicio, fecha_fin],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            space_before=0,
            space_after=0
        )

        # CLÁUSULA PRIMERA - OBJETO Y FUNCIONES
        cargo = self.job_id.name.upper() if self.job_id else 'AUXILIAR DE ALMACEN'
        self._add_clausula(
            document,
            "PRIMERA",
            template_code='contrato_clausula_primera',
            texto=f"""EL EMPLEADOR contrata los servicios personales del TRABAJADOR y éste se obliga a poner al servicio del EMPLEADOR toda su capacidad normal de trabajo, en forma exclusiva en el desempeño de las funciones propias del oficio mencionado y en las labores anexas y complementarias del mismo, de conformidad con las órdenes e instrucciones que le imparta EL EMPLEADOR directamente o a través de sus representantes; a no prestar directa ni indirectamente servicios laborales a otros EMPLEADORES, ni a trabajar por cuenta propia en el mismo oficio, durante la vigencia de este contrato. EL TRABAJADOR, se compromete a utilizar los horarios laborales para ejercer las funciones establecidas en el contrato de trabajo, durante la vigencia de este.
Asimismo, EL TRABAJADOR, se compromete a cumplir con sus funciones, prestando, la diligencia, honestidad, eficacia y el cuidado necesario, para realizar el objeto contractual propuesto.

FUNCIONES: El EMPLEADOR contrata al TRABAJADOR para desempeñarse en el cargo de {{cargo}}, quien tendrá como principales funciones las siguientes, pero sin limitarse a ello y atendiendo a las órdenes e instrucciones impartidas por EL EMPLEADOR:

Funciones específicas:
•	Se encuentran en el otrosí N°1, éste contiene las responsabilidades del cargo, responsabilidades de seguridad, salud y ambiente y responsabilidades de gestión calidad, así mismo el perfil completo para el cual cargo que fue contratado se encuentra en el documento llamado PC -01 Perfiles del cargo.""",
            cargo=cargo
        )

        # CLÁUSULA SEGUNDA
        self._add_clausula(
            document,
            "SEGUNDA",
            template_code='contrato_clausula_segunda',
            texto="""Las partes declaran que en el presente contrato se entienden incorporadas, en lo pertinente, las disposiciones legales que regulan las relaciones entre empleador y trabajadores, en especial, las del contrato de trabajo para el oficio que se suscribe, además, de las obligaciones consignadas en los reglamentos de trabajo y de higiene y seguridad industrial de la empresa, y cualquier otra política o disposición de EL EMPLEADOR.

De conformidad a la figura del IUSVARIANDI, el empleador podrá hacer modificaciones en cuanto a tiempo, modo, lugar, cantidad y calidad de las funciones; siempre que no se modifiquen condiciones esenciales del contrato y no genere vulneración a derechos fundamentales del trabajador y su entorno familiar."""
        )

        # CLÁUSULA TERCERA
        ciudad = self.company_id.city.upper() if self.company_id.city else "MEDELLIN"
        self._add_clausula(
            document,
            "TERCERA",
            template_code='contrato_clausula_tercera',
            texto="""LUGAR: La gestión encomendada al TRABAJADOR la realizará en la zona o región que se le asigne para desempeñar sus funciones, zona o región que inicialmente será la comprendida para la ciudad de {ciudad}.

PARÁGRAFO PRIMERO: EL EMPLEADOR se reserva la facultad y EL TRABAJADOR la acepta, de trasladarlo a las zonas que tenga establecidas dentro del territorio nacional. La aceptación de este traslado por parte del TRABAJADOR forma parte fundamental de las estipulaciones de este contrato. Queda fijado expresamente que EL EMPLEADOR puede cambiar el sitio o lugar de trabajo; por lo tanto, el traslado que EL EMPLEADOR haga al TRABAJADOR a cualquiera de los lugares que se dejan expresamente señalados en este parágrafo, no podrá tomarse en ningún caso como modificación de las condiciones laborales pactadas.

PARÁGRAFO SEGUNDO: El trabajador desde ahora, acepta los cambios de oficio que decida el empleador, siempre que sus condiciones laborales se mantengan, se respeten sus derechos y no le causen perjuicios.""",
            ciudad=ciudad
        )

        # CLÁUSULA CUARTA - Obligaciones del Trabajador
        self._add_clausula(
            document,
            "CUARTA",
            template_code='contrato_clausula_cuarta',
            texto="""OBLIGACIONES DEL TRABAJADOR: En relación con la actividad propia del trabajador, éste la ejecutará dentro de las
            siguientes modalidades que implican claras obligaciones para el mismo trabajador así: a) Observar rigurosamente las normas que le fije el
            empleador para la realización de la labor a que se refiere en el presente contrato. b) Guardar absoluta reserva, salvo autorización expresa del empleador,
            de todas aquellas informaciones que lleguen a su conocimiento en razón de su trabajo, y que sean por naturaleza privadas. c) Ejecutar por sí mismo las
            funciones asignadas y cumplir estrictamente las instrucciones que le sean dadas por el empleador, o por quienes lo representen, respecto del desarrollo
            de sus actividades. d) Cuidar permanente los intereses de la empresa. e) Dedicar la totalidad de su jornada de trabajo y cumplir a cabalidad con sus
            funciones. f) Programar diariamente su trabajo y asistir puntualmente a las reuniones o citaciones que efectúe el empleador a las cuales hubiere sido citado. g)
            Cumplir permanentemente con espíritu de lealtad, colaboración, y disciplina con la empresa. h) Conservar y devolver al empleador, una vez terminado el presente
            contrato, los elementos especiales de trabajo suministrados, específicamente: distintivos, uniformes, dotación, teléfonos, elementos de seguridad, entre otros.
            i) Guardar buen trato y compostura con los clientes y visitantes que ocupan o acuden al lugar de trabajo asignado. j) Desplegar la mayor vigilancia posible
            sobre objetos, personas y bienes entregados, en atención al sitio donde presta sus servicios la compañía empleadora. k) Las demás obligaciones consagradas
            en la ley, en el Reglamento Interno de Trabajo y en el Reglamento de Seguridad y Salud en el trabajo. l) Avisar oportunamente y por escrito, a la empresa
            todo cambio en su dirección, teléfono o ciudad de residencia.

PARÁGRAFO: Cualquier violación de estas obligaciones contractuales se califica como falta grave y dará lugar a la terminación unilateral y con
justa causa por parte de EL EMPLEADOR del contrato de trabajo, previo la realización de proceso disciplinario para dar
cumplimiento al art. 115 CST y a las disposiciones jurisprudenciales y legales de la materia."""
        )

        # CLÁUSULA QUINTA - Obligaciones del Empleador
        self._add_clausula(
            document,
            "QUINTA",
            template_code='contrato_clausula_quinta',
            texto="""OBLIGACIONES DEL EMPLEADOR: a) Entregar al TRABAJADOR de forma oportuna todas las herramientas de trabajo y elementos de trabajo necesarios
            para el desarrollo de sus labores. b) Brindar de forma clara las metas de trabajo y los indicadores de gestión que determinan la labor del TRABAJADOR. c)
            Suministrar al TRABAJADOR toda la información que posea y que sea necesaria para el adecuado desempeño de sus funciones. d)
            Pagar al TRABAJADOR la remuneración pactada en el presente contrato, de forma QUINCENAL. e) Atender las comunicaciones del
            TRABAJADOR en cuanto a daños en sus herramientas de trabajo o imposibilidad en el cumplimiento de sus
            funciones, así como las demás remitidas por éste a aquel."""
        )

        # CLÁUSULA SEXTA - Remuneración
        salario_formateado = f"$ {salario:,.0f}".replace(",", ".")
        salario_letras = self._numero_a_letras(salario).lower()
        self._add_clausula(
            document,
            "SEXTA",
            template_code='contrato_clausula_sexta',
            texto="""REMUNERACIÓN: El EMPLEADOR pagará al TRABAJADOR un salario
            mensual que asciende a la suma de {salario_letras} ({salario_formateado}), el cual será pagado de forma TRANSFERENCIA ELECTRONICA.

PARÁGRAFO PRIMERO: Dentro de este pago se encuentra incluida la remuneración de
los descansos dominicales y festivos de que tratan los capítulos I y II del título
VII del Código Sustantivo del Trabajo. Se aclara y se conviene que en los casos en que EL
TRABAJADOR devengue comisiones o cualquier otra modalidad de salario variable, el 82,5% de
dichos ingresos constituye remuneración ordinaria y el 17,5% restante está destinada a remunerar
el descanso en los días dominicales y festivos de que tratan los capítulos I y II del título VII
del Código Sustantivo del Trabajo.

PARÁGRAFO SEGUNDO: Las partes expresamente acuerdan que en concordancia con el artículo 15 de la Ley
50 de 1990, se acuerda que no constituyen salario ni en dinero ni en especie, las sumas que ocasional
o habitualmente llegue a recibir EL TRABAJADOR de EL EMPLEADOR o por mera liberalidad, tales como:
gastos de representación, gasolina, auxilio de movilización, dotaciones, primas extralegales,
bonificaciones, participación de utilidades, aguinaldos de navidad, primas de antigüedad, participación
en méritos o calificación de servicios y cumplimiento de metas, bonos por rendimiento, bonos por productividad,
beneficios o ventajas que se le presten a EL TRABAJADOR y que se encuentren contempladas en el Código
Sustantivo del Trabajo o en las políticas de beneficios laborales que voluntaria y unilateralmente tienen
previstos EL EMPLEADOR. Dentro de los auxilios que otorga la empresa están; alimentación, alojamiento, aguinaldo,
bonificación – periódicas u ocasionales, mantenimientos de vehículos, auxilios generales.

PARAGRAFO TERCERO: Estos conceptos o los que más adelante lleguen a existir y que sean entregados por
EL EMPLEADOR, no constituirán salario ni en dinero, ni en especie, para ningún efecto legal; es decir,
no serán considerados como salario, ni para liquidar prestaciones sociales, ni indemnizaciones de carácter
laboral, ni harán parte de conformidad con el artículo 17 de la Ley 344 de 1996, de la base para liquidar
las cotizaciones al sistema general de seguridad social y aportes parafiscales con destino al ICBF, SENA,
Cajas de Compensación Familiar. El reconocimiento y pago de dichos beneficios es unilateral y facultativo
por parte de EL EMPLEADOR, lo que significa que pueden ser suprimidos unilateralmente.

PARÁGRAFO CUARTO. Los planes de bienestar laboral de la empresa son beneficios que son otorgados por mera
liberalidad del EMPLEADOR y no constituye, ni constituirá salario, ni pago laboral que sea base para la cotización y
pago de prestaciones sociales, Seguridad Social Integral y Aportes parafiscales.

PARÁGRAFO QUINTO. EL EMPLEADOR no suministra ninguna clase de salario en especie. Si posteriormente se
llegare a pactar, el mismo no hará parte de la base para la liquidación de prestaciones sociales
(prima de servicios, auxilio de Cesantía e Interés a las Cesantías); ni base para la cotización y pago a la
Seguridad Social Integral (salud, pensión, Riesgos Laborales); ni base para los Aportes Parafiscales.
De conformidad al artículo 15 de la Ley 50 de 1990, el artículo 128 del Código Sustantivo del Trabajo y el acuerdo 1035 de 2015 de la UGPP.

PARÁGRAFO QUINTO. Cuando por causa emanada directa o indirectamente de la relación contractual
existan obligaciones de tipo económico a cargo del TRABAJADOR y a favor del
EMPLEADOR, éste procederá a efectuar las deducciones a que hubiere lugar en
cualquier tiempo y, más concretamente, a la terminación del presente contrato,
así lo autoriza desde ahora EL TRABAJADOR, entendiendo expresamente las partes
que la presente autorización cumple las condiciones, de orden escrita previa, aplicable para cada caso.""",
            salario_letras=salario_letras,
            salario_formateado=salario_formateado
        )

        # CLÁUSULA SÉPTIMA - Jornada de Trabajo
        self._add_clausula(
            document,
            "SÉPTIMA",
            template_code='contrato_clausula_septima',
            texto="""JORNADA DE TRABAJO. Por razón de sus funciones EL TRABAJADOR se obliga a laborar
            la jornada ordinaria de ocho (8) horas diarias y de cuarenta y cuatro (44) a la semana,
            en los términos y dentro de las horas señaladas por el EMPLEADOR, pudiendo hacer este
            ajuste o cambios de horario cuando lo estime conveniente. Por el acuerdo expreso o tácito
            de las partes, podrán repartirse las horas de la jornada ordinaria en forma prevista en el
            artículo 23 de la ley 50 de 1990, teniendo en cuenta que los tiempos de descanso entre las
            secciones de la jornada no se computan dentro de las misma, según el artículo 167 del Código Sustantivo del Trabajo.

PARÁGRAFO PRIMERO: De conformidad con lo establecido en el artículo 51 de la Ley 789 de 2002, EL EMPLEADOR y EL TRABAJADOR
podrán acordar que la jornada semanal de cuarenta y cuatro (44) horas se realice mediante jornadas diarias flexibles de
trabajo, distribuidas en máximo seis días a la semana con un día de descanso obligatorio, que podrá coincidir con el domingo.
En este caso, el número de horas de trabajo diario podrá repartirse de manera variable durante la respectiva semana y podrá ser
de mínimo cuatro (4) horas continuas y hasta diez (10) horas diarias sin lugar a ningún recargo por trabajo suplementario,
cuando el número de horas de trabajo no exceda el promedio de cuarenta y cuatro (44) horas semanales dentro de la jornada
ordinaria de 6 am a 9 p.m. Los turnos se programarán de acuerdo a las necesidades de EL EMPLEADOR.

PARÁGRAFO SEGUNDO: El TRABAJADOR pacta con EL EMPLEADOR que los fines de semana previa programación por parte de EL EMPLEADOR,
tendrá una disponibilidad para los eventos en que EL EMPLEADOR requiera de los servicios. Solo en el evento en que durante la
disponibilidad EL TRABAJADOR preste servicios, se cancelará el salario correspondiente y los demás conceptos laborales que se causen.

PARÁGRAFO TERCERO: EL TRABAJADOR declara conocer y aceptar que, en épocas de temporadas especiales para
EL EMPLEADOR por su actividad, puede ser requerido para laborar y deberá cumplir con la obligación de prestar sus servicios."""
        )

        # CLÁUSULA OCTAVA - Horas Extras
        self._add_clausula(
            document,
            "OCTAVA",
            template_code='contrato_clausula_octava',
            texto="""HORAS EXTRAS, TRABAJO DOMINICAL Y/O FESTIVO: Todo trabajo suplementario o en horas extras y
            todo trabajo en día domingo o festivo en los que legalmente deba concederse descanso, se remunerará
            conforme a la ley, así como los correspondientes recargos nocturnos. Para el reconocimiento y pago del
            trabajo suplementario, dominical o festivo el EMPLEADOR o sus representantes deben autorizarlo previamente por
            escrito. Cuando la necesidad de este trabajo se presente de manera imprevista o inaplazable deberá notificarse
            por el medio más expedito al trabajador, de este modo deberá ejecutarse la orden y darse cuenta del trabajador
            requerido. EL EMPLEADOR, en consecuencia, no reconocerá ningún trabajo suplementario o en días de descanso
            legalmente obligatorio que no haya sido autorizado previamente o avisado inmediatamente, como queda dicho.

PARÁGRAFO PRIMERO: Las partes hacen constar que en esta remuneración queda incluido el pago de los servicios que EL
TRABAJADOR se obliga a realizar durante el tiempo estipulado en el presente contrato, y el de la remuneración por recargo nocturno.

PARÁGRAFO SEGUNDO: Si por cualquier circunstancia EL TRABAJADOR presentare su servicio en día dominical o festivo,
no tendrá derecho a sobre remuneración alguna, si tal trabajo no hubiere sido autorizado por EL EMPLEADOR, previamente y por escrito.

PARÁGRAFO TERCERO: EL TRABAJADOR se obliga a laborar la jornada ordinaria en los turnos y dentro de las horas
dispuestas por EL EMPLEADOR, pudiendo hacer éste ajustes o cambios de horario cuando lo estime conveniente.
Por el acuerdo expreso o tácito de las partes, podrán repartirse las horas de la jornada ordinaria en la
forma prevista en el artículo 164 del Código Sustantivo del trabajo, modificado por el artículo 23 de la
Ley 50 de 1990, teniendo en cuenta que los tiempos de descanso entre las secciones de la jornada no se
computan dentro de la misma, según el artículo 167 ibidem."""
        )

        # CLÁUSULA NOVENA - Duración
        self._add_clausula(
            document,
            "NOVENA",
            template_code='contrato_clausula_novena',
            texto="""DURACIÓN: Acuerdan las partes mediante el presente contrato de trabajo que la duración del
            mismo será CUATRO meses. No obstante, si antes de la fecha de vencimiento del término estipulado,
            ninguna de las partes avisare por escrito a la otra su intención de no prorrogar el contrato de
            trabajo, con una antelación de treinta (30) días, este de entenderá prorrogado por un período
            igual al inicialmente pactado. Para todos los efectos, este contrato podrá prorrogarse hasta por
            tres (3) períodos iguales o inferiores al inicialmente pactado, al cabo de los cuales el término de
            renovación no puede ser inferior a un (1) año y así sucesivamente."""
        )

        # CLÁUSULA DÉCIMA - Periodo de Prueba
        self._add_clausula(
            document,
            "DÉCIMA",
            template_code='contrato_clausula_decima',
            texto="""PERIODO DE PRUEBA: No puede exceder de dos (2) meses. En los contratos de trabajo a término
            fijo, cuya duración sea inferior a un (1) año, el período de prueba no podrá ser superior a la
            quinta parte del término inicialmente pactado para el respectivo contrato, sin que pueda exceder
            de dos meses, por consiguiente, el período de prueba en este caso es de 24 DIAS. Significa lo
            anterior que durante este lapso empleador y/o trabajador pueden darlo por terminado unilateralmente,
            pero vencido el mismo, la duración del contrato se torna conforme la esencia del presente contrato,
            siempre que subsistan las causas que lo originaron y la materia del trabajo, de conformidad con el
            artículo 80 del Código Sustantivo del Trabajo."""
        )

        # CLÁUSULA DÉCIMA PRIMERA - Terminación
        self._add_clausula(
            document,
            "DÉCIMA PRIMERA",
            template_code='contrato_clausula_decima_primera',
            texto="""FORMAS DE TERMINACIÓN DEL CONTRATO DE TRABAJO: El contrato de trabajo podrá darse por terminado por:
•	Por el mutuo acuerdo de las partes, el cual deberá constar por escrito en acta de transacción laboral.
•	Por el incumplimiento de las obligaciones y prohibiciones que se expresan en el Código Sustantivo del Trabajo,
el Reglamento Interno de Trabajo, o las que se pactan expresamente en este documento. Lo anterior se entenderá como
Justas Causas para cualquiera de las partes, permitiéndole la terminación unilateral de este contrato, previo debido
proceso disciplinario.
•	La terminación unilateral del contrato por parte de EL EMPLEADOR, con la debida indemnización."""
        )

        # CLÁUSULA DÉCIMA SEGUNDA - Justas Causas
        self._add_clausula(
            document,
            "DÉCIMA SEGUNDA",
            template_code='contrato_clausula_decima_segunda',
            texto="""JUSTAS CAUSAS PARA TERMINAR EL CONTRATO DE TRABAJO: Son justas causas para
        dar por terminado unilateralmente este contrato por cualquiera de las partes, las enumeradas en el artículo 7º
        del Decreto 2351 de 1965.; y, además, por parte del EMPLEADOR, las faltas que para el efecto se califiquen como
        graves en el espacio reservado para cláusulas adicionales en el presente contrato, y las demás normas aplicables
        del Reglamento Interno de Trabajo, Reglamento de Seguridad y Salud en el Trabajo o el incumplimiento a las normas
        que se apliquen por extensión en los manuales de convivencia o reglamentos del lugar donde se esté prestando el
        servicio, demás que considere la empresa y las que se deriven de la naturaleza del oficio contratado,
        calificándose también como faltas graves, las siguientes conductas:

1. Cualquier violación de las obligaciones o prohibiciones contenidas en el artículo 58 y 60 del C.S.T. y el Reglamento Interno de Trabajo.
2. La violación por parte de EL TRABAJADOR de cualquiera de las obligaciones legales, contractuales y reglamentarias.
3. El hecho de que EL TRABAJADOR llegue en estado de embriaguez al trabajo o ingiera bebidas embriagantes o sustancias alucinógenas en su sitio de trabajo.
4. La ejecución ineficiente por parte de EL TRABAJADOR de funciones al servicio de terceros en actividades similares o competitivas del empleador.
5. La revelación de sistemas, métodos o procedimientos exclusivos o ingeniados en la empresa.
6. La falta de diligencia y cuidado de los elementos de trabajo que le sean suministrados para el cumplimiento de su labor.
7. El incumplimiento de cualquier de los compromisos previstos en este contrato.
8. No entregar oportunamente a EL EMPLEADOR las sumas de dinero o valores que reciba para fines específicos, en razón
de su cargo y no sean utilizados para los destinos que se hayan ordenado.
9. La no asistencia a una jornada completa de su jornada de trabajo, sin excusa suficiente a juicio del empleador.
10. La desobediencia o indisciplina a las órdenes que en forma particular le impartan los superiores inmediatos.
11. El incumplimiento de las normas de convivencia del lugar de trabajo.
12. No utilizar adecuadamente los elementos de seguridad industrial suministrador por EL EMPLEADOR o no utilizar los mismos.
13. El hecho de que EL TRABAJADOR abandone el sitio de trabajo sin permiso de EL EMPLEADOR.
14. Recibir o solicitar dádivas, regalos, donaciones u obsequios a cualquiera de los proveedores, clientes y contratista de la compañía.
15. Cualquier delito o contravención en que incurra el TRABAJADOR en perjuicio de los intereses del EMPLEADOR o contra su vida,
honra y bienes, o contra sus representantes o compañeros de trabajo, sin perjuicio de las acciones penales respectivas.

PARÁGRAFO PRIMERO: Previa la aplicación de las sanciones o terminación del contrato de trabajo a que haya lugar
por las faltas graves en que incurra el trabajador, el EMPLEADOR respetará el debido proceso disciplinario.

PARÁGRAFO SEGUNDO: Las partes acuerdan que la falta al trabajo por un (1) día o más sin causa justificada,
ha de entenderse como abandono de trabajo, a no ser que se presente excusa justificada a juicio de EL EMPLEADOR.
Cuando la causa de la falta fuere enfermedad de cualquier índole, deberá acreditarse en todos los casos con el
correspondiente certificado de incapacidad expedida por la E.P.S. correspondiente.

PARÁGRAFO TERCERO: Se considerará especialmente grave y dará lugar a la terminación del contrato de trabajo
de manera INMEDIATA, sin lugar a indemnización alguna, asistir al lugar de trabajo bajo los efectos del alcohol
o bajo efectos alucinógenos o cualquier sustancia psicoactiva.

PARÁGRAFO CUARTO. Son justas causas, la comisión de las prohibiciones y la omisión de las obligaciones del
TRABAJADOR, tanto las consignadas en este contrato; así como, las que se encuentran estipuladas en el Código
Sustantivo del Trabajo y el Reglamento Interno de Trabajo.

PARÁGRAFO QUINTO: En caso de terminación unilateral por parte de EL EMPLEADOR sin justa causa, El TRABAJADOR
tendrá derecho al pago de las indemnizaciones de que trata el artículo 8 del decreto 2351 de 1965."""
        )

        # CLÁUSULA DÉCIMA TERCERA - Preaviso
        self._add_clausula(
            document,
            "DÉCIMA TERCERA",
            template_code='contrato_clausula_decima_tercera',
            texto="""PREAVISO: En caso de renuncia por parte del TRABAJADOR, este deberá hacerlo saber al empleador por
            escrito con un término prudente para no ocasionar perjuicios graves a la compañía. En caso de renuncia
            intempestiva que ocasione perjuicios graves y/o irreparables, LA EMPRESA podrá emprender las acciones
            legales tendientes a buscar resarcir los perjuicios o daños causados."""
        )

        # CLÁUSULA DÉCIMA CUARTA - Confidencialidad
        self._add_clausula(
            document,
            "DÉCIMA CUARTA",
            template_code='contrato_clausula_decima_cuarta',
            texto="""CONFIDENCIALIDAD Y RESERVA DE LA INFORMACIÓN: El trabajador y el empleador
        se someten a las reglas básicas de reserva de información, por ende se prohíbe la divulgación de la misma,
        sin autorización expresa; la divulgación, uso personal o por interpuesta persona o a favor de terceros de
        información, patentes, diseños, líneas o proveedores de la compañía en detrimento o no de ella, es considerada
        falta grave, con las consecuencias que de ello deriva, así mismo, y conforme a documento adjunto, se suscribe la
        cláusula de confidencialidad. Conforme a lo anterior, EL TRABAJADOR se compromete a cumplir las siguientes obligaciones:

1. A guardar absoluta reserva sobre toda la información que adquiera o conozca en razón de la RELACIÓN LABORAL, con el propietario
de los bienes inmateriales, y, se obliga a no utilizar esta información, fuera de la Empresa, a no comunicarlo a terceros y que incluye,
más no se limita, a todas las descripciones, datos, productos, procesos y operaciones, los secretos profesionales, industriales, comerciales
y tecnológicos de la empresa, como software, operaciones, desarrollos de programas o sistemas de cómputo, códigos fuente o códigos objeto,
programas o sistemas de cómputo, algoritmos, fórmulas, diagramas, planos, procesos, análisis, estudios, bases de datos, diseños, dibujos,
sistemas de cálculos, mejoras, signos distintivos, procedimientos, formulaciones, planos, soportes lógicos, informaciones confidenciales,
documentación tecnológica, fotografías, videos, audios, muestras, estrategias de mercadeo, resultados de pruebas y ensayos, materiales,
Know How, medios, formas de distribución o comercialización de productos, datos sobre costos de producción, distribución, u otros, datos
sobre la capacidad instalada y existencias, datos sobre compras o ventas (facturas o contabilidad), información sobre clientes, información
sobre proveedores (descuentos, cantidades entregadas), estudios de mercado, proyectos de inversión, estrategias (comerciales, publicitarias,
industriales, etc.) métodos, fórmulas, y cualquier otra información de naturaleza técnica, económica, registros, compilaciones, información de
clientes o interna de los contratantes, inventos, marcas, patentes, nombres comerciales, transferencia de tecnología, secretos industriales,
y derechos de propiedad industrial o intelectual, licencias y en general todo aspecto relacionado con la propiedad intelectual susceptibles
de protección mediante las figuras de la legislación regulatoria de la Propiedad intelectual o de aquella información de naturaleza reservada,
y no reservada que pueda generar perjuicios al EMPLEADOR durante la vigencia del contrato y posterior a dicha vigencia.

2. A no revelar, difundir, o utilizar ni para su propio beneficio dichos aspectos de la propiedad intelectual, o la información
no protegida por la propiedad intelectual de la empresa.

3. A no realizar actos de competencia desleal con la información, conocimientos, planos, formulaciones, estrategias de mercadeo,
ensayos, diseños y demás datos que le suministre el EMPLEADOR o a los que llegue o llegare a tener acceso debido al presente contrato,
toda vez que esa información y demás componentes de la propiedad intelectual se le han suministrado o los ha conocido para efectos de
este contrato y no para otros fines.

4. Reconoce que la información de carácter confidencial incluye, pero no se limita a toda la información de la compañía y/o
de cualquiera de sus clientes y/o potenciales clientes, como la relacionada con cifras, los comprobantes contables, pagos,
planes, negocios, procedimientos, estrategias (incluidas las publicitarias), y políticas.

5. A devolver toda la información confidencial que tenga en su posesión a la terminación de la relación laboral,
como documentos, archivos, informes, dibujos, planos, diseños etc.

6. A permitir a la empresa para que tenga acceso directamente o por intermedio de la persona o personas que ésta designe,
en cualquier momento, a toda la información que contenga el computador que tenga asignado como elemento de trabajo.

PARÁGRAFO PRIMERO. Durante el término de vigencia del presente contrato se presume como violación del compromiso de
confidencialidad y por ende un incumplimiento del presente acuerdo, cualquier utilización o divulgación de la información
confidencial con la intención de obtener un provecho personal, directa o indirectamente, lo cual incluye la utilización
de la información confidencial en la realización de trabajos o la prestación de servicios a personas naturales o jurídicas
que desarrollen actividades similares o conexas al objeto social de la empresa y que puedan considerarse competencia de esta.

PARÁGRAFO SEGUNDO. La violación de esta obligación durante la vigencia del contrato constituye falta grave que da lugar
a la terminación del contrato de trabajo con justa causa de manera inmediata, aún por la primera vez. Finalizado el
contrato de trabajo, da lugar al pago de la indemnización de los perjuicios que cause a la Empresa.

PARÁGRAFO TERCERO. Autoriza el TRABAJADOR desde ahora la retención de los valores adeudados a la empresa por cualquier
concepto para hacer efectiva la pena o sanción que se describe en documento aparte al contrato de trabajo, y que se suscribe
como anexo a este, siendo por tanto parte integral del mismo; Sin perjuicio de las demás indemnizaciones, y el inicio de la
investigación respectiva por violación de la ley penal.

PARÁGRAFO CUARTO: CONSECUENCIAS LABORALES DEL INCUMPLIMIENTO DE LA CLÁUSULA DE CONFIDENCIALIDAD:
La violación de esta Cláusula de Confidencialidad, constituye Justa Causa para dar por terminado el Contrato de Trabajo (art. 62 núm. 8º Código Laboral).

Asimismo, al ser una Obligación Especial del Trabajador, según el artículo 58 numeral 2º
que reza: "….. No comunicar con terceros, salvo la autorización expresa, las informaciones
que tenga sobre su trabajo, especialmente sobre las cosas que sean de naturaleza reservada o
cuya divulgación pueda ocasionar perjuicios al empleador, lo que no obsta para denunciar delitos
comunes o violaciones del contrato o de las normas legales del trabajo ante las autoridades competentes"

Como consecuencia a lo anterior, el artículo 250 Literal C del Código Sustantivo del Trabajo,
permite no pagar las Cesantías cuando el contrato de trabajo ha terminado porque el trabajador reveló
los secretos técnicos o comerciales o dio a conocer asuntos de carácter reservado, con perjuicio grave
para la empresa, por lo que el empleador podrá abstenerse de pagar las cesantías hasta que un Juez decida.

PARÁGRAFO QUINTO: CONSECUENCIAS PENALES DEL INCUMPLIMIENTO DE LA CLÁUSULA DE CONFIDENCIALIDAD: Se podría
incurrir en un delito. El Código Penal establece varios Tipos Penales (delitos) relacionados con la violación a la
Confidencialidad o Reserva, a saber:

Art. 194 Divulgación y Empleo De Documentos Reservados. El que en provecho propio o ajeno o con perjuicio de otro
divulgue o emplee el contenido de un documento que deba permanecer en reserva, incurrirá en multa, siempre que la
conducta no constituya delito sancionado con pena mayor.

Art. 308 Violación de Reserva Industrial o Comercial. El que emplee, revele o divulgue descubrimiento,
invención científica, proceso o aplicación industrial o comercial, llegados a su conocimiento por razón de su cargo,
oficio o profesión y que deban permanecer en reserva, incurrirá en prisión de 32 a 90 meses y multa de 26.66 a 3.000 s.m.m.l.v.

En la misma pena incurrirá el que indebidamente conozca, copie u obtenga secreto relacionado con descubrimiento,
invención científica, proceso o aplicación industrial o comercial.

La pena será de 48 a 126 meses de prisión y multa de 133.33 a 4500 s.m.m.l.v., si se obtiene provecho propio o de tercero."""
        )

        # CLÁUSULA DÉCIMA QUINTA - Protección de Datos
        self._add_clausula(
            document,
            "DÉCIMA QUINTA",
            template_code='contrato_clausula_decima_quinta',
            texto="""CONSULTA DE DATOS PERSONALES: EL TRABAJADOR autoriza de manera previa,
        expresa e informada AL EMPLEADOR para que, directamente o a través de sus empleados, consultores,
        asesores y/o terceros encargados del Tratamiento de Datos Personales y/o sensibles, bien sea en
        Colombia o en el exterior, lleven a cabo cualquier operación o conjunto de operaciones tales como la
        recolección, almacenamiento, uso, circulación, supresión, transferencia y transmisión sobre sus Datos
        Personales, entendidos como cualquier información vinculada o que pueda asociarse al TRABAJADOR para el
        cumplimiento de los fines del EMPLEADOR que incluyen pero no se limitan al cumplimiento de las obligaciones
        legales o contractuales del EMPLEADOR con terceros, la debida ejecución del Contrato de Trabajo,
        el cumplimiento de las políticas internas del EMPLEADOR, el cumplimiento de las obligaciones legales
        y reglamentarias del TRABAJADOR, la administración de sus sistemas de información y comunicaciones,
        la generación de copias y archivos de seguridad de la información en los equipos proporcionados por
        EL EMPLEADOR, el ofrecimiento de beneficios extralegales por EL EMPLEADOR al TRABAJADOR, en control y
        prevención por parte del EMPLEADOR de fraudes y lavado de activos, los mecanismos y protocolos de seguridad
        de la infraestructura y las instalaciones del EMPLEADOR, la elaboración de encuestas (comerciales, académicas,
        o de cualquier otra clase) y en general cualquier estudio técnico o de campo relacionado directa o indirectamente
        con EL EMPLEADOR, la creación de bases de datos de acuerdo a las características y perfiles del TRABAJADOR.
        EL TRABAJADOR autoriza de manera previa, expresa e informada al EMPLEADOR para que, directamente o a través
        de sus empleados, consultores, asesores y/o terceros en Colombia o en el exterior realice Tratamiento de
        Datos Personales, incluido el dato biométrico, la videograbación de imagen obtenidos a través de procesos
        de video vigilancia y registro de huella digital, y cualquier otro Dato Personal sensible. EL TRABAJADOR
        conoce el carácter facultativo de entregar o no sus Datos Personales de carácter sensibles. EL TRABAJADOR
        autoriza de manera previa, expresa e informada para que el Empleador continúe sometiendo a Tratamiento los
        Datos Personales que hubieren recolectado o de cualquier forma sometido a Tratamiento con anterioridad al
        Contrato de Trabajo.

Así mismo, EL TRABAJADOR autoriza de manera previa, expresa e informada al EMPLEADOR para transferir y/o transmitir
los Datos Personales del Trabajador o permitir el acceso a éstos, a terceros, tales como Empresas Promotoras de Salud
EPS vigiladas por la Superintendencia Nacional de Salud, Administradoras de Fondos de Pensiones, Administradora de
Riesgos Laborales, Entidades Bancarias y Aseguradoras vigiladas por la Superintendencia Financiera de Colombia y
Cajas de Compensación Familiar vigiladas por la Superintendencia del Subsidio Familiar, ubicados en Colombia o en
el exterior para el cumplimiento de los mismos fines del EMPLEADOR, incluso a países que no proporcionen niveles
adecuados de protección de Datos Personales. Previa solicitud del TRABAJADOR mediante el procedimiento apropiado,
EL EMPLEADOR le suministrará la información completa de los terceros que lleven a cabo el Tratamiento de sus Datos
Personales. EL TRABAJADOR reconoce y acepta que el Tratamiento de sus Datos Personales efectuado por fuera del
territorio colombiano puede regirse por leyes extranjeras. EL TRABAJADOR reconoce que ha sido informado de los
derechos que le asisten en su calidad de Titular de Datos Personales, entre los que se encuentran los siguientes: i)
Conocer, actualizar y rectificar sus Datos Personales frente al Empleador o quienes por cuenta de éste realicen el
Tratamiento de sus Datos Personales; ii) Solicitar prueba de la autorización otorgada al Empleador salvo cuando la
ley no lo requiera; iii) Previa solicitud, ser informado sobre el uso que se ha dado a sus Datos Personales, por EL
EMPLEADOR o quienes por cuenta de éste realicen el Tratamiento de sus Datos Personales, iv) Presentar ante las
autoridades competente quejas por violaciones al régimen legal colombiano de protección de datos personales; v)
Revocar la presente autorización y/o solicitar la supresión de sus Datos Personales cuando la autoridad competente
determine que el Empleador incurrió en conductas contrarias a la ley y a la Constitución, y vi) Acceder en forma
gratuita a sus Datos Personales que hayan sido objeto de Tratamiento. (Decreto No. 1377 del 27 de junio de 2013, Ley 1581 de 2012)."""
        )

        # CLÁUSULA DÉCIMA SEXTA - Propiedad Intelectual
        self._add_clausula(
            document,
            "DÉCIMA SEXTA",
            template_code='contrato_clausula_decima_sexta',
            texto="""PROPIEDAD INTELECTUAL: Las partes acuerdan que cualquier obra, invención o desarrollo
        que sean objeto de derechos de propiedad intelectual, realizados en todo o en parte por EL TRABAJADOR en el marco de
        la relación laboral que entre los mismos se configura, serán de titularidad de EL EMPLEADOR y en este sentido,
        EL TRABAJADOR se obliga expresamente a suscribir todos los documentos que sean requeridos para formalizar las
        cesiones a que haya lugar, con el fin de transferir los derechos patrimoniales que resulten de su titularidad
        a favor de EL EMPLEADOR, en virtud de lo cual declara, acepta y autoriza que EL EMPLEADOR adquiere el derecho
        de propiedad de la obra, invención, producto o desarrollo derivado de la ejecución de sus funciones y en
        consecuencia, podrá utilizarlo a su arbitrio, facultad que implica el derecho a la reproducción, desarrollo
        posterior, comunicación, comercialización, distribución y en general cualquier acto que implique la utilización.
        En ese orden de ideas, EL TRABAJADOR no podrá hacer uso de la obra, invención, producto o desarrollo, de la
        ejecución de sus funciones, en personas diferentes a EL EMPLEADOR ni para fines diferentes a los establecidos.

Los descubrimientos o invenciones y creaciones y mejoras en los procedimientos, los mismo que todos los trabajos y
consiguientes resultados de las actividades de EL TRABAJADOR, mientras preste sus servicios a EL EMPLEADOR, así
como los nombres de propiedad exclusiva de EL EMPLEADOR, serán propiedad de éste, además de tener el derecho de
hacer patentar a su nombre o a nombre de terceros esos inventos o mejoras para lo cual EL TRABAJADOR se obliga a
facilitar el cumplimiento oportuno de las formalidades correspondientes y a dar su firma y a extender los documentos
que sean necesarios para tal fin según y cuando se le solicite EL EMPLEADOR.

PARÁGRAFO PRIMERO. En consecuencia, se compromete el TRABAJADOR a firmar todo contrato o acto necesario para la transferencia
de derechos de propiedad intelectual e industrial al EMPLEADOR y a no realizar ningún reclamo a futuro de pagos relacionados con
regalías, perjuicios, o indemnizaciones de ningún tipo.

PARÁGRAFO SEGUNDO: EL TRABAJADOR permanecerá con los derechos morales de su obra creación, invención, etc."""
        )

        # CLÁUSULA DÉCIMA SÉPTIMA - Deducciones
        self._add_clausula(
            document,
            "DÉCIMA SÉPTIMA",
            template_code='contrato_clausula_decima_septima',
            texto="""AUTORIZACIÓN DE DEDUCCIONES PERMITIDAS: EL TRABAJADOR autoriza desde ahora en forma expresa
        a EL EMPLEADOR para que, de sus salarios, prestaciones sociales, vacaciones, primas, comisiones e indemnizaciones,
        auxilios y demás, descuente las sumas de dineros que por cualquier concepto le llegare a adeudar, ya sea por los
        daños o pérdidas de las cuales pueda resultar responsable por negligencia, imprevisión, desobediencia o faltas a
        los reglamentos. Así mismo podrá descontar los dineros que EL TRABAJADOR se haya apropiado indebidamente. Igualmente,
        desde ahora autoriza expresamente a EL EMPLEADOR para deducir de los mismos conceptos cualquier suma que a la terminación
        del contrato resulte a deber a EL EMPLEADOR a cualquier título.

Lo anterior, sin perjuicio de las deducciones legales que se deban realizar, por concepto de pago de seguridad social y por concepto
de préstamos para: vivienda, educación, alimentación, tecnología, vestido o cualquier otra denominación como haya sido realizado dicho préstamo."""
        )

        # CLÁUSULA DÉCIMA OCTAVA - Legislación
        self._add_clausula(
            document,
            "DÉCIMA OCTAVA",
            template_code='contrato_clausula_decima_octava',
            texto="""LEGISLACIÓN: El contrato ha sido redactado estrictamente de acuerdo con la ley y la jurisprudencia y
            será interpretado de buena fe y en consonancia con el Código Sustantivo del Trabajo cuyo objeto, definido
            en su artículo 1º, es lograr la justicia en las relaciones entre EMPLEADORES y TRABAJADORES dentro de un
            espíritu de coordinación económica y equilibrio social."""
        )

        # CLÁUSULA DÉCIMA NOVENA - Integralidad
        self._add_clausula(
            document,
            "DÉCIMA NOVENA",
            template_code='contrato_clausula_decima_novena',
            texto="""INTEGRALIDAD: El presente contrato reemplaza en su integridad y deja sin efecto alguno
            cualquier otro contrato verbal o escrito celebrado entre las partes con anterioridad. Las
            modificaciones que se acuerden al presente contrato se anotarán a continuación de su texto."""
        )

        # Cierre del contrato usando plantilla
        fecha_firma = datetime.now().strftime("%d días del mes de %B de %Y").upper()
        texto_cierre = f"Para constancia se firma en la ciudad de {ciudad} a los {fecha_firma}, en dos copias una para el trabajador y otra para el empleador, firmada por ambos en señal de aceptación."

        self._add_templated_paragraph(
            document,
            'contrato_texto_cierre',
            default_text=texto_cierre,
            bold_words=[fecha_firma],
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            space_before=0,
            space_after=0
        )
        document.add_paragraph()
        document.add_paragraph()
        # Tabla de firmas 2x2
        tabla_firmas = document.add_table(rows=2, cols=2)
        tabla_firmas.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Fila 1: Líneas para firmas (con underline)
        cell_firma_empleador = tabla_firmas.rows[0].cells[0]
        p_firma_emp = cell_firma_empleador.paragraphs[0]
        p_firma_emp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_firma_emp = p_firma_emp.add_run('_____________________________')
        run_firma_emp.font.size = Pt(11)
        run_firma_emp.font.name = 'Gisha'

        cell_firma_trabajador = tabla_firmas.rows[0].cells[1]
        p_firma_trab = cell_firma_trabajador.paragraphs[0]
        p_firma_trab.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_firma_trab = p_firma_trab.add_run('_____________________________')
        run_firma_trab.font.size = Pt(11)
        run_firma_trab.font.name = 'Gisha'

        # Fila 2: Nombres y datos
        cell_nombre_empleador = tabla_firmas.rows[1].cells[0]
        p_nombre_emp = cell_nombre_empleador.paragraphs[0]
        p_nombre_emp.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Nombre empresa
        run_empresa = p_nombre_emp.add_run(f"{self.company_id.name or 'EMPAQUETADURAS Y EMPAQUES S.A'}\n")
        run_empresa.font.size = Pt(11)
        run_empresa.font.name = 'Gisha'

        # Representante Legal
        run_rep = p_nombre_emp.add_run('Representante Legal\n')
        run_rep.font.size = Pt(11)
        run_rep.font.name = 'Gisha'

        # C.C.
        run_cc_rep = p_nombre_emp.add_run('C.C.')
        run_cc_rep.font.size = Pt(11)
        run_cc_rep.font.name = 'Gisha'

        cell_nombre_trabajador = tabla_firmas.rows[1].cells[1]
        p_nombre_trab = cell_nombre_trabajador.paragraphs[0]
        p_nombre_trab.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Nombre trabajador
        run_nombre = p_nombre_trab.add_run(f"{self.name or 'Nombre'}\n")
        run_nombre.font.size = Pt(11)
        run_nombre.font.name = 'Gisha'

        # C.C.
        run_cc_trab = p_nombre_trab.add_run('C.C.')
        run_cc_trab.font.size = Pt(11)
        run_cc_trab.font.name = 'Gisha'

        # Quitar bordes de la tabla de firmas
        from docx.oxml import OxmlElement
        for row in tabla_firmas.rows:
            for cell in row.cells:
                tc = cell._element
                tcPr = tc.get_or_add_tcPr()
                tcBorders = OxmlElement('w:tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                    border = OxmlElement(f'w:{border_name}')
                    border.set(qn('w:val'), 'none')
                    tcBorders.append(border)
                tcPr.append(tcBorders)

        # Guardar documento
        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)
        safe_name = (self.name or 'sin_nombre').replace(' ', '_')
        filename = f"Contrato_Trabajo_{safe_name}.docx"
        return buffer.read(), filename

    def _add_clausula(self, document, numero, texto='', template_code=None, **variables):
        """
        Helper para agregar cláusulas al documento con resaltado de palabras clave.

        Ahora soporta plantillas escalables!

        Args:
            document: Documento Word
            numero (str): Número de la cláusula (ej: "PRIMERA", "SEGUNDA")
            texto (str): Texto por defecto si no existe plantilla
            template_code (str): Código de la plantilla en la BD (ej: 'contrato_clausula_primera')
            **variables: Variables para reemplazar en el texto (ej: ciudad='MEDELLIN')

        Ejemplo sin plantilla (modo antiguo):
            self._add_clausula(document, "PRIMERA", "Texto de la cláusula...")

        Ejemplo con plantilla (modo nuevo):
            self._add_clausula(
                document,
                "PRIMERA",
                texto="Texto por defecto...",
                template_code='contrato_clausula_primera',
                ciudad='MEDELLIN',
                cargo='AUXILIAR'
            )
        """
        clausula = document.add_paragraph()
        clausula.paragraph_format.space_before = Pt(0)
        clausula.paragraph_format.space_after = Pt(0)
        run_titulo = clausula.add_run(f"{numero}: ")
        run_titulo.font.size = Pt(11)
        run_titulo.font.name = 'Gisha'
        run_titulo.font.bold = True

        # Si se proporciona template_code, obtener texto de plantilla
        if template_code:
            texto = self._get_template_text(template_code, texto)

        # Reemplazar variables en el texto si se proporcionaron
        if variables:
            for key, value in variables.items():
                placeholder = f"{{{key}}}"
                texto = texto.replace(placeholder, str(value))

        # Limpiar espacios múltiples y saltos de línea extras
        # Primero eliminar la indentación al inicio de cada línea
        texto = re.sub(r'^\s+', '', texto, flags=re.MULTILINE)
        # Reemplazar múltiples saltos de línea con uno solo
        texto = re.sub(r'\n\n+', '\n\n', texto)
        # Reemplazar múltiples espacios consecutivos con un solo espacio
        texto = re.sub(r' +', ' ', texto)
        # Limpiar espacios al inicio y final
        texto = texto.strip()

        # Palabras clave a resaltar en negrita
        keywords_bold = ["EL TRABAJADOR", "EL EMPLEADOR", "TRABAJADOR", "EMPLEADOR"]

        # Palabras/frases a resaltar en amarillo
        keywords_highlight = [
            "ocho (8) horas diarias y cuarenta y cuatro (44)",
            "recargo por trabajo suplementario"
        ]

        # Agregar el cargo del empleado a las palabras clave
        if self.job_id and self.job_id.name:
            cargo_upper = self.job_id.name.upper()
            if cargo_upper not in keywords_bold:
                keywords_bold.append(cargo_upper)
            # También resaltar el cargo en amarillo
            if cargo_upper not in keywords_highlight:
                keywords_highlight.append(cargo_upper)

        # Combinar todas las palabras clave para el patrón
        all_keywords = keywords_bold + keywords_highlight

        # Dividir el texto y aplicar formato selectivo
        # Crear patrón de regex que coincida con cualquiera de las palabras clave
        pattern = '|'.join(re.escape(kw) for kw in all_keywords)
        parts = re.split(f'({pattern})', texto)

        for part in parts:
            run = clausula.add_run(part)
            run.font.size = Pt(11)
            run.font.name = 'Gisha'

            # Aplicar negrita si es palabra clave
            if part in keywords_bold:
                run.font.bold = True

            # Aplicar resaltado amarillo si está en la lista
            if part in keywords_highlight:
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW

        clausula.alignment = WD_ALIGN_PARAGRAPH.LEFT