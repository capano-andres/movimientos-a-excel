"""
Asiento de Sueldos (mensual) a partir de los PDF de ARCA "Declaración en línea":

  * Formulario F.931 (ver_formulario.aspx)  → importes de la DDJJ (aportes,
    contribuciones, LRT, SCVO, retenciones, detracción, montos que se ingresan).
  * Consulta de Nómina (Nomina_<CUIT>_<AAAAMM>_<SEC>.pdf) → columna "Suma Totales"
    con el desglose de aportes y contribuciones (jubilación, PAMI, ANSSAL, FNE,
    asignaciones familiares, etc.).

Lo que ARCA no informa (sueldo bruto, sindicatos, IERIC, intereses del VEP) se
completa a mano en la app. El Excel replica la hoja mensual que usa el estudio
("7. Asiento Sueldos AAAA.xls").
"""
import io
import re
import unicodedata

import PyPDF2
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from plantilla_asiento_sueldos import PLANTILLA

MESES = ["", "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
         "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

_NUM = r'-?\d{1,3}(?:\.\d{3})*,\d{2}'


def _texto_pdf(data: bytes) -> str:
    reader = PyPDF2.PdfReader(io.BytesIO(data))
    return "\n".join((p.extract_text() or "") for p in reader.pages)


def _num(s: str) -> float:
    return float(s.replace('.', '').replace(',', '.'))


def _sin_acentos(s: str) -> str:
    return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode()


# ─── F.931 ──────────────────────────────────────────────────────────────────────

# Etiqueta (sin espacios ni acentos, regex) → clave. El PDF del F.931 sale con
# espacios cortando palabras y números ("S .S.", "9.834 .415,68"), así que se
# busca sobre el texto sin espacios. Las que aparecen dos veces (S.S. y O.S. en
# la misma fila) se toman por orden.
_F931_CAMPOS = [
    ('aportes_ss',          r'a1-TotaldeaportesS\.S\.'),
    ('aportes_os',          r'a1-TotaldeaportesO\.S\.'),
    ('aportes_ss_pagar',    r'a3-AportesS\.S\.apagar'),
    ('aportes_os_pagar',    r'a3-AportesO\.S\.apagar'),
    ('asig_fam_pagadas',    r'b-Asignacionesfamiliarespagadas'),
    ('detraccion',          r'b3-Detraccionart\.23Ley27\.541'),
    ('subtotal_contrib_ss', r'SubtotalcontribucionesS\.S\.'),
    ('subtotal_contrib_os', r'SubtotalcontribucionesO\.S\.'),
    ('contrib_ss_pagar',    r'ContribucionesS\.S\.apagar'),
    ('contrib_os_pagar',    r'ContribucionesO\.S\.apagar'),
    ('saldo_ret_anterior',  r'Saldoretencionesperiodoanterior'),
    ('retenciones_periodo', r'Retencionesdelperiodo'),
    ('ret_aplicadas_ss',    r'RetencionesaplicadasaSeguridadSocial'),
    ('ret_aplicadas_os',    r'RetencionesaplicadasaObraSocial'),
    ('saldo_ret_futuro',    r'Saldoderetencionesaperiodofuturo'),
    ('lrt',                 r'L\.R\.T\.totalapagar'),
    ('scvo',                r'S\.C\.V\.O\.aPagar:'),
    ('ing_301',             r'301-AportesdeSeguridadSocial'),
    ('ing_302',             r'302-AportesdeObraSocial'),
    ('ing_351',             r'351-ContribucionesdeSeguridadSocial'),
    ('ing_352',             r'352-ContribucionesdeObraSocial'),
    ('ing_360',             r'360-ContribucionesRENATRE'),
    ('ing_312',             r'312-L\.R\.T\.'),
    ('ing_028',             r'028-SeguroColectivodeVidaObligatorio'),
    ('ing_270',             r'270-ValesAlimentarios/Cajasdealimentos'),
    ('ing_935',             r'935-Seg\.SepelioUATRE'),
]


def parsear_f931_pdf(data: bytes) -> dict:
    """Lee el PDF del F.931 (Declaración en línea). Lanza ValueError si no lo es."""
    texto = _texto_pdf(data)
    plano = re.sub(r'\s+', '', _sin_acentos(texto))
    if '931' not in plano or 'MONTOSQUESEINGRESAN' not in plano.upper():
        raise ValueError("El PDF no parece un formulario F.931 de Declaración en línea.")

    res = {}
    for clave, etiqueta in _F931_CAMPOS:
        m = re.search(etiqueta + '(' + _NUM + ')', plano)
        res[clave] = _num(m.group(1)) if m else 0.0
    # "b1 - Total de contribuciones" aparece dos veces: S.S. y O.S.
    b1 = re.findall(r'b1-Totaldecontribuciones(' + _NUM + ')', plano)
    res['contrib_ss'] = _num(b1[0]) if len(b1) > 0 else 0.0
    res['contrib_os'] = _num(b1[1]) if len(b1) > 1 else 0.0

    m = re.search(r'C\.U\.I\.T\.(\d{2}-\d{8}-\d)', plano)
    res['cuit'] = m.group(1) if m else ''
    m = re.search(r'(\d{2})/(\d{4})ServiciosEventuales', plano)
    res['mes'], res['anio'] = (int(m.group(1)), int(m.group(2))) if m else (0, 0)
    m = re.search(r'Empleadosennomina:(\d+)', plano)
    res['empleados'] = int(m.group(1)) if m else 0
    m = re.search(r'Raz.n\s*Social:.*?\n(.+?)\s+\d{4,}\s+Suma', texto)
    razon = m.group(1) if m else ''
    res['razon_social'] = re.sub(r'\s+\.', '.', re.sub(r'\s{2,}', ' ', razon)).strip()
    res['total_ingresa'] = round(sum(res[k] for k in res if k.startswith('ing_')), 2)
    return res


# ─── Nómina ─────────────────────────────────────────────────────────────────────

def parsear_nomina_pdf(data: bytes) -> dict:
    """Lee la "Consulta de nómina de declaraciones juradas presentadas" y devuelve
    la columna "Suma Totales" como {etiqueta normalizada: importe}, más meta."""
    texto = _texto_pdf(data)
    t = _sin_acentos(texto)
    if 'NOMINA DE DECLARACIONES JURADAS' not in t.upper():
        raise ValueError("El PDF no parece la Consulta de Nómina de Declaración en línea.")

    # Etiquetas de la primera página: desde "CUIL" hasta el primer CUIL (11 dígitos) o "Suma Totales".
    lineas = [l.strip() for l in t.splitlines()]
    i0 = lineas.index('CUIL')
    etiquetas = []
    for l in lineas[i0 + 1:]:
        if re.fullmatch(r'\d{11}', l) or l.startswith('Total Aportes OS'):
            if l.startswith('Total Aportes OS'):
                etiquetas.append('Total Aportes OS')
            break
        etiquetas.append(l)

    j = t.rfind('Suma Totales')
    if j < 0:
        raise ValueError("La nómina no tiene la columna 'Suma Totales' (¿falta la última página?).")
    valores = []
    for l in t[j + len('Suma Totales'):].splitlines():
        l = l.strip()
        if not l:
            continue
        if l == '-' or re.fullmatch(_NUM, l):
            valores.append(l)
        else:
            m = re.match('(' + _NUM + ')', l)   # "235.172,75DECLARACION EN LINEA"
            if m:
                valores.append(m.group(1))
            break
    # etiquetas[0] = "Apellido y Nombre" ... alinean 1 a 1 con los valores
    if len(valores) != len(etiquetas):
        raise ValueError(f"No se pudo leer la columna Suma Totales ({len(valores)} valores para "
                         f"{len(etiquetas)} conceptos).")
    totales = {}
    for etq, v in zip(etiquetas, valores):
        if v != '-':
            totales[re.sub(r'\s+', ' ', etq).strip().upper()] = _num(v)

    m = re.search(r'(\d{2}-\d{8}-\d)\s+(.+?)\s+(\d{2})/(\d{4})\s+(\d{3})', t)
    meta = {}
    if m:
        meta = {'cuit': m.group(1), 'razon_social': m.group(2).strip(),
                'mes': int(m.group(3)), 'anio': int(m.group(4)), 'secuencia': m.group(5)}
    return {'totales': totales, 'meta': meta}


def _n(tot: dict, *claves) -> float:
    return round(sum(tot.get(c, 0.0) for c in claves), 2)


# ─── Datos manuales ─────────────────────────────────────────────────────────────

# (clave, etiqueta en la planilla) — aportes que retiene el empleador (del libro de sueldos)
SINDICATOS_APORTES = [
    ('ap_uocra_svida',  'Sind. UOCRA (S.Vida)'),
    ('ap_uecara',       'Sind. UECARA'),
    ('ap_uocra_sol',    'Sind. UOCRA (Aport.Sol)'),
    ('ap_cuota_uocra',  'Cuota Sindical UOCRA'),
    ('ap_ieric',        'I.E.R.I.C'),
]
# Contribuciones patronales que no están en el 931
SINDICATOS_CONTRIB = [
    ('co_uecara',       'Sind. UECARA'),
    ('co_uocra_svida',  'Sind. UOCRA (S.Vida)'),
    ('co_ieric',        'I.E.R.I.C'),
]
INTERESES = [
    ('int_301', 301, 'Aporte Seg. Social'),
    ('int_302', 302, 'Aporte Obra Social'),
    ('int_312', 312, 'Aseg. Riego de Trabajo'),
    ('int_351', 351, 'Contrib. Seg. Social'),
    ('int_352', 352, 'Contrib. Obra Social'),
]


def resumen_desde_pdfs(f931: dict, nomina: dict) -> dict:
    """Importes del 931 + nómina que usa la planilla (para mostrar y controlar)."""
    tot = nomina['totales']
    return {
        'ap_jubilacion': _n(tot, 'APORTE PREVISIONAL', 'APORTE DIFERELNCIAL PREV', 'AP. PERSONAL REG. ESP.'),
        'ap_ley19032':   _n(tot, 'APORTE PAMI'),
        'ap_os':         _n(tot, 'TOTAL APORTES OS'),
        'ap_anssal':     _n(tot, 'APORTE ANSSAL', 'APORTE ADICIONAL SS', 'DECRETO 788/05'),
        'co_jubilacion': _n(tot, 'CONTRIBUCION PREVISIONAL', 'CONTRIB. TAREA DIF.', 'INSSJP DTO 1273-2641/02'),
        'co_ley19032':   _n(tot, 'CONTRIBUCION PAMI'),
        'co_os':         _n(tot, 'TOTAL CONTRIBUCIONES OS'),
        'co_anssal':     _n(tot, 'CONTRIBUCION ANSSAL'),
        'asig_fliares':  _n(tot, 'CONTRIBUCION ASIG. FAMILIARES'),
        'fne':           _n(tot, 'FONDO NAC. DE EMPLEO'),
        'asig_pagadas':  _n(tot, 'ASIG. FAMILIARES PAGADAS'),
        'total_ap_ss':   _n(tot, 'TOTAL APORTES SS'),
        'total_co_ss':   _n(tot, 'TOTAL CONTRIBUCIONES SS'),
    }


def controles(f931: dict, nomina: dict) -> list:
    """Lista de (descripción, valor 931, valor nómina) que deberían coincidir."""
    r = resumen_desde_pdfs(f931, nomina)
    m = nomina.get('meta', {})
    out = [
        ("Aportes S.S. (a1)", f931['aportes_ss'], r['total_ap_ss']),
        ("Aportes O.S. (a1)", f931['aportes_os'], r['ap_os']),
        ("Contribuciones S.S. (b1)", f931['contrib_ss'], r['total_co_ss']),
        ("Contribuciones O.S. (b1)", f931['contrib_os'], r['co_os']),
    ]
    if m.get('mes'):
        out.append(("Período", f"{f931['mes']:02d}/{f931['anio']}", f"{m['mes']:02d}/{m['anio']}"))
    if m.get('cuit'):
        out.append(("CUIT", f931['cuit'], m['cuit']))
    return out


# ─── Excel ──────────────────────────────────────────────────────────────────────

def _aplicar_plantilla(ws) -> None:
    """Formato de la hoja de ejemplo del estudio (plantilla_asiento_sueldos.py)."""
    p = PLANTILLA
    for ref, d in p['celdas'].items():
        c = ws[ref]
        c.font = Font(name='Arial', **d.get('font', {}))
        if 'fill' in d:
            c.fill = PatternFill('solid', fgColor=d['fill'])
        if 'border' in d:
            c.border = Border(**{lado: Side(style=est) for lado, est in d['border'].items()})
        if 'fmt' in d:
            c.number_format = d['fmt']
        if 'align' in d:
            c.alignment = Alignment(horizontal=d['align'])
        if 'texto' in d:
            c.value = d['texto']
    for rango in p['merges']:
        ws.merge_cells(rango)
    for col, ancho in p['anchos'].items():
        ws.column_dimensions[col].width = ancho
    for fila, alto in p['altos'].items():
        ws.row_dimensions[fila].height = alto


def crear_excel_asiento_sueldos(f931: dict, nomina: dict, manual: dict, output) -> None:
    """Arma la hoja mensual con el mismo diseño (posiciones, fuentes, colores y
    bordes) que la planilla del estudio.

    manual: sueldos (bruto), claves de SINDICATOS_APORTES / SINDICATOS_CONTRIB /
    INTERESES (importes), 'banco' (nombre de la cuenta) y 'fecha_pago' (datetime o None).
    """
    r = resumen_desde_pdfs(f931, nomina)
    g = lambda k: float(manual.get(k) or 0.0)
    mes, anio = f931['mes'], f931['anio']

    wb = Workbook()
    ws = wb.active
    ws.title = f"{MESES[mes].capitalize()} {anio}" if mes else "Asiento Sueldos"
    _aplicar_plantilla(ws)

    def put(ref, valor):
        ws[ref].value = valor

    put('B1', f931.get('razon_social') or nomina.get('meta', {}).get('razon_social', ''))
    put('B3', MESES[mes])
    put('I3', anio)

    # Salario familiar
    put('C6', r['asig_fliares']); put('D6', r['asig_pagadas'])
    put('C7', r['fne']);          put('D7', 0)
    put('C8', '=C6+C7');          put('D8', '=D6+D7')

    # Aportes (Libro / 931 / Diferencia) y Contribuciones (931)
    aportes = [r['ap_jubilacion'], r['ap_ley19032'], r['ap_os'], r['ap_anssal']]
    contrib = [r['co_jubilacion'], r['co_ley19032'], r['co_os'], r['co_anssal']]
    for i in range(4):
        f = 12 + i
        put(f'C{f}', manual.get(f'libro_{i}', aportes[i]))
        put(f'D{f}', aportes[i])
        put(f'E{f}', f'=D{f}-C{f}')
        put(f'H{f}', contrib[i])
    for i, (clave, _) in enumerate(SINDICATOS_APORTES):
        f = 16 + i
        put(f'C{f}', g(clave))
        put(f'E{f}', f'=D{f}-C{f}')
    for f, cod in ((16, 407), (17, 406), (18, 412), (19, 409)):
        put(f'F{f}', cod)
    put('H19', f931['scvo'])
    put('H20', f931['lrt'])
    put('C21', '=SUM(C12:C20)'); put('D21', '=SUM(D12:D20)'); put('E21', '=SUM(E12:E20)')
    put('H21', '=SUM(H12:H20)+D21+C8')                         # TOTAL 931
    put('H22', f931['ret_aplicadas_ss'] + f931['ret_aplicadas_os'])
    put('H23', '=H21-H22')                                     # TOTAL FINAL
    put('I23', '=H23-C55')                                     # contra lo pagado = detracción

    put('C24', '=H21')
    put('C25', '=SUM(C46:C51)+H58')
    put('C26', '=C24-C25')

    # Devengamiento de sueldos
    put('C30', g('sueldos'))
    put('D31', '=D12+D13+D15')
    put('D32', '=D14')
    for i in range(len(SINDICATOS_APORTES)):
        put(f'D{33 + i}', f'=C{16 + i}')
    put('D38', '=C30-SUM(D31:D37)')
    put('C39', '=C30'); put('D39', '=SUM(D31:D38)'); put('E39', '=C39-D39')

    # Devengamiento de cargas sociales (351 = b1 total; la detracción va aparte)
    put('H30', '=I38')
    put('I31', f931['contrib_ss']); put('J31', f931['subtotal_contrib_ss']); put('K31', '=J31-I31')
    put('I32', f931['contrib_os']); put('J32', f931['subtotal_contrib_os']); put('K32', '=J32-I32')
    put('I33', f931['lrt'])
    put('I34', f931['scvo'])
    for i, (clave, _) in enumerate(SINDICATOS_CONTRIB):
        put(f'I{35 + i}', g(clave))
    put('H38', '=H30'); put('I38', '=SUM(I31:I37)')
    for ref, fmt in (('J31', '#,##0.00'), ('J32', '#,##0.00'), ('K31', '#,##0.00'), ('K32', '#,##0.00')):
        ws[ref].number_format = fmt
        ws[ref].font = Font(name='Arial', size=10)

    # Intereses por pago tardío
    for i, (clave, cod, _) in enumerate(INTERESES):
        put(f'F{42 + i}', cod)
        put(f'H{42 + i}', g(clave))
    put('H47', '=SUM(H42:H46)')

    # Pago DDJJ SUSS
    put('B43', f'PAGO DDJJ SUSS {mes:02d}/{anio}')
    if manual.get('fecha_pago'):
        put('C44', manual['fecha_pago'])
    pago = [f931['aportes_ss_pagar'], f931['aportes_os_pagar'], f931['subtotal_contrib_ss'],
            f931['subtotal_contrib_os'], f931['lrt'], f931['scvo']]
    for i, v in enumerate(pago):
        put(f'C{46 + i}', v)
        put(f'D{46 + i}', 0)
    saldo = round(f931['retenciones_periodo'] - f931['ret_aplicadas_ss'] - f931['ret_aplicadas_os'], 2)
    put('C52', max(saldo, 0.0))
    put('C53', '=H47')
    put('C54', f931['retenciones_periodo'])
    put('B55', f"a {manual.get('banco') or 'Banco'}")
    put('C55', f931['total_ingresa'])
    put('C56', '=H47')
    put('C57', 0)
    if saldo < 0:   # se usaron retenciones de períodos anteriores
        put('B58', 'a Saldo a favor Suss')
        put('C58', -saldo)
        for ref in ('B58', 'C58'):
            ws[ref].font = Font(name='Arial', size=10)
        ws['C58'].number_format = ws['C57'].number_format
    put('C59', '=H23-C55')                                     # Control 931

    # Intereses a pagar / SUSS a pagar / Detracción
    put('H50', '=H47')
    put('H54', 0)
    put('H58', f931['detraccion'])
    put('H59', f931['detraccion'])

    wb.save(output)
