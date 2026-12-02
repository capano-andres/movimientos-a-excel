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

def crear_excel_asiento_sueldos(f931: dict, nomina: dict, manual: dict, output) -> None:
    """Arma la hoja mensual igual a la planilla del estudio.

    manual: sueldos (bruto), claves de SINDICATOS_APORTES / SINDICATOS_CONTRIB /
    INTERESES (importes), 'banco' (nombre de la cuenta) y 'fecha_pago' (date o None).
    """
    r = resumen_desde_pdfs(f931, nomina)
    g = lambda k: float(manual.get(k) or 0.0)
    mes, anio = f931['mes'], f931['anio']

    wb = Workbook()
    ws = wb.active
    ws.title = f"{MESES[mes].capitalize()} {anio}" if mes else "Asiento Sueldos"

    MONEY = '#,##0.00;-#,##0.00;"-"'
    bold = Font(bold=True)
    titulo = Font(bold=True, size=12)
    fill_hdr = PatternFill('solid', fgColor='D9E1F2')
    fill_man = PatternFill('solid', fgColor='FFF2CC')   # celdas cargadas a mano
    thin = Side(style='thin', color='999999')
    caja = Border(top=thin, bottom=thin, left=thin, right=thin)

    def put(cell, value, fmt=None, font=None, fill=None):
        c = ws[cell]
        c.value = value
        if fmt:
            c.number_format = fmt
        if font:
            c.font = font
        if fill:
            c.fill = fill
        return c

    def money(cell, value, fill=None, font=None):
        return put(cell, value, MONEY, font=font, fill=fill)

    put('A1', f931.get('razon_social') or nomina.get('meta', {}).get('razon_social', ''), font=titulo)
    put('D1', f"CUIT {f931.get('cuit', '')}")
    put('A3', MESES[mes], font=titulo)
    put('H3', anio, font=titulo)

    # Salario familiar
    put('A5', 'SALARIO FAMILIAR', font=bold)
    put('C5', 'Asig. x Hijo', font=bold)
    put('A6', 'Asig.Fliares'); money('B6', r['asig_fliares']); money('C6', r['asig_pagadas'])
    put('A7', 'F.N.E.');       money('B7', r['fne'])
    put('A8', 'TOTAL', font=bold); money('B8', '=B6+B7', font=bold); money('C8', '=C6+C7', font=bold)

    # Aportes / Contribuciones
    put('A10', 'APORTES', font=bold); put('F10', 'CONTRIBUCIONES', font=bold)
    for c, v in (('A11', 'CARGA SOCIAL'), ('B11', 'LIBRO'), ('C11', 931), ('D11', 'DIFERENCIA'), ('G11', 931)):
        put(c, v, font=bold, fill=fill_hdr)
    filas_ap = [
        ('Jubilacion', r['ap_jubilacion'], 'Jubilacion', r['co_jubilacion']),
        ('Ley 19.032', r['ap_ley19032'], 'Ley 19.032', r['co_ley19032']),
        ('Obra Social', r['ap_os'], 'Obra Social', r['co_os']),
        ('Anssal', r['ap_anssal'], 'Anssal', r['co_anssal']),
    ]
    for i, (la, va, lc, vc) in enumerate(filas_ap):
        f = 12 + i
        put(f'A{f}', la); money(f'B{f}', manual.get(f'libro_{i}', va), fill=fill_man); money(f'C{f}', va)
        money(f'D{f}', f'=C{f}-B{f}')
        put(f'F{f}', lc); money(f'G{f}', vc)
    otros_contrib = [(407, 'Fondo de Desempleo', None), (406, 'R.N.I.C.', None), (412, 'Fodeco', None),
                     (409, 'Seg. Vida Obligatorio', f931['scvo']), (None, 'A.R.T.', f931['lrt'])]
    for i, ((clave, etq), (cod, lc, vc)) in enumerate(zip(SINDICATOS_APORTES, otros_contrib)):
        f = 16 + i
        put(f'A{f}', etq); money(f'B{f}', g(clave), fill=fill_man)
        money(f'D{f}', f'=C{f}-B{f}')
        if cod:
            put(f'E{f}', cod)
        put(f'F{f}', lc)
        if vc is not None:
            money(f'G{f}', vc)
    money('B21', '=SUM(B12:B20)', font=bold); money('C21', '=SUM(C12:C20)', font=bold)
    money('D21', '=SUM(D12:D20)', font=bold)
    put('F21', 'TOTAL 931', font=bold); money('G21', '=SUM(G12:G20)+C21+B8', font=bold)
    put('F22', 'Retenciones'); money('G22', f931['ret_aplicadas_ss'] + f931['ret_aplicadas_os'])
    put('F23', 'TOTAL FINAL', font=bold); money('G23', '=G21-G22', font=bold)
    money('H23', '=G23-C55')   # diferencia contra lo que se paga = detracción

    put('A24', 'Total 931'); money('B24', '=G21')
    put('A25', 'Asientos');  money('B25', '=SUM(B46:B51)+G58')
    put('A26', 'DIFERENCIA', font=bold); money('B26', '=B24-B25', font=bold)

    # Devengamiento de sueldos
    put('A28', 'DEVENGAMIENTOS DE SUELDOS', font=bold)
    put('F28', 'DEVENGAMIENTOS CARGAS SOCIALES', font=bold)
    put('A29', 'ASIENTO', font=bold); put('B29', 'hab c/ ret +habs/ret-hijo-asig esc')
    put('F29', 'ASIENTO', font=bold)
    put('A30', 'Sueldos'); money('B30', g('sueldos'), fill=fill_man)
    put('A31', 'Aporte Seg. Social (301)'); money('C31', '=C12+C13+C15')
    put('A32', 'Aporte Obra Social (302)'); money('C32', '=C14')
    for i, (_, etq) in enumerate(SINDICATOS_APORTES):
        f = 33 + i
        put(f'A{f}', etq); money(f'C{f}', f'=B{16 + i}')
    put('A38', 'Sueldos a pagar'); money('C38', '=B30-SUM(C31:C37)')
    put('D38', 'CONTROL')
    put('A39', 'TOTALES', font=bold); money('B39', '=B30', font=bold)
    money('C39', '=SUM(C31:C38)', font=bold); money('D39', '=B39-C39', font=bold)

    # Devengamiento de cargas sociales
    put('F30', 'Cargas Sociales'); money('G30', '=H38')
    cs = [('Contrib. Seg. Social (351)', f931['contrib_ss']),
          ('Contrib. Obra Social (352)', f931['contrib_os']),
          ('Ley Riesgo de Trab.  (312)', f931['lrt']),
          ('Seg. Vida Obligatorio (28)', f931['scvo'])]
    for i, (etq, v) in enumerate(cs):
        put(f'F{31 + i}', etq); money(f'H{31 + i}', v)
    for i, (clave, etq) in enumerate(SINDICATOS_CONTRIB):
        put(f'F{35 + i}', etq); money(f'H{35 + i}', g(clave), fill=fill_man)
    put('F38', 'TOTALES', font=bold); money('G38', '=G30', font=bold); money('H38', '=SUM(H31:H37)', font=bold)

    # Intereses por pago tardío
    put('F41', 'INTERESES POR PAGO TARDIO', font=bold)
    for i, (clave, cod, etq) in enumerate(INTERESES):
        f = 42 + i
        put(f'E{f}', cod); put(f'F{f}', etq); money(f'G{f}', g(clave), fill=fill_man)
    put('F47', 'TOTAL INTERESES', font=bold); money('G47', '=SUM(G42:G46)', font=bold)

    # Pago DDJJ SUSS
    put('A43', f'PAGO DDJJ SUSS {mes:02d}/{anio}', font=bold)
    put('A44', 'Fecha de Pago')
    if manual.get('fecha_pago'):
        put('B44', manual['fecha_pago'], fmt='DD/MM/YYYY', fill=fill_man)
    put('C44', 'DEUDA POR')
    put('A45', 'ASIENTO', font=bold); put('C45', 'FALTA DE PAGO')
    pago = [('Aporte Seg. Social (301)', f931['aportes_ss_pagar']),
            ('Aporte Obra Social (302)', f931['aportes_os_pagar']),
            ('Contrib. Seg. Social (351)', f931['subtotal_contrib_ss']),
            ('Contrib. Obra Social (352)', f931['subtotal_contrib_os']),
            ('Ley Riesgo de Trab.  (312)', f931['lrt']),
            ('Seg. Vida Obligatorio (28)', f931['scvo'])]
    for i, (etq, v) in enumerate(pago):
        f = 46 + i
        put(f'A{f}', etq); money(f'B{f}', v); money(f'C{f}', 0)
    saldo = round(f931['retenciones_periodo'] - f931['ret_aplicadas_ss'] - f931['ret_aplicadas_os'], 2)
    put('A52', 'Saldo a Favor SUSS'); money('B52', max(saldo, 0.0))
    put('A53', 'Intereses'); money('B53', '=G47')
    put('A54', 'a Retenc.Suss'); money('C54', f931['retenciones_periodo'])
    put('A55', f"a {manual.get('banco') or 'Banco'}")
    money('C55', f931['total_ingresa'])
    put('A56', 'a Int. a Pagar'); money('C56', '=G47')
    put('A57', 'a Saldo a favor Suss'); money('C57', max(-saldo, 0.0))
    put('A58', 'a SUSS a Pagar'); money('C58', 0)
    put('A59', 'TOTALES', font=bold); money('B59', '=SUM(B46:B53)', font=bold)
    money('C59', '=SUM(C54:C58)', font=bold)
    put('A60', 'Control 931', font=bold); money('B60', '=G23-C55', font=bold)

    # Intereses a pagar / SUSS a pagar / detracción
    put('E49', 'ASIENTO', font=bold)
    put('E50', 'INTERESES A PAGAR'); money('G50', '=G47')
    put('E51', 'FECHA - VEP PAGO')
    put('E53', 'ASIENTO', font=bold)
    put('E54', 'SUSS A PAGAR'); money('G54', 0)
    put('E57', 'ASIENTO', font=bold)
    put('E58', 'Detraccion'); put('F58', 'Contrib. Seg. Social (351)'); money('G58', f931['detraccion'])
    put('E59', 'Art. 23');    put('F59', 'a Cargas sociales');          money('G59', f931['detraccion'])
    put('E60', 'Ley 27.541')

    put('A62', 'Celdas en amarillo: datos cargados a mano (libro de sueldos / VEP). '
               'El resto sale del F.931 y de la Nómina de ARCA.')
    ws['A62'].font = Font(italic=True, color='666666')

    for col, w in zip('ABCDEFGH', (30, 18, 16, 14, 18, 30, 18, 16)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=10, max_row=60):
        for c in row:
            if c.value is not None and c.column <= 8:
                c.alignment = Alignment(vertical='center')

    wb.save(output)
