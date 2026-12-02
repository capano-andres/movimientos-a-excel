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
    ('asig_compensadas',    r'b2-Asignacionescompensadas'),
    ('excedentes_os',       r'b2-Excedentesdecontribucionesafavor'),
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


# ─── Libro de Sueldos Digital (Registro de Novedades) ───────────────────────────

TIPOS_CONCEPTO = ["Haber", "Aporte 931", "Otro descuento", "Excluir"]

_RE_CONCEPTO_LSD = re.compile(r'^(\d+)\s+(.+?)\s+\$\s*(-?[\d.\s]+,\s*\d\s*\d)\s+\$')


def parsear_libro_sueldos_pdf(data: bytes) -> dict:
    """Lee el "Resumen de liquidación de sueldos ingresada a ARCA" (Libro de Sueldos
    Digital → Registro de Novedades). Devuelve meta y la lista de conceptos con su
    importe total (haberes en positivo, descuentos en negativo)."""
    texto = _sin_acentos(_texto_pdf(data))
    if 'LIQUIDACION DE SUELDOS INGRESADA' not in texto.upper():
        raise ValueError("El PDF no parece el resumen de liquidación del Libro de Sueldos Digital.")
    conceptos = []
    for linea in texto.splitlines():
        m = _RE_CONCEPTO_LSD.match(linea.strip())
        if m:
            desc = re.sub(r'\s+', ' ', re.sub(r'\s+([.,])', r'\1', m.group(2))).strip()
            conceptos.append({'codigo': m.group(1), 'concepto': desc,
                              'importe': _num(re.sub(r'\s+', '', m.group(3)))})
    m = re.search(r'Importes\s*T\s*otales\s*\$\s*(-?[\d.\s]+,\s*\d\s*\d)', texto)
    total = _num(re.sub(r'\s+', '', m.group(1))) if m else round(sum(c['importe'] for c in conceptos), 2)
    meta = {}
    m = re.search(r'Contribuyente:\s*(\d{11})\s*Raz.n Social:\s*(.+)', texto)
    if m:
        meta['cuit'] = f"{m.group(1)[:2]}-{m.group(1)[2:10]}-{m.group(1)[10]}"
        meta['razon_social'] = m.group(2).strip()
    m = re.search(r'Per.odo:\s*(\d{4})(\d{2})', texto)
    if m:
        meta['anio'], meta['mes'] = int(m.group(1)), int(m.group(2))
    m = re.search(r'Liquidaci.n:\s*(\S+)', texto)
    meta['liquidacion'] = m.group(1) if m else ''
    m = re.search(r'Cantidad de trabajadores:\s*(\d+)', texto)
    meta['trabajadores'] = int(m.group(1)) if m else 0
    if not conceptos:
        raise ValueError("No se encontraron conceptos en el resumen del Libro de Sueldos.")
    return {'meta': meta, 'conceptos': conceptos, 'total': total}


_KW_APORTE_931 = r'JUBIL|19\.?032|PAMI|INSSJP|ANSSAL|OBR?A? ?SOC|O\.? ?S\.|SALUD|^\d{6}\b'
_KW_HABER_NEG = r'NO TRAB|N/T|AUSEN|INASIST|LICENCIA S/G|DESCUENTO DIAS'
_KW_EXCLUIR = r'\bHIJO|ASIG\.? ?(FAM|ESC|PRENAT|MATERN)|ESCOLAR|PRENATAL|AYUDA ESC'
_RENGLONES = [(r'SIND|DIND|CUOTA|GREMI|8\.1\.1|APORTE SOLID|CAMIONER|UOCRA|UECARA', 'Sindicato'),
              (r'SEGURO|SEPEL|S\.? ?VIDA', 'Seguro'),
              (r'JUDIC|EMBARG|ALIMENT', 'Ret Judicial'),
              (r'IERIC|I\.E\.R\.I\.C', 'I.E.R.I.C'),
              (r'ANTICIPO|ADELANTO', 'Anticipos')]


def clasificar_concepto(concepto: str, importe: float) -> tuple:
    """Sugerencia (tipo, renglón) para un concepto del Libro de Sueldos.
    tipo ∈ TIPOS_CONCEPTO; renglón = cómo se agrupa en la planilla si es otro descuento."""
    c = _sin_acentos(concepto).upper()
    if re.search(_KW_EXCLUIR, c):
        return 'Excluir', ''
    if importe >= 0 or re.search(_KW_HABER_NEG, c):
        return 'Haber', ''
    if re.search(_KW_APORTE_931, c):
        return 'Aporte 931', ''
    for patron, renglon in _RENGLONES:
        if re.search(patron, c):
            return 'Otro descuento', renglon
    return 'Otro descuento', concepto.title()


def sugerir_modelo(texto_conceptos: str):
    """Modelo de planilla (clave de MODELOS) según los conceptos del libro, o None."""
    t = _sin_acentos(texto_conceptos).upper()
    if re.search(r'UOCRA|UECARA|IERIC|I\.E\.R\.I\.C|CONSTRUC', t):
        return "Construcción (UOCRA / UECARA / IERIC)"
    if re.search(r'CHOFER|CAMION|8\.1\.1|\bKM\b', t):
        return "Transporte (Sindicato / Seguro / Ret. Judicial)"
    return None


def resumir_libro(conceptos: list) -> dict:
    """conceptos: [{'concepto', 'importe', 'tipo', 'renglon'}] (ya clasificados).
    Devuelve sueldos (haberes), aportes 931, descuentos agrupados por renglón y neto."""
    sueldos = round(sum(c['importe'] for c in conceptos if c['tipo'] == 'Haber'), 2)
    aportes = round(-sum(c['importe'] for c in conceptos if c['tipo'] == 'Aporte 931'), 2)
    grupos = {}
    for c in conceptos:
        if c['tipo'] == 'Otro descuento':
            r = (c.get('renglon') or c['concepto']).strip()
            grupos[r] = round(grupos.get(r, 0.0) - c['importe'], 2)
    neto = round(sueldos - aportes - sum(grupos.values()), 2)
    return {'sueldos': sueldos, 'aportes_931': aportes, 'descuentos': list(grupos.items()), 'neto': neto}


def _n(tot: dict, *claves) -> float:
    return round(sum(tot.get(c, 0.0) for c in claves), 2)


# ─── Datos manuales ─────────────────────────────────────────────────────────────

# Renglones que ARCA no informa y cambian según el rubro / convenio de cada cliente.
# 'descuentos': lo que se le retiene al empleado además de los aportes del 931
# (sindicato, seguro, embargos…); 'contribuciones': lo que paga la empresa fuera del 931.
MODELOS = {
    "Construcción (UOCRA / UECARA / IERIC)": {
        'descuentos': ['Sind. UOCRA (S.Vida)', 'Sind. UECARA', 'Sind. UOCRA (Aport.Sol)',
                       'Cuota Sindical UOCRA', 'I.E.R.I.C'],
        'contribuciones': ['Sind. UECARA', 'Sind. UOCRA (S.Vida)', 'I.E.R.I.C'],
    },
    "Transporte (Sindicato / Seguro / Ret. Judicial)": {
        'descuentos': ['Sindicato', 'Seguro', 'Ret Judicial'],
        'contribuciones': ['Sindicato', 'Contrib. Extr. Obra Social', 'Federacion'],
    },
    "Otro (cargar los renglones a mano)": {
        'descuentos': [],
        'contribuciones': [],
    },
}
# Renglones fijos de la columna de contribuciones de la planilla (régimen de la
# construcción; en otros rubros quedan vacíos, como en las planillas del estudio).
CONTRIB_FIJAS = [(407, 'Fondo de Desempleo'), (406, 'R.N.I.C.'), (412, 'Fodeco')]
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
#
# El diseño (fuentes, colores, bordes, formatos) es el de la planilla del estudio:
# cada celda que se escribe toma el formato de la celda equivalente de la hoja de
# ejemplo (plantilla_asiento_sueldos.py, coordenadas de esa hoja). Las filas se
# arman dinámicamente porque la cantidad de renglones de sindicatos / bancos cambia
# según el cliente.

def _copiar_estilo(c, ref_plantilla: str) -> None:
    d = PLANTILLA['celdas'].get(ref_plantilla)
    if not d:
        return
    c.font = Font(name='Arial', **d.get('font', {}))
    if 'fill' in d:
        c.fill = PatternFill('solid', fgColor=d['fill'])
    if 'border' in d:
        c.border = Border(**{lado: Side(style=est) for lado, est in d['border'].items()})
    if 'fmt' in d:
        c.number_format = d['fmt']
    if 'align' in d:
        c.alignment = Alignment(horizontal=d['align'])


def _texto_plantilla(ref: str):
    return PLANTILLA['celdas'].get(ref, {}).get('texto')


def crear_excel_asiento_sueldos(f931: dict, nomina: dict, manual: dict, output) -> None:
    """Arma la hoja mensual con el diseño de la planilla del estudio.

    manual:
      sueldos            sueldo bruto del libro
      descuentos         [(concepto, importe)] retenidos al empleado (sindicato, seguro, embargos…)
      contribuciones     [(concepto, importe)] contribuciones fuera del 931
      int_301 … int_352  intereses por pago tardío (VEP)
      bancos             [(cuenta, importe)] de dónde salió el pago; lo que falte hasta
                         los montos que se ingresan queda en "a SUSS a Pagar"
      fecha_pago         datetime o None
    """
    r = resumen_desde_pdfs(f931, nomina)
    g = lambda k: float(manual.get(k) or 0.0)
    descuentos = [(str(c), float(v or 0)) for c, v in manual.get('descuentos', [])]
    contrib_extra = [(str(c), float(v or 0)) for c, v in manual.get('contribuciones', [])]
    bancos = [(str(c), float(v or 0)) for c, v in manual.get('bancos', [])]
    mes, anio = f931['mes'], f931['anio']

    wb = Workbook()
    ws = wb.active
    ws.title = f"{MESES[mes].capitalize()} {anio}" if mes else "Asiento Sueldos"
    for col, ancho in PLANTILLA['anchos'].items():
        ws.column_dimensions[col].width = ancho

    def put(ref, valor=None, estilo=None, texto_de=None):
        """Escribe `valor` en `ref` con el formato de la celda `estilo` de la plantilla
        (por defecto, la misma coordenada). `texto_de` toma el rótulo de la plantilla."""
        c = ws[ref]
        _copiar_estilo(c, estilo or ref)
        if texto_de:
            valor = _texto_plantilla(texto_de)
        if valor is not None:
            c.value = valor
        return c

    def fila(r_dest, r_plant, cols, valores=None):
        """Copia el formato (y rótulos) de la fila r_plant de la plantilla en r_dest."""
        valores = valores or {}
        for col in cols:
            ref_p = f'{col}{r_plant}'
            v = valores.get(col, _texto_plantilla(ref_p))
            put(f'{col}{r_dest}', v, estilo=ref_p)

    # ── Encabezado y salario familiar (filas fijas) ──
    put('B1', f931.get('razon_social') or nomina.get('meta', {}).get('razon_social', ''))
    put('B3', MESES[mes])
    put('I3', anio)
    for rr in range(5, 9):
        fila(rr, rr, 'BCD')
    ws.merge_cells('B5:C5')
    put('C6', r['asig_fliares']); put('D6', r['asig_pagadas'])
    put('C7', r['fne']);          put('D7', 0)
    put('C8', '=C6+C7');          put('D8', '=D6+D7')

    # ── Aportes / Contribuciones ──
    fila(10, 10, 'BCDEGHI'); fila(11, 11, 'BCDEGHI')
    ws.merge_cells('B10:E10'); ws.merge_cells('G10:I10')
    aportes = [r['ap_jubilacion'], r['ap_ley19032'], r['ap_os'], r['ap_anssal']]
    contrib = [r['co_jubilacion'], r['co_ley19032'], r['co_os'], r['co_anssal']]
    for i in range(4):
        f = 12 + i
        fila(f, f, 'BCDEGH')
        put(f'C{f}', aportes[i]); put(f'D{f}', aportes[i]); put(f'E{f}', f'=D{f}-C{f}')
        put(f'H{f}', contrib[i])
    # descuentos al empleado (columna izquierda) y renglones fijos + SCVO + ART (derecha)
    for i, (concepto, importe) in enumerate(descuentos):
        f = 16 + i
        fila(f, 17, 'BCDE', {'B': concepto, 'C': importe, 'E': f'=D{f}-C{f}'})
    derecha = [(cod, etq, None, 17) for cod, etq in CONTRIB_FIJAS]
    derecha += [(409, 'Seg. Vida Obligatorio', f931['scvo'], 19), (None, 'A.R.T.', f931['lrt'], 20)]
    for i, (cod, etq, v, r_plant) in enumerate(derecha):
        f = 16 + i
        fila(f, r_plant, 'GH', {'G': etq, 'H': v})
        if cod:
            put(f'F{f}', cod, estilo=f'F{r_plant}')
    ult_der = 16 + len(derecha) - 1
    t = 16 + max(len(descuentos), len(derecha))        # fila de totales (21 en la planilla)
    fila(t, 21, 'CDE', {'C': f'=SUM(C12:C{t - 1})', 'D': f'=SUM(D12:D{t - 1})', 'E': f'=SUM(E12:E{t - 1})'})
    put(f'G{t}', estilo='G21', texto_de='G21')
    put(f'H{t}', f'=SUM(H12:H{ult_der})+D{t}+C8', estilo='H21')        # TOTAL 931
    put(f'G{t + 1}', estilo='G22', texto_de='G22')
    put(f'H{t + 1}', f931['ret_aplicadas_ss'] + f931['ret_aplicadas_os'], estilo='H22')
    put(f'G{t + 2}', estilo='G23', texto_de='G23')
    put(f'H{t + 2}', f'=H{t}-H{t + 1}', estilo='H23')                     # TOTAL FINAL
    tot931, tot_final = f'H{t}', f'H{t + 2}'

    # ── Devengamiento de sueldos (izquierda) y de cargas sociales (derecha) ──
    d0 = t + 7
    fila(d0, 28, 'BCDGHI'); fila(d0 + 1, 29, 'BCDGHI')
    ws.merge_cells(f'B{d0}:D{d0}'); ws.merge_cells(f'G{d0}:I{d0}')
    f = d0 + 2
    fila(f, 30, 'BCD', {'C': g('sueldos')}); r_sueldos = f
    fila(f + 1, 31, 'BCD', {'D': '=D12+D13+D15'})
    fila(f + 2, 32, 'BCD', {'D': '=D14'})
    f += 3
    for i, (concepto, _) in enumerate(descuentos):
        fila(f, 33, 'BCD', {'B': concepto, 'D': f'=C{16 + i}'})
        f += 1
    fila(f, 38, 'BCDE', {'D': f'=C{r_sueldos}-SUM(D{r_sueldos + 1}:D{f - 1})'}); r_sap = f
    fila(f + 1, 39, 'BCDE', {'C': f'=C{r_sueldos}', 'D': f'=SUM(D{r_sueldos + 1}:D{r_sap})',
                             'E': f'=C{f + 1}-D{f + 1}'})
    fin_izq = f + 1

    f = d0 + 2
    r_cs = f
    fila(f, 30, 'GHI')
    r351, r352, r312, r28 = f + 1, f + 2, f + 3, f + 4
    fila(r351, 31, 'GHI', {'I': f931['contrib_ss']})
    fila(r352, 32, 'GHI', {'I': f931['contrib_os']})
    fila(r312, 33, 'GHI', {'I': f931['lrt']})
    fila(r28, 34, 'GHI', {'I': f931['scvo']})
    f = r28 + 1
    for concepto, importe in contrib_extra:
        fila(f, 35, 'GHI', {'G': concepto, 'I': importe})
        f += 1
    r_tot_cs = f
    fila(f, 38, 'GHI', {'H': f'=H{r_cs}', 'I': f'=SUM(I{r351}:I{f - 1})'})
    put(f'H{r_cs}', f'=I{r_tot_cs}', estilo='H30')
    fin_der = f

    # ── Intereses por pago tardío (derecha) ──
    p0 = max(fin_izq, fin_der) + 2
    fila(p0, 41, 'GH')
    ws.merge_cells(f'G{p0}:H{p0}')
    for i, (clave, cod, etq) in enumerate(INTERESES):
        rr = p0 + 1 + i
        fila(rr, 42 + i, 'FGH', {'F': cod, 'G': etq, 'H': g(clave)})
    r_tot_int = p0 + 6
    fila(r_tot_int, 47, 'GH', {'H': f'=SUM(H{p0 + 1}:H{p0 + 5})'})

    # ── Detracción (fuera del cuadro de cargas sociales, como en la planilla) ──
    # Subtotal 931 = b1 − b2 − b3 (S.S.) y b1 − b2 (O.S.); la diferencia es la detracción.
    r_det = p0 + 17                                  # fila del asiento de detracción (58 en la planilla)
    resta_ss = f'-H{r_det}' + (f"-{f931.get('asig_compensadas', 0)}" if f931.get('asig_compensadas') else '')
    resta_os = f"-{f931['excedentes_os']}" if f931.get('excedentes_os') else ''
    for rr, resta in ((r351, resta_ss), (r352, resta_os)):
        put(f'J{rr}', f'=I{rr}{resta}', estilo='C25')
        put(f'K{rr}', f'=J{rr}-I{rr}', estilo='C25')
        ws[f'J{rr}'].border = Border()
        ws[f'K{rr}'].border = Border()

    # ── Pago DDJJ SUSS (izquierda) ──
    q = p0 + 2
    fila(q, 43, 'BCD', {'B': f'PAGO DDJJ SUSS {mes:02d}/{anio}'})
    ws.merge_cells(f'B{q}:D{q}')
    fila(q + 1, 44, 'BCD', {'C': manual.get('fecha_pago')})
    fila(q + 2, 45, 'BCD')
    ws.merge_cells(f'C{q + 1}:C{q + 2}')
    debe = [('Aporte Seg. Social (301)', f931['aportes_ss_pagar']),
            ('Aporte Obra Social (302)', f931['aportes_os_pagar']),
            ('Contrib. Seg. Social (351)', f'=J{r351}'),
            ('Contrib. Obra Social (352)', f'=J{r352}'),
            ('Ley Riesgo de Trab.  (312)', f'=I{r312}'),
            ('Seg. Vida Obligatorio (28)', f'=I{r28}')]
    rr = q + 3
    for i, (etq, v) in enumerate(debe):
        fila(rr, 46 + i, 'BCD', {'B': etq, 'C': v, 'D': 0})
        rr += 1
    r_debe_fin = rr - 1
    saldo = round(f931['retenciones_periodo'] - f931['ret_aplicadas_ss'] - f931['ret_aplicadas_os'], 2)
    fila(rr, 52, 'BC', {'C': max(saldo, 0.0)}); rr += 1
    fila(rr, 53, 'BC', {'C': f'=H{r_tot_int}'}); rr += 1
    r_haber_ini = rr
    fila(rr, 54, 'BC', {'C': f931['retenciones_periodo']}); rr += 1
    if not bancos:
        bancos = [('Banco', f931['total_ingresa'])]
    r_banco_ini = rr
    for cuenta, importe in bancos:
        nombre = cuenta if cuenta.lower().startswith('a ') else f'a {cuenta}'
        fila(rr, 55, 'BC', {'B': nombre, 'C': importe})
        rr += 1
    r_banco_fin = rr - 1
    fila(rr, 56, 'BC', {'C': f'=H{r_tot_int}'}); rr += 1
    if saldo < 0:                  # se usaron retenciones de períodos anteriores
        fila(rr, 57, 'BC', {'B': 'a Saldo a favor Suss', 'C': -saldo}); rr += 1
    r_sap = rr                     # lo que no se pagó por banco queda a pagar
    fila(rr, 57, 'BC', {'C': f"={f931['total_ingresa']}-SUM(C{r_banco_ini}:C{r_banco_fin})"})
    rr += 2
    fila(rr, 59, 'BC', {'C': f'={tot_final}-SUM(C{r_banco_ini}:C{r_banco_fin})-C{r_sap}'})   # Control 931
    put(f'I{t + 2}', f'={tot_final}-SUM(C{r_banco_ini}:C{r_banco_fin})-C{r_sap}', estilo='I23')

    # ── Total 931 vs asientos (izquierda, debajo del cuadro de aportes) ──
    fila(t + 3, 24, 'BC', {'C': f'={tot931}'})
    fila(t + 4, 25, 'BC', {'C': f'=SUM(C{q + 3}:C{r_debe_fin})+H{r_det}'})
    fila(t + 5, 26, 'BC', {'C': f'=C{t + 3}-C{t + 4}'})

    # ── Asientos de intereses, SUSS a pagar y detracción (derecha) ──
    a0 = p0 + 8
    fila(a0, 49, 'FGH')
    fila(a0 + 1, 50, 'FGH', {'H': f'=H{r_tot_int}'})
    fila(a0 + 2, 51, 'FGH', {'H': None})
    fila(a0 + 4, 53, 'FGH')
    fila(a0 + 5, 54, 'FGH', {'H': f'=C{r_sap}'})
    fila(a0 + 6, 55, 'FGH', {'H': None})
    fila(a0 + 8, 57, 'FGH', {'H': None})
    fila(r_det, 58, 'FGH', {'H': f931['detraccion']})
    fila(r_det + 1, 59, 'FGH', {'H': f931['detraccion']})
    fila(r_det + 2, 60, 'FGH', {'H': None})

    wb.save(output)
