import sys
sys.setrecursionlimit(10_000)  # default 1000 se queda corto para xlrd parseando .xls en Streamlit Cloud

import streamlit as st
import io
import re
import zipfile
import hashlib
import unicodedata
import pandas as pd
import openpyxl
import PyPDF2
from pathlib import Path
from openpyxl.styles import Border, Side, Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import requests

# Los XLS exportados por Mendez/AddiSyc usan BIFF3 ("Markus Wiederstein Excel Format"),
# limitado por xlrd a 16.384 filas. Subimos el tope al maximo de Excel moderno
# para evitar el AssertionError en put_cell_unragged cuando el archivo es grande.
import xlrd.sheet as _xlrd_sheet
_orig_sheet_init = _xlrd_sheet.Sheet.__init__
def _patched_sheet_init(self, *args, **kwargs):
    _orig_sheet_init(self, *args, **kwargs)
    self.utter_max_rows = 1048576
_xlrd_sheet.Sheet.__init__ = _patched_sheet_init

from extractor_movimientos import parsear_archivo, crear_excel, crear_excel_consolidado_simple, generar_sifere_txt, generar_sifere_retenciones_txt, generar_percepciones_arba, generar_arba_desde_excel, generar_retenciones_arba, generar_retenciones_arba_desde_excel, construir_sistema_aux_set, CONCEPTOS_MAP, normalizar_csv_ventas_arca, consolidar_ventas_citi, generar_citi_ventas_lineas, generar_citi_alicuotas_lineas, crear_excel_ventas_citi, parsear_arca_retenciones_xls, transformar_retenciones_a_csv_arca, generar_zip_retenciones_arca, asignar_mes_por_xls_mendez, crear_excel_asiento_anual, cargar_base_apoc, guardar_base_apoc, descargar_base_apoc, parsear_retenciones_arba_txt, transformar_retenciones_arba_a_csv, parsear_linea_retencion_arba
from extractor_movimientos import crear_plantilla_retenciones_arba, crear_plantilla_percepciones_arba
import asiento_sueldos
from base_proveedores import RepoGitHub, GitHubError, cargar_local, guardar_local, normalizar_cuits
from datetime import datetime, timedelta

def arca_credenciales():
    """(cert, key, cuit_representada) desde st.secrets["arca"], o None si no está configurado."""
    try:
        cfg = st.secrets["arca"]
        return str(cfg["cert"]), str(cfg["key"]), str(cfg["cuit_representada"])
    except Exception:
        return None


@st.cache_data(show_spinner=False)
def obtener_razon_social_arca(cuit):
    """Razón social / nombre del CUIT según el padrón de ARCA (ws_sr_constancia_inscripcion).
    Devuelve None si el CUIT no existe en ARCA. Los errores de conexión o autenticación
    se propagan como ArcaError (y así no quedan cacheados)."""
    from arca_padron import consultar_cuit, ArcaError
    cred = arca_credenciales()
    if not cred:
        raise ArcaError("Falta configurar el certificado de ARCA en los Secrets.")
    try:
        datos = consultar_cuit(cuit, *cred)
    except ValueError:
        return None  # CUIT mal formado
    except ArcaError as e:
        if "no existe" in str(e).lower() or "inexistente" in str(e).lower():
            return None
        raise
    return datos.get("nombre") or None


def buscar_razones_sociales_arca(cuits):
    """{cuit: razón social} buscando en el padrón de ARCA, con barra de progreso.
    Los CUITs que no se encuentran quedan fuera del dict. Devuelve (razones, error):
    error es None, o el motivo por el que no se pudo consultar (sin certificado,
    auth/conexión)."""
    cuits = sorted(set(cuits))
    if not cuits:
        return {}, None
    if not arca_credenciales():
        return {}, "falta configurar el certificado de ARCA en los Secrets."
    from arca_padron import ArcaError
    razones = {}
    prog_text = f"Buscando {len(cuits)} razones sociales en ARCA..."
    barra = st.progress(0, text=prog_text)
    try:
        for i, ck in enumerate(cuits):
            try:
                rz = obtener_razon_social_arca(ck)
            except ArcaError as e:
                return razones, str(e)  # auth/conexión: no seguir consultando
            if rz:
                razones[ck] = rz
            barra.progress((i + 1) / len(cuits), text=prog_text)
    finally:
        barra.empty()
    return razones, None


def repo_github_proveedores():
    """RepoGitHub con el token de st.secrets["github"], o None si no está configurado."""
    try:
        cfg = st.secrets["github"]
        return RepoGitHub(str(cfg["token"]), str(cfg["repo"]),
                          str(cfg.get("branch", "main")), str(cfg.get("path", "data/proveedores_cuits.txt")))
    except Exception:
        return None


def diagnostico_secrets_github():
    """Por qué no hay token de GitHub, sin mostrar valores (sólo nombres de secciones/claves)."""
    try:
        claves = list(st.secrets.keys())
    except Exception as e:
        return f"no se pudieron leer los Secrets ({type(e).__name__})."
    if "github" not in claves:
        donde = next((k for k in claves if hasattr(st.secrets[k], "keys") and "token" in st.secrets[k]), None)
        if "token" in claves:
            return ("hay un `token` suelto, fuera de la sección: falta la línea `[github]` arriba de "
                    "`token` y `repo`.")
        if donde:
            return (f"el `token` quedó adentro de la sección `[{donde}]`: agregá la línea `[github]` "
                    "arriba de `token` y `repo`.")
        return f"no hay sección `[github]` (secciones encontradas: {', '.join(claves) or 'ninguna'})."
    cfg = st.secrets["github"]
    faltan = [k for k in ("token", "repo") if k not in cfg]
    if faltan:
        return f"en `[github]` falta: {', '.join(faltan)} (claves encontradas: {', '.join(cfg.keys())})."
    return None


@st.cache_data(ttl=600, show_spinner=False)
def _cuits_en_github():
    return repo_github_proveedores().leer()[0]


def cargar_base_cuits():
    """(set de CUIT ya dados de alta en Addisyc, aviso o None). Con token de GitHub
    se lee el archivo del repo (lo último guardado); si GitHub falla, el del deploy."""
    if repo_github_proveedores():
        try:
            return _cuits_en_github(), None
        except GitHubError as e:
            return cargar_local(), f"No se pudo leer la base en GitHub ({e}); se usa la del último deploy."
    return cargar_local(), None


def agregar_a_base(cuits, motivo):
    """Suma CUIT a la base. Con token: commit directo en GitHub (no se toca el archivo
    del deploy, para no trabar las actualizaciones de Streamlit Cloud). Sin token: sólo
    en el disco, y se pierde al reiniciar. Devuelve (agregados, error, en_github)."""
    cuits = normalizar_cuits(cuits)
    repo = repo_github_proveedores()
    if repo:
        try:
            n, _ = repo.agregar(cuits, motivo)
            _cuits_en_github.clear()
            return n, None, True
        except GitHubError as e:
            return 0, str(e), True
    local = cargar_local()
    nuevos = cuits - local
    if nuevos:
        guardar_local(local | nuevos)
    return len(nuevos), None, False


def _fmt_miles(n):
    return f"{n:,}".replace(',', '.')


RET_ARBA = "ARBA (IIBB Bs.As.)"
COL_ARBA_IIBB = "Percepciones de Ingresos Brutos"
COL_ARBA_NAC = "Otros Imp. Nac. (como IVA/Ganancias)"


def mostrar_alta_proveedores(agentes, base_prov):
    """Avisa qué agentes de retención ({cuit_11: nombre}) no están en la base de
    Addisyc. Devuelve la lista de CUIT nuevos."""
    nuevos = sorted(ck for ck in agentes if ck not in base_prov)
    if nuevos:
        st.info(
            f"**{len(nuevos)} proveedores para dar de alta en Addisyc** antes de importar "
            f"(se suman a la base al generar el .zip):\n\n"
            + "\n".join(f"- {ck[:2]}-{ck[2:10]}-{ck[10]} · {agentes[ck] or 'sin nombre'}" for ck in nuevos)
        )
    else:
        st.success(f"✓ Los {len(agentes)} agentes de retención ya están cargados en Addisyc")
    return nuevos


def render_base_proveedores():
    """Expander de la base de proveedores de Addisyc (común a IVA, Ganancias y ARBA).
    Devuelve el set de CUIT cargados."""
    base_prov, aviso_base = cargar_base_cuits()
    en_github = repo_github_proveedores() is not None

    with st.expander(
        "Base de proveedores de Addisyc · "
        + (f"{_fmt_miles(len(base_prov))} CUITs" if base_prov else "vacía")
        + (" · GitHub" if en_github else " · sin GitHub"),
        expanded=not base_prov or not en_github,
    ):
        st.caption(
            "CUIT de los proveedores ya dados de alta en Addisyc (una sola lista para todas las "
            "empresas, sólo CUIT, sin nombres). Los CUIT nuevos se agregan solos al generar el .zip."
        )
        if aviso_base:
            st.warning(aviso_base)
        if en_github:
            st.success("Se guarda directo en GitHub: no se pierde cuando la app se reinicia.")
        else:
            st.warning("No hay token de GitHub en los Secrets: "
                       + (diagnostico_secrets_github() or "revisá la sección [github].")
                       + " Mientras tanto, los CUIT que se agreguen se pierden cuando la app se reinicia.")
    return base_prov


@st.cache_data(show_spinner=False)
def _leer_pdfs_sueldos(pdf931: bytes, pdf_nomina: bytes):
    f931 = asiento_sueldos.parsear_f931_pdf(pdf931)
    nomina = asiento_sueldos.parsear_nomina_pdf(pdf_nomina)
    # La razón social de la nómina sale limpia; la del F.931 a veces viene cortada
    # por PyPDF2 ("TRANSPOR TES ANAN S.A.").
    if nomina['meta'].get('razon_social'):
        f931['razon_social'] = nomina['meta']['razon_social']
    return f931, nomina


def _fmt_pesos(x):
    return f"{x:,.2f}".replace(',', '_').replace('.', ',').replace('_', '.')


def _parse_fecha_ddmmaaaa(txt):
    txt = (txt or '').strip()
    if not txt:
        return None
    try:
        return datetime.strptime(txt, '%d/%m/%Y')
    except ValueError:
        return False


@st.cache_data(show_spinner=False)
def _leer_libro_sueldos(pdf: bytes):
    return asiento_sueldos.parsear_libro_sueldos_pdf(pdf)


def render_libro_sueldos(ups_libro, f931, nomina, k):
    """Card 02b: resumen(es) del Libro de Sueldos Digital → sueldos, descuentos y neto.
    Devuelve el resumen (asiento_sueldos.resumir_libro) o None si no hay libro."""
    if not ups_libro:
        return None
    st.markdown('<div class="card"><div class="card-label">02b · Libro de Sueldos Digital</div>', unsafe_allow_html=True)
    filas, total_libros = [], 0.0
    for up in ups_libro:
        try:
            lib = _leer_libro_sueldos(up.getvalue())
        except Exception as e:
            st.error(f"{up.name}: {e}")
            continue
        m = lib['meta']
        if (m.get('cuit') and m['cuit'] != f931['cuit']) or (m.get('mes') and (m['mes'], m['anio']) != (f931['mes'], f931['anio'])):
            st.warning(f"{up.name} es de CUIT {m.get('cuit')} · período {m.get('mes', 0):02d}/{m.get('anio')}: "
                       f"no coincide con el F.931.")
        total_libros += lib['total']
        for c in lib['conceptos']:
            tipo, renglon = asiento_sueldos.clasificar_concepto(c['concepto'], c['importe'])
            filas.append({"Liq.": m.get('liquidacion', ''), "Código": c['codigo'], "Concepto": c['concepto'],
                          "Importe": c['importe'], "Tipo": tipo, "Renglón": renglon})
    if not filas:
        st.markdown('</div>', unsafe_allow_html=True)
        return None
    st.caption("Revisá la clasificación de cada concepto. **Haber**: suma al sueldo bruto · **Aporte 931**: "
               "jubilación, PAMI, ANSSAL, obra social · **Otro descuento**: se agrupa por *Renglón* en la planilla "
               "(sindicato, seguro, ret. judicial…) · **Excluir**: no se usa (p. ej. asignaciones familiares).")
    df = st.data_editor(
        pd.DataFrame(filas),
        column_config={
            "Importe": st.column_config.NumberColumn("Importe", format="%.2f"),
            "Tipo": st.column_config.SelectboxColumn("Tipo", options=asiento_sueldos.TIPOS_CONCEPTO, required=True),
        },
        disabled=["Liq.", "Código", "Concepto", "Importe"],
        hide_index=True, use_container_width=True, key=f"sue_libro_{k}_{len(filas)}")
    res = asiento_sueldos.resumir_libro([
        {'concepto': r["Concepto"], 'importe': float(r["Importe"]), 'tipo': r["Tipo"],
         'renglon': str(r["Renglón"] or '').strip() if str(r["Renglón"]) != 'None' else ''}
        for _, r in df.iterrows()])
    aportes_931 = round(f931['aportes_ss'] + f931['aportes_os'], 2)
    ctrl = [("Sueldos (haberes)", _fmt_pesos(res['sueldos']), "", ""),
            ("Aportes 931", _fmt_pesos(res['aportes_931']), _fmt_pesos(aportes_931),
             "✓" if abs(res['aportes_931'] - aportes_931) < 0.02 else "✗"),
            ("Otros descuentos", _fmt_pesos(sum(v for _, v in res['descuentos'])), "", ""),
            ("Neto (sueldos a pagar)", _fmt_pesos(res['neto']), _fmt_pesos(total_libros),
             "✓" if abs(res['neto'] - total_libros) < 0.02 else "✗")]
    st.dataframe(pd.DataFrame(ctrl, columns=["", "Libro", "Control (931 / total del PDF)", "✓"]),
                 hide_index=True, use_container_width=True)
    if abs(res['aportes_931'] - aportes_931) >= 0.02:
        st.warning("Los aportes del libro no coinciden con los del F.931: revisá qué conceptos están como «Aporte 931».")
    st.markdown('</div>', unsafe_allow_html=True)
    res['modelo'] = asiento_sueldos.sugerir_modelo(' '.join(str(c) for c in df["Concepto"]))
    return res


def render_asiento_sueldos(up931, up_nomina, ups_libro=None):
    """Herramienta 1, modo "Asiento de Sueldos (mensual)": F.931 + Nómina de ARCA
    (PDF de Declaración en línea) + opcional resumen del Libro de Sueldos Digital
    → hoja del asiento mensual de sueldos."""
    if up931 is None or up_nomina is None:
        st.info("Subí los dos PDF de ARCA (F.931 y Nómina) para continuar.")
        return
    try:
        f931, nomina = _leer_pdfs_sueldos(up931.getvalue(), up_nomina.getvalue())
    except Exception as e:
        st.error(f"No se pudieron leer los PDF: {e}")
        return

    st.markdown('<div class="card"><div class="card-label">02 · Datos leídos de ARCA</div>', unsafe_allow_html=True)
    st.markdown(f"**{f931['razon_social']}** · CUIT {f931['cuit']} · Período "
                f"**{f931['mes']:02d}/{f931['anio']}** · {f931['empleados']} empleados")
    filas = []
    hay_dif = False
    for desc, v931, vnom in asiento_sueldos.controles(f931, nomina):
        if isinstance(v931, float):
            ok = abs(v931 - vnom) < 0.02
            a, b = _fmt_pesos(v931), _fmt_pesos(vnom)
        else:
            ok = v931 == vnom
            a, b = str(v931), str(vnom)
        hay_dif |= not ok
        filas.append({"Control": desc, "F.931": a, "Nómina": b, "": "✓" if ok else "✗"})
    st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True)
    if hay_dif:
        st.warning("El F.931 y la Nómina no coinciden: revisá que sean de la misma empresa, período y secuencia.")
    st.markdown('</div>', unsafe_allow_html=True)

    k = f"{f931['cuit']}_{f931['anio']}{f931['mes']:02d}"
    libro = render_libro_sueldos(ups_libro, f931, nomina, k)

    st.markdown('<div class="card"><div class="card-label">03 · Datos que no informa ARCA (a mano)</div>', unsafe_allow_html=True)
    st.caption("Salen del libro de sueldos / recibos y del VEP. Lo que dejes en 0 queda en 0 en la planilla."
               + (" El sueldo y los descuentos al empleado se toman del Libro de Sueldos Digital." if libro else ""))
    manual = {}

    def num(label, clave):
        manual[clave] = st.number_input(label, value=0.0, step=0.01, format="%.2f", key=f"sue_{clave}_{k}")

    if libro:
        manual['sueldos'] = libro['sueldos']
    else:
        num("Sueldos (hab c/ret + hab s/ret − hijo − asig. esc.)", 'sueldos')
    modelos = list(asiento_sueldos.MODELOS)
    sugerido = (libro or {}).get('modelo')
    modelo = st.selectbox("Modelo de planilla (renglones de sindicatos según el rubro)", modelos,
                          index=modelos.index(sugerido) if sugerido in modelos else 0,
                          key=f"sue_modelo_{k}_{sugerido}")
    preset = asiento_sueldos.MODELOS[modelo]
    cfg_num = st.column_config.NumberColumn("Importe", format="%.2f", step=0.01)
    cfg_txt = st.column_config.TextColumn("Concepto", required=True)

    def tabla(titulo, conceptos, clave):
        st.markdown(f"**{titulo}**")
        df = st.data_editor(
            pd.DataFrame({"Concepto": conceptos, "Importe": [0.0] * len(conceptos)}),
            column_config={"Concepto": cfg_txt, "Importe": cfg_num},
            num_rows="dynamic", hide_index=True, use_container_width=True,
            key=f"sue_{clave}_{modelo}_{k}")
        return [(str(c).strip(), float(v or 0)) for c, v in zip(df["Concepto"], df["Importe"])
                if str(c).strip() and str(c) != 'None']

    c1, c2 = st.columns(2)
    with c1:
        if libro:
            manual['descuentos'] = libro['descuentos']
            st.markdown("**Otros descuentos al empleado** (del Libro de Sueldos)")
            st.dataframe(pd.DataFrame([(r, _fmt_pesos(v)) for r, v in libro['descuentos']],
                                      columns=["Concepto", "Importe"]), hide_index=True, use_container_width=True)
        else:
            manual['descuentos'] = tabla("Otros descuentos al empleado (sindicato, seguro, embargos…)",
                                         preset['descuentos'], 'descuentos')
    with c2:
        manual['contribuciones'] = tabla("Contribuciones fuera del 931", preset['contribuciones'], 'contrib')
    st.caption("Podés renombrar, agregar o borrar renglones; se respetan en la planilla.")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Intereses por pago tardío (VEP)**")
        for clave, cod, etq in asiento_sueldos.INTERESES:
            num(f"{cod} · {etq}", clave)
    with c2:
        st.markdown("**Pago del VEP: cuentas de banco**")
        total_ing = f931['total_ingresa']
        df_b = st.data_editor(
            pd.DataFrame({"Cuenta": ["Bco Credicoop"], "Importe": [total_ing]}),
            column_config={"Cuenta": st.column_config.TextColumn("Cuenta", required=True), "Importe": cfg_num},
            num_rows="dynamic", hide_index=True, use_container_width=True, key=f"sue_bancos_{k}")
        manual['bancos'] = [(str(c).strip(), float(v or 0)) for c, v in zip(df_b["Cuenta"], df_b["Importe"])
                            if str(c).strip() and str(c) != 'None']
        pagado = round(sum(v for _, v in manual['bancos']), 2)
        st.caption(f"Montos que se ingresan según el 931: **{_fmt_pesos(total_ing)}**. "
                   + (f"Lo que no se pagó ({_fmt_pesos(total_ing - pagado)}) queda en «a SUSS a Pagar»."
                      if abs(total_ing - pagado) >= 0.01 else "Pagado completo."))
        fecha_txt = st.text_input("Fecha de pago (dd/mm/aaaa, opcional)", key=f"sue_fecha_{k}")
    fecha = _parse_fecha_ddmmaaaa(fecha_txt)
    if fecha is False:
        st.error("La fecha de pago no tiene el formato dd/mm/aaaa.")
        fecha = None
    manual['fecha_pago'] = fecha
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="card"><div class="card-label">04 · Generar</div>', unsafe_allow_html=True)
    out = io.BytesIO()
    asiento_sueldos.crear_excel_asiento_sueldos(f931, nomina, manual, out)
    nombre = re.sub(r'[^\w.-]+', '_', f931['razon_social'] or f931['cuit']).strip('_')
    st.download_button(
        "⬇  Descargar Asiento de Sueldos (Excel)",
        data=out.getvalue(),
        file_name=f"Asiento_Sueldos_{nombre}_{f931['anio']}{f931['mes']:02d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.markdown('</div>', unsafe_allow_html=True)


def render_importacion_retenciones_arba(tipo_cbte_pos, columna_importe, base_prov):
    """Herramienta 12, opción ARBA: TXT de retenciones de ARBA (CR) y de retenciones
    SIRTAC (CT) → un .zip Portal IVA por cada tipo, para importar en Mendez/Addisyc."""
    st.markdown('<div class="card"><div class="card-label">02 · TXT de ARBA (retenciones y/o SIRTAC)</div>', unsafe_allow_html=True)
    st.caption(
        "Subí los TXT descargados de ARBA: el de **retenciones** (…CR….txt) y/o el de "
        "**retenciones SIRTAC** (…CT….txt). Se reconocen solos por su formato."
    )
    archivos = st.file_uploader(
        "TXT ARBA",
        type=["txt"],
        accept_multiple_files=True,
        label_visibility="collapsed",
        key="ret_arba_txt",
    )

    # Si cambian los archivos, descartar lo calculado con los anteriores.
    firma = tuple(sorted((f.name, f.size) for f in archivos or []))
    if st.session_state.get('ret_arba_firma') != firma:
        for k in ('ret_arba_registros', 'ret_arba_tabla', 'ret_arba_resultados', 'ret_arba_editor'):
            st.session_state.pop(k, None)
        st.session_state['ret_arba_firma'] = firma
    st.markdown('</div>', unsafe_allow_html=True)

    if not archivos:
        st.markdown("""
        <div style="text-align: center; padding: 2rem 1rem; font-family: 'Space Mono', monospace;
                    font-size: 0.72rem; color: #6b7280; letter-spacing: 0.12em;">
            SUBÍ LOS TXT DE ARBA · RETENCIONES / SIRTAC
        </div>
        """, unsafe_allow_html=True)
        return

    # ── 03 · Razones sociales: ARCA + edición manual ─────────────────────────────
    st.markdown('<div class="card"><div class="card-label">03 · Razones sociales de los agentes</div>', unsafe_allow_html=True)
    st.caption(
        "Los TXT de ARBA no traen la razón social. Se buscan en el padrón de ARCA "
        "(igual que en Consulta de CUIT) y las que falten se completan a mano en la tabla. "
        "Los marcados **⚠ Nuevo** no están en la base de proveedores de Addisyc: "
        "dalos de alta en Addisyc antes de importar."
    )
    if st.button("⬡  Leer TXT y buscar razones sociales", key="ret_arba_buscar"):
        try:
            registros = []
            for f in archivos:
                try:
                    registros += parsear_retenciones_arba_txt(f.getvalue().decode("latin-1", errors="replace"))
                except ValueError as ve:
                    raise ValueError(f"{f.name}: {ve}")

            razones, error_arca = buscar_razones_sociales_arca(r['cuit_limpio'] for r in registros)
            if error_arca:
                st.warning(f"No se pudieron buscar las razones sociales en ARCA: {error_arca} "
                           f"Completalas a mano en la tabla.")

            por_cuit = {}
            for r in registros:
                d = por_cuit.setdefault(r['cuit_limpio'], {'cuit': r['cuit'], 'n': 0, 'total': 0.0, 'tipos': set()})
                d['n'] += 1
                d['total'] += r['monto']
                d['tipos'].add('SIRTAC' if r['sirtac'] else 'ARBA')
            filas = []
            for ck, d in por_cuit.items():
                filas.append({
                    'CUIT': d['cuit'],
                    'En Addisyc': '✓ Cargado' if ck in base_prov else '⚠ Nuevo',
                    'Razón social': razones.get(ck, ''),
                    'Origen': 'ARCA' if ck in razones else '⚠ Completar',
                    'Tipo': ' + '.join(sorted(d['tipos'])),
                    'Retenciones': d['n'],
                    'Total': round(d['total'], 2),
                })
            # Los nuevos primero: son los que hay que dar de alta en Addisyc.
            filas.sort(key=lambda f: (f['En Addisyc'] != '⚠ Nuevo', f['CUIT']))
            st.session_state['ret_arba_tabla'] = pd.DataFrame(filas)
            st.session_state['ret_arba_registros'] = registros
            for k in ('ret_arba_resultados', 'ret_arba_editor'):
                st.session_state.pop(k, None)
        except ValueError as ve:
            st.error(f"Error de validación: {ve}")
        except Exception as e:
            st.error(f"Error al procesar: {e}")
            import traceback
            st.code(traceback.format_exc())

    tabla = st.session_state.get('ret_arba_tabla')
    if tabla is None:
        st.markdown('</div>', unsafe_allow_html=True)
        return
    editada = st.data_editor(
        tabla,
        key="ret_arba_editor",
        hide_index=True,
        use_container_width=True,
        disabled=['CUIT', 'En Addisyc', 'Origen', 'Tipo', 'Retenciones', 'Total'],
        column_config={
            'Razón social': st.column_config.TextColumn('Razón social', help="Editable", max_chars=200),
            'Total': st.column_config.NumberColumn('Total', format="%.2f"),
        },
    )
    razones = {
        re.sub(r'\D', '', str(c)): str(rz or '').strip()
        for c, rz in zip(editada['CUIT'], editada['Razón social'])
    }
    faltan = [c for c, rz in zip(editada['CUIT'], editada['Razón social']) if not str(rz or '').strip()]
    mostrar_alta_proveedores(razones, base_prov)
    if faltan:
        st.warning(f"Faltan {len(faltan)} razones sociales: " + ", ".join(faltan))
    else:
        st.success(f"✓ {len(editada)} CUITs con razón social")
    st.markdown('</div>', unsafe_allow_html=True)

    # Si se editó una razón social después de generar, el .zip quedó viejo.
    res_prev = st.session_state.get('ret_arba_resultados')
    if res_prev and res_prev[0].get('razones') != razones:
        st.session_state.pop('ret_arba_resultados', None)

    # ── 04 · Generar ─────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">04 · Generar .zip Portal IVA</div>', unsafe_allow_html=True)
    if faltan:
        st.caption("Completá todas las razones sociales para generar el .zip.")
    if st.button("⬡  Generar .zip", key="ret_arba_btn", disabled=bool(faltan)):
        try:
            registros = st.session_state['ret_arba_registros']
            grupos = [("Retenciones ARBA", [r for r in registros if not r['sirtac']]),
                      ("Retenciones SIRTAC", [r for r in registros if r['sirtac']])]
            grupos = [(n, regs) for n, regs in grupos if regs]

            # Mendez/Addisyc importa un concepto por archivo: un .zip por tipo. El
            # SIRTAC se fecha un minuto después para que los dos .zip no se llamen igual.
            ahora = datetime.now()
            resultados = []
            for i, (nombre, regs) in enumerate(grupos):
                csv_text, periodo = transformar_retenciones_arba_a_csv(
                    regs, razones, tipo_cbte_pos, columna_importe)
                zip_bytes, zip_name = generar_zip_retenciones_arca(
                    csv_text, periodo, now=ahora + timedelta(minutes=i))
                resultados.append({
                    'nombre': nombre, 'zip_bytes': zip_bytes, 'zip_name': zip_name,
                    'count': len(regs), 'periodo': periodo,
                    'total': round(sum(r['monto'] for r in regs), 2),
                    'razones': dict(razones),
                })
            st.session_state['ret_arba_resultados'] = resultados

            # Los CUIT nuevos se dan por cargados en Addisyc: se suman a la base.
            try:
                n_alta, error_base, en_gh = agregar_a_base(razones.keys(), "retenciones ARBA")
                if error_base:
                    st.warning(f"No se pudieron guardar los CUIT nuevos en GitHub: {error_base}")
                elif n_alta:
                    st.success(f"✓ {n_alta} proveedores nuevos agregados a la base de Addisyc"
                               + (" (guardado en GitHub)" if en_gh else ""))
            except Exception as e:
                st.warning(f"No se pudo actualizar la base de proveedores: {e}")

            st.success("✓ .zip generado correctamente")
            chips = ''.join(
                f'<div class="stat-chip"><div class="stat-val">{r["count"]}</div>'
                f'<div class="stat-lbl">{r["nombre"].upper()}</div></div>'
                f'<div class="stat-chip"><div class="stat-val">$ {r["total"]:,.2f}</div>'
                f'<div class="stat-lbl">TOTAL {r["nombre"].split()[-1].upper()}</div></div>'
                for r in resultados
            )
            st.markdown(
                f'<div class="stats-row">{chips}'
                f'<div class="stat-chip"><div class="stat-val">{tipo_cbte_pos}</div><div class="stat-lbl">TIPO CBTE</div></div>'
                f'</div>',
                unsafe_allow_html=True,
            )
        except ValueError as ve:
            st.error(f"Error de validación: {ve}")
        except Exception as e:
            st.error(f"Error al procesar: {e}")
            import traceback
            st.code(traceback.format_exc())
    st.markdown('</div>', unsafe_allow_html=True)

    resultados = st.session_state.get('ret_arba_resultados')
    if resultados:
        st.markdown('<div class="card"><div class="card-label">05 · Descargar</div>', unsafe_allow_html=True)
        for i, r in enumerate(resultados):
            st.download_button(
                label=f"↓  .zip {r['nombre']} ({r['periodo']}) · {r['count']} registros",
                data=r['zip_bytes'],
                file_name=r['zip_name'],
                mime="application/zip",
                use_container_width=True,
                key=f"dl_ret_arba_{i}",
            )
        st.markdown('</div>', unsafe_allow_html=True)


# --- Page Config ---
st.set_page_config(
    page_title="ADDISYC ETL",
    page_icon="📗",
    layout="centered"
)

# --- Styling ---
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Space+Mono:wght@400;700&family=Syne:wght@400;600;800&display=swap');

:root {
    --bg:        #0d0f14;
    --surface:   #141720;
    --border:    #252935;
    --accent:    #e8c84a;
    --accent2:   #4ae8a0;
    --text:      #e4e8f0;
    --muted:     #6b7280;
    --danger:    #f87171;
    --radius:    10px;
}

*, *::before, *::after { box-sizing: border-box; }

.stApp {
    background-color: var(--bg) !important;
    font-family: 'Syne', sans-serif;
    color: var(--text);
}

.block-container {
    padding-top: 2.5rem !important;
    padding-bottom: 3rem !important;
    max-width: 860px !important;
}

h1, h2, h3, h4, p, span, div, label {
    color: var(--text) !important;
}

/* Header */
.etl-logo {
    font-family: 'Space Mono', monospace;
    font-size: 0.7rem;
    letter-spacing: 0.35em;
    color: var(--accent) !important;
    text-transform: uppercase;
    text-align: center;
    margin-bottom: 0.8rem;
}
.etl-title {
    font-family: 'Syne', sans-serif !important;
    font-weight: 800;
    font-size: 3.4rem !important;
    line-height: 1.4;
    color: var(--text) !important;
    text-align: center;
    margin: 0 0 0.5rem !important;
}
.etl-title span { color: var(--accent) !important; }
.etl-subtitle {
    font-size: 0.85rem;
    color: var(--muted) !important;
    font-family: 'Space Mono', monospace;
    letter-spacing: 0.05em;
    text-align: center;
}
.divider {
    border: none;
    border-top: 1px solid var(--border);
    margin: 1.8rem 0;
}

/* Cards */
.card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1.6rem 1.8rem;
    margin-bottom: 1.2rem;
    position: relative;
    overflow: hidden;
}
.card::before {
    content: '';
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 2px;
    background: linear-gradient(90deg, var(--accent), transparent);
}
.card-label {
    font-family: 'Space Mono', monospace;
    font-size: 0.75rem;
    font-weight: 700;
    letter-spacing: 0.2em;
    color: var(--accent) !important;
    text-transform: uppercase;
    margin-bottom: 1rem;
}

/* File uploader */
[data-testid="stFileUploader"] > div,
[data-testid="stFileUploader"] > div > div,
[data-testid="stFileUploader"] section,
[data-testid="stFileUploader"] section > div,
[data-testid="stFileUploadDropzone"],
[data-testid="stFileDropzoneInstructions"],
.stFileUploader > div,
.stFileUploader section {
    background: #1a1d24 !important;
    background-color: #1a1d24 !important;
    border: 1.5px dashed var(--border) !important;
    border-radius: var(--radius) !important;
    transition: border-color 0.2s ease;
}
[data-testid="stFileUploader"] > div:hover,
[data-testid="stFileUploadDropzone"]:hover,
.stFileUploader > div:hover {
    border-color: var(--accent) !important;
}
.stFileUploader label, [data-testid="stFileUploader"] label {
    color: var(--muted) !important;
}
[data-testid="stFileUploader"] small,
[data-testid="stFileUploader"] span,
[data-testid="stFileDropzoneInstructions"] span,
[data-testid="stFileDropzoneInstructions"] small,
[data-testid="stFileDropzoneInstructions"] div {
    color: var(--muted) !important;
}
.stFileUploader button, [data-testid="stFileUploader"] button {
    background: var(--surface) !important;
    color: var(--accent) !important;
    border: 1px solid var(--border) !important;
    border-radius: 6px !important;
    font-family: 'Space Mono', monospace !important;
    font-size: 0.75rem !important;
}
.stFileUploader button:hover, [data-testid="stFileUploader"] button:hover {
    border-color: var(--accent) !important;
}

/* Traducir textos del file uploader al español */
/* Ocultar todo el texto original dentro del dropzone instructions */
[data-testid="stFileUploaderDropzoneInstructions"] span,
[data-testid="stFileUploaderDropzoneInstructions"] small,
[data-testid="stFileUploaderDropzoneInstructions"] div,
[data-testid="stFileDropzoneInstructions"] span,
[data-testid="stFileDropzoneInstructions"] small,
[data-testid="stFileDropzoneInstructions"] div {
    font-size: 0 !important;
    line-height: 0 !important;
    color: transparent !important;
}
/* Restaurar el ícono SVG */
[data-testid="stFileUploaderDropzoneInstructions"] svg,
[data-testid="stFileDropzoneInstructions"] svg {
    font-size: initial !important;
    line-height: initial !important;
    color: var(--muted) !important;
    fill: var(--muted) !important;
}
/* Inyectar texto en español en el contenedor principal */
[data-testid="stFileUploaderDropzoneInstructions"]::after,
[data-testid="stFileDropzoneInstructions"]::after {
    content: "Arrastrá y soltá el archivo acá\A Límite de 200MB por archivo";
    white-space: pre;
    font-family: 'Syne', sans-serif;
    font-size: 0.9rem;
    line-height: 1.4;
    color: var(--muted) !important;
    margin-left: 0.8rem;
    display: inline-block;
    vertical-align: middle;
}
/* Botón "Browse files" → "Buscar archivo" (SOLO el del dropzone, NO el de eliminar archivo) */
[data-testid="stFileUploaderDropzone"] button {
    font-size: 0 !important;
    color: transparent !important;
    position: relative;
    min-width: 140px !important;
    width: auto !important;
    padding-left: 1rem !important;
    padding-right: 1rem !important;
    white-space: nowrap !important;
}
[data-testid="stFileUploaderDropzone"] button * {
    font-size: 0 !important;
    color: transparent !important;
}
[data-testid="stFileUploaderDropzone"] button::after {
    content: "Buscar archivo";
    font-size: 0.75rem !important;
    color: var(--accent) !important;
    font-family: 'Space Mono', monospace !important;
    letter-spacing: 0.04em;
    position: absolute;
    inset: 0;
    display: flex;
    align-items: center;
    justify-content: center;
}

/* Checkbox */
.stCheckbox label span { color: var(--text) !important; }
[data-testid="stCheckbox"] > label > div {
    border-color: var(--border) !important;
}

/* Main action button */
.stButton > button {
    width: 100% !important;
    background: var(--accent) !important;
    color: #0a0c10 !important;
    border: none !important;
    border-radius: var(--radius) !important;
    font-family: 'Syne', sans-serif !important;
    font-weight: 800 !important;
    font-size: 1rem !important;
    letter-spacing: 0.08em;
    height: 3.2em !important;
    margin-top: 0.5rem;
    transition: all 0.18s ease !important;
    box-shadow: 0 0 20px rgba(232,200,74,0.15);
    text-shadow: none !important;
    -webkit-text-fill-color: #0a0c10 !important;
}
.stButton > button:hover {
    background: #f5d84e !important;
    box-shadow: 0 0 30px rgba(232,200,74,0.3) !important;
    transform: translateY(-1px);
}
.stButton > button:active { transform: translateY(0); }

/* Download button */
[data-testid="stDownloadButton"] > button {
    background: transparent !important;
    color: var(--accent2) !important;
    border: 1.5px solid var(--accent2) !important;
    border-radius: var(--radius) !important;
    font-family: 'Space Mono', monospace !important;
    font-size: 0.8rem !important;
    letter-spacing: 0.06em;
    width: 100% !important;
    height: 3em !important;
    margin-top: 0.8rem;
    transition: all 0.18s ease !important;
}
[data-testid="stDownloadButton"] > button:hover {
    background: rgba(74,232,160,0.08) !important;
    box-shadow: 0 0 20px rgba(74,232,160,0.2) !important;
}

/* Alerts */
[data-testid="stAlert"] {
    border-radius: var(--radius) !important;
}
.stSuccess > div {
    background: rgba(74,232,160,0.07) !important;
    border: 1px solid rgba(74,232,160,0.25) !important;
}
.stSuccess p, .stSuccess span, .stSuccess strong { color: var(--accent2) !important; }

.stError > div {
    background: rgba(248,113,113,0.07) !important;
    border: 1px solid rgba(248,113,113,0.3) !important;
}
.stError p, .stError span { color: var(--danger) !important; }

.stWarning > div {
    background: rgba(232,200,74,0.07) !important;
    border: 1px solid rgba(232,200,74,0.25) !important;
}
.stWarning p, .stWarning span { color: var(--accent) !important; }

.stInfo > div {
    background: rgba(99,122,255,0.07) !important;
    border: 1px solid rgba(99,122,255,0.3) !important;
}
.stInfo p, .stInfo span, .stInfo strong { color: #a5b4fc !important; }

/* Spinner */
.stSpinner > div { border-top-color: var(--accent) !important; }

/* Stats row */
.stats-row {
    display: flex;
    gap: 0.8rem;
    margin-top: 1rem;
}
.stat-chip {
    flex: 1;
    background: #0a0c10;
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 0.7rem 0.5rem;
    text-align: center;
}
.stat-chip .stat-val {
    font-family: 'Space Mono', monospace;
    font-size: 1.3rem;
    font-weight: 700;
    color: var(--accent) !important;
    display: block;
}
.stat-chip .stat-lbl {
    font-size: 0.65rem;
    letter-spacing: 0.1em;
    color: var(--muted) !important;
    text-transform: uppercase;
    display: block;
    margin-top: 0.2rem;
}

/* Scrollbar */
::-webkit-scrollbar { width: 5px; }
::-webkit-scrollbar-track { background: var(--bg); }
::-webkit-scrollbar-thumb { background: var(--border); border-radius: 99px; }

/* Navbar / Header bar */
header[data-testid="stHeader"],
.stAppHeader,
header.stAppHeader {
    background: #1a1d24 !important;
    background-color: #1a1d24 !important;
    border-bottom: 1px solid var(--border) !important;
}
header[data-testid="stHeader"] *,
.stAppHeader * {
    color: var(--accent) !important;
}

/* Selectbox */
[data-testid="stSelectbox"] > div > div,
.stSelectbox > div > div {
    background: #1a1d24 !important;
    background-color: #1a1d24 !important;
    border: 1.5px solid var(--border) !important;
    border-radius: var(--radius) !important;
    color: var(--accent) !important;
}
[data-testid="stSelectbox"] > div > div:hover,
.stSelectbox > div > div:hover {
    border-color: var(--accent) !important;
}
[data-testid="stSelectbox"] span,
[data-testid="stSelectbox"] div[data-baseweb="select"] span,
.stSelectbox span {
    color: var(--accent) !important;
}
[data-testid="stSelectbox"] svg {
    fill: var(--accent) !important;
}
[data-testid="stSelectbox"] label {
    color: var(--muted) !important;
}
/* Selectbox dropdown menu */
[data-baseweb="popover"],
[data-baseweb="popover"] > div,
[data-baseweb="menu"],
ul[role="listbox"],
div[data-baseweb="popover"] div,
div[data-baseweb="popover"] ul {
    background: #1a1d24 !important;
    background-color: #1a1d24 !important;
    border-color: var(--border) !important;
}
[data-baseweb="popover"] {
    border: 1px solid var(--border) !important;
    border-radius: var(--radius) !important;
}
ul[role="listbox"] li,
[data-baseweb="menu"] li,
[data-baseweb="popover"] li,
li[role="option"] {
    background: #1a1d24 !important;
    background-color: #1a1d24 !important;
    color: var(--text) !important;
}
ul[role="listbox"] li:hover,
[data-baseweb="menu"] li:hover,
[data-baseweb="popover"] li:hover,
li[role="option"]:hover,
ul[role="listbox"] li[aria-selected="true"],
[data-baseweb="menu"] li[aria-selected="true"],
li[role="option"][aria-selected="true"] {
    background: var(--surface) !important;
    background-color: var(--surface) !important;
    color: var(--accent) !important;
}

/* Radio buttons */
[data-testid="stRadio"] > div > div > label > div {
    background: #1a1d24 !important;
}

/* Footer */
.etl-footer {
    text-align: center;
    padding-top: 2rem;
    font-family: 'Space Mono', monospace;
    font-size: 0.62rem;
    color: var(--muted) !important;
    letter-spacing: 0.15em;
}
</style>
""", unsafe_allow_html=True)


# ─── Header ────────────────────────────────────────────────────────────────────
st.markdown("""
<!-- Dani ♥ -->
<div>
    <h1 class="etl-title">Transformación<span> Datos Mendez</span></h1>
    <p class="etl-subtitle">TXT  →  XLSX</p>
    <span aria-hidden="true" style="position:absolute;left:-9999px;top:auto;width:1px;height:1px;overflow:hidden;">Dani ♥</span>
</div>
<hr class="divider">
""", unsafe_allow_html=True)


# ─── Selector de herramienta ────────────────────────────────────────────────────────────
TOOL_MOVIMIENTOS = "Listado por fecha TXT Mendez a Excel limpio"
TOOL_PORTAL_IVA = "Archivo .zip PORTAL IVA"
TOOL_SIFERE = "Archivos SIFERE (.txt)"
TOOL_LIQUIDACIONES = "Liquidaciones Tarjeta FISERV (.pdf)"
TOOL_ARBA = "Agentes de Recaudacion ARBA"
TOOL_CRUCE_CONCEPTO = "Excel Mendez + TXT Mendez"
TOOL_CM05 = "Papeles de Trabajo CM05"
TOOL_CRUCE_DEDUCCIONES = "Cruce de Deducciones"
TOOL_IMPORTACION = "Importacion Compras (TXT + ZIP ARCA -> ZIPs por Concepto)"
TOOL_VENTAS_CITI = "Armado .zip Importacion Ventas / CITI (ZIP ARCA -> VENTAS.txt + ALICUOTAS.txt)"
TOOL_RETENCIONES = "Importacion Retenciones IVA / Ganancias / ARBA (XLS ARCA o TXT ARBA -> .zip Portal IVA)"
TOOL_CONSULTA_CUIT = "Consulta de CUIT (Padrón ARCA)"

# En orden alfabético (sin distinguir mayúsculas ni acentos).
HERRAMIENTAS = sorted(
    [TOOL_MOVIMIENTOS, TOOL_PORTAL_IVA, TOOL_SIFERE, TOOL_ARBA, TOOL_LIQUIDACIONES, TOOL_CRUCE_CONCEPTO,
     TOOL_CM05, TOOL_CRUCE_DEDUCCIONES, TOOL_IMPORTACION, TOOL_VENTAS_CITI, TOOL_RETENCIONES, TOOL_CONSULTA_CUIT],
    key=lambda h: unicodedata.normalize('NFKD', h).encode('ascii', 'ignore').decode().casefold(),
)
herramienta = st.selectbox(
    "Seleccioná la herramienta:",
    options=HERRAMIENTAS,
    index=HERRAMIENTAS.index(TOOL_MOVIMIENTOS),
)

if herramienta in (TOOL_MOVIMIENTOS, TOOL_PORTAL_IVA):
    with st.expander("📋 Códigos de comprobantes ARCA"):
        st.markdown("""
| Código | Tipo | Código | Tipo | Código | Tipo |
|--------|------|--------|------|--------|------|
| 1 | FC A | 2 | ND A | 3 | NC A |
| 6 | FC B | 7 | ND B | 8 | NC B |
| 11 | FC C | 12 | ND C | 13 | NC C |
| 51 | FC M | 52 | ND M | 53 | NC M |
| 19 | FC | 20 | ND | 21 | NC |
| 22 | FC | 37 | ND | 38 | NC |
| 195 | FC T | 196 | ND T | 197 | NC T |
| 201 | FC A | 202 | ND A | 203 | NC A |
| 206 | FC B | 207 | ND B | 208 | NC B |
| 211 | FC C | 212 | ND C | 213 | NC C |
| 81 | TF A | 45 | ND A | 48 | NC A |
| 82 | TF B | 46 | ND B | 43 | NC B |
| 111 | TF C | 47 | ND C | 44 | NC C |
| 118 | TF M | 90 | NC | 83 | TK |
| 109 | TK C | 110 | TK | 112 | TK A |
| 113 | TK B | 114 | TK C | 115 | TK A |
| 116 | TK B | 117 | TK C | 119 | TK M |
| 120 | TK M | 4 | RC A → FC A | 9 | RC B → FC B |
| 15 | RC C → FC C | | | | |

**FC** = Factura · **NC** = Nota de Crédito · **ND** = Nota de Débito · **TF** = Tique Factura · **TK** = Tique · **RC** = Recibo (se trata como FC)
        """)

# ─── Parser de Liquidaciones CABAL (PDF "LIQUIDACION PARA PAGO A COMERCIOS") ──────
# Bloques "FECHA DE PAGO : dd/mm/aaaa  LIQUIDACION NRO. : n" con subgrupos de ventas
# (CABAL DEBITO / TARJETA DE CREDITO) y un cierre "TOT. FEC. PAGO:" con los descuentos
# totales de la liquidación. Devuelve una fila por liquidación con los mismos nombres
# de columna que entiende el Resumen Impositivo del formato Fiserv.
_CABAL_RE_BLOQUE = re.compile(r"FECHA DE PAGO\s*:\s*(\d{2}/\d{2}/\d{4})\s+LIQUIDACION NRO\.\s*:\s*(\d+)")
_CABAL_RE_VENTAS = re.compile(r"^\s*(?:TOT\. FEC\. PAGO:\s*\S+\s+)?(.*?)\s*TOTAL DE VENTAS\. CANTIDAD\.*\s+\d+\s+([\d.]+,\d{2})")
_CABAL_RE_CONCEPTO = re.compile(r"^\s*([A-Z][A-Z0-9 ./+]*?[A-Z.])\s{2,}.*?(\d{1,3}(?:\.\d{3})*,\d{2})(-)?\s*$")


def _cabal_num(s):
    return float(s.replace(".", "").replace(",", "."))


def parsear_pdf_cabal(texto):
    """Parsea un PDF de liquidación CABAL. Devuelve (movimientos, banco)."""
    texto = texto.replace("−", "-")
    lineas = texto.splitlines()

    banco = "CABAL"
    for l in lineas:
        m = re.match(r"^\s+(\S.*?)\s{2,}\d{10,}\s+\d{11}", l)
        if m:
            banco = m.group(1).strip()
            break

    movimientos = []
    mov = None
    en_totales = False
    fechas_pres = []

    def _cerrar():
        if mov is not None:
            if fechas_pres:
                mov["Fecha Pres."] = min(fechas_pres, key=lambda f: (f[6:], f[3:5], f[:2]))
            else:
                mov["Fecha Pres."] = mov["Fecha Pago"]
            movimientos.append(mov)

    for l in lineas:
        mb = _CABAL_RE_BLOQUE.search(l)
        if mb:
            _cerrar()
            mov = {"Fecha Pago": mb.group(1), "Liquidacion": int(mb.group(2))}
            fechas_pres = []
            en_totales = False
            continue
        if mov is None:
            continue
        if l.strip().startswith("-----"):
            en_totales = False
            continue
        if "*TOTAL RESUMEN*" in l:
            mf = re.match(r"\s*(\d{2}/\d{2}/\d{4})", l)
            if mf:
                fechas_pres.append(mf.group(1))
            continue
        if "TOT. FEC. PAGO:" in l:
            en_totales = True
            continue  # el total de ventas ya se tomó por tipo
        mv = _CABAL_RE_VENTAS.match(l)
        if mv and not en_totales:
            tipo = mv.group(1).strip().upper()
            if "CREDITO" in tipo:
                col = "VENTAS CABAL CREDITO"
            elif "DEBITO" in tipo:
                col = "VENTAS CABAL DEBITO"
            else:
                col = f"VENTAS {tipo}" if tipo else "VENTAS"
            mov[col] = round(mov.get(col, 0) + _cabal_num(mv.group(2)), 2)
            continue
        if en_totales:
            mc = _CABAL_RE_CONCEPTO.match(l)
            if not mc:
                continue
            concepto = re.sub(r"\s*\.{2,}\s*$", "", mc.group(1)).strip()
            if concepto.startswith("TOTAL DE VENTAS") or concepto.startswith("NETO A LIQUIDAR"):
                continue
            # Mismo criterio que Fiserv: descuento ("−" final en el PDF) = positivo,
            # concepto a favor del comercio = negativo. El neto final siempre positivo.
            if concepto.startswith("IMPORTE NETO"):
                valor = _cabal_num(mc.group(2))
            else:
                valor = _cabal_num(mc.group(2)) * (1 if mc.group(3) else -1)
            if round(valor, 2) == 0:
                continue
            mov[concepto] = round(mov.get(concepto, 0) + valor, 2)
    _cerrar()
    return movimientos, banco


# ─── Parser de Liquidaciones VISA Santander (PDF) ──────────────────────────────────
# Estructura del PDF: bloques "FECHA DE PAGO DD/MM" con uno o más Liq. N°/Lote N°,
# detalle de ventas y descuentos por línea (Arancel, Serv.Costos Financieros, Servicio
# PAYWAY, Deduc.Impositivas) más una línea "Total del día" con monto presentado, total
# descuentos y neto percibido. Al final del PDF: "DESGLOSE DE DESCUENTOS" con montos
# consolidados (arancel por tipo, plan cuotas por modalidad, base imponible IVA,
# deducciones impositivas, percep./retenc. AFIP-DGI).
RE_SANT_BLOQUE_FECHA = re.compile(
    r'FECHA DE PAGO\s+(\d{2}/\d{2})(.*?)(?=FECHA DE PAGO\s+\d{2}/\d{2}|SE ACREDITO EN|DESGLOSE DE DESCUENTOS|Fin de la informaci|\Z)',
    re.DOTALL,
)
RE_SANT_FECHA_PRES = re.compile(r'Fecha de presentaci[oó]n\s+(\d{2}/\d{2})')
RE_SANT_LIQ_LOTE = re.compile(r'Liq\.\s*N[°º]\s*(\d+)\s*-\s*Lote\s*N[°º]\s*(\d+)')
RE_SANT_VENTA = re.compile(r'(\d+\s+Vent[as]+\s+[^\n$]+?)\$\s*([\d.]+,\d{2})')
RE_SANT_TOTAL_DIA = re.compile(
    r'Total del d[ií]a\s*\$?\s*([\d.]+,\d{2})\s*\$?\s*([\d.]+,\d{2})\s*\$?\s*([\d.]+,\d{2})',
    re.DOTALL,
)
RE_SANT_DESC_LINE = re.compile(
    r'(Arancel|Serv\.Costos Financieros|Servicio PAYWAY|Serv\.Cobro Anticipado|Deduc\.Impositivas)\s*\$\s*([\d.]+,\d{2})',
    re.IGNORECASE,
)
RE_SANT_LINEA_MONTO = re.compile(r'^(.*?)\$\s*(-?[\d.]+,\d{2})\s*$')
RE_SANT_TASA_LINE = re.compile(r'Tasa\s+([\d,]+\s*%)')
RE_SANT_FECHA_EMI = re.compile(r'FECHA DE EMISION:\s*\d{2}/\d{2}/(\d{4})')

_SANT_SECTION_HEADERS = {
    "arancel": re.compile(r'^\s*Arancel\s*$', re.IGNORECASE),
    "scf": re.compile(r'^\s*Servicio Costos Financieros\s*$', re.IGNORECASE),
    "payway": re.compile(r'^\s*Servicio\s+PAYWAY\b', re.IGNORECASE),
    "base_iva": re.compile(r'^\s*Base Imponible IVA\b', re.IGNORECASE),
    "deduc": re.compile(r'^\s*Deducciones Impositivas\s*$', re.IGNORECASE),
    "afip": re.compile(r'^\s*Percep\.\/?\s*Retenc\.\s*AFIP', re.IGNORECASE),
    "ecommerce": re.compile(r'^\s*Serv\.\s*Ecommerce\s*$', re.IGNORECASE),
}


def _sant_parse_monto(s: str) -> float:
    return float(s.strip().replace(".", "").replace(",", "."))


def _sant_parsear_desglose(texto: str) -> dict:
    """Parsea la sección DESGLOSE DE DESCUENTOS (o Serv.Ecommerce en PDFs vacíos)
    con un state machine que tolera labels multi-línea y headers mezclados."""
    res = {
        "arancel": [],
        "serv_costos_financieros": [],
        "servicio_payway": [],
        "base_imp_iva": None,
        "deducciones_impositivas": [],
        "afip_dgi": None,
    }
    m = re.search(
        r'DESGLOSE DE DESCUENTOS(.*?)(?:Fin de la informaci|Constancia Mensual|SR\. COMERCIANTE|\Z)',
        texto, re.DOTALL,
    )
    cuerpo = m.group(1) if m else ""

    if not cuerpo:
        m_eco = re.search(
            r'(Serv\.\s*Ecommerce.*?)(?:SR\. COMERCIANTE|Fin de la informaci|\Z)',
            texto, re.DOTALL,
        )
        cuerpo = m_eco.group(1) if m_eco else ""
        if cuerpo:
            etiqueta_buffer = []
            for raw in cuerpo.split("\n"):
                line = raw.strip()
                if not line or _SANT_SECTION_HEADERS["ecommerce"].match(line):
                    continue
                m_l = RE_SANT_LINEA_MONTO.match(line)
                if m_l:
                    label = " ".join([*etiqueta_buffer, m_l.group(1).strip()]).strip() or "Cargo por Servicio"
                    res["servicio_payway"].append((label, _sant_parse_monto(m_l.group(2))))
                    etiqueta_buffer = []
                else:
                    etiqueta_buffer.append(line)
        return res

    state = None
    sub_label = ""
    etiqueta_buffer = []
    base_iva_tasa = None

    for raw in cuerpo.split("\n"):
        line = raw.strip()
        if not line:
            continue

        cambio = None
        for sec, rx in _SANT_SECTION_HEADERS.items():
            if rx.match(line):
                cambio = sec
                break
        if cambio:
            state = cambio
            sub_label = ""
            etiqueta_buffer = []
            if cambio == "afip":
                m_l = RE_SANT_LINEA_MONTO.match(line)
                if m_l:
                    res["afip_dgi"] = (
                        "Percep./Retenc. AFIP-DGI (RG 796)",
                        _sant_parse_monto(m_l.group(2)),
                    )
            continue

        # SCF subcategoría: PyPDF2 a veces colapsa subcategoría + primera entrada
        # ("-Plan Cuotas       10 Ventas en  3 cuotas $ 534.808,00") en una sola línea.
        if state == "scf" and line.startswith("-"):
            m_l = RE_SANT_LINEA_MONTO.match(line)
            if m_l:
                rest = m_l.group(1).lstrip("- ").strip()
                sm = re.match(r'(.+?)\s{2,}(\d+\s+Vent[as]+.*)', rest) \
                    or re.match(r'(.+?)\s+(\d+\s+Vent[as]+.*)', rest)
                if sm:
                    sub_label = sm.group(1).strip()
                    full = f"{sub_label} - {sm.group(2).strip()}"
                else:
                    sub_label = rest
                    full = rest
                res["serv_costos_financieros"].append((full, _sant_parse_monto(m_l.group(2))))
                etiqueta_buffer = []
            else:
                sub_label = line.lstrip("- ").strip()
                etiqueta_buffer = []
            continue

        if state == "base_iva":
            t = RE_SANT_TASA_LINE.search(line)
            if t:
                base_iva_tasa = t.group(1).strip()
                m_l = RE_SANT_LINEA_MONTO.match(line)
                if m_l:
                    res["base_imp_iva"] = (
                        f"Tasa {base_iva_tasa} (Monto Gravado)",
                        _sant_parse_monto(m_l.group(2)),
                    )
                continue
            m_l = RE_SANT_LINEA_MONTO.match(line)
            if m_l and base_iva_tasa:
                res["base_imp_iva"] = (
                    f"Tasa {base_iva_tasa} (Monto Gravado)",
                    _sant_parse_monto(m_l.group(2)),
                )
                continue

        m_l = RE_SANT_LINEA_MONTO.match(line)
        if m_l:
            label = " ".join([*etiqueta_buffer, m_l.group(1).strip()]).strip()
            monto = _sant_parse_monto(m_l.group(2))
            if state == "arancel":
                lbl = re.sub(r'^Arancel\s+', '', label).strip() or label
                res["arancel"].append((lbl, monto))
            elif state == "scf":
                lbl = f"{sub_label} - {label}" if sub_label else label
                res["serv_costos_financieros"].append((lbl, monto))
            elif state == "payway":
                res["servicio_payway"].append((label or "Cargo por Servicio", monto))
            elif state == "deduc":
                res["deducciones_impositivas"].append((label, monto))
            elif state == "afip":
                res["afip_dgi"] = ("Percep./Retenc. AFIP-DGI (RG 796)", monto)
            etiqueta_buffer = []
        else:
            etiqueta_buffer.append(line)

    return res


def _sant_extract_rate(label: str) -> tuple:
    """Extrae la tasa numérica de un label como 'IVA  21,00 %' → (0.21, '21,00')."""
    m = re.search(r'(\d+(?:,\d+)?)\s*%', label)
    if not m:
        return (0.0, "")
    rate_str = m.group(1)
    return (float(rate_str.replace(",", ".")) / 100, rate_str)


def _sant_parsear_constancia(texto: str) -> list:
    """Parsea la Constancia RG 796 - Percepción IVA (Reg.493) al final del PDF.
    Devuelve lista de dicts {fecha_pago, liq, importe}; vacío si no hay constancia."""
    m = re.search(
        r'Constancia Mensual.*?(?=Fin de la informaci|\Z)',
        texto, re.DOTALL,
    )
    if not m:
        return []
    body = m.group(0)
    items = []
    for fecha, liq, imp in re.findall(
        r'(\d{2}/\d{2}/\d{4})\s+(\d+)\s+\$\s*([\d.]+,\d{2})',
        body,
    ):
        items.append({
            "fecha_pago": fecha,
            "liq": liq,
            "importe": _sant_parse_monto(imp),
        })
    return items


def parsear_pdf_santander(texto: str) -> dict:
    """Parsea un PDF de liquidación VISA Santander. Devuelve dict con `liquidaciones`
    (una fila por FECHA DE PAGO con IVA/Perc.IB/SIRTAC calculados con las alícuotas
    del desglose), `desglose` (totales del periodo) y `meta` (razón social, periodo,
    nro de resumen, etiquetas de tasas)."""
    desglose = _sant_parsear_desglose(texto)

    # Alícuotas: leer del desglose; si no aparecen, usar defaults razonables.
    tasa_iva, lbl_iva = 0.21, "21,00"
    tasa_perc_ib, lbl_perc_ib = 0.04, "4,00"
    tasa_sirtac, lbl_sirtac = 0.015, "1,50"
    for label, _ in desglose.get("deducciones_impositivas", []):
        rate, rate_str = _sant_extract_rate(label)
        if rate <= 0:
            continue
        up = label.upper()
        if "SIRTAC" in up:
            tasa_sirtac, lbl_sirtac = rate, rate_str
        elif "BUENOS AIRES" in up or "PERC. IB" in up or "PERC IB" in up:
            tasa_perc_ib, lbl_perc_ib = rate, rate_str
        elif "IVA" in up and "PERC" not in up:
            tasa_iva, lbl_iva = rate, rate_str

    # Año del periodo: priorizar la FECHA DE EMISION (encabezado), no la primera línea
    fecha_emi_match = re.search(
        r'FECHA DE EMISION:\s*\n.*?(\d{2})/(\d{2})/(\d{4})',
        texto, re.DOTALL,
    )
    año = fecha_emi_match.group(3) if fecha_emi_match else "2025"

    # Constancia RG 796 → AFIP-DGI por fecha de pago.  La Constancia lista cada
    # percepción IVA (RG 2408 Reg.493) con su Liq. N° y fecha. Sumamos por fecha
    # para asignar a cada bloque "FECHA DE PAGO" del cuerpo.
    constancia = _sant_parsear_constancia(texto)
    afip_por_fecha = {}
    for it in constancia:
        afip_por_fecha[it["fecha_pago"]] = afip_por_fecha.get(it["fecha_pago"], 0.0) + it["importe"]

    liquidaciones = []
    for m in RE_SANT_BLOQUE_FECHA.finditer(texto):
        fecha_pago_dm = m.group(1)
        cuerpo = m.group(2)

        fecha_pres_match = RE_SANT_FECHA_PRES.search(cuerpo)
        fecha_pres_dm = fecha_pres_match.group(1) if fecha_pres_match else ""

        liqs = RE_SANT_LIQ_LOTE.findall(cuerpo)
        ventas = RE_SANT_VENTA.findall(cuerpo)

        total_match = RE_SANT_TOTAL_DIA.search(cuerpo)
        if total_match:
            monto_pres = _sant_parse_monto(total_match.group(1))
            neto = _sant_parse_monto(total_match.group(3))
        else:
            monto_pres = sum(_sant_parse_monto(v[1]) for v in ventas)
            neto = 0.0

        arancel = scf = payway = deduc_imp = 0.0
        for label, monto_s in RE_SANT_DESC_LINE.findall(cuerpo):
            monto = _sant_parse_monto(monto_s)
            lbl_l = label.lower()
            if "arancel" in lbl_l:
                arancel += monto
            elif "deduc" in lbl_l:
                deduc_imp += monto
            elif "payway" in lbl_l:
                payway += monto
            else:
                scf += monto  # Costos Financieros + Cobro Anticipado

        # Impuestos por liquidación. IVA y SIRTAC se calculan con fórmula (sus
        # bases son inequívocas). Perc.IB se calcula por **residuo** sobre la línea
        # Deduc.Impositivas del PDF para que el resultado refleje exactamente lo
        # que el banco descontó (correctamente 0 en días puro Tj.Débito, etc.). Si
        # no hay Constancia (no podemos extraer AFIP), fallback a fórmula directa.
        fecha_pago_full = f"{fecha_pago_dm}/{año}"
        base_aplicable = arancel + scf + payway
        iva = round(base_aplicable * tasa_iva, 2)
        sirtac = round(monto_pres * tasa_sirtac, 2)
        afip_dgi = afip_por_fecha.get(fecha_pago_full, 0.0)
        if afip_por_fecha:
            perc_ib = round(deduc_imp - iva - sirtac - afip_dgi, 2)
            if perc_ib < 0:
                perc_ib = 0.0  # safety: redondeos / ediciones del banco
        else:
            perc_ib = round(base_aplicable * tasa_perc_ib, 2)

        if liqs:
            por_liq = {}
            for liq, lote in liqs:
                por_liq.setdefault(liq, []).append(lote)
            liq_str = ", ".join(f"{liq}/L{'+'.join(lotes)}" for liq, lotes in por_liq.items())
        else:
            liq_str = ""

        detalle = " + ".join(re.sub(r'\s+', ' ', v[0]).strip() for v in ventas) if ventas else ""

        liquidaciones.append({
            "Fecha Pago": fecha_pago_full,
            "Fecha Pres.": f"{fecha_pres_dm}/{año}" if fecha_pres_dm else "",
            "Liquidaciones": liq_str,
            "Detalle": detalle,
            "Monto Presentado": monto_pres,
            "Arancel": arancel,
            "Serv. Costos Financieros": scf,
            "Servicio PAYWAY": payway,
            "IVA": iva,
            "Perc.IB": perc_ib,
            "SIRTAC": sirtac,
            "AFIP-DGI": afip_dgi,
            "Neto Percibido": neto,
        })

    # ─── Metadata desde el encabezado ───────────────────────────────────────
    fecha_emision = ""
    periodo = ""
    nro_resumen = ""
    if fecha_emi_match:
        dd, mm, yyyy = fecha_emi_match.group(1), fecha_emi_match.group(2), fecha_emi_match.group(3)
        fecha_emision = f"{dd}/{mm}/{yyyy}"
        periodo = f"{mm}/{yyyy}"
        # Nro de resumen: primer número largo (≥8 dígitos) después de la fecha de emisión
        m_nro = re.search(
            r'\n\s*(\d{8,})',
            texto[fecha_emi_match.end():fecha_emi_match.end() + 200],
        )
        if m_nro:
            nro_resumen = m_nro.group(1)

    # Razón Social: sigue al label "Razón Social" en línea separada y precede a "Establecimiento"
    razon_match = re.search(
        r'Raz[óo]n Social\s*\n\s*([^\n]+?)\s*\n\s*Establecimiento',
        texto,
    )
    razon_social = razon_match.group(1).strip() if razon_match else ""

    meta = {
        "nro_resumen": nro_resumen,
        "razon_social": razon_social,
        "periodo": periodo,
        "fecha_emision": fecha_emision,
        "tasa_iva_label": lbl_iva,
        "tasa_perc_ib_label": lbl_perc_ib,
        "tasa_sirtac_label": lbl_sirtac,
    }

    return {"liquidaciones": liquidaciones, "desglose": desglose, "meta": meta}


if herramienta == TOOL_MOVIMIENTOS:
        # ─── Card 01: Archivo ──────────────────────────────────────────────────────────
        # Se llena después del radio: en "Asiento de Sueldos" se suben los PDF de ARCA.
        card_archivo = st.container()


        # ─── Card 02: Opciones ─────────────────────────────────────────────────────────
        st.markdown('<div class="card"><div class="card-label">02 · Opciones de exportación</div>', unsafe_allow_html=True)
        OPT_SOLO = "Solo Movimientos"
        OPT_RESUMENES = "Incluir hojas de resumen"
        OPT_ARCA = "Cruce de comprobantes con ARCA"
        OPT_ARCA_ANUAL = "Cruce de comprobantes con ARCA (Anual)"
        OPT_ASIENTO = "Asiento Contable"
        OPT_ASIENTO_ANUAL = "Asiento Contable Anualizado (1 hoja x mes)"
        OPT_SUELDOS = "Asiento de Sueldos (mensual)"

        modo_export = st.radio(
            "Seleccioná el modo de exportación:",
            options=[OPT_SOLO, OPT_RESUMENES, OPT_ARCA, OPT_ARCA_ANUAL, OPT_ASIENTO, OPT_ASIENTO_ANUAL, OPT_SUELDOS],
            index=0,
            help="Solo se puede elegir una opción a la vez."
        )
        asiento_exentas  = False
        if modo_export == OPT_ASIENTO:
            asiento_exentas = st.checkbox(
                "¿Con discriminación de ventas exentas? (solo ventas, informativo)",
                value=False,
                help="Agrega las columnas GRAVADAS y EXENTAS por concepto en el asiento de ventas."
            )
        con_resumenes    = modo_export == OPT_RESUMENES
        cruce_arca       = modo_export == OPT_ARCA
        cruce_arca_anual = modo_export == OPT_ARCA_ANUAL
        con_asiento      = modo_export == OPT_ASIENTO
        asiento_anual    = modo_export == OPT_ASIENTO_ANUAL
        es_cruce         = cruce_arca or cruce_arca_anual
        asiento_sueldos_modo = modo_export == OPT_SUELDOS
        st.markdown('</div>', unsafe_allow_html=True)

        uploaded_file = None
        with card_archivo:
            if asiento_sueldos_modo:
                st.markdown('<div class="card"><div class="card-label">01 · PDF de ARCA · Declaración en línea</div>', unsafe_allow_html=True)
                up_f931 = st.file_uploader(
                    "Formulario F.931 (PDF: Declaración en línea → Consultar → Formulario)",
                    type=["pdf"], key="sueldos_f931")
                up_nomina = st.file_uploader(
                    "Nómina del F.931 (PDF: Nomina_CUIT_AAAAMM_SEC.pdf, con la columna Suma Totales)",
                    type=["pdf"], key="sueldos_nomina")
                ups_libro = st.file_uploader(
                    "Opcional · Libro de Sueldos Digital → Registro de Novedades: resumen de liquidación (PDF). "
                    "Trae el sueldo bruto, los descuentos y el neto. Si hubo varias liquidaciones en el mes, subilas todas.",
                    type=["pdf"], accept_multiple_files=True, key="sueldos_libro")
                st.markdown('</div>', unsafe_allow_html=True)
            else:
                st.markdown('<div class="card"><div class="card-label">01 · Archivo fuente</div>', unsafe_allow_html=True)
                uploaded_file = st.file_uploader(
                    "Arrastrá tu archivo o hacé click para seleccionarlo",
                    type=["txt", "prn"],
                    label_visibility="visible"
                )
                st.markdown('</div>', unsafe_allow_html=True)

        if asiento_sueldos_modo:
            render_asiento_sueldos(up_f931, up_nomina, ups_libro)

        # ─── Card 02b: Archivo ARCA (condicional) ──────────────────────────────────────
        df_arca = None
        df_arca_raw = None       # CSV crudo (str), para round-trip a .zip de faltantes
        arca_csv_basename = None # Nombre del CSV interno del .zip
        arca_sep = None          # Separator del CSV original
        arca_zip_name = None     # Nombre del .zip subido
        if es_cruce:
            _arca_card_lbl = "02b · Archivo ARCA Anual (.zip)" if cruce_arca_anual else "02b · Archivo ARCA (.zip)"
            st.markdown(f'<div class="card"><div class="card-label">{_arca_card_lbl}</div>', unsafe_allow_html=True)
            _arca_help = (
                "Subí el .zip de 'Mis Comprobantes → Consulta → Recibidos' (anual)"
                if cruce_arca_anual else
                "Subí el .zip descargado de ARCA con los comprobantes"
            )
            uploaded_arca = st.file_uploader(
                _arca_help,
                type=["zip"],
                label_visibility="visible",
                key="arca_zip"
            )
            if uploaded_arca:
                try:
                    with zipfile.ZipFile(io.BytesIO(uploaded_arca.getvalue())) as zf:
                        all_files = [f for f in zf.namelist() if not f.endswith('/')]
                        if all_files:
                            target_file = all_files[0]
                            with zf.open(target_file) as data_file:
                                raw = data_file.read()
                            csv_text = raw.decode('latin-1')
                            sep = ';' if csv_text.count(';') > csv_text.count(',') else ','
                            df_arca = pd.read_csv(
                                io.StringIO(csv_text), sep=sep, on_bad_lines='skip'
                            )
                            # Vista cruda para round-trip al .zip de faltantes
                            df_arca_raw = pd.read_csv(
                                io.StringIO(csv_text), sep=sep,
                                dtype=str, keep_default_na=False, on_bad_lines='skip'
                            )
                            arca_csv_basename = target_file
                            arca_sep = sep
                            arca_zip_name = uploaded_arca.name
                            # Mapear códigos de comprobante ARCA a tipos del sistema (con letra)
                            ARCA_TIPO_MAP = {
                                # Facturas
                                1: 'FC A', 6: 'FC B', 11: 'FC C', 51: 'FC M',
                                19: 'FC', 22: 'FC', 195: 'FC T',
                                201: 'FC A', 206: 'FC B', 211: 'FC C',
                                # Recibos (se tratan como FC)
                                4: 'FC A', 9: 'FC B', 15: 'FC C',
                                # Notas de Débito
                                2: 'ND A', 7: 'ND B', 12: 'ND C', 52: 'ND M',
                                20: 'ND', 37: 'ND', 196: 'ND T',
                                45: 'ND A', 46: 'ND B', 47: 'ND C',
                                202: 'ND A', 207: 'ND B', 212: 'ND C',
                                # Notas de Crédito
                                3: 'NC A', 8: 'NC B', 13: 'NC C', 53: 'NC M',
                                21: 'NC', 38: 'NC', 90: 'NC', 197: 'NC T',
                                43: 'NC B', 44: 'NC C', 48: 'NC A',
                                203: 'NC A', 208: 'NC B', 213: 'NC C',
                                # Tique Factura
                                81: 'TF A', 82: 'TF B', 111: 'TF C', 118: 'TF M',
                                # Tique
                                83: 'TK', 109: 'TK C', 110: 'TK',
                                112: 'TK A', 113: 'TK B', 114: 'TK C',
                                115: 'TK A', 116: 'TK B', 117: 'TK C',
                                119: 'TK M', 120: 'TK M',
                            }
                            col_tipo = 'Tipo de Comprobante'
                            if col_tipo in df_arca.columns:
                                df_arca[col_tipo] = pd.to_numeric(df_arca[col_tipo], errors='coerce').astype('Int64')
                                df_arca[col_tipo] = df_arca[col_tipo].map(ARCA_TIPO_MAP).fillna(df_arca[col_tipo].astype(str))

                            # ── Limpieza de columnas ARCA ──────────────────────────────
                            if cruce_arca_anual:
                                # Esquema anual "Mis Comprobantes - Recibidos": dropear
                                # primero las columnas ambiguas/sobrantes y luego renombrar
                                # a los mismos nombres internos que el cruce mensual.
                                ANNUAL_DROP_KEYWORDS = [
                                    ['neto', 'gravado', 'total'],
                                    ['total', 'iva'],
                                    ['tipo', 'doc'],
                                    ['nro', 'doc', 'receptor'],
                                    ['autorizaci'],
                                    ['mero', 'hasta'],
                                ]
                                _drop = []
                                for _kws in ANNUAL_DROP_KEYWORDS:
                                    for c in df_arca.columns:
                                        if all(k in c.strip().lower() for k in _kws):
                                            _drop.append(c)
                                df_arca = df_arca.drop(columns=[c for c in _drop if c in df_arca.columns], errors='ignore')
                                # Netos por alícuota PRIMERO (se consumen antes que los
                                # importes de IVA, que comparten keyword 'iva').
                                RENAME_RULES = [
                                    (['fecha', 'emisi'], 'Fecha'),
                                    (['tipo', 'comprobante'], 'Comprobante'),
                                    (['punto', 'venta'], 'PV'),
                                    (['mero', 'desde'], 'Nro.'),
                                    (['nro', 'doc', 'emisor'], 'CUIT'),
                                    (['denominaci', 'emisor'], 'Razon Social'),
                                    (['imp', 'total'], 'Total'),
                                    (['tipo', 'cambio'], 'Tipo Cambio'),
                                    (['moneda'], 'Moneda'),
                                    (['neto', 'no', 'gravado'], 'No Gravado'),
                                    (['op', 'exenta'], 'Exento'),
                                    (['otros', 'tributos'], 'Otros. Trib.'),
                                    (['neto', 'gravado', 'iva', '0'], 'IVA 0%'),
                                    (['neto', 'gravado', 'iva', '2,5'], 'Gravado IVA 2,5'),
                                    (['neto', 'gravado', 'iva', '10'], 'Gravado IVA 10,5'),
                                    (['neto', 'gravado', 'iva', '21'], 'Gravado IVA 21'),
                                    (['neto', 'gravado', 'iva', '27'], 'Gravado IVA 27'),
                                    (['neto', 'gravado', 'iva', '5%'], 'Gravado IVA 5'),
                                    (['iva', '2,5'], 'IVA 2,5'),
                                    (['iva', '10'], 'IVA 10,5'),
                                    (['iva', '21'], 'IVA 21'),
                                    (['iva', '27'], 'IVA 27'),
                                    (['iva', '5%'], 'IVA 5'),
                                ]
                            else:
                                # Renombrar columnas (usa partial match para encodings rotos)
                                RENAME_RULES = [
                                    (['fecha', 'emisi'], 'Fecha'),
                                    (['tipo', 'comprobante'], 'Comprobante'),
                                    (['punto', 'venta'], 'PV'),
                                    (['mero', 'comprobante'], 'Nro.'),
                                    (['tipo', 'doc', 'vendedor'], 'Tipo Doc.'),
                                    (['nro', 'doc', 'vendedor'], 'CUIT'),
                                    (['denominaci', 'vendedor'], 'Razon Social'),
                                    (['importe', 'total'], 'Total'),
                                    (['moneda', 'original'], 'Moneda'),
                                    (['tipo', 'cambio'], 'Tipo Cambio'),
                                    (['importe', 'no', 'gravado'], 'No Gravado'),
                                    (['importe', 'exento'], 'Exento'),
                                    (['pagos', 'cta', 'otros'], 'Otras Perc.'),
                                    (['percepciones', 'ingresos', 'brutos'], 'Perc IIBB'),
                                    (['impuestos', 'municipales'], 'Impuestos Munic.'),
                                    (['percepciones', 'pagos', 'cuenta', 'iva'], 'Perc. IVA'),
                                    (['impuestos', 'internos'], 'Imp. Int.'),
                                    (['importe', 'otros', 'tributos'], 'Otros. Trib.'),
                                    (['neto', 'gravado', 'iva', '0'], 'IVA 0%'),
                                    (['neto', 'gravado', 'iva', '21'], 'Gravado IVA 21'),
                                    (['importe', 'iva', '21'], 'IVA 21'),
                                    (['neto', 'gravado', 'iva', '27'], 'Gravado IVA 27'),
                                    (['importe', 'iva', '27'], 'IVA 27'),
                                    (['neto', 'gravado', 'iva', '10'], 'Gravado IVA 10,5'),
                                    (['importe', 'iva', '10'], 'IVA 10,5'),
                                    (['neto', 'gravado', 'iva', '2'], 'Gravado IVA 2,5'),
                                    (['importe', 'iva', '2'], 'IVA 2,5'),
                                    (['neto', 'gravado', 'iva', '5%'], 'Gravado IVA 5'),
                                    (['importe', 'iva', '5%'], 'IVA 5'),
                                ]
                            rename_map = {}
                            for keywords, new_name in RENAME_RULES:
                                for c in df_arca.columns:
                                    cl = c.strip().lower()
                                    if all(k in cl for k in keywords) and c not in rename_map:
                                        rename_map[c] = new_name
                                        break
                            df_arca = df_arca.rename(columns=rename_map)

                            # Convertir fecha de aaaa-mm-dd a dd/mm/aaaa
                            if 'Fecha' in df_arca.columns:
                                df_arca['Fecha'] = df_arca['Fecha'].astype(str).apply(
                                    lambda x: '/'.join(x.split('-')[::-1]) if '-' in x else x
                                )

                            # Eliminar columnas no deseadas (el modo anual ya dropeó antes de renombrar)
                            if not cruce_arca_anual:
                                DROP_KEYWORDS = [
                                    ['dito', 'fiscal', 'computable'],
                                    ['total', 'neto', 'gravado'],
                                    ['total', 'iva'],
                                    ['tipo', 'doc'],
                                ]
                                cols_to_drop = []
                                for keywords in DROP_KEYWORDS:
                                    for c in df_arca.columns:
                                        cl = c.strip().lower()
                                        if all(k in cl for k in keywords):
                                            cols_to_drop.append(c)
                                            break
                                df_arca = df_arca.drop(columns=[c for c in cols_to_drop if c in df_arca.columns], errors='ignore')

                            # Mover Total al final
                            if 'Total' in df_arca.columns:
                                total_data = df_arca.pop('Total')
                                df_arca['Total'] = total_data

                            # Columna Auxiliar: Tipo + PV + Nro Comprobante + Nro Doc Vendedor
                            def find_col(df, keywords):
                                """Busca columna que contenga todas las keywords (case-insensitive)."""
                                for c in df.columns:
                                    cl = c.strip().lower()
                                    if all(k in cl for k in keywords):
                                        return c
                                return None

                            # Crear columna Auxiliar con nombres ya renombrados
                            aux_cols = ['Comprobante', 'PV', 'Nro.', 'CUIT']
                            if all(c in df_arca.columns for c in aux_cols):
                                df_arca['Auxiliar'] = (
                                    df_arca['Comprobante'].astype(str) +
                                    df_arca['PV'].astype(str) +
                                    df_arca['Nro.'].astype(str) +
                                    df_arca['CUIT'].astype(str)
                                )
                                # Mover Auxiliar justo antes de Total
                                cols = list(df_arca.columns)
                                cols.remove('Auxiliar')
                                total_pos = cols.index('Total') if 'Total' in cols else len(cols)
                                cols.insert(total_pos, 'Auxiliar')
                                df_arca = df_arca[cols]

                            # Columnas monetarias a convertir de formato argentino a float.
                            if cruce_arca_anual:
                                # Lista explícita: en el CSV anual las alícuotas vienen ANTES
                                # de 'No Gravado', así que la selección posicional no sirve.
                                _money_internos = [
                                    'No Gravado', 'Exento', 'Otros. Trib.', 'IVA 0%',
                                    'Gravado IVA 2,5', 'IVA 2,5', 'Gravado IVA 5', 'IVA 5',
                                    'Gravado IVA 10,5', 'IVA 10,5', 'Gravado IVA 21', 'IVA 21',
                                    'Gravado IVA 27', 'IVA 27', 'Total',
                                ]
                                money_cols = [c for c in _money_internos if c in df_arca.columns]
                            else:
                                # Mensual: desde 'No Gravado' en adelante (excluyendo Auxiliar)
                                all_cols = list(df_arca.columns)
                                ng_idx = all_cols.index('No Gravado') if 'No Gravado' in all_cols else None
                                money_cols = [c for c in all_cols[ng_idx:] if c != 'Auxiliar'] if ng_idx is not None else []
                            if money_cols:
                                for c in money_cols:
                                    # Convertir formato argentino: 1.234,56 -> 1234.56
                                    df_arca[c] = df_arca[c].astype(str).str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
                                    df_arca[c] = pd.to_numeric(df_arca[c], errors='coerce').fillna(0)
                                # Eliminar columnas monetarias que son todo cero
                                empty_money = [c for c in money_cols if (df_arca[c] == 0).all()]
                                df_arca = df_arca.drop(columns=empty_money)

                            st.success(f"**{target_file}** · {len(df_arca)} comprobantes leídos de ARCA")
                        else:
                            st.error("El .zip está vacío")
                except Exception as e:
                    st.error(f"Error al leer el .zip: {str(e)}")
            else:
                st.info("Subí el archivo .zip de ARCA para continuar")
            st.markdown('</div>', unsafe_allow_html=True)

        # ─── Card 02c: Excel del Sistema Mendez (condicional al modo Anualizado) ─────
        xls_mendez_bytes = None
        xls_mendez_name = None
        if asiento_anual:
            st.markdown('<div class="card"><div class="card-label">02c · Excel del Sistema Mendez (.XLS)</div>', unsafe_allow_html=True)
            uploaded_mendez = st.file_uploader(
                "Subí el .XLS del sistema Mendez con las fechas completas por comprobante",
                type=["xls", "xlsx"],
                label_visibility="visible",
                key="mendez_xls",
                help="El TXT anual sólo trae el día; el XLS aporta mes/año por cruce de Tipo+PV+Nro+CUIT."
            )
            if uploaded_mendez:
                xls_mendez_bytes = uploaded_mendez.getvalue()
                xls_mendez_name = uploaded_mendez.name
                st.success(f"**{xls_mendez_name}** listo para cruzar")
            else:
                st.info("Subí el .XLS de Mendez para continuar")
            st.markdown('</div>', unsafe_allow_html=True)


        if uploaded_file is not None:
            filename = Path(uploaded_file.name).stem
            st.success(f"**{uploaded_file.name}** listo para procesar")

            st.markdown('<div class="card"><div class="card-label">03 · Procesar</div>', unsafe_allow_html=True)

            if st.button("⬡  Procesar Archivo"):
                try:
                    with st.spinner("Analizando información..."):
                        content = uploaded_file.getvalue().decode("latin-1")
                        transacciones, meta = parsear_archivo(content=content)

                    # Importes que Mendez imprimió como "****,**" (no entraban en la columna)
                    if meta.get('desbordes'):
                        _fmt_m = lambda v: f"$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                        _lineas = []
                        for _d in meta['desbordes']:
                            _rec = ", ".join(f"{k} {_fmt_m(v)}" for k, v in _d['reconstruidos'].items())
                            _falta = f" · **sin poder reconstruir: {', '.join(_d['sin_dato'])}**" if _d['sin_dato'] else ""
                            _lineas.append(f"- {_d.get('comprobante', '?')} · {_d['tasa']}: "
                                           f"{_rec or 'nada reconstruido'}{_falta}")
                        st.warning(
                            "**Importes demasiado grandes para el listado de Mendez.** El TXT los trae como "
                            "`****,**` porque no entran en la columna; se reconstruyeron con el resto de los "
                            "importes del renglón (Neto = Total − IVA − Percepción, o IVA ÷ alícuota). "
                            "Controlalos contra el comprobante:\n\n" + "\n".join(_lineas)
                        )

                    if not transacciones:
                        st.error("No se encontraron transacciones. Verificá el formato del archivo.")
                    elif asiento_anual and xls_mendez_bytes is None:
                        st.error("Subí el .XLS de Mendez para poder discriminar los meses.")
                    else:
                        with st.spinner("Generando Excel..."):
                            output = io.BytesIO()
                            if asiento_anual:
                                con_mes, sin_mes = asignar_mes_por_xls_mendez(
                                    transacciones, io.BytesIO(xls_mendez_bytes)
                                )
                                stats_anual = crear_excel_asiento_anual(con_mes, sin_mes, meta, output)
                                if stats_anual['sin_asignar'] > 0:
                                    st.warning(
                                        f"⚠ {stats_anual['sin_asignar']} comprobantes no se cruzaron "
                                        f"con el XLS Mendez — se volcaron en la hoja 'Sin Asignar'."
                                    )
                            else:
                                crear_excel(transacciones, meta, output,
                                            con_resumenes=con_resumenes,
                                            cruce_arca=es_cruce,
                                            df_arca=df_arca,
                                            con_asiento=con_asiento,
                                            discriminar_exentas=asiento_exentas)
                            output.seek(0)

                        st.success("✓  Proceso completado con éxito")

                        # Stats chips
                        from collections import Counter
                        tipos = Counter(t['Tipo'] for t in transacciones)
                        st.markdown(f"""
                        <div class="stats-row">
                            <div class="stat-chip">
                                <span class="stat-val">{len(transacciones)}</span>
                                <span class="stat-lbl">Total</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{tipos.get('FC', 0)}</span>
                                <span class="stat-lbl">Facturas</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{tipos.get('NC', 0)}</span>
                                <span class="stat-lbl">Notas Cred.</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{tipos.get('ND', 0) + tipos.get('TF', 0) + tipos.get('TK', 0)}</span>
                                <span class="stat-lbl">Otros</span>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)

                        st.info(
                            f"**{meta.get('tipo_reporte', 'N/A')}** · "
                            f"{meta.get('razon_social', 'Contribuyente')} · "
                            f"{meta.get('periodo', '')}"
                        )

                        if es_cruce:
                            excel_filename = "Cruce Compras.xlsx"
                        elif asiento_anual:
                            excel_filename = f"{filename}_asiento_anual.xlsx"
                        elif con_asiento:
                            excel_filename = f"{filename}_asiento.xlsx"
                        else:
                            excel_filename = f"{filename}_procesado.xlsx"
                        st.download_button(
                            label="↓  Descargar Excel",
                            data=output,
                            file_name=excel_filename,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

                        # ── Cruce ARCA: .zip de comprobantes faltantes (mismo formato que ARCA) ──
                        if es_cruce and df_arca is not None and df_arca_raw is not None and 'Auxiliar' in df_arca.columns:
                            sistema_aux_set = construir_sistema_aux_set(transacciones)
                            mask_falt = ~df_arca['Auxiliar'].astype(str).isin(sistema_aux_set)
                            falt_idx = df_arca.index[mask_falt]
                            df_falt_raw = df_arca_raw.loc[df_arca_raw.index.intersection(falt_idx)]

                            if len(df_falt_raw) > 0:
                                # Serializar a CSV con el mismo separator/encoding del ARCA original
                                csv_io = io.StringIO()
                                df_falt_raw.to_csv(csv_io, sep=arca_sep, index=False, lineterminator='\n')
                                csv_bytes = csv_io.getvalue().encode('latin-1', errors='replace')

                                # Empaquetar en .zip preservando el nombre del CSV interno
                                zip_buf = io.BytesIO()
                                with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
                                    zout.writestr(arca_csv_basename, csv_bytes)

                                # Nombre del .zip de salida: derivado del original
                                base_zip_name = Path(arca_zip_name).stem if arca_zip_name else 'ARCA'
                                falt_zip_name = f"{base_zip_name}_FALTANTES.zip"

                                st.download_button(
                                    label=f"↓  Descargar .zip de Faltantes ({len(df_falt_raw)} comprobantes)",
                                    data=zip_buf.getvalue(),
                                    file_name=falt_zip_name,
                                    mime="application/zip",
                                    use_container_width=True,
                                )

                except Exception as e:
                    st.error(f"Error al procesar el archivo: {str(e)}")
                    st.exception(e)

            st.markdown('</div>', unsafe_allow_html=True)

        else:
            st.markdown("""
            <div style="
                text-align: center;
                padding: 2rem 1rem;
                font-family: 'Space Mono', monospace;
                font-size: 0.72rem;
                color: #6b7280;
                letter-spacing: 0.12em;
            ">
                ESPERANDO ARCHIVO · PASO 01
            </div>
            """, unsafe_allow_html=True)


elif herramienta == TOOL_PORTAL_IVA:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Archivo .zip PORTAL IVA (modos: Limpiar / Edición .zip)
    # ───────────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Archivo ARCA (.zip)</div>', unsafe_allow_html=True)
    uploaded_zip_iva = st.file_uploader(
        "Subí el .zip descargado del Portal IVA de ARCA",
        type=["zip"],
        label_visibility="visible",
        key="portal_iva_zip"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_zip_iva:
        st.success(f"**{uploaded_zip_iva.name}** listo para procesar")

        st.markdown('<div class="card"><div class="card-label">02 · Modo</div>', unsafe_allow_html=True)
        MODO_PORTAL_LIMPIAR = "Limpiar"
        MODO_PORTAL_EDITAR = "Edición .zip"
        modo_portal = st.radio(
            "Elegí qué hacer con el .zip:",
            options=[MODO_PORTAL_LIMPIAR, MODO_PORTAL_EDITAR],
            horizontal=True,
            key="portal_iva_modo",
            help="Limpiar: genera un Excel formateado con los movimientos. Edición .zip: round-trip a Excel para editar masivamente el CSV de ARCA y devolverlo en su mismo formato .zip."
        )
        st.markdown('</div>', unsafe_allow_html=True)

        if modo_portal == MODO_PORTAL_EDITAR:
            # ── Modo Edición .zip: round-trip a Excel ─────────────────────────
            EDIT_DATOS_SHEET = "Comprobantes"
            EDIT_META_SHEET = "_meta"

            st.markdown('<div class="card"><div class="card-label">03 · Generar Excel para edición</div>', unsafe_allow_html=True)
            st.caption(
                "Genera un .xlsx con todas las filas y columnas del CSV interno del .zip. "
                "Editalo en Excel (sort, filter, autofill, Ctrl+Enter, fórmulas, copy/paste de rangos), "
                "después subilo en el paso 04 y la app rearma el .zip con el formato original."
            )

            source_id_edit = f"{uploaded_zip_iva.name}|{uploaded_zip_iva.size}"
            if st.session_state.get('edit_source_id') != source_id_edit:
                st.session_state['edit_source_id'] = source_id_edit
                st.session_state.pop('edit_xlsx_bytes', None)
                st.session_state.pop('edit_xlsx_name', None)

            if st.button("⬡  Generar Excel editable", use_container_width=True, key='edit_btn_make_xlsx'):
                try:
                    from openpyxl.styles import Font, PatternFill, Alignment
                    from openpyxl.utils import get_column_letter

                    with st.spinner("Leyendo ZIP..."):
                        with zipfile.ZipFile(io.BytesIO(uploaded_zip_iva.getvalue())) as zf_in:
                            archivos_in = [f for f in zf_in.namelist() if not f.endswith('/')]
                            if not archivos_in:
                                st.error("El .zip está vacío.")
                                st.stop()
                            target_in = archivos_in[0]
                            raw_in = zf_in.open(target_in).read()

                    csv_text_in = raw_in.decode('latin-1')
                    sep_in = ';' if csv_text_in.count(';') > csv_text_in.count(',') else ','
                    df_in = pd.read_csv(
                        io.StringIO(csv_text_in),
                        sep=sep_in,
                        dtype=str,
                        keep_default_na=False,
                        na_values=[],
                        on_bad_lines='skip',
                    )

                    with st.spinner("Generando Excel..."):
                        wb_e = openpyxl.Workbook()
                        ws_e = wb_e.active
                        ws_e.title = EDIT_DATOS_SHEET
                        cols_in = list(df_in.columns)
                        ws_e.append(cols_in)

                        header_fill_e = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
                        header_font_e = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                        header_align_e = Alignment(horizontal="center", vertical="center")
                        for col_idx in range(1, len(cols_in) + 1):
                            cell = ws_e.cell(row=1, column=col_idx)
                            cell.fill = header_fill_e
                            cell.font = header_font_e
                            cell.alignment = header_align_e

                        for _, row in df_in.iterrows():
                            ws_e.append([row[c] for c in cols_in])

                        ws_e.freeze_panes = "A2"
                        for i, col_name in enumerate(cols_in, start=1):
                            sample_len = max([len(str(col_name))] + [len(str(v)) for v in df_in[col_name].head(50)])
                            ws_e.column_dimensions[get_column_letter(i)].width = min(max(sample_len + 2, 10), 40)

                        ws_meta_e = wb_e.create_sheet(EDIT_META_SHEET)
                        ws_meta_e.append(["csv_basename", Path(target_in).name])
                        ws_meta_e.append(["sep", sep_in])
                        ws_meta_e.append(["zip_basename", Path(uploaded_zip_iva.name).name])
                        ws_meta_e.sheet_state = "hidden"

                        out_xlsx_e = io.BytesIO()
                        wb_e.save(out_xlsx_e)
                        st.session_state['edit_xlsx_bytes'] = out_xlsx_e.getvalue()
                        st.session_state['edit_xlsx_name'] = f"{Path(uploaded_zip_iva.name).stem}_EDITAR.xlsx"

                    st.success(f"Excel generado · {len(df_in)} filas · {len(cols_in)} columnas")
                except Exception as e:
                    st.error(f"Error al generar el Excel: {e}")

            if 'edit_xlsx_bytes' in st.session_state:
                st.download_button(
                    label=f"↓  Descargar {st.session_state['edit_xlsx_name']}",
                    data=st.session_state['edit_xlsx_bytes'],
                    file_name=st.session_state['edit_xlsx_name'],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key='edit_btn_download_xlsx',
                )
            st.markdown('</div>', unsafe_allow_html=True)

            st.markdown('<div class="card"><div class="card-label">04 · Subir Excel editado</div>', unsafe_allow_html=True)
            uploaded_xlsx_edit = st.file_uploader(
                "Subí el Excel editado para reconstruir el .zip",
                type=["xlsx"],
                key="edit_xlsx_upload"
            )
            st.markdown('</div>', unsafe_allow_html=True)

            if uploaded_xlsx_edit is not None:
                st.markdown('<div class="card"><div class="card-label">05 · Generar .zip modificado</div>', unsafe_allow_html=True)
                if st.button("⬡  Generar .zip modificado", use_container_width=True, key='edit_btn_gen_zip'):
                    try:
                        xlsx_bytes_e = uploaded_xlsx_edit.getvalue()

                        try:
                            df_meta_e = pd.read_excel(
                                io.BytesIO(xlsx_bytes_e),
                                sheet_name=EDIT_META_SHEET,
                                header=None, dtype=str, keep_default_na=False,
                            )
                            meta_dict_e = dict(zip(df_meta_e.iloc[:, 0], df_meta_e.iloc[:, 1]))
                            sep_out = meta_dict_e.get('sep', ';')
                            csv_basename_out = meta_dict_e.get('csv_basename', 'comprobantes.csv')
                            zip_basename_out = meta_dict_e.get('zip_basename', 'modificado.zip')
                        except Exception:
                            st.error(f"El Excel no contiene la hoja `{EDIT_META_SHEET}` con la metadata. Asegurate de subir el archivo generado por esta misma herramienta.")
                            st.stop()

                        df_out = pd.read_excel(
                            io.BytesIO(xlsx_bytes_e),
                            sheet_name=EDIT_DATOS_SHEET,
                            dtype=str, keep_default_na=False,
                        )

                        csv_io_out = io.StringIO()
                        df_out.to_csv(csv_io_out, sep=sep_out, index=False, lineterminator='\n')
                        csv_bytes_out = csv_io_out.getvalue().encode('latin-1', errors='replace')

                        zip_buf_out = io.BytesIO()
                        with zipfile.ZipFile(zip_buf_out, 'w', zipfile.ZIP_DEFLATED) as zout_e:
                            zout_e.writestr(csv_basename_out, csv_bytes_out)

                        nombre_zip_out = f"{Path(zip_basename_out).stem}_EDITADO.zip"
                        st.success(f".zip generado · {len(df_out)} filas · CSV interno: {csv_basename_out}")
                        st.download_button(
                            label=f"↓  Descargar {nombre_zip_out}",
                            data=zip_buf_out.getvalue(),
                            file_name=nombre_zip_out,
                            mime="application/zip",
                            use_container_width=True,
                            key='edit_btn_download_zip',
                        )
                    except Exception as e:
                        st.error(f"Error al reconstruir el .zip: {e}")
                st.markdown('</div>', unsafe_allow_html=True)

            st.stop()

        st.markdown('<div class="card"><div class="card-label">03 · Datos del contribuyente</div>', unsafe_allow_html=True)
        nombre_contribuyente = st.text_input("Nombre / Razón Social del contribuyente", value="", key="nombre_portal_iva")
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="card"><div class="card-label">04 · Procesar</div>', unsafe_allow_html=True)

        if st.button("⬡  Procesar ZIP"):
            if not nombre_contribuyente.strip():
                st.error("Ingresá el nombre del contribuyente para continuar.")
            else:
              try:
                with st.spinner("Leyendo archivo ARCA..."):
                    with zipfile.ZipFile(io.BytesIO(uploaded_zip_iva.getvalue())) as zf:
                        all_files = [f for f in zf.namelist() if not f.endswith('/')]
                        if not all_files:
                            st.error("El .zip está vacío")
                            st.stop()
                        target_file = all_files[0]
                        with zf.open(target_file) as data_file:
                            raw = data_file.read()

                    csv_text = raw.decode('latin-1')
                    sep = ';' if csv_text.count(';') > csv_text.count(',') else ','
                    df_iva = pd.read_csv(io.StringIO(csv_text), sep=sep, on_bad_lines='skip')

                    # Detectar tipo (Compras/Ventas), CUIT y periodo del nombre del zip
                    import re as _re
                    zip_name_raw = uploaded_zip_iva.name.upper()
                    es_ventas = 'VENTA' in zip_name_raw
                    es_compras = 'COMPRA' in zip_name_raw
                    tipo_portal = 'VENTAS' if es_ventas else ('COMPRAS' if es_compras else 'PORTAL IVA')

                    # Buscar CUIT (11 dígitos) y periodo (YYYYMM o YYYY-MM)
                    cuit_match = _re.search(r'(\d{11})', zip_name_raw)
                    cuit_portal = cuit_match.group(1) if cuit_match else ''
                    periodo_match = _re.search(r'(\d{4})(\d{2})(?!\d)', zip_name_raw)
                    if periodo_match:
                        meses = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio',
                                 'Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
                        m_num = int(periodo_match.group(2))
                        periodo_portal = f"{meses[m_num]} {periodo_match.group(1)}" if 1 <= m_num <= 12 else ''
                    else:
                        periodo_portal = ''

                    # Mapear códigos de comprobante
                    ARCA_TIPO_MAP = {
                        1: 'FC A', 6: 'FC B', 11: 'FC C', 51: 'FC M',
                        19: 'FC', 22: 'FC', 195: 'FC T',
                        201: 'FC A', 206: 'FC B', 211: 'FC C',
                        # Recibos (se tratan como FC)
                        4: 'FC A', 9: 'FC B', 15: 'FC C',
                        2: 'ND A', 7: 'ND B', 12: 'ND C', 52: 'ND M',
                        20: 'ND', 37: 'ND', 196: 'ND T',
                        45: 'ND A', 46: 'ND B', 47: 'ND C',
                        202: 'ND A', 207: 'ND B', 212: 'ND C',
                        3: 'NC A', 8: 'NC B', 13: 'NC C', 53: 'NC M',
                        21: 'NC', 38: 'NC', 90: 'NC', 197: 'NC T',
                        43: 'NC B', 44: 'NC C', 48: 'NC A',
                        203: 'NC A', 208: 'NC B', 213: 'NC C',
                        81: 'TF A', 82: 'TF B', 111: 'TF C', 118: 'TF M',
                        83: 'TK', 109: 'TK C', 110: 'TK',
                        112: 'TK A', 113: 'TK B', 114: 'TK C',
                        115: 'TK A', 116: 'TK B', 117: 'TK C',
                        119: 'TK M', 120: 'TK M',
                    }

                    def find_col_iva(df, keywords):
                        for c in df.columns:
                            cl = c.strip().lower()
                            if all(k in cl for k in keywords):
                                return c
                        return None

                    col_tipo_iva = find_col_iva(df_iva, ['tipo', 'comprobante'])
                    if col_tipo_iva:
                        df_iva[col_tipo_iva] = pd.to_numeric(df_iva[col_tipo_iva], errors='coerce').astype('Int64')
                        df_iva[col_tipo_iva] = df_iva[col_tipo_iva].map(ARCA_TIPO_MAP).fillna(df_iva[col_tipo_iva].astype(str))

                    # Renombrar columnas (funciona para compras y ventas)
                    RENAME_RULES = [
                        (['fecha', 'emisi'], 'Fecha'),
                        (['tipo', 'comprobante'], 'Comprobante'),
                        (['punto', 'venta'], 'PV'),
                        (['mero', 'comprobante', 'hasta'], 'Nro. Hasta'),
                        (['mero', 'comprobante'], 'Nro.'),
                        (['tipo', 'doc'], 'Tipo Doc.'),
                        (['nro', 'doc', 'vendedor'], 'CUIT'),
                        (['nro', 'doc', 'comprador'], 'CUIT'),
                        (['denominaci', 'vendedor'], 'Razon Social'),
                        (['denominaci', 'comprador'], 'Razon Social'),
                        (['fecha', 'vencimiento'], 'Fecha Vto. Pago'),
                        (['importe', 'total'], 'Total'),
                        (['moneda', 'original'], 'Moneda'),
                        (['tipo', 'cambio'], 'Tipo Cambio'),
                        (['importe', 'no', 'gravado'], 'No Gravado'),
                        (['importe', 'exento'], 'Exento'),
                        (['pagos', 'cta', 'otros'], 'Otras Perc.'),
                        (['percepciones', 'ingresos', 'brutos'], 'Perc IIBB'),
                        (['impuestos', 'municipales'], 'Impuestos Munic.'),
                        (['percepciones', 'pagos', 'cuenta', 'iva'], 'Perc. IVA'),
                        (['percepci', 'no', 'categorizados'], 'Perc. No Cat.'),
                        (['impuestos', 'internos'], 'Imp. Int.'),
                        (['importe', 'otros', 'tributos'], 'Otros. Trib.'),
                        (['neto', 'gravado', 'iva', '0'], 'IVA 0%'),
                        (['neto', 'gravado', 'iva', '21'], 'Gravado IVA 21'),
                        (['importe', 'iva', '21'], 'IVA 21'),
                        (['neto', 'gravado', 'iva', '27'], 'Gravado IVA 27'),
                        (['importe', 'iva', '27'], 'IVA 27'),
                        (['neto', 'gravado', 'iva', '10'], 'Gravado IVA 10,5'),
                        (['importe', 'iva', '10'], 'IVA 10,5'),
                        (['neto', 'gravado', 'iva', '2'], 'Gravado IVA 2,5'),
                        (['importe', 'iva', '2'], 'IVA 2,5'),
                        (['neto', 'gravado', 'iva', '5%'], 'Gravado IVA 5'),
                        (['importe', 'iva', '5%'], 'IVA 5'),
                    ]
                    rename_map = {}
                    for keywords, new_name in RENAME_RULES:
                        for c in df_iva.columns:
                            cl = c.strip().lower()
                            if all(k in cl for k in keywords) and c not in rename_map:
                                rename_map[c] = new_name
                                break
                    df_iva = df_iva.rename(columns=rename_map)

                    # Convertir fecha de aaaa-mm-dd a dd/mm/aaaa
                    if 'Fecha' in df_iva.columns:
                        df_iva['Fecha'] = df_iva['Fecha'].astype(str).apply(
                            lambda x: '/'.join(x.split('-')[::-1]) if '-' in x else x
                        )

                    # Eliminar columnas no deseadas
                    DROP_KW = [
                        ['dito', 'fiscal', 'computable'],
                        ['total', 'neto', 'gravado'],
                        ['total', 'iva'],
                        ['tipo', 'doc'],
                        ['nro.', 'hasta'],
                        ['fecha', 'vto'],
                    ]
                    cols_to_drop = []
                    for kws in DROP_KW:
                        for c in df_iva.columns:
                            cl = c.strip().lower()
                            if all(k in cl for k in kws):
                                cols_to_drop.append(c)
                                break
                    df_iva = df_iva.drop(columns=[c for c in cols_to_drop if c in df_iva.columns], errors='ignore')

                    # Mover Total al final
                    if 'Total' in df_iva.columns:
                        total_data = df_iva.pop('Total')
                        df_iva['Total'] = total_data

                    # Columnas monetarias: convertir y limpiar
                    all_cols_iva = list(df_iva.columns)
                    non_money = {'Fecha', 'Comprobante', 'PV', 'Nro.', 'CUIT', 'Razon Social', 'Moneda', 'Tipo Cambio'}
                    money_cols_iva = [c for c in all_cols_iva if c not in non_money and c in df_iva.select_dtypes(include='object').columns]
                    for c in money_cols_iva:
                        df_iva[c] = df_iva[c].astype(str).str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
                        df_iva[c] = pd.to_numeric(df_iva[c], errors='coerce').fillna(0)
                    # Rellenar NaN restantes en columnas numéricas
                    for c in all_cols_iva:
                        if c not in non_money and df_iva[c].dtype in ('float64', 'int64'):
                            df_iva[c] = df_iva[c].fillna(0)
                    # Eliminar columnas monetarias todo cero
                    empty_cols = [c for c in all_cols_iva if c not in non_money and c in df_iva.columns and df_iva[c].dtype in ('float64', 'int64') and (df_iva[c] == 0).all()]
                    df_iva = df_iva.drop(columns=empty_cols)

                with st.spinner("Generando Excel..."):
                    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
                    from openpyxl.utils import get_column_letter

                    output = io.BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        df_iva.to_excel(writer, sheet_name=tipo_portal, index=False, startrow=5)
                        ws = writer.sheets[tipo_portal]
                        n_cols = len(df_iva.columns)

                        title_font = Font(bold=True, size=14, color='FFFFFF')
                        title_fill = PatternFill('solid', fgColor='2F5496')
                        header_font = Font(bold=True, size=10, color='FFFFFF')
                        header_fill = PatternFill('solid', fgColor='4472C4')
                        header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        center_align = Alignment(horizontal='center', vertical='center')
                        thin_border = Border(
                            left=Side(style='thin'), right=Side(style='thin'),
                            top=Side(style='thin'), bottom=Side(style='thin')
                        )
                        zebra_fill = PatternFill('solid', fgColor='D6E4F0')
                        money_fmt = '$#,##0.00'

                        ws.merge_cells(f'A1:{get_column_letter(n_cols)}1')
                        ws['A1'] = nombre_contribuyente.strip().upper()
                        ws['A1'].font = title_font; ws['A1'].fill = title_fill
                        ws['A1'].alignment = center_align

                        ws.merge_cells(f'A2:{get_column_letter(n_cols)}2')
                        sub_parts = [p for p in [f'CUIT: {cuit_portal}' if cuit_portal else '', f'{len(df_iva)} comprobantes'] if p]
                        ws['A2'] = ' | '.join(sub_parts)
                        ws['A2'].font = Font(bold=True, size=11, color='2F5496')
                        ws['A2'].alignment = center_align

                        ws.merge_cells(f'A5:{get_column_letter(n_cols)}5')
                        ws['A5'] = f'{tipo_portal} {periodo_portal}'.strip()
                        ws['A5'].font = Font(bold=True, size=12, color='2F5496')
                        ws['A5'].alignment = center_align

                        col_list = list(df_iva.columns)
                        non_money_set = {'Fecha', 'Comprobante', 'PV', 'Nro.', 'CUIT', 'Razon Social', 'Auxiliar'}
                        money_indices = [i + 1 for i, c in enumerate(col_list) if c not in non_money_set and df_iva[c].dtype in ('float64', 'int64')]

                        for col_idx in range(1, n_cols + 1):
                            cell = ws.cell(row=6, column=col_idx)
                            cell.font = header_font; cell.fill = header_fill
                            cell.alignment = header_align; cell.border = thin_border

                        for row_idx in range(7, len(df_iva) + 7):
                            for col_idx in range(1, n_cols + 1):
                                cell = ws.cell(row=row_idx, column=col_idx)
                                cell.alignment = center_align
                                if col_idx in money_indices:
                                    cell.number_format = money_fmt
                            if (row_idx - 7) % 2 == 0:
                                for col_idx in range(1, n_cols + 1):
                                    ws.cell(row=row_idx, column=col_idx).fill = zebra_fill

                        # Fila TOTAL con fórmulas SUM
                        total_row = len(df_iva) + 7
                        col_list = list(df_iva.columns)
                        non_money_set2 = {'Fecha', 'Comprobante', 'PV', 'Nro.', 'CUIT', 'Razon Social', 'Moneda', 'Tipo Cambio'}
                        for col_idx in range(1, n_cols + 1):
                            cell = ws.cell(row=total_row, column=col_idx)
                            col_name = col_list[col_idx - 1] if col_idx - 1 < len(col_list) else ''
                            if col_name not in non_money_set2 and col_idx in money_indices:
                                letter = get_column_letter(col_idx)
                                cell.value = f'=SUM({letter}7:{letter}{total_row - 1})'
                                cell.number_format = money_fmt
                            elif col_idx == 1:
                                cell.value = 'TOTAL'
                            cell.font = Font(bold=True, size=10, color='FFFFFF')
                            cell.fill = PatternFill('solid', fgColor='2F5496')
                            cell.alignment = center_align

                        for col_idx in range(1, n_cols + 1):
                            max_len = max(
                                len(str(ws.cell(row=r, column=col_idx).value or ''))
                                for r in range(6, min(len(df_iva) + 7, 50))
                            )
                            letter = get_column_letter(col_idx)
                            ws.column_dimensions[letter].width = max(max_len + 3, 8)

                    output.seek(0)

                st.success("✓  Proceso completado con éxito")

                from collections import Counter
                tipos_iva = Counter(df_iva['Comprobante']) if 'Comprobante' in df_iva.columns else {}
                fc_count = sum(v for k, v in tipos_iva.items() if str(k).startswith('FC'))
                nc_count = sum(v for k, v in tipos_iva.items() if str(k).startswith('NC'))
                otros_count = len(df_iva) - fc_count - nc_count

                st.markdown(f"""
                <div class="stats-row">
                    <div class="stat-chip">
                        <span class="stat-val">{len(df_iva)}</span>
                        <span class="stat-lbl">Total</span>
                    </div>
                    <div class="stat-chip">
                        <span class="stat-val">{fc_count}</span>
                        <span class="stat-lbl">Facturas</span>
                    </div>
                    <div class="stat-chip">
                        <span class="stat-val">{nc_count}</span>
                        <span class="stat-lbl">Notas Cred.</span>
                    </div>
                    <div class="stat-chip">
                        <span class="stat-val">{otros_count}</span>
                        <span class="stat-lbl">Otros</span>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                excel_name = 'Compras' if tipo_portal == 'COMPRAS' else ('Ventas' if tipo_portal == 'VENTAS' else Path(uploaded_zip_iva.name).stem)
                st.download_button(
                    label="↓  Descargar Excel",
                    data=output,
                    file_name=f"{excel_name}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

              except Exception as e:
                st.error(f"Error al procesar: {str(e)}")
                st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            ESPERANDO ARCHIVO .ZIP · PASO 01
        </div>
        """, unsafe_allow_html=True)


elif herramienta == TOOL_SIFERE:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Archivos SIFERE (TXT)
    # ───────────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Tipo de archivo SIFERE</div>', unsafe_allow_html=True)
    tipo_sifere = st.radio(
        "¿Qué tipo de archivo SIFERE querés generar?",
        options=["Percepciones", "Retenciones"],  # "Percepciones AGIP (RentasCiudad.xls)" deshabilitado temporalmente
        horizontal=True,
        key="sifere_tipo"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    # # ── Rama AGIP desde XLS ──────────────────────────────────────────────────────
    # if tipo_sifere == "Percepciones AGIP (RentasCiudad.xls)":
    # st.markdown('<div class="card"><div class="card-label">02 · Archivo RentasCiudad (.xls / .csv)</div>', unsafe_allow_html=True)
    # uploaded_agip_xls = st.file_uploader(
    # "Subí el archivo exportado de Rentas Ciudad AGIP",
    # type=["xls", "csv"],
    # label_visibility="visible",
    # key="sifere_agip_xls"
    # )
    # st.markdown('</div>', unsafe_allow_html=True)
    #
    # st.markdown('<div class="card"><div class="card-label">03 · Datos del período</div>', unsafe_allow_html=True)
    # col_ag1, col_ag2 = st.columns(2)
    # with col_ag1:
    # cuit_agip = st.text_input("CUIT del contribuyente (sin guiones)", value="", placeholder="30631005833", key="sifere_agip_cuit")
    # with col_ag2:
    # periodo_agip = st.text_input("Período (MM/AAAA)", value="", placeholder="03/2026", key="sifere_agip_periodo")
    # st.markdown('</div>', unsafe_allow_html=True)
    #
    # st.markdown('<div class="card"><div class="card-label">03b · Excepciones de Punto de Venta (opcional)</div>', unsafe_allow_html=True)
    # st.caption(
    # "Algunos proveedores tienen PV que termina en ceros (ej: 1000, 200) y el sistema no puede detectarlo automáticamente. "
    # "Ingresá los casos especiales en formato `CUIT:PV` (uno por línea, el CUIT sin guiones)."
    # )
    # pv_overrides_raw = st.text_area(
    # "Excepciones CUIT → PV (sin guiones · sin ceros iniciales)",
    # value="",
    # placeholder="30123456789:1000\n30987654321:200\n20111222333:10",
    # height=100,
    # key="sifere_agip_pv_overrides"
    # )
    # # Parsear las excepciones → dict {cuit_sin_guiones: pv_str_zfill4}
    # pv_overrides = {}
    # for line in pv_overrides_raw.strip().splitlines():
    # line = line.strip()
    # if ':' in line:
    # parts = line.split(':', 1)
    # cuit_ov = re.sub(r'\D', '', parts[0].strip())
    # pv_ov   = parts[1].strip().lstrip('0') or '0'
    # if cuit_ov:
    # pv_overrides[cuit_ov] = pv_ov.zfill(4)
    # if pv_overrides:
    # st.info(f"✓ {len(pv_overrides)} excepción(es) cargada(s): " + ", ".join(f"{k}→{v}" for k, v in pv_overrides.items()))
    # st.markdown('</div>', unsafe_allow_html=True)
    #
    # if uploaded_agip_xls:
    # agip_filename = Path(uploaded_agip_xls.name).stem
    # st.success(f"**{uploaded_agip_xls.name}** listo para procesar")
    # st.markdown('<div class="card"><div class="card-label">04 · Generar TXT SIFERE AGIP</div>', unsafe_allow_html=True)
    #
    # if st.button("⬡  Generar SIFERE desde AGIP"):
    # if not re.match(r'^(0[1-9]|1[0-2])/\d{4}$', periodo_agip.strip()):
    # st.error("El período debe tener formato MM/AAAA (ej: 03/2026).")
    # else:
    # try:
    # with st.spinner("Leyendo archivo AGIP..."):
    # raw_agip = uploaded_agip_xls.getvalue()
    # texto_agip = raw_agip.decode('latin-1', errors='replace')
    # if texto_agip.lstrip().startswith('sep='):
    # df_agip = pd.read_csv(io.StringIO(texto_agip), sep=',', encoding='latin-1', skiprows=1, on_bad_lines='skip')
    # else:
    # df_agip = pd.read_csv(io.StringIO(texto_agip), sep=',', encoding='latin-1', on_bad_lines='skip')
    #
    # # El CSV de RentasCiudad usa el CUIT como índice; resetear
    # df_agip = df_agip.reset_index()
    # df_agip.columns = [str(c).strip() for c in df_agip.columns]
    #
    # # Columnas por posición (por encoding la col 0 es el CUIT real):
    # # 0=CUIT prov, 1=NAdher, 2=RazonSocial, 3=NroCert, 4=Norma,
    # # 5=FechaPerc, 6=TipoComp(F/C/D), 7=NroComp("A0  XXXX"),
    # # 8=FechaComp(DD/MM/YYYY), 9=MontoPercibido, 10=BaseCalculo
    # idx_cuit    = 0
    # idx_tipo    = 6
    # idx_nrocomp = 7
    # idx_fecha   = 8
    # idx_monto   = 9
    #
    # per_parts = periodo_agip.strip().split('/')
    # mes_agip  = per_parts[0].zfill(2)
    # anio_agip = per_parts[1]
    #
    # TIPO_AGIP_SIFERE = {'F': 'FA', 'f': 'FA', 'C': 'CA', 'c': 'CA', 'D': 'DA', 'd': 'DA'}
    # lineas = []
    # errores = []
    #
    # for _, fila in df_agip.iterrows():
    # try:
    # cuit_prov_raw = str(fila.iloc[idx_cuit]).strip().replace('.', '').replace('-', '')
    # nro_comp_raw  = str(fila.iloc[idx_nrocomp]).strip()
    # tipo_raw      = str(fila.iloc[idx_tipo]).strip()
    # fecha_raw     = str(fila.iloc[idx_fecha]).strip()
    # monto_raw     = fila.iloc[idx_monto]
    #
    # # Parsear "A0   711000008388283" → PV(4) + Nro(8)
    # # AGIP concatena el punto de venta (sin ceros iniciales)
    # # seguido de ceros de relleno y luego el Nro (8 dígitos).
    # # Regla: últimos 8 dígitos = Nro, el resto quitando
    # # los ceros de relleno del final = PV.
    # # EXCEPCIÓN: si el PV termina en ceros (ej: 1000) el
    # # rstrip falla → se usa el override manual si está definido.
    # partes_comp = nro_comp_raw.split()
    # if len(partes_comp) >= 2:
    # numero_largo = re.sub(r'\D', '', partes_comp[1])
    # else:
    # numero_largo = re.sub(r'\D', '', nro_comp_raw[2:])
    #
    # cuit_prov_clean_key = re.sub(r'\D', '', str(fila.iloc[idx_cuit]).strip())
    # if cuit_prov_clean_key in pv_overrides:
    # # Override manual: PV conocido, Nro = últimos 8
    # pv_sif  = pv_overrides[cuit_prov_clean_key]
    # nro_sif = numero_largo[-8:].zfill(8)
    # elif len(numero_largo) > 8:
    # nro_sif = numero_largo[-8:].zfill(8)
    # pv_raw  = numero_largo[:-8].rstrip('0') or '0'
    # pv_sif  = pv_raw[-4:].zfill(4)
    # else:
    # nro_sif = numero_largo.zfill(8)
    # pv_sif  = '0000'
    #
    #
    # tipo_sif = TIPO_AGIP_SIFERE.get(tipo_raw, 'FA')
    #
    # cuit_prov_clean = cuit_prov_raw.replace('-', '')
    # if len(cuit_prov_clean) == 11:
    # cuit_prov_fmt = f"{cuit_prov_clean[:2]}-{cuit_prov_clean[2:10]}-{cuit_prov_clean[10]}"
    # else:
    # cuit_prov_fmt = cuit_prov_clean.ljust(13)
    #
    # fecha_sif = fecha_raw if re.match(r'\d{2}/\d{2}/\d{4}', fecha_raw) else f"01/{mes_agip}/{anio_agip}"
    #
    # try:
    # monto_val = float(str(monto_raw).replace(',', '.'))
    # except Exception:
    # monto_val = 0.0
    # if monto_val == 0.0:
    # continue
    #
    # parte_entera  = int(abs(monto_val))
    # parte_decimal = f"{abs(monto_val):.2f}".split('.')[1]
    # monto_fmt = f"-{parte_entera:07d},{parte_decimal}" if tipo_sif == 'CA' else f" {parte_entera:07d},{parte_decimal}"
    #
    # linea = f"901{cuit_prov_fmt}{fecha_sif}{pv_sif}{nro_sif}{tipo_sif}{monto_fmt}"
    # lineas.append(linea)
    #
    # except Exception as ex_fila:
    # errores.append(str(ex_fila))
    # continue
    #
    # txt_agip = "\r\n".join(lineas)
    # st.success(f"✓  SIFERE AGIP generado: **{len(lineas)} líneas**")
    #
    # if errores:
    # st.warning(f"Se omitieron {len(errores)} filas con errores.")
    # with st.expander("Ver errores"):
    # for e in errores[:20]: st.text(e)
    #
    # st.markdown(f"""
    # <div class="stats-row">
    # <div class="stat-chip"><span class="stat-val">{len(df_agip)}</span><span class="stat-lbl">Registros</span></div>
    # <div class="stat-chip"><span class="stat-val">{len(lineas)}</span><span class="stat-lbl">Líneas TXT</span></div>
    # <div class="stat-chip"><span class="stat-val">901</span><span class="stat-lbl">Jurisdicción AGIP</span></div>
    # </div>
    # """, unsafe_allow_html=True)
    #
    # st.download_button(
    # label="↓  Descargar TXT SIFERE AGIP",
    # data=txt_agip.encode("latin-1", errors="replace"),
    # file_name=f"{agip_filename}_sifere_agip.txt",
    # mime="text/plain",
    # use_container_width=True,
    # )
    # except Exception as e:
    # st.error(f"Error al procesar el archivo: {str(e)}")
    # st.exception(e)
    #
    # st.markdown('</div>', unsafe_allow_html=True)
    # else:
    # st.markdown('<div style="text-align:center;padding:2rem 1rem;font-family:\'Space Mono\',monospace;font-size:0.72rem;color:#6b7280;letter-spacing:0.12em;">ESPERANDO ARCHIVO RENTAS CIUDAD · PASO 02</div>', unsafe_allow_html=True)

    # ── Rama TXT Mendez (Percepciones / Retenciones) ──────────────────────────────
    st.markdown('<div class="card"><div class="card-label">02 · Archivo fuente para SIFERE</div>', unsafe_allow_html=True)
    uploaded_sifere = st.file_uploader(
        "Arrastrá tu archivo de movimientos o hacé click para seleccionarlo",
        type=["txt", "prn"],
        label_visibility="visible",
        key="sifere_file"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_sifere:
        sifere_filename = Path(uploaded_sifere.name).stem
        st.success(f"**{uploaded_sifere.name}** listo para procesar")

        tipo_label = tipo_sifere.lower()  # "percepciones" o "retenciones"
        st.markdown(f'<div class="card"><div class="card-label">03 · Generar TXT SIFERE ({tipo_sifere})</div>', unsafe_allow_html=True)

        if st.button(f"⬡  Generar archivo SIFERE ({tipo_sifere})"):
            try:
                with st.spinner("Procesando..."):
                    raw_bytes = uploaded_sifere.getvalue()
                    content_str = raw_bytes.decode('latin-1', errors='replace')
                    movimientos, metadata = parsear_archivo(content=content_str)

                    if tipo_sifere == "Percepciones":
                        txt_sifere = generar_sifere_txt(movimientos, metadata)
                    else:
                        txt_sifere = generar_sifere_retenciones_txt(movimientos, metadata)

                st.success(f"✓  Archivo SIFERE ({tipo_sifere}) generado con éxito")

                # Stats
                st.markdown(f"""
                <div class="stats-row">
                    <div class="stat-chip">
                        <span class="stat-val">{len(movimientos)}</span>
                        <span class="stat-lbl">Movimientos</span>
                    </div>
                    <div class="stat-chip">
                        <span class="stat-val">{len(txt_sifere.splitlines())}</span>
                        <span class="stat-lbl">Líneas TXT</span>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                st.download_button(
                    label=f"↓  Descargar TXT SIFERE ({tipo_sifere})",
                    data=txt_sifere.encode("latin-1", errors="replace"),
                    file_name=f"{sifere_filename}_sifere_{tipo_label}.txt",
                    mime="text/plain",
                    use_container_width=True,
                )

            except Exception as e:
                st.error(f"Error al procesar el archivo: {str(e)}")
                st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)

    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            ESPERANDO ARCHIVO · PASO 01
        </div>
        """, unsafe_allow_html=True)



elif herramienta == TOOL_LIQUIDACIONES:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Liquidaciones Tarjeta (PDF)
    # ───────────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Archivo PDF de Liquidaciones</div>', unsafe_allow_html=True)
    uploaded_liq = st.file_uploader(
        "Arrastrá tu PDF de liquidaciones o hacé click para seleccionarlo",
        type=["pdf"],
        label_visibility="visible",
        key="liquidaciones_pdf"
    )
    formato_pdf = st.radio(
        "Formato del PDF",
        options=["Fiserv / First Data", "Santander", "Cabal"],
        index=0,
        horizontal=True,
        key="liq_formato_pdf",
        help="Fiserv: tabular con columnas $. Santander: bloques 'FECHA DE PAGO' con desglose final. "
             "Cabal: 'LIQUIDACION PARA PAGO A COMERCIOS' (débito y crédito en el mismo PDF).",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_liq:
        liq_filename = Path(uploaded_liq.name).stem
        st.success(f"**{uploaded_liq.name}** listo para procesar")

        # ─── Auto-fill desde el encabezado del PDF (sólo Santander) ───────────────
        # Si el archivo cambió, parseamos metadata y pre-cargamos los inputs vía
        # session_state. El usuario puede sobrescribir manualmente — no volvemos a
        # auto-fill en ese caso (porque el file_id ya se registró).
        sant_meta = {}
        if formato_pdf == "Santander":
            file_id = f"{uploaded_liq.name}|{uploaded_liq.size}"
            if st.session_state.get("liq_sant_last_file_id") != file_id:
                try:
                    _rd = PyPDF2.PdfReader(io.BytesIO(uploaded_liq.getvalue()))
                    _txt = "".join(p.extract_text() + "\n" for p in _rd.pages)
                    sant_meta = parsear_pdf_santander(_txt)["meta"]
                    st.session_state["liq_sant_meta"] = sant_meta
                    st.session_state["liq_sant_last_file_id"] = file_id
                    if sant_meta.get("razon_social"):
                        st.session_state["liq_contribuyente"] = sant_meta["razon_social"]
                    if sant_meta.get("periodo"):
                        st.session_state["liq_periodo"] = sant_meta["periodo"]
                except Exception:
                    sant_meta = {}
            else:
                sant_meta = st.session_state.get("liq_sant_meta", {})

        # ─── Card 02: Datos del contribuyente ──────────────────────────────────────
        st.markdown('<div class="card"><div class="card-label">02 · Datos del contribuyente</div>', unsafe_allow_html=True)
        col_a, col_b = st.columns(2)
        with col_a:
            nombre_contribuyente = st.text_input(
                "Nombre del contribuyente",
                value="",
                placeholder="Ej: Juan Pérez",
                key="liq_contribuyente"
            )
        with col_b:
            if formato_pdf == "Santander":
                # Santander emite un único resumen consolidado por tarjeta —
                # no se subdivide en Crédito/Débito.
                tipo_tarjeta = st.selectbox(
                    "Tipo de tarjeta / Entidad",
                    options=["Visa", "Mastercard", "American Express", "Maestro",
                             "Cabal", "Naranja", "First Data", "Otra"],
                    index=0,
                    key="liq_tarjeta_santander",
                )
            elif formato_pdf == "Cabal":
                # El PDF de Cabal trae débito y crédito juntos
                tipo_tarjeta = st.selectbox(
                    "Tipo de tarjeta / Entidad",
                    options=["Cabal", "Cabal Crédito", "Cabal Débito", "Otra"],
                    index=0,
                    key="liq_tarjeta_cabal",
                )
            else:
                tipo_tarjeta = st.selectbox(
                    "Tipo de tarjeta / Entidad",
                    options=["Visa Crédito", "Visa Débito", "Mastercard Crédito", "Mastercard Débito",
                             "American Express Crédito", "American Express Débito",
                             "Maestro Crédito", "Maestro Débito",
                             "Cabal Crédito", "Cabal Débito", "Naranja",
                             "First Data", "Otra"],
                    index=0,
                    key="liq_tarjeta",
                )
        # Si selecciona "Otra", mostrar text input
        if tipo_tarjeta == "Otra":
            tipo_tarjeta_custom = st.text_input(
                "Especificá el tipo de tarjeta / entidad",
                value="",
                placeholder="Ej: Mercado Pago",
                key="liq_tarjeta_custom"
            )
            tipo_tarjeta_final = tipo_tarjeta_custom.strip() if tipo_tarjeta_custom.strip() else "Otra"
        else:
            tipo_tarjeta_final = tipo_tarjeta

        periodo_liq = st.text_input(
            "Periodo (MM/AAAA)",
            value="",
            placeholder="Ej: 04/2025",
            key="liq_periodo"
        )
        if periodo_liq and not re.match(r'^(0[1-9]|1[0-2])/\d{4}$', periodo_liq):
            st.error("El periodo debe tener formato MM/AAAA (ej: 04/2025)")
        st.markdown('</div>', unsafe_allow_html=True)

        # ─── Card 03: Procesar ─────────────────────────────────────────────────────
        st.markdown('<div class="card"><div class="card-label">03 · Generar Excel de Liquidaciones</div>', unsafe_allow_html=True)

        btn_procesar = st.button("⬡  Procesar Liquidaciones")

        # ─── Botón Procesar ────────────────────────────────────────────────────────
        if btn_procesar:
            if not nombre_contribuyente.strip():
                st.warning("Ingresá el nombre del contribuyente antes de procesar.")
            elif not periodo_liq.strip():
                st.warning("Ingresá el periodo (MM/AAAA) antes de procesar.")
            elif formato_pdf == "Santander":
                # ─── Rama Santander ──────────────────────────────────────────────
                try:
                    periodo_parts = periodo_liq.strip().split("/")
                    if len(periodo_parts) == 2:
                        mes_liq = periodo_parts[0].zfill(2)
                        anio_liq = periodo_parts[1]
                        periodo_codigo = anio_liq[2:] + mes_liq
                    else:
                        periodo_codigo = "2501"

                    with st.spinner("Leyendo PDF..."):
                        reader = PyPDF2.PdfReader(io.BytesIO(uploaded_liq.getvalue()))
                        texto = "".join(p.extract_text() + "\n" for p in reader.pages)

                    with st.spinner("Extrayendo liquidaciones VISA Santander..."):
                        out = parsear_pdf_santander(texto)

                    if not out["liquidaciones"]:
                        st.error("No se encontraron bloques 'FECHA DE PAGO' en el PDF. Verificá que sea un resumen mensual VISA Santander.")
                    else:
                        meta = out["meta"]
                        # Etiquetas dinámicas con la alícuota leída del desglose
                        col_iva = f"IVA {meta['tasa_iva_label']} %"
                        col_perc_ib = f"Perc. IB {meta['tasa_perc_ib_label']} %"
                        col_sirtac = f"Ret. IB SIRTAC {meta['tasa_sirtac_label']} %"

                        df_liq = pd.DataFrame(out["liquidaciones"]).rename(columns={
                            "IVA": col_iva,
                            "Perc.IB": col_perc_ib,
                            "SIRTAC": col_sirtac,
                        })[[
                            "Fecha Pago", "Fecha Pres.", "Liquidaciones", "Detalle",
                            "Monto Presentado", "Arancel", "Serv. Costos Financieros",
                            "Servicio PAYWAY", col_iva, col_perc_ib, col_sirtac,
                            "AFIP-DGI", "Neto Percibido",
                        ]]

                        # Encabezado: usar Nro de Resumen del PDF (más identificativo que la primera liq)
                        nro_resumen_clean = (meta.get("nro_resumen") or "").lstrip("0") or "0"
                        encabezado_fc = f"FC {periodo_codigo}-{nro_resumen_clean}/A"
                        banco = "BANCO SANTANDER RIO S.A."

                        with st.spinner("Generando Excel..."):
                            output = io.BytesIO()
                            money_fmt = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
                            header_fill = PatternFill('solid', fgColor='2E7D32')
                            zebra_fill = PatternFill('solid', fgColor='C8E6C9')
                            base_iva_fill = PatternFill('solid', fgColor='E3F2FD')
                            header_font_white = Font(bold=True, size=11, color='FFFFFF')
                            center_align = Alignment(horizontal='center', vertical='center')
                            thick_side = Side(border_style='thick', color='000000')
                            no_side = Side(border_style=None)

                            def _santander_encabezado(ws):
                                ws.sheet_view.showGridLines = False
                                ws.insert_cols(1)
                                ws.column_dimensions['A'].width = 4
                                ws.insert_rows(1)
                                ws.insert_rows(2, 6)
                                merge_end = "E"
                                cabecera = [
                                    (2, f"LIQUIDACION DE TARJETA: {tipo_tarjeta_final.upper()} SANTANDER", Font(bold=True, size=14, color='FFFFFF'), header_fill),
                                    (3, nombre_contribuyente.upper(), Font(bold=True, size=11, color='2E7D32'), None),
                                    (4, encabezado_fc, Font(bold=True, size=11, color='2E7D32'), None),
                                    (5, banco, Font(italic=True, size=10, color='388E3C'), None),
                                    (6, f"PERIODO: {periodo_liq.strip()}", Font(italic=True, size=10, color='388E3C'), None),
                                ]
                                for r, val, font, fill in cabecera:
                                    ws.merge_cells(f'B{r}:{merge_end}{r}')
                                    cell = ws[f'B{r}']
                                    cell.value = val
                                    cell.font = font
                                    if fill:
                                        cell.fill = fill
                                    cell.alignment = center_align
                                for row_i in range(2, 7):
                                    for col_i in range(2, 6):
                                        c = ws.cell(row=row_i, column=col_i)
                                        t = thick_side if row_i == 2 else no_side
                                        b = thick_side if row_i == 6 else no_side
                                        l = thick_side if col_i == 2 else no_side
                                        r_ = thick_side if col_i == 5 else no_side
                                        c.border = Border(top=t, bottom=b, left=l, right=r_)

                            def formatear_hoja_liq_sant(ws, df):
                                _santander_encabezado(ws)
                                first_data_col = 2
                                last_data_col = len(df.columns) + 1
                                data_header_row = 8
                                data_start_row = 9
                                last_data_row = data_start_row + len(df) - 1
                                total_row = last_data_row + 1
                                for col_idx in range(first_data_col, last_data_col + 1):
                                    cell = ws.cell(row=data_header_row, column=col_idx)
                                    cell.font = header_font_white
                                    cell.fill = header_fill
                                    cell.alignment = center_align
                                text_cols = {2, 3, 4, 5}
                                for row_idx in range(data_start_row, last_data_row + 1):
                                    for col_idx in range(first_data_col, last_data_col + 1):
                                        cell = ws.cell(row=row_idx, column=col_idx)
                                        cell.alignment = center_align
                                        if col_idx not in text_cols and isinstance(cell.value, (int, float)):
                                            cell.number_format = money_fmt
                                    if (row_idx - data_start_row) % 2 == 0:
                                        for col_idx in range(first_data_col, last_data_col + 1):
                                            ws.cell(row=row_idx, column=col_idx).fill = zebra_fill
                                ws.merge_cells(f'B{total_row}:E{total_row}')
                                ws[f'B{total_row}'] = "TOTAL"
                                ws[f'B{total_row}'].font = Font(bold=True, size=11, color='FFFFFF')
                                ws[f'B{total_row}'].fill = header_fill
                                ws[f'B{total_row}'].alignment = center_align
                                for col_idx in range(3, 6):
                                    ws.cell(row=total_row, column=col_idx).fill = header_fill
                                for col_idx in range(6, last_data_col + 1):
                                    cell = ws.cell(row=total_row, column=col_idx)
                                    col_letter = get_column_letter(col_idx)
                                    cell.value = f"=SUM({col_letter}{data_start_row}:{col_letter}{last_data_row})"
                                    cell.number_format = money_fmt
                                    cell.font = Font(bold=True, size=10, color='FFFFFF')
                                    cell.fill = header_fill
                                    cell.alignment = center_align
                                for row_i in range(data_header_row, total_row + 1):
                                    is_special = row_i in (data_header_row, total_row)
                                    for col_i in range(first_data_col, last_data_col + 1):
                                        cell = ws.cell(row=row_i, column=col_i)
                                        t = thick_side if row_i == data_header_row else (thick_side if row_i == total_row else no_side)
                                        b = thick_side if row_i == total_row else (thick_side if row_i == data_header_row else no_side)
                                        l = thick_side if (col_i == first_data_col or is_special) else no_side
                                        r_ = thick_side if (col_i == last_data_col or is_special) else no_side
                                        cell.border = Border(top=t, bottom=b, left=l, right=r_)
                                for col_idx in range(first_data_col, last_data_col + 1):
                                    col_letter = get_column_letter(col_idx)
                                    max_len = max(
                                        len(str(ws.cell(row=r, column=col_idx).value or ''))
                                        for r in range(data_header_row, min(total_row + 1, data_header_row + 50))
                                    )
                                    ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
                                ws.column_dimensions['E'].width = max(ws.column_dimensions['E'].width, 38)
                                # ─── Resumen Impositivo (referencia las celdas de la fila TOTAL) ──
                                # NETO 21 = Arancel + SCF + PAYWAY (suma de las 3 columnas, fila TOTAL).
                                # IVA / Perc.IB / SIRTAC / AFIP-DGI = celdas TOTAL de cada columna.
                                df_cols = list(df.columns)
                                idx_arancel = df_cols.index("Arancel") + first_data_col
                                idx_scf = df_cols.index("Serv. Costos Financieros") + first_data_col
                                idx_payway = df_cols.index("Servicio PAYWAY") + first_data_col
                                idx_iva = next((i + first_data_col for i, c in enumerate(df_cols) if c.startswith("IVA ")), None)
                                idx_pib = next((i + first_data_col for i, c in enumerate(df_cols) if c.startswith("Perc. IB ")), None)
                                idx_sir = next((i + first_data_col for i, c in enumerate(df_cols) if "SIRTAC" in c), None)
                                idx_afip = (df_cols.index("AFIP-DGI") + first_data_col) if "AFIP-DGI" in df_cols else None
                                resumen = [(
                                    "NETO 21",
                                    f"={get_column_letter(idx_arancel)}{total_row}+{get_column_letter(idx_scf)}{total_row}+{get_column_letter(idx_payway)}{total_row}",
                                )]
                                if idx_iva:
                                    resumen.append(("IVA 21", f"={get_column_letter(idx_iva)}{total_row}"))
                                if idx_pib:
                                    resumen.append(("PERC. IB BS AS", f"={get_column_letter(idx_pib)}{total_row}"))
                                if idx_sir:
                                    resumen.append(("SIRTAC", f"={get_column_letter(idx_sir)}{total_row}"))
                                if idx_afip:
                                    resumen.append(("PERC. AFIP-DGI", f"={get_column_letter(idx_afip)}{total_row}"))
                                rs = total_row + 2
                                ws.merge_cells(f'B{rs}:D{rs}')
                                ws[f'B{rs}'] = "RESUMEN IMPOSITIVO"
                                ws[f'B{rs}'].font = Font(bold=True, size=11, color='FFFFFF')
                                ws[f'B{rs}'].fill = header_fill
                                ws[f'B{rs}'].alignment = center_align
                                for idx, (concepto, formula) in enumerate(resumen):
                                    r = rs + 1 + idx
                                    ws.merge_cells(f'B{r}:C{r}')
                                    ws[f'B{r}'] = concepto
                                    ws[f'B{r}'].font = Font(bold=True, size=10)
                                    ws[f'B{r}'].alignment = center_align
                                    cv = ws.cell(row=r, column=4)
                                    cv.value = formula
                                    cv.number_format = money_fmt
                                    cv.alignment = center_align
                                    if idx % 2 == 0:
                                        ws[f'B{r}'].fill = zebra_fill
                                        ws.cell(row=r, column=3).fill = zebra_fill
                                        cv.fill = zebra_fill
                                rt = rs + 1 + len(resumen)
                                ws.merge_cells(f'B{rt}:C{rt}')
                                ws[f'B{rt}'] = "TOTAL"
                                ws[f'B{rt}'].font = Font(bold=True, size=11, color='FFFFFF')
                                ws[f'B{rt}'].fill = header_fill
                                ws[f'B{rt}'].alignment = center_align
                                ws.cell(row=rt, column=3).fill = header_fill
                                ct = ws.cell(row=rt, column=4)
                                # TOTAL del resumen = IVA + Perc.IB + SIRTAC + AFIP (suma desde el segundo item, NETO 21 es base imponible).
                                ct.value = f"=SUM(D{rs+2}:D{rt-1})"
                                ct.number_format = money_fmt
                                ct.font = Font(bold=True, size=10, color='FFFFFF')
                                ct.fill = header_fill
                                ct.alignment = center_align
                                for row_i in range(rs, rt + 1):
                                    for col_i in range(2, 5):
                                        c = ws.cell(row=row_i, column=col_i)
                                        t = thick_side if row_i == rs else no_side
                                        b = thick_side if row_i == rt else no_side
                                        l = thick_side if col_i == 2 else no_side
                                        r_ = thick_side if col_i == 4 else no_side
                                        c.border = Border(top=t, bottom=b, left=l, right=r_)

                            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                                df_liq.to_excel(writer, sheet_name="Liquidaciones", index=False)
                                wb = writer.book
                                formatear_hoja_liq_sant(wb["Liquidaciones"], df_liq)

                            output.seek(0)

                        st.success(f"✓  {len(df_liq)} fechas de pago procesadas (formato Santander)")
                        n_constancia = sum(1 for v in (out.get("liquidaciones") or []) if v.get("AFIP-DGI", 0) > 0)
                        st.markdown(f"""
                        <div class="stats-row">
                            <div class="stat-chip">
                                <span class="stat-val">{len(df_liq)}</span>
                                <span class="stat-lbl">Fechas de Pago</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{n_constancia}</span>
                                <span class="stat-lbl">Con Perc. AFIP</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{len(reader.pages)}</span>
                                <span class="stat-lbl">Páginas PDF</span>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)
                        st.info(
                            f"**{nombre_contribuyente}** · {tipo_tarjeta_final} Santander · "
                            f"**{encabezado_fc}** · {banco}"
                        )
                        st.download_button(
                            label="↓  Descargar Excel de Liquidaciones",
                            data=output,
                            file_name=f"{liq_filename}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )
                except Exception as e:
                    st.error(f"Error al procesar el archivo: {str(e)}")
                    st.exception(e)
            else:
                try:
                    # Parsear periodo para el encabezado (MM/AAAA -> AAMM)
                    periodo_parts = periodo_liq.strip().split("/")
                    if len(periodo_parts) == 2:
                        mes_liq = periodo_parts[0].zfill(2)
                        anio_liq = periodo_parts[1]
                        periodo_codigo = anio_liq[2:] + mes_liq  # AAMM
                    else:
                        mes_liq = "01"
                        anio_liq = "2025"
                        periodo_codigo = "2501"

                    with st.spinner("Leyendo PDF..."):
                        reader = PyPDF2.PdfReader(io.BytesIO(uploaded_liq.getvalue()))
                        texto = "".join(page.extract_text() + "\n" for page in reader.pages)
                        texto_lines = texto.splitlines()

                    with st.spinner("Extrayendo movimientos..."):
                        capturar = False
                        movimientos = []
                        movimiento = {}
                        if formato_pdf == "Cabal":
                            # Cabal: una fila por liquidación con los mismos nombres de columna
                            # que el clasificador del Resumen Impositivo (ver parsear_pdf_cabal)
                            movimientos, banco = parsear_pdf_cabal(texto)
                            texto_lines = []
                        else:
                            # Extraer nombre del banco de la segunda línea del PDF
                            banco = texto_lines[1] if len(texto_lines) > 1 else "Banco desconocido"

                        for linea in texto_lines:
                            if "F.de Pago" in linea:
                                cbu_match = re.search(r"\d{1,3}(\.\d{3})*,\d+\-?\s+(\d+)", linea)
                                if cbu_match:
                                    # Línea de cierre con datos reales de pago → guardar movimiento
                                    capturar = False
                                    todas_fechas = re.findall(r"(\d{2}/\d{2}/\d{4})", linea)
                                    fecha_pres = todas_fechas[0] if len(todas_fechas) >= 1 else "No se encontró fecha"
                                    fecha_pago = todas_fechas[-1] if len(todas_fechas) >= 2 else fecha_pres
                                    movimiento["Liquidacion"] = round(float(cbu_match.group(2)))
                                    movimiento["Fecha Pago"] = fecha_pago
                                    movimiento["Fecha Pres."] = fecha_pres
                                    if movimiento.get("Liquidacion"):
                                        movimientos.append(movimiento.copy())
                                        movimiento = {}
                                    capturar = True  # Activar captura para el bloque siguiente
                                else:
                                    # Línea de encabezado de bloque (sin datos de pago) → activar captura
                                    capturar = True
                                continue  # No procesar líneas F.de Pago como dato

                            if "VENTAS" in linea or "QR" in linea or "AJUSTE" in linea or "ACREDITACIONES PAGO QRD" in linea:
                                capturar = True

                            if capturar:
                                partes = linea.split("$")
                                if len(partes) > 1:
                                    concepto_raw = partes[0].strip()
                                    # Limpiar el +/- del final del nombre del concepto (notación del formato)
                                    concepto = concepto_raw.rstrip("+-").strip()
                                    # Signo: "+" al final del concepto = crédito/reversa = negativo
                                    #        "-" al final del concepto = deducción normal = positivo
                                    #        "-" en el valor (formato original FISERV) = negativo
                                    #        EXCEPCION: una venta ("VENTAS...+") es un alta, no una
                                    #        reversa, y debe permanecer positiva.
                                    es_negativo = ("-" in partes[1]) or (
                                        concepto_raw.endswith("+") and not concepto.upper().startswith("VENTAS")
                                    )
                                    valor = partes[1].strip().replace("Fecha", "").replace("-", "").replace(".", "").replace(",", ".")
                                    if "/" not in valor:
                                        try:
                                            num_val = round(float(valor), 2) * (-1 if es_negativo else 1)
                                            if "ACREDITACIONES PAGO QRD" in concepto:
                                                num_val = -abs(num_val)

                                            # Sumar si el concepto ya existe en el movimiento
                                            if concepto in movimiento and isinstance(movimiento[concepto], (int, float)):
                                                movimiento[concepto] += num_val
                                            else:
                                                movimiento[concepto] = num_val
                                        except ValueError:
                                            continue
                                    else:
                                        movimiento[concepto] = partes[1]

                    if not movimientos:
                        st.error(f"No se encontraron liquidaciones en el PDF. Verificá que el formato elegido ({formato_pdf}) sea el del archivo.")
                    else:
                        with st.spinner("Generando Excel..."):
                            df_total = pd.DataFrame(movimientos).fillna(0)
                            
                            # Integrar ACREDITACIONES PAGO QRD a QR RETENCION IIBB
                            col_acred = next((c for c in df_total.columns if "ACREDITACIONES PAGO QRD" in c), None)
                            col_qr_ret = next((c for c in df_total.columns if "QR" in c and "RETENCION" in c and "IIBB" in c), None)
                            
                            if col_acred:
                                if col_qr_ret:
                                    df_total[col_qr_ret] += df_total[col_acred]
                                else:
                                    df_total["QR RETENCION IIBB"] = df_total[col_acred]

                            # CARGO TERMINAL FISERV queda en Liquidaciones (gasto exento del resumen), no en QR
                            columnas_qr = [
                                col for col in df_total.columns
                                if (col.upper().startswith("QR") or "FISERV" in col.upper())
                                and "CARGO TERMINAL" not in col.upper()
                            ]
                            df_qr = df_total[df_total[columnas_qr].sum(axis=1) != 0][["Fecha Pago", "Fecha Pres.", "Liquidacion"] + columnas_qr] if columnas_qr else None
                            columnas_ajuste = [col for col in df_total.columns if "AJUSTE" in col]
                            df_ajuste = df_total[df_total[columnas_ajuste].sum(axis=1) != 0][["Fecha Pago", "Fecha Pres.", "Liquidacion"] + columnas_ajuste] if columnas_ajuste else None

                            df_movimientos = df_total.drop(columns=columnas_qr + columnas_ajuste)
                            columnas_importe_neto = [col for col in df_movimientos.columns if "IMPORTE NETO" in col]
                            columnas_ventas = [col for col in df_movimientos.columns if col.startswith("VENTAS")]
                            columnas_restantes = [col for col in df_movimientos.columns if col not in columnas_importe_neto + columnas_ventas + ["Fecha Pago", "Fecha Pres.", "Liquidacion"]]
                            df_movimientos = df_movimientos[["Fecha Pago", "Fecha Pres.", "Liquidacion"] + columnas_restantes + columnas_importe_neto + columnas_ventas]

                            # Obtener primer numero de liquidacion
                            primer_liq = str(int(df_movimientos["Liquidacion"].iloc[0])) if len(df_movimientos) > 0 else "0"
                            encabezado_fc = f"FC {periodo_codigo}-{primer_liq}/A"

                            # CUIT First Data (hardcoded, no aparece en extractos)
                            CUIT_FIRST_DATA = "30-52221156-3"

                            output = io.BytesIO()
                            border = Border(
                                left=Side(border_style="thin"), right=Side(border_style="thin"),
                                top=Side(border_style="thin"), bottom=Side(border_style="thin")
                            )
                            money_fmt = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
                            # Colores VERDES
                            header_fill = PatternFill('solid', fgColor='2E7D32')
                            zebra_fill = PatternFill('solid', fgColor='C8E6C9')
                            header_font_white = Font(bold=True, size=11, color='FFFFFF')
                            center_align = Alignment(horizontal='center', vertical='center')

                            avisos_liq = []

                            def formatear_hoja_liq(ws, df_hoja, columnas_ignorar, titulo_encabezado=None, nombre_entidad="", mostrar_resumen=True):
                                # Ocultar líneas de cuadrícula
                                ws.sheet_view.showGridLines = False

                                # Insertar columna vacía al principio como separador visual
                                ws.insert_cols(1)
                                ws.column_dimensions['A'].width = 4  # Ancho para espaciado visual

                                # Insertar fila vacía al principio como separador visual
                                ws.insert_rows(1)

                                n_cols = len(df_hoja.columns)
                                # Offset +1 por la columna espaciadora
                                col_offset = 1
                                first_data_col = 1 + col_offset  # Columna B
                                last_data_col = n_cols + col_offset  # Última columna de datos

                                # Encabezado: filas de titulo
                                if titulo_encabezado:
                                    ws.insert_rows(2, 6)  # 5 filas de encabezado + 1 en blanco (después de fila vacía)

                                    # 4 columnas para el encabezado (B:E)
                                    merge_end = get_column_letter(first_data_col + 3)  # 4 columnas desde B

                                    # Fila 2: LIQUIDACION DE TARJETA: (tarjeta)
                                    ws.merge_cells(f'B2:{merge_end}2')
                                    ws['B2'] = f"LIQUIDACION DE TARJETA: {tipo_tarjeta_final.upper()}"
                                    ws['B2'].font = Font(bold=True, size=14, color='FFFFFF')
                                    ws['B2'].fill = header_fill
                                    ws['B2'].alignment = center_align

                                    # Fila 3: Contribuyente
                                    ws.merge_cells(f'B3:{merge_end}3')
                                    ws['B3'] = nombre_contribuyente.upper()
                                    ws['B3'].font = Font(bold=True, size=11, color='2E7D32')
                                    ws['B3'].alignment = center_align

                                    # Fila 4: Comprobante (AAMM-NroLiq/A)
                                    ws.merge_cells(f'B4:{merge_end}4')
                                    ws['B4'] = titulo_encabezado
                                    ws['B4'].font = Font(bold=True, size=11, color='2E7D32')
                                    ws['B4'].alignment = center_align

                                    # Fila 5: Entidad bancaria
                                    ws.merge_cells(f'B5:{merge_end}5')
                                    entidad_display = nombre_entidad if nombre_entidad else banco
                                    ws['B5'] = entidad_display
                                    ws['B5'].font = Font(italic=True, size=10, color='388E3C')
                                    ws['B5'].alignment = center_align

                                    # Fila 6: Periodo
                                    ws.merge_cells(f'B6:{merge_end}6')
                                    ws['B6'] = f"PERIODO: {periodo_liq.strip()}"
                                    ws['B6'].font = Font(italic=True, size=10, color='388E3C')
                                    ws['B6'].alignment = center_align

                                    # ─── Borde negro intenso externo en el encabezado (filas 2-6, cols B:merge_end) ───
                                    thick_side = Side(border_style='thick', color='000000')
                                    no_side = Side(border_style=None)
                                    merge_end_idx = first_data_col + 3
                                    for row_i in range(2, 7):
                                        for col_i in range(first_data_col, merge_end_idx + 1):
                                            cell = ws.cell(row=row_i, column=col_i)
                                            t = thick_side if row_i == 2 else no_side
                                            b = thick_side if row_i == 6 else no_side
                                            l = thick_side if col_i == first_data_col else no_side
                                            r = thick_side if col_i == merge_end_idx else no_side
                                            cell.border = Border(top=t, bottom=b, left=l, right=r)

                                    # Fila 7: en blanco (separador)
                                    data_header_row = 8
                                    data_start_row = 9
                                else:
                                    data_header_row = 2
                                    data_start_row = 3

                                # Ajustar columnas_ignorar con offset (B=col2, C=col3, etc.)
                                columnas_ignorar_offset = [get_column_letter(ord(c) - ord('A') + 1 + col_offset) for c in columnas_ignorar]

                                # Estilo de encabezados de columna
                                for col_idx in range(first_data_col, last_data_col + 1):
                                    cell = ws.cell(row=data_header_row, column=col_idx)
                                    cell.font = header_font_white
                                    cell.fill = header_fill
                                    cell.alignment = center_align
                                    cell.border = border

                                # Estilo de datos (sin bordes internos)
                                last_data_row = data_start_row + len(df_hoja) - 1
                                for row_idx in range(data_start_row, last_data_row + 1):
                                    for col_idx in range(first_data_col, last_data_col + 1):
                                        cell = ws.cell(row=row_idx, column=col_idx)
                                        cell.alignment = center_align
                                        if cell.column_letter not in columnas_ignorar_offset:
                                            if isinstance(cell.value, (int, float)):
                                                cell.number_format = money_fmt
                                    # Zebra verde
                                    if (row_idx - data_start_row) % 2 == 0:
                                        for col_idx in range(first_data_col, last_data_col + 1):
                                            ws.cell(row=row_idx, column=col_idx).fill = zebra_fill

                                # Fila TOTAL
                                total_row = last_data_row + 1
                                fc = first_data_col
                                fc_letter = get_column_letter(fc)
                                fc2_letter = get_column_letter(fc + 2)  # incluye Fecha Pago, Fecha Pres. y Nro Liquidacion
                                ws.merge_cells(f'{fc_letter}{total_row}:{fc2_letter}{total_row}')
                                ws[f'{fc_letter}{total_row}'] = "TOTAL"
                                ws[f'{fc_letter}{total_row}'].font = Font(bold=True, size=11, color='FFFFFF')
                                ws[f'{fc_letter}{total_row}'].fill = header_fill
                                ws[f'{fc_letter}{total_row}'].alignment = center_align
                                ws.cell(row=total_row, column=fc + 1).fill = header_fill
                                ws.cell(row=total_row, column=fc + 2).fill = header_fill

                                # SUM desde fc+3 en adelante (saltando Fecha Pago, Fecha Pres. y Nro Liquidacion)
                                for col_idx in range(fc + 3, last_data_col + 1):
                                    cell = ws.cell(row=total_row, column=col_idx)
                                    col_letter = get_column_letter(col_idx)
                                    cell.value = f"=SUM({col_letter}{data_start_row}:{col_letter}{last_data_row})"
                                    cell.number_format = money_fmt
                                    cell.font = Font(bold=True, size=10, color='FFFFFF')
                                    cell.fill = header_fill
                                    cell.alignment = center_align

                                # ─── Borde negro intenso externo + verticales en header y total ───
                                thick_side = Side(border_style='thick', color='000000')
                                no_side = Side(border_style=None)
                                for row_i in range(data_header_row, total_row + 1):
                                    is_header = (row_i == data_header_row)
                                    is_total = (row_i == total_row)
                                    is_special_row = is_header or is_total
                                    for col_i in range(first_data_col, last_data_col + 1):
                                        cell = ws.cell(row=row_i, column=col_i)
                                        t = thick_side if is_header else (thick_side if is_total else no_side)
                                        b = thick_side if is_total else (thick_side if is_header else no_side)
                                        # Verticales thick en header y total, solo extremos en datos
                                        l = thick_side if (col_i == first_data_col or is_special_row) else no_side
                                        r = thick_side if (col_i == last_data_col or is_special_row) else no_side
                                        cell.border = Border(top=t, bottom=b, left=l, right=r)

                                # Auto-ajustar columnas (solo las de datos)
                                for col_idx in range(first_data_col, last_data_col + 1):
                                    col_letter = get_column_letter(col_idx)
                                    max_len = max(
                                        len(str(ws.cell(row=r, column=col_idx).value or ''))
                                        for r in range(data_header_row, min(total_row + 1, data_header_row + 50))
                                    )
                                    ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

                                # ─── CARGO TERMINAL y ACREDITACIONES highlight (siempre) ───────────────────
                                cols_hoja = list(df_hoja.columns)
                                cargo_terminal_cols = []
                                acreditaciones_cols = []
                                for i, col in enumerate(cols_hoja):
                                    real_col = i + 1 + col_offset  # +1 por offset de columna espaciadora
                                    if "CARGO TERMINAL" in col.upper():
                                        cargo_terminal_cols.append((real_col, get_column_letter(real_col)))
                                    if "ACREDITACIONES PAGO QRD" in col.upper():
                                        acreditaciones_cols.append((real_col, get_column_letter(real_col)))

                                yellow_fill = PatternFill('solid', fgColor='FFD600')
                                for col_idx_ct, col_letter_ct in cargo_terminal_cols:
                                    hdr_cell = ws.cell(row=data_header_row, column=col_idx_ct)
                                    hdr_cell.fill = PatternFill('solid', fgColor='FF6F00')
                                    hdr_cell.font = Font(bold=True, size=11, color='FFFFFF')
                                    from openpyxl.comments import Comment
                                    hdr_cell.comment = Comment("ATENCION: Cargo terminal detectado", "Sistema")
                                    for row_idx in range(data_start_row, total_row + 1):
                                        ws.cell(row=row_idx, column=col_idx_ct).fill = yellow_fill

                                for col_idx_ac, col_letter_ac in acreditaciones_cols:
                                    hdr_cell = ws.cell(row=data_header_row, column=col_idx_ac)
                                    hdr_cell.fill = yellow_fill
                                    hdr_cell.font = Font(bold=True, size=11, color='000000')
                                    for row_idx in range(data_start_row, total_row + 1):
                                        ws.cell(row=row_idx, column=col_idx_ac).fill = yellow_fill

                                # ─── Tabla resumen de impuestos (solo Liquidaciones) ──────
                                if mostrar_resumen:
                                    iva21_col_letters = []
                                    iva105_col_letters = []
                                    perc_iva_col_letters = []
                                    perc_iibb_col_letters = []
                                    sirtac_col_letters = []
                                    cargo_terminal_col_letters = []
                                    ventas_col_letters = []
                                    neto_pagos_col_letters = []

                                    for i, col in enumerate(cols_hoja):
                                        col_upper = col.upper()
                                        col_letter = get_column_letter(i + 1 + col_offset)
                                        # "PER B.A.I.BR.DN.01/04" = Percepción IIBB Bs.As. (no dice "PERC")
                                        tiene_perc = "PERC" in col_upper or col_upper.startswith("PER ")
                                        if "IVA" in col_upper and not tiene_perc:
                                            if "IVA RI" in col_upper or ("10,50" not in col and "10.50" not in col):
                                                iva21_col_letters.append(col_letter)
                                            else:
                                                iva105_col_letters.append(col_letter)
                                        if tiene_perc and "IVA" in col_upper:
                                            perc_iva_col_letters.append(col_letter)
                                        elif (tiene_perc or "I.BR" in col_upper or "ING.BR" in col_upper) \
                                                and "IVA" not in col_upper and "SIRTAC" not in col_upper:
                                            perc_iibb_col_letters.append(col_letter)
                                        if "SIRTAC" in col_upper:
                                            sirtac_col_letters.append(col_letter)
                                        if "CARGO TERMINAL" in col_upper:
                                            cargo_terminal_col_letters.append(col_letter)
                                        if col_upper.startswith("VENTAS"):
                                            ventas_col_letters.append(col_letter)
                                        if "IMPORTE NETO" in col_upper:
                                            neto_pagos_col_letters.append(col_letter)

                                    tr = total_row
                                    letra_a_col = {
                                        get_column_letter(i + 1 + col_offset): c for i, c in enumerate(cols_hoja)
                                    }

                                    # Conceptos que se descuentan del Importe Neto pero viven en las hojas
                                    # QR (First Data, comprobante aparte) y AJUSTE: no van al resumen, pero
                                    # hay que restarlos de Ventas − Neto para que el AJUST RED no los absorba.
                                    otras_hojas = []  # (nombre hoja, df, columnas de importe)
                                    if df_qr is not None:
                                        otras_hojas.append(("QR", df_qr, columnas_qr))
                                    if df_ajuste is not None:
                                        otras_hojas.append(("AJUSTE", df_ajuste, columnas_ajuste))

                                    def _otras(sufijo=None, df_sub=None):
                                        """Devuelve (expresión Excel, valor Python) de lo que se fue a QR/AJUSTE.
                                        Con `sufijo` filtra por Fecha Pres. (cuadro del mes anterior)."""
                                        partes, total_py = [], 0.0
                                        for hoja, df_o, cols_o in otras_hojas:
                                            ini_o = 9  # mismas filas que formatear_hoja_liq con encabezado
                                            fin_o = ini_o + len(df_o) - 1
                                            for j, c_o in enumerate(cols_o):
                                                l_o = get_column_letter(5 + j)  # B,C,D = Fecha Pago/Pres./Liq
                                                if sufijo:
                                                    partes.append(
                                                        f"SUMIF('{hoja}'!$C${ini_o}:$C${fin_o},\"*{sufijo}\","
                                                        f"'{hoja}'!{l_o}{ini_o}:{l_o}{fin_o})"
                                                    )
                                                else:
                                                    partes.append(f"'{hoja}'!{l_o}{fin_o + 1}")
                                        if df_sub is not None and otras_hojas:
                                            cols_all = [c for _, _, cs in otras_hojas for c in cs]
                                            total_py = float(df_total.loc[df_sub.index, cols_all].to_numpy().sum())
                                        return "+".join(partes), total_py

                                    def _armar_items(ref, df_sub, val_col, primera_fila, otras=("", 0.0)):
                                        """Arma (concepto, fórmula) del resumen. `ref(letras)` devuelve la expresión
                                        Excel que suma esas columnas; `df_sub` son las filas que abarca (para decidir
                                        el AJUST RED en Python)."""
                                        def _suma_py(letras):
                                            return float(sum(df_sub[letra_a_col[l]].sum() for l in letras))

                                        def _hay(letras):
                                            # Omite renglones en cero (ej. sin IVA 10.5 en el mes anterior)
                                            return bool(letras) and round(abs(_suma_py(letras)), 2) != 0

                                        items = []
                                        if _hay(iva21_col_letters):
                                            r_ = ref(iva21_col_letters)
                                            items.append(("NETO 21", f"=ABS({r_})/0.21"))
                                            items.append(("IVA 21", f"=ABS({r_})"))
                                        if _hay(iva105_col_letters):
                                            r_ = ref(iva105_col_letters)
                                            items.append(("NETO 10.5", f"=ABS({r_})/0.105"))
                                            items.append(("IVA 10.5", f"=ABS({r_})"))
                                        if _hay(perc_iva_col_letters):
                                            items.append(("PERC. IVA", f"=ABS({ref(perc_iva_col_letters)})"))
                                        if _hay(sirtac_col_letters):
                                            items.append(("SIRTAC", f"=ABS({ref(sirtac_col_letters)})"))
                                        if _hay(perc_iibb_col_letters):
                                            items.append(("PERC. IIBB", f"=ABS({ref(perc_iibb_col_letters)})"))
                                        if _hay(cargo_terminal_col_letters):
                                            items.append(("EXENTO (CARGO TERMINAL)", f"=ABS({ref(cargo_terminal_col_letters)})"))

                                        # ─── AJUST RED: el resumen debe cuadrar con Ventas − Importe Neto ───
                                        # (NETO 21 / NETO 10.5 salen de IVA/alícuota y pueden diferir en centavos)
                                        diff_py = 0.0
                                        if items and ventas_col_letters and neto_pagos_col_letters:
                                            iva21_py = abs(_suma_py(iva21_col_letters))
                                            iva105_py = abs(_suma_py(iva105_col_letters))
                                            resumen_py = (
                                                iva21_py / 0.21 + iva21_py
                                                + iva105_py / 0.105 + iva105_py
                                                + abs(_suma_py(perc_iva_col_letters))
                                                + abs(_suma_py(sirtac_col_letters))
                                                + abs(_suma_py(perc_iibb_col_letters))
                                                + abs(_suma_py(cargo_terminal_col_letters))
                                            )
                                            otras_expr, otras_py = otras
                                            desc_py = _suma_py(ventas_col_letters) - _suma_py(neto_pagos_col_letters) - otras_py
                                            diff_py = round(desc_py - resumen_py, 2)
                                            if abs(diff_py) >= 0.01:
                                                vl = get_column_letter(val_col)
                                                ultima = primera_fila + len(items) - 1
                                                resta_otras = f"-({otras_expr})" if otras_expr else ""
                                                items.append((
                                                    "AJUST RED",
                                                    f"=({ref(ventas_col_letters)})-({ref(neto_pagos_col_letters)})"
                                                    f"{resta_otras}-SUM({vl}{primera_fila}:{vl}{ultima})",
                                                ))
                                        return items, diff_py

                                    def _escribir_resumen(items, titulo, col_ini, fila_ini):
                                        """Escribe un cuadro de resumen de 3 columnas (concepto en 2, valor en 1)."""
                                        merge_a = get_column_letter(col_ini)
                                        merge_b = get_column_letter(col_ini + 1)
                                        val_col = col_ini + 2
                                        val_col_letter = get_column_letter(val_col)
                                        ws.merge_cells(f'{merge_a}{fila_ini}:{val_col_letter}{fila_ini}')
                                        ws[f'{merge_a}{fila_ini}'] = titulo
                                        ws[f'{merge_a}{fila_ini}'].font = Font(bold=True, size=11, color='FFFFFF')
                                        ws[f'{merge_a}{fila_ini}'].fill = header_fill
                                        ws[f'{merge_a}{fila_ini}'].alignment = center_align

                                        for idx, (concepto, formula) in enumerate(items):
                                            r = fila_ini + 1 + idx
                                            ws.merge_cells(f'{merge_a}{r}:{merge_b}{r}')
                                            ws[f'{merge_a}{r}'] = concepto
                                            ws[f'{merge_a}{r}'].font = Font(bold=True, size=10)
                                            ws[f'{merge_a}{r}'].alignment = center_align
                                            cell_val = ws.cell(row=r, column=val_col)
                                            cell_val.value = formula
                                            cell_val.number_format = money_fmt
                                            cell_val.alignment = center_align
                                            if idx % 2 == 0:
                                                ws[f'{merge_a}{r}'].fill = zebra_fill
                                                ws.cell(row=r, column=col_ini + 1).fill = zebra_fill
                                                cell_val.fill = zebra_fill

                                        # Fila TOTAL del resumen
                                        r_total = fila_ini + 1 + len(items)
                                        ws.merge_cells(f'{merge_a}{r_total}:{merge_b}{r_total}')
                                        ws[f'{merge_a}{r_total}'] = "TOTAL"
                                        ws[f'{merge_a}{r_total}'].font = Font(bold=True, size=11, color='FFFFFF')
                                        ws[f'{merge_a}{r_total}'].fill = header_fill
                                        ws[f'{merge_a}{r_total}'].alignment = center_align
                                        ws.cell(row=r_total, column=col_ini + 1).fill = header_fill
                                        cell_total = ws.cell(row=r_total, column=val_col)
                                        cell_total.value = f"=SUM({val_col_letter}{fila_ini + 1}:{val_col_letter}{r_total - 1})"
                                        cell_total.number_format = money_fmt
                                        cell_total.font = Font(bold=True, size=10, color='FFFFFF')
                                        cell_total.fill = header_fill
                                        cell_total.alignment = center_align

                                        # ─── Borde negro intenso externo ───
                                        thick_side = Side(border_style='thick', color='000000')
                                        no_side = Side(border_style=None)
                                        for row_i in range(fila_ini, r_total + 1):
                                            for col_i in range(col_ini, val_col + 1):
                                                cell = ws.cell(row=row_i, column=col_i)
                                                t = thick_side if row_i == fila_ini else no_side
                                                b = thick_side if row_i == r_total else no_side
                                                l = thick_side if col_i == col_ini else no_side
                                                r_s = thick_side if col_i == val_col else no_side
                                                cell.border = Border(top=t, bottom=b, left=l, right=r_s)

                                    resumen_start = total_row + 2

                                    # ─── Resumen Impositivo (total de la hoja) ───
                                    resumen_items, diff_total = _armar_items(
                                        lambda letras: "+".join(f"{l}{tr}" for l in letras),
                                        df_hoja, first_data_col + 2, resumen_start + 1,
                                        otras=_otras(df_sub=df_hoja),
                                    )
                                    if abs(diff_total) > 1:
                                        avisos_liq.append(
                                            f"El Resumen Impositivo no cuadra por $ {diff_total:,.2f} contra "
                                            f"Ventas − Importe Neto: puede haber un concepto sin clasificar "
                                            f"(quedó en AJUST RED)."
                                        )
                                    if resumen_items:
                                        _escribir_resumen(resumen_items, "RESUMEN IMPOSITIVO", first_data_col, resumen_start)

                                    # ─── Resumen Impositivo del MES ANTERIOR (Fecha Pres. del mes previo al período) ───
                                    try:
                                        _mm, _aaaa = (int(x) for x in periodo_liq.strip().split("/"))
                                        _mm_ant, _aaaa_ant = (12, _aaaa - 1) if _mm == 1 else (_mm - 1, _aaaa)
                                        sufijo_ant = f"/{_mm_ant:02d}/{_aaaa_ant}"
                                    except ValueError:
                                        sufijo_ant = None
                                    if sufijo_ant and "Fecha Pres." in df_hoja.columns:
                                        mask_ant = df_hoja["Fecha Pres."].astype(str).str.strip().str.endswith(sufijo_ant)
                                        if mask_ant.any():
                                            pres_letter = get_column_letter(first_data_col + 1)
                                            rango_pres = f"${pres_letter}${data_start_row}:${pres_letter}${last_data_row}"

                                            def _ref_ant(letras):
                                                return "+".join(
                                                    f'SUMIF({rango_pres},"*{sufijo_ant}",{l}{data_start_row}:{l}{last_data_row})'
                                                    for l in letras
                                                )

                                            col_ant = first_data_col + 4  # deja una columna libre a la derecha del resumen
                                            items_ant, diff_ant = _armar_items(
                                                _ref_ant, df_hoja[mask_ant], col_ant + 2, resumen_start + 1,
                                                otras=_otras(sufijo=sufijo_ant, df_sub=df_hoja[mask_ant]),
                                            )
                                            if items_ant:
                                                _escribir_resumen(
                                                    items_ant,
                                                    f"RESUMEN IMPOSITIVO MES ANTERIOR ({sufijo_ant[1:]}) · {int(mask_ant.sum())} liq.",
                                                    col_ant, resumen_start,
                                                )
                                            if abs(diff_ant) > 1:
                                                avisos_liq.append(
                                                    f"El Resumen del mes anterior no cuadra por $ {diff_ant:,.2f} "
                                                    f"contra Ventas − Importe Neto (quedó en AJUST RED)."
                                                )

                            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                                df_movimientos.to_excel(writer, sheet_name="Liquidaciones", index=False)
                                if df_qr is not None:
                                    df_qr.to_excel(writer, sheet_name="QR", index=False)
                                if df_ajuste is not None:
                                    df_ajuste.to_excel(writer, sheet_name="AJUSTE", index=False)

                                # Formatear hojas
                                wb = writer.book
                                formatear_hoja_liq(wb["Liquidaciones"], df_movimientos, ["A", "B", "C"], encabezado_fc, banco, mostrar_resumen=True)
                                if df_qr is not None:
                                    formatear_hoja_liq(wb["QR"], df_qr, ["A", "B", "C"], encabezado_fc, "First Data", mostrar_resumen=False)
                                if df_ajuste is not None:
                                    formatear_hoja_liq(wb["AJUSTE"], df_ajuste, ["A", "B", "C"], encabezado_fc, banco, mostrar_resumen=False)

                            output.seek(0)

                        st.success("✓  Liquidaciones procesadas con éxito")
                        for _aviso in avisos_liq:
                            st.warning(f"⚠ {_aviso}")

                        # Stats
                        st.markdown(f"""
                        <div class="stats-row">
                            <div class="stat-chip">
                                <span class="stat-val">{len(movimientos)}</span>
                                <span class="stat-lbl">Liquidaciones</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{len(columnas_qr)}</span>
                                <span class="stat-lbl">Cols. QR</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{len(columnas_ajuste)}</span>
                                <span class="stat-lbl">Cols. Ajuste</span>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)

                        st.info(
                            f"**{nombre_contribuyente}** · {tipo_tarjeta_final} · "
                            f"**{encabezado_fc}** · {banco} · "
                            f"{len(reader.pages)} páginas"
                        )

                        st.download_button(
                            label="↓  Descargar Excel de Liquidaciones",
                            data=output,
                            file_name=f"{liq_filename}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

                except Exception as e:
                    st.error(f"Error al procesar el archivo: {str(e)}")
                    st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)

    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            ESPERANDO ARCHIVO PDF · PASO 01
        </div>
        """, unsafe_allow_html=True)


elif herramienta == TOOL_ARBA:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Archivo Percepciones ARBA
    # ───────────────────────────────────────────────────────────────────────────────
    st.info("""
    **🔗 Diseños de Registro Oficiales ARBA (ARWeb)**
    * [Ver Formato para Percepciones (PDF)](https://www.arba.gov.ar/archivos/Publicaciones/Nuevo%20Disenio%20de%20Registro%20ARWeb%20Prod..pdf)
    * [Ver Formato para Retenciones (HTML)](https://www.arba.gov.ar/archivos/Tramites/Diseno-de-registros-de-lotes-de-importacion-A-122R.html)
    """)
    
    st.markdown('<div class="card"><div class="card-label">00 · Tipo de Presentación</div>', unsafe_allow_html=True)
    tipo_presentacion_arba = st.radio(
        "Seleccioná el régimen a declarar:",
        ["Percepciones", "Retenciones"],
        index=0,
        horizontal=True,
        key="arba_tipo"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="card"><div class="card-label">01 · Archivo fuente (Mendez o Excel)</div>', unsafe_allow_html=True)
    
    with st.expander("ℹ️ ¿Cómo debe estar estructurado el Excel?"):
        if "Retenciones" in tipo_presentacion_arba:
            st.markdown("""
            Para la importación de **Retenciones** (diseño A-122R), el archivo debe contener estas columnas (el orden no importa,
            con o sin tildes; se lee la primera hoja y se saltean los renglones sin CUIT o sin fecha, como el TOTAL):
            - **Fecha**: Fecha de la retención (ej: `DD/MM/YYYY` o `YYYY-MM-DD`).
            - **Nro. comprobante**: (o "Transacción", "ID") Número de la retención. Si es corto (hasta 7 dígitos) se arma
              período + comprobante (ej: 1431 → `00000020261110001431`); si es largo se usa tal cual (máx. 20 dígitos).
            - **CUIT retenido**: (o "CUIT") CUIT del contribuyente retenido (con o sin guiones).
            - **Alícuota**: (o "Tasa") En porcentaje (`0.90`) o en decimal (`0.009`).
            - **Base imponible**: (o "Neto", "Base") Monto imponible sobre el que se retiene.
            - **Retención**: (o "Importe") Monto retenido (se usa para confirmar la alícuota).
            - **Sucursal**: (opcional, o "PV", "Suc") Si no está, se usa `00001`.
            """)
        else:
            st.markdown("""
            Si vas a cargar un Excel para convertirlo al TXT de ARBA, el sistema buscará las siguientes columnas (el orden no importa,
            con o sin tildes; se lee la primera hoja y se saltean los renglones sin CUIT o sin fecha, como el TOTAL):
            - **Fecha percepción**: (o "Fecha") ej: `DD/MM/YYYY` o `YYYY-MM-DD`. Tiene que ser del período declarado.
            - **Fecha emisión**: Sólo método Percibido (P7). Fecha de la factura; si falta, se usa la de percepción.
            - **Tipo comprobante**: (o "Tipo") `FC`/`F` factura, `NC`/`C` nota de crédito, `ND`/`D` nota de débito, `RC`/`R` recibo,
              `NV`/`V` nota de venta, `FCE`/`E`, `NCE`/`H`, `NDE`/`I` (electrónicos de crédito MiPyME).
            - **Letra**: Letra del comprobante (ej: `A`, `B`). Si falta, `A`.
            - **Punto de venta**: (o "Sucursal", "PV").
            - **Nro. comprobante**: (o "Número") Número del comprobante.
            - **CUIT**: CUIT del cliente percibido (con o sin guiones).
            - **Base imponible**: (o "Neto") Monto base sobre el que se aplicó la alícuota.
            - **Alícuota**: (o "Tasa") En porcentaje (`1.50`) o en decimal (`0.015`).
            - **Percepción**: (o "Importe") Monto percibido.

            Las notas de crédito (`NC` y `NCE`) se informan con montos negativos: si en el Excel están en positivo, la app les pone el signo.

            **Método** (diseño ARBA desde 03/2026): **Devengado (D7)** es mensual, 71 caracteres por renglón;
            **Percibido (P7)** es mensual o quincenal, 81 caracteres (agrega la fecha de emisión).
            """)

    if "Retenciones" in tipo_presentacion_arba:
        _plantilla_label, _plantilla_data, _plantilla_nombre = (
            "Retenciones", crear_plantilla_retenciones_arba, "Plantilla_retenciones_ARBA.xlsx")
    else:
        _plantilla_label, _plantilla_data, _plantilla_nombre = (
            "Percepciones", crear_plantilla_percepciones_arba, "Plantilla_percepciones_ARBA.xlsx")
    st.download_button(
        label=f"↓  Descargar plantilla de {_plantilla_label} (Excel)",
        data=_plantilla_data(),
        file_name=_plantilla_nombre,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"arba_plantilla_{_plantilla_label.lower()}",
    )

    texto_uploader = "Subí tu Excel de Retenciones (.xls, .xlsx)" if "Retenciones" in tipo_presentacion_arba else "Subí tu archivo de ventas (.txt) o tu Excel de deducciones (.xls, .xlsx)"
    tipos_uploader = ["xls", "xlsx"] if "Retenciones" in tipo_presentacion_arba else ["txt", "prn", "xls", "xlsx"]
    
    uploaded_arba = st.file_uploader(
        texto_uploader,
        type=tipos_uploader,
        label_visibility="visible",
        key="arba_file"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_arba:
        arba_filename = Path(uploaded_arba.name).stem
        ext = Path(uploaded_arba.name).suffix.lower()
        st.success(f"**{uploaded_arba.name}** listo para procesar")

        # ─── Card 02: Periodo y CUIT ────────────────────────────────────────────────
        st.markdown('<div class="card"><div class="card-label">02 · Datos de la Declaración</div>', unsafe_allow_html=True)
        col_p, col_q, col_c = st.columns(3)
        with col_p:
            periodo_arba = st.text_input(
                "Ingresá el periodo (MM/AAAA)",
                value="",
                placeholder="Ej: 03/2026",
                key="arba_periodo"
            )
        with col_q:
            quincena_arba = st.selectbox(
                "Quincena", 
                ["0 (Mensual)", "1 (Primera)", "2 (Segunda)"], 
                key="arba_q"
            )
        with col_c:
            cuit_agente_arba = st.text_input(
                "Ingresá el CUIT del Agente",
                value="",
                placeholder="Ej: 30-12345678-9",
                key="arba_cuit"
            )
            
        if "Retenciones" in tipo_presentacion_arba:
            col_a, col_l = st.columns(2)
            with col_a:
                actividad_arba = st.text_input("Cod. Actividad", placeholder="Ej: 68", key="arba_act")
            with col_l:
                lote_arba = st.text_input("Nro Lote", value="00001", key="arba_lote")
        else:
            metodo_perc_arba = st.radio(
                "Método (actividad 7)",
                ["Devengado (D7) — mensual, 71 caracteres",
                 "Percibido (P7) — mensual o quincenal, 81 caracteres (con fecha de emisión)"],
                index=0,
                key="arba_metodo_perc",
                help="Diseño de registro ARBA vigente desde 03/2026. Percibido agrega la fecha de emisión del comprobante.",
            )

        st.markdown('</div>', unsafe_allow_html=True)

        # ─── Card 03: Procesar y Exportar ZIP ──────────────────────────────────────
        st.markdown('<div class="card"><div class="card-label">03 · Generar Archivo ARBA ZIP</div>', unsafe_allow_html=True)

        if st.button("⬡  Generar y Hashear ZIP"):
            periodo_limpio = periodo_arba.strip()
            cuit_limpio = cuit_agente_arba.strip().replace('-', '')

            if not re.match(r'^(\d{2})/(\d{4})$', periodo_limpio):
                st.error("El periodo es obligatorio y debe tener el formato **MM/AAAA** (ej: 03/2026)")
            elif not cuit_limpio or len(cuit_limpio) != 11:
                st.error("El CUIT del agente es obligatorio y debe ser válido (11 dígitos, ej: 30123456789)")
            else:
                mes_p, anio_p = periodo_limpio.split('/')
                
                try:
                    with st.spinner(f"Procesando {tipo_presentacion_arba}..."):
                        txt_arba = ""
                        n_lineas = 0
                        es_retencion = "Retenciones" in tipo_presentacion_arba

                        if es_retencion and (not actividad_arba.strip() or not lote_arba.strip()):
                            st.error("Para Retenciones, el Código de Actividad y el Número de Lote no pueden estar vacíos.")
                            st.stop()

                        es_percibido = (not es_retencion) and metodo_perc_arba.startswith("Percibido")
                        if not es_retencion and not es_percibido and quincena_arba.split(" ")[0] != "0":
                            st.error("El método **Devengado (D7)** es mensual: elegí la quincena **0 (Mensual)**, "
                                     "o cambiá el método a **Percibido (P7)** para presentar por quincena.")
                            st.stop()

                        if ext in ['.xls', '.xlsx']:
                            df_in = pd.read_excel(io.BytesIO(uploaded_arba.getvalue()))
                            if es_retencion:
                                periodo_ret = f"{anio_p}{mes_p}{quincena_arba.split(' ')[0]}"  # AAAAMMQ
                                txt_arba = generar_retenciones_arba_desde_excel(df_in, periodo=periodo_ret)
                                n_lineas = len(txt_arba.splitlines())
                            else:
                                txt_arba = generar_arba_desde_excel(df_in, percibido=es_percibido)
                                n_lineas = len(txt_arba.splitlines())
                        else:
                            if es_retencion:
                                st.error("Las Retenciones de ARBA solo pueden generarse a partir de un archivo Excel con las columnas requeridas.")
                                st.stop()
                            
                            raw_bytes = uploaded_arba.getvalue()
                            content_str = raw_bytes.decode('latin-1', errors='replace')
                            movimientos, metadata = parsear_archivo(content=content_str)
                            metadata['periodo'] = f"Desde el 01/{mes_p}/{anio_p} hasta el 28/{mes_p}/{anio_p}"
                            
                            txt_arba, _ = generar_percepciones_arba(movimientos, metadata, percibido=es_percibido)
                            n_lineas = len(txt_arba.splitlines())

                    if not txt_arba.strip():
                        st.warning(f"No se encontraron operaciones válidas de {tipo_presentacion_arba} en el archivo.")
                    else:
                        st.success("✓  Declaración procesada correctamente")

                        st.markdown(f"""
                        <div class="stats-row">
                            <div class="stat-chip">
                                <span class="stat-val">{n_lineas}</span>
                                <span class="stat-lbl">Registros Procesados</span>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)

                        # ─── Crear archivo ZIP en memoria ───
                        q_val = quincena_arba.split(" ")[0]
                        periodo_file = f"{anio_p}{mes_p}{q_val}"  # AAAAMMQ

                        if es_retencion:
                            lote_fmt = str(lote_arba).zfill(5)[:5]
                            nombre_txt = f"ER-{cuit_limpio}-{periodo_file}-{actividad_arba.strip()}-LOTE{lote_fmt}.txt"
                        else:
                            tipo_letra_perc = "P7" if es_percibido else "D7"
                            nombre_txt = f"AR-{cuit_limpio}-{periodo_file}-{tipo_letra_perc}-LOTE1.txt"

                        txt_bytes = txt_arba.encode("latin-1", errors="replace")
                        zip_buffer = io.BytesIO()
                        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
                            zipf.writestr(nombre_txt, txt_bytes)
                        zip_bytes = zip_buffer.getvalue()

                        # ─── Nombres de salida (con/sin Hash) ───
                        if es_retencion:
                            # Según indicaciones, retenciones va sin hash MD5
                            nombre_zip = f"ER-{cuit_limpio}-{periodo_file}-{actividad_arba.strip()}-LOTE{lote_fmt}.zip"
                        else:
                            hash_md5 = hashlib.md5(zip_bytes).hexdigest().upper()
                            nombre_zip = f"AR-{cuit_limpio}-{periodo_file}-{tipo_letra_perc}-LOTE1_{hash_md5}.ZIP"

                        st.download_button(
                            label=f"↓  Descargar {nombre_zip}",
                            data=zip_bytes,
                            file_name=nombre_zip,
                            mime="application/zip",
                            use_container_width=True,
                        )

                except Exception as e:
                    st.error(f"Error al procesar el archivo: {str(e)}")
                    st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)

    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            ESPERANDO ARCHIVO · PASO 01
        </div>
        """, unsafe_allow_html=True)


elif herramienta == TOOL_CRUCE_CONCEPTO:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Cruce Concepto (TXT + Excel Sistema)
    # ───────────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Archivo TXT (Comprobantes)</div>', unsafe_allow_html=True)
    uploaded_txt_concepto = st.file_uploader(
        "Subí el .txt de Comprobantes de Compras (del sistema)",
        type=["txt", "prn"],
        label_visibility="visible",
        key="cruce_concepto_txt"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="card"><div class="card-label">02 · Archivo Excel Sistema (.xls)</div>', unsafe_allow_html=True)
    uploaded_xls_concepto = st.file_uploader(
        "Subí el Excel del sistema (.xls) con las compras",
        type=["xls", "xlsx"],
        label_visibility="visible",
        key="cruce_concepto_xls"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_txt_concepto and uploaded_xls_concepto:
        st.success(f"**{uploaded_txt_concepto.name}** + **{uploaded_xls_concepto.name}** listos para cruzar")

        st.markdown('<div class="card"><div class="card-label">03 · Formato de salida</div>', unsafe_allow_html=True)
        FMT_SISTEMA = "Formato Sistema (un impuesto por fila)"
        FMT_CONSOLIDADO = "Formato Consolidado (un comprobante por fila)"
        formato_cruce = st.radio(
            "Seleccioná el formato de salida:",
            options=[FMT_SISTEMA, FMT_CONSOLIDADO],
            index=0,
            help="**Sistema**: mantiene la estructura del Excel (varias filas por comprobante, una por tasa). "
                 "**Consolidado**: una fila por comprobante con columnas separadas para cada tasa de IVA.",
            key="cruce_formato"
        )
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="card"><div class="card-label">04 · Procesar</div>', unsafe_allow_html=True)

        if st.button("⬡  Cruzar Concepto"):
            try:
                with st.spinner("Parseando TXT..."):
                    txt_content = uploaded_txt_concepto.getvalue().decode("latin-1")
                    transacciones, meta_txt = parsear_archivo(content=txt_content)

                if not transacciones:
                    st.error("No se encontraron transacciones en el TXT. Verificá el formato.")
                else:
                    with st.spinner("Leyendo Excel Sistema..."):
                        df_xls = pd.read_excel(io.BytesIO(uploaded_xls_concepto.getvalue()))

                        # Limpiar: quitar filas completamente vacías y fila de TOTALES
                        df_xls = df_xls.dropna(how='all')
                        # Buscar TOTALES en Fecha y Cond (donde suele estar)
                        for col_check in ['Fecha', 'Cond']:
                            if col_check in df_xls.columns:
                                df_xls = df_xls[~df_xls[col_check].astype(str).str.upper().str.contains('TOTAL', na=False)]
                        # En Nombre, solo eliminar la fila de resumen (valor exacto tipo "TOTALES" o "TOTAL GENERAL")
                        # NO eliminar empresas cuyo nombre contenga "TOTAL" (ej: "ELECTRICIDAD TOTAL S.A.")
                        if 'Nombre' in df_xls.columns:
                            df_xls = df_xls[~df_xls['Nombre'].astype(str).str.strip().str.upper().str.match(r'^TOTALE?S?\s*$|^TOTAL\s+GENERAL', na=False)]
                        df_xls = df_xls.reset_index(drop=True)

                    # ── Construir lookup de Concepto desde TXT ──────────────
                    # Clave: tipo + pv + nro (sin letra) + cuit (sin guiones)
                    concepto_lookup = {}
                    for t in transacciones:
                        numero_raw = t['Numero']
                        pv_txt = numero_raw.split('-')[0] if '-' in numero_raw else numero_raw[:5]
                        resto_num = numero_raw.split('-')[1] if '-' in numero_raw else numero_raw[5:]
                        # Quitar letra final del nro
                        nro_txt = resto_num[:-1] if resto_num and resto_num[-1].isalpha() else resto_num
                        cuit_txt = t['CUIT'].replace('-', '')

                        # Normalizar: quitar ceros a la izquierda del PV y Nro
                        try:
                            pv_norm = str(int(pv_txt))
                        except ValueError:
                            pv_norm = pv_txt
                        try:
                            nro_norm = str(int(nro_txt))
                        except ValueError:
                            nro_norm = nro_txt

                        key = f"{t['Tipo']}|{pv_norm}|{nro_norm}|{cuit_txt}"
                        concepto_lookup[key] = (t['Concepto'], t['Letra'])

                    # ── Parsear columnas del Excel ──────────────────────────
                    # El Excel tiene: Fecha, TC, Numero, Nombre, Cond, C.U.I.T., ...
                    # Numero tiene formato "PPPPP-NNNNNNNNNN/L" o similar
                    # Tipos del Excel del sistema (FCE, NCE, NDE) son equivalentes a FC/NC/ND en el TXT
                    _TC_NORMALIZE = {'FCE': 'FC', 'NCE': 'NC', 'NDE': 'ND'}

                    def extraer_key_xls(row):
                        tc = _TC_NORMALIZE.get(str(row.get('TC', '')).strip(), str(row.get('TC', '')).strip())
                        numero = str(row.get('Numero', '')).strip()
                        cuit = str(row.get('C.U.I.T.', '')).replace('-', '').replace('.', '').strip()

                        # Separar PV y Nro del campo Numero (ej: 00003-00021793/A)
                        if '-' in numero:
                            parts = numero.split('-', 1)
                            pv_raw = parts[0]
                            nro_raw = parts[1]
                        elif '/' in numero:
                            parts = numero.split('/', 1)
                            pv_raw = parts[0]
                            nro_raw = parts[1]
                        else:
                            pv_raw = numero[:5] if len(numero) >= 5 else numero
                            nro_raw = numero[5:] if len(numero) > 5 else ''

                        # Quitar letra y / del nro
                        nro_clean = re.sub(r'[/A-Za-z]+$', '', nro_raw).strip()

                        try:
                            pv_norm = str(int(pv_raw))
                        except ValueError:
                            pv_norm = pv_raw
                        try:
                            nro_norm = str(int(nro_clean))
                        except ValueError:
                            nro_norm = nro_clean

                        return f"{tc}|{pv_norm}|{nro_norm}|{cuit}"

                    with st.spinner("Cruzando datos..."):
                        # Filas "cabecera" son las que tienen Fecha; las demás son sub-filas del mismo movimiento
                        mask_header = df_xls['Fecha'].notna() & (df_xls['Fecha'] != '')

                        # Agregar columnas de Concepto y Jurisdicción
                        conceptos_cod = []
                        jurisdicciones = []
                        fecha_from_xls = {}  # key → fecha completa del Excel
                        matched = 0
                        last_concepto = ''
                        last_jur = ''
                        not_found_rows: list[dict] = []
                        for idx, row in df_xls.iterrows():
                            if mask_header.iloc[idx]:
                                # Es fila cabecera → buscar concepto y jurisdicción
                                key = extraer_key_xls(row)
                                result = concepto_lookup.get(key)
                                if result is not None:
                                    matched += 1
                                    last_concepto, last_jur = result
                                    # Guardar fecha completa del Excel para el formato consolidado
                                    fecha_from_xls[key] = str(row.get('Fecha', '')).strip()
                                else:
                                    last_concepto = ''
                                    last_jur = ''
                                    # Capturar los valores originales antes de las transformaciones posteriores
                                    not_found_rows.append({
                                        'Fecha': str(row.get('Fecha', '')).strip(),
                                        'Tipo': str(row.get('TC', '')).strip(),
                                        'Numero': str(row.get('Numero', '')).strip(),
                                        'Nombre': str(row.get('Nombre', '')).strip(),
                                        'CUIT': str(row.get('C.U.I.T.', '')).strip(),
                                    })
                                conceptos_cod.append(last_concepto)
                                jurisdicciones.append(last_jur)
                            else:
                                # Sub-fila → propagar de la cabecera
                                conceptos_cod.append(last_concepto)
                                jurisdicciones.append(last_jur)

                        # Insertar Concepto y Jurisdicción después de C.U.I.T.
                        cuit_pos = df_xls.columns.get_loc('C.U.I.T.') + 1 if 'C.U.I.T.' in df_xls.columns else len(df_xls.columns)
                        df_xls.insert(cuit_pos, 'Concepto', conceptos_cod)
                        df_xls.insert(cuit_pos + 1, 'Jur.', jurisdicciones)

                        # Forward-fill columnas identificatorias a sub-filas
                        for col_ff in ['Fecha', 'TC', 'Numero', 'Nombre', 'Cond', 'C.U.I.T.', 'Concepto', 'Jur.']:
                            if col_ff in df_xls.columns:
                                df_xls[col_ff] = df_xls[col_ff].ffill()

                        # Separar Fecha (dd/mm/yyyy) en Dia, Mes, Año
                        if 'Fecha' in df_xls.columns:
                            fecha_pos = df_xls.columns.get_loc('Fecha')
                            fecha_str = df_xls['Fecha'].astype(str)
                            # Intentar parsear como dd/mm/yyyy
                            partes_fecha = fecha_str.str.split('/', expand=True)
                            if partes_fecha.shape[1] >= 3:
                                df_xls.insert(fecha_pos, 'Dia', pd.to_numeric(partes_fecha[0], errors='coerce').fillna(0).astype(int))
                                df_xls.insert(fecha_pos + 1, 'Mes', pd.to_numeric(partes_fecha[1], errors='coerce').fillna(0).astype(int))
                                df_xls.insert(fecha_pos + 2, 'Año', pd.to_numeric(partes_fecha[2], errors='coerce').fillna(0).astype(int))
                                df_xls.drop(columns=['Fecha'], inplace=True)

                        if 'Numero' in df_xls.columns:
                            num_pos = df_xls.columns.get_loc('Numero')
                            def split_numero(val):
                                s = str(val).strip()
                                # Quitar /Letra o Letra final del numero
                                letra = ''
                                if '/' in s:
                                    parts = s.rsplit('/', 1)
                                    s = parts[0]
                                    letra = parts[1] if len(parts) > 1 else ''
                                elif s and s[-1].isalpha():
                                    letra = s[-1]
                                    s = s[:-1]
                                return s, letra

                            numero_list, letra_list = [], []
                            for val in df_xls['Numero']:
                                numero, letra = split_numero(val)
                                numero_list.append(numero)
                                letra_list.append(letra)

                            df_xls['Numero'] = numero_list
                            df_xls.insert(num_pos + 1, 'Letra', letra_list)

                        # Formatear CUIT con guiones (XX-XXXXXXXX-X)
                        if 'C.U.I.T.' in df_xls.columns:
                            def fmt_cuit(val):
                                s = str(val).replace('-', '').replace('.', '').replace(' ', '').strip()
                                # Quitar .0 si viene de float
                                if s.endswith('.0'):
                                    s = s[:-2]
                                if len(s) == 11 and s.isdigit():
                                    return f"{s[:2]}-{s[2:10]}-{s[10]}"
                                return s
                            df_xls['C.U.I.T.'] = df_xls['C.U.I.T.'].apply(fmt_cuit)

                        # Rellenar y convertir columnas monetarias a numérico
                        for col_fill in ['Neto', 'Iva', 'Sobretasa', 'Retenciones']:
                            if col_fill in df_xls.columns:
                                df_xls[col_fill] = pd.to_numeric(df_xls[col_fill], errors='coerce').fillna(0)

                    total_valid = mask_header.sum()
                    not_found = total_valid - matched

                    st.success("✓  Cruce completado")

                    # Stats
                    st.markdown(f"""
                    <div class="stats-row">
                        <div class="stat-chip">
                            <span class="stat-val">{total_valid}</span>
                            <span class="stat-lbl">Comprobantes</span>
                        </div>
                        <div class="stat-chip">
                            <span class="stat-val">{matched}</span>
                            <span class="stat-lbl">Matcheados</span>
                        </div>
                        <div class="stat-chip">
                            <span class="stat-val">{not_found}</span>
                            <span class="stat-lbl">No encontrados</span>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

                    if not_found > 0:
                        st.warning(f"**{not_found}** comprobantes del Excel no fueron encontrados en el TXT")
                        with st.expander(f"Ver detalle de los {not_found} comprobantes no encontrados"):
                            df_nf = pd.DataFrame(not_found_rows)
                            st.dataframe(df_nf, use_container_width=True, hide_index=True)

                    if formato_cruce == FMT_CONSOLIDADO:
                        # ── Formato Consolidado: usar crear_excel del TXT ──
                        # Una fila por comprobante, con columnas por cada tasa
                        # Enriquecer transacciones con la fecha completa del Excel
                        for t in transacciones:
                            numero_raw = t['Numero']
                            pv_txt = numero_raw.split('-')[0] if '-' in numero_raw else numero_raw[:5]
                            resto_num = numero_raw.split('-')[1] if '-' in numero_raw else numero_raw[5:]
                            nro_txt = resto_num[:-1] if resto_num and resto_num[-1].isalpha() else resto_num
                            cuit_txt = t['CUIT'].replace('-', '')
                            try:
                                pv_n = str(int(pv_txt))
                            except ValueError:
                                pv_n = pv_txt
                            try:
                                nro_n = str(int(nro_txt))
                            except ValueError:
                                nro_n = nro_txt
                            tkey = f"{t['Tipo']}|{pv_n}|{nro_n}|{cuit_txt}"
                            if tkey in fecha_from_xls:
                                t['Fecha'] = fecha_from_xls[tkey]

                        with st.spinner("Generando Excel consolidado..."):
                            output = io.BytesIO()
                            crear_excel_consolidado_simple(transacciones, meta_txt, output)
                            output.seek(0)

                        st.download_button(
                            label="↓  Descargar Consolidado",
                            data=output,
                            file_name="Movimientos_Consolidado.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

                    else:
                        # ── Formato Sistema: Excel enriquecido con Concepto/Jur ──
                        from openpyxl.styles import Border, Side, Font, PatternFill, Alignment
                        from openpyxl.utils import get_column_letter

                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            # startrow=4 → encabezados columna en fila 5, datos desde fila 6
                            df_xls.to_excel(writer, sheet_name='Movimientos', index=False, startrow=4)
                            ws = writer.sheets['Movimientos']

                            total_cols = len(df_xls.columns)
                            last_col_letter = get_column_letter(total_cols)
                            center_align = Alignment(horizontal='center', vertical='center')

                            # ── Encabezado con datos del cliente ──────────────
                            ws.merge_cells(f'A1:{last_col_letter}1')
                            ws['A1'] = meta_txt.get('razon_social', 'CONTRIBUYENTE').upper()
                            ws['A1'].font = Font(bold=True, size=14, color='FFFFFF')
                            ws['A1'].fill = PatternFill('solid', fgColor='2F5496')
                            ws['A1'].alignment = center_align

                            ws.merge_cells(f'A2:{last_col_letter}2')
                            tipo_rep = meta_txt.get('tipo_reporte', 'COMPRAS')
                            ws['A2'] = tipo_rep.upper()
                            ws['A2'].font = Font(bold=True, size=12, color='C00000')
                            ws['A2'].alignment = center_align

                            ws.merge_cells(f'A3:{last_col_letter}3')
                            ws['A3'] = f"CUIT: {meta_txt.get('cuit_empresa', '')} | Periodo: {meta_txt.get('periodo', '')}"
                            ws['A3'].font = Font(bold=True, size=11, color='2F5496')
                            ws['A3'].alignment = center_align

                            # ── Estilo encabezados de columna (fila 5) ────────
                            header_font = Font(bold=True, size=10, color='FFFFFF')
                            header_fill = PatternFill('solid', fgColor='4472C4')
                            header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
                            for col_idx in range(1, total_cols + 1):
                                cell = ws.cell(row=5, column=col_idx)
                                cell.font = header_font
                                cell.fill = header_fill
                                cell.alignment = header_align

                            # ── Formato numérico con 2 decimales, rojo si negativo ──
                            num_fmt_red = '$#,##0.00;[Red]-$#,##0.00'
                            col_list_xls = list(df_xls.columns)
                            money_cols_xls = ['Neto', 'Iva', 'Sobretasa', 'Retenciones', 'Total']
                            money_indices = [col_list_xls.index(c) + 1 for c in money_cols_xls if c in col_list_xls]

                            data_start_row = 6
                            for row in range(data_start_row, len(df_xls) + data_start_row):
                                for col_idx in money_indices:
                                    cell = ws.cell(row=row, column=col_idx)
                                    cell.number_format = num_fmt_red

                        output.seek(0)

                        st.download_button(
                            label="↓  Descargar Movimientos",
                            data=output,
                            file_name="Movimientos.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

            except Exception as e:
                st.error(f"Error al procesar: {str(e)}")
                st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)

    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            SUBÍ AMBOS ARCHIVOS · TXT + EXCEL SISTEMA
        </div>
        """, unsafe_allow_html=True)

elif herramienta == TOOL_CM05:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Papeles de Trabajo CM05
    # Cruce consolidado TXT + Excel Sistema + Resumen x Concepto + Resumen x Jur.
    # ───────────────────────────────────────────────────────────────────────────────

    # ─── Card 01: TXT ──────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Archivo TXT (Movimientos Mendez)</div>', unsafe_allow_html=True)
    uploaded_cm05_txt = st.file_uploader(
        "Arrastrá el TXT de movimientos o hacé click para seleccionarlo",
        type=["txt", "prn"],
        label_visibility="visible",
        key="cm05_txt"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    # ─── Card 02: Excel Sistema ─────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">02 · Archivo Excel Sistema (.xls / .xlsx)</div>', unsafe_allow_html=True)
    uploaded_cm05_xls = st.file_uploader(
        "Arrastrá el Excel del sistema con las compras o hacé click para seleccionarlo",
        type=["xls", "xlsx"],
        label_visibility="visible",
        key="cm05_xls"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_cm05_txt and uploaded_cm05_xls:
        st.success(
            f"**{uploaded_cm05_txt.name}** + **{uploaded_cm05_xls.name}** listos para procesar"
        )

        st.markdown('<div class="card"><div class="card-label">03 · Procesar</div>', unsafe_allow_html=True)

        if st.button("⬡  Generar Papeles de Trabajo CM05"):
            try:
                # ── 1. Parsear TXT ─────────────────────────────────────────────
                with st.spinner("Parseando TXT..."):
                    txt_content_cm05 = uploaded_cm05_txt.getvalue().decode("latin-1", errors="replace")
                    transacciones_cm05, meta_cm05 = parsear_archivo(content=txt_content_cm05)

                if not transacciones_cm05:
                    st.error("No se encontraron transacciones en el TXT. Verificá el formato del archivo.")
                else:
                    # ── 2. Leer Excel Sistema (primera hoja para el cruce) ──────
                    with st.spinner("Leyendo Excel Sistema..."):
                        df_xls_cm05 = pd.read_excel(
                            io.BytesIO(uploaded_cm05_xls.getvalue()),
                            sheet_name=0
                        )

                        # Limpiar: quitar filas vacías y totales
                        df_xls_cm05 = df_xls_cm05.dropna(how='all')
                        for col_check in ['Fecha', 'Cond']:
                            if col_check in df_xls_cm05.columns:
                                df_xls_cm05 = df_xls_cm05[
                                    ~df_xls_cm05[col_check].astype(str).str.upper().str.contains('TOTAL', na=False)
                                ]
                        if 'Nombre' in df_xls_cm05.columns:
                            df_xls_cm05 = df_xls_cm05[
                                ~df_xls_cm05['Nombre'].astype(str).str.strip().str.upper().str.match(
                                    r'^TOTALE?S?\s*$|^TOTAL\s+GENERAL', na=False
                                )
                            ]
                        df_xls_cm05 = df_xls_cm05.reset_index(drop=True)

                    # ── 3. Construir lookup de Concepto/Letra desde TXT ─────────
                    with st.spinner("Cruzando datos..."):
                        _TC_NORM_CM05 = {'FCE': 'FC', 'NCE': 'NC', 'NDE': 'ND'}

                        concepto_lookup_cm05 = {}
                        fecha_from_xls_cm05 = {}

                        for t in transacciones_cm05:
                            numero_raw = t['Numero']
                            pv_txt = numero_raw.split('-')[0] if '-' in numero_raw else numero_raw[:5]
                            resto_num = numero_raw.split('-')[1] if '-' in numero_raw else numero_raw[5:]
                            nro_txt = resto_num[:-1] if resto_num and resto_num[-1].isalpha() else resto_num
                            cuit_txt = t['CUIT'].replace('-', '')
                            try:
                                pv_norm = str(int(pv_txt))
                            except ValueError:
                                pv_norm = pv_txt
                            try:
                                nro_norm = str(int(nro_txt))
                            except ValueError:
                                nro_norm = nro_txt
                            key = f"{t['Tipo']}|{pv_norm}|{nro_norm}|{cuit_txt}"
                            concepto_lookup_cm05[key] = (t['Concepto'], t['Letra'])

                        def extraer_key_cm05(row):
                            tc = _TC_NORM_CM05.get(str(row.get('TC', '')).strip(), str(row.get('TC', '')).strip())
                            numero = str(row.get('Numero', '')).strip()
                            cuit = str(row.get('C.U.I.T.', '')).replace('-', '').replace('.', '').strip()
                            if '-' in numero:
                                parts = numero.split('-', 1)
                                pv_raw, nro_raw = parts[0], parts[1]
                            elif '/' in numero:
                                parts = numero.split('/', 1)
                                pv_raw, nro_raw = parts[0], parts[1]
                            else:
                                pv_raw = numero[:5] if len(numero) >= 5 else numero
                                nro_raw = numero[5:] if len(numero) > 5 else ''
                            nro_clean = re.sub(r'[/A-Za-z]+$', '', nro_raw).strip()
                            try:
                                pv_norm = str(int(pv_raw))
                            except ValueError:
                                pv_norm = pv_raw
                            try:
                                nro_norm = str(int(nro_clean))
                            except ValueError:
                                nro_norm = nro_clean
                            return f"{tc}|{pv_norm}|{nro_norm}|{cuit}"

                        # Filas cabecera (tienen Fecha)
                        mask_header_cm05 = df_xls_cm05['Fecha'].notna() & (df_xls_cm05['Fecha'] != '') \
                            if 'Fecha' in df_xls_cm05.columns else pd.Series([True] * len(df_xls_cm05))

                        matched_cm05 = 0
                        last_concepto_cm05 = ''
                        last_jur_cm05 = ''
                        conceptos_cod_cm05 = []
                        jurisdicciones_cm05 = []
                        not_found_rows_cm05: list[dict] = []

                        for idx, row in df_xls_cm05.iterrows():
                            if mask_header_cm05.iloc[idx]:
                                key = extraer_key_cm05(row)
                                result = concepto_lookup_cm05.get(key)
                                if result is not None:
                                    matched_cm05 += 1
                                    last_concepto_cm05, last_jur_cm05 = result
                                    fecha_from_xls_cm05[key] = str(row.get('Fecha', '')).strip()
                                else:
                                    last_concepto_cm05 = ''
                                    last_jur_cm05 = ''
                                    not_found_rows_cm05.append({
                                        'Fecha': str(row.get('Fecha', '')).strip(),
                                        'Tipo': str(row.get('TC', '')).strip(),
                                        'Numero': str(row.get('Numero', '')).strip(),
                                        'Nombre': str(row.get('Nombre', '')).strip(),
                                        'CUIT': str(row.get('C.U.I.T.', '')).strip(),
                                    })
                                conceptos_cod_cm05.append(last_concepto_cm05)
                                jurisdicciones_cm05.append(last_jur_cm05)
                            else:
                                conceptos_cod_cm05.append(last_concepto_cm05)
                                jurisdicciones_cm05.append(last_jur_cm05)

                        # Enriquecer transacciones con fecha del Excel
                        for t in transacciones_cm05:
                            numero_raw = t['Numero']
                            pv_txt = numero_raw.split('-')[0] if '-' in numero_raw else numero_raw[:5]
                            resto_num = numero_raw.split('-')[1] if '-' in numero_raw else numero_raw[5:]
                            nro_txt = resto_num[:-1] if resto_num and resto_num[-1].isalpha() else resto_num
                            cuit_txt = t['CUIT'].replace('-', '')
                            try:
                                pv_n = str(int(pv_txt))
                            except ValueError:
                                pv_n = pv_txt
                            try:
                                nro_n = str(int(nro_txt))
                            except ValueError:
                                nro_n = nro_txt
                            tkey = f"{t['Tipo']}|{pv_n}|{nro_n}|{cuit_txt}"
                            if tkey in fecha_from_xls_cm05:
                                t['Fecha'] = fecha_from_xls_cm05[tkey]

                    # ── 4. Generar Excel consolidado con resumenes via crear_excel ─
                    with st.spinner("Generando Excel de Papeles de Trabajo CM05..."):
                        output_cm05_raw = io.BytesIO()
                        crear_excel(
                            transacciones_cm05,
                            meta_cm05,
                            output_cm05_raw,
                            con_resumenes=True,
                            con_auxiliar=False,
                            cruce_arca=False,
                            df_arca=None,
                            con_asiento=False,
                        )
                        output_cm05_raw.seek(0)

                        # ── Filtrar: mantener solo las 3 hojas necesarias ────────
                        from openpyxl import load_workbook
                        HOJAS_CM05 = {"Movimientos", "Resumen x Concepto", "Resumen x Concepto y Jur."}
                        wb_cm05 = load_workbook(output_cm05_raw)
                        for titulo in [ws.title for ws in wb_cm05.worksheets]:
                            if titulo not in HOJAS_CM05:
                                del wb_cm05[titulo]

                        # ── Post-procesar "Resumen x Concepto" ────────────────────
                        # Encabezados en fila 6 (startrow=5 en pandas → fila 6 en Excel)
                        ws_rc_cm05 = wb_cm05["Resumen x Concepto"]
                        HDR_ROW_CM05 = 6
                        DATA_START_CM05 = HDR_ROW_CM05 + 1
                        last_row_cm05 = ws_rc_cm05.max_row
                        total_row_cm05 = last_row_cm05  # la última fila es TOTAL GENERAL

                        # Columnas fijas que NO se reclasifican
                        # (no incluimos 'cantidad' aquí para que pase al elif)
                        SKIP_NAMES_CM05 = {'concepto', 'descripcion', 'deducciones', 'total'}

                        # Mapear número de columna → nombre de header
                        col_hdr_cm05 = {}
                        for cell in ws_rc_cm05[HDR_ROW_CM05]:
                            if cell.value is not None:
                                col_hdr_cm05[cell.column] = str(cell.value)

                        # ── Clasificar columnas ───────────────────────────────────
                        iva_cols_cm05  = []   # IVA*
                        cant_cols_cm05 = []   # Cantidad → eliminar
                        neto_cols_cm05 = []   # Neto* / Exento / Monotributo → Neto
                        otro_cols_cm05 = []   # Otros impuestos → también van a Neto

                        for col_n, hdr in col_hdr_cm05.items():
                            hl = hdr.lower()
                            hu = hdr.upper()
                            if hl in SKIP_NAMES_CM05:
                                continue
                            elif hl == 'cantidad':
                                cant_cols_cm05.append(col_n)
                            elif hl.startswith('iva'):
                                iva_cols_cm05.append(col_n)
                            elif any(k in hu for k in ('PERC', 'RET.', 'SIRCREB')):
                                pass  # deducciones: no se tocan
                            elif any(k in hl for k in ('neto', 'exento', 'monotributo')):
                                neto_cols_cm05.append(col_n)
                            else:
                                # Otros impuestos (IMP.CIG, IMP.SELLO, etc.) → suman al Neto
                                otro_cols_cm05.append(col_n)

                        # Todos los que van al Neto
                        all_neto_src = neto_cols_cm05 + otro_cols_cm05

                        def _combinar_formula(ws, row_i, cols):
                            """
                            Construye '=part1+part2+...' combinando
                            fórmulas (string) y valores numéricos de varias celdas.
                            """
                            parts = []
                            for c in cols:
                                v = ws.cell(row=row_i, column=c).value
                                if v is None:
                                    continue
                                elif isinstance(v, str) and v.startswith('='):
                                    parts.append(v[1:])   # quitar el '='
                                elif isinstance(v, (int, float)):
                                    parts.append(str(v))
                            return ('=' + '+'.join(parts)) if parts else 0

                        from openpyxl.utils import get_column_letter as _gcl

                        # ── Neto: combinar fórmulas en primera col Neto ───────────
                        neto_dest_col = all_neto_src[0] if all_neto_src else None
                        if neto_dest_col:
                            ws_rc_cm05.cell(row=HDR_ROW_CM05, column=neto_dest_col).value = "Neto"
                            fmt_neto = ws_rc_cm05.cell(row=DATA_START_CM05, column=neto_dest_col).number_format
                            for row_i in range(DATA_START_CM05, total_row_cm05):  # excluye TOTAL
                                cell = ws_rc_cm05.cell(row=row_i, column=neto_dest_col)
                                cell.value = _combinar_formula(ws_rc_cm05, row_i, all_neto_src)
                                if fmt_neto:
                                    cell.number_format = fmt_neto

                        # ── IVA: combinar fórmulas en primera col IVA ─────────────
                        iva_dest_col = iva_cols_cm05[0] if iva_cols_cm05 else None
                        if iva_dest_col:
                            ws_rc_cm05.cell(row=HDR_ROW_CM05, column=iva_dest_col).value = "IVA"
                            fmt_iva = ws_rc_cm05.cell(row=DATA_START_CM05, column=iva_dest_col).number_format
                            for row_i in range(DATA_START_CM05, total_row_cm05):
                                cell = ws_rc_cm05.cell(row=row_i, column=iva_dest_col)
                                cell.value = _combinar_formula(ws_rc_cm05, row_i, iva_cols_cm05)
                                if fmt_iva:
                                    cell.number_format = fmt_iva

                        # ── Eliminar columnas sobrantes (de mayor a menor) ────────
                        cols_to_del_cm05 = sorted(
                            all_neto_src[1:]    # neto + otros sobrantes
                            + iva_cols_cm05[1:] # iva sobrantes
                            + cant_cols_cm05,   # Cantidad
                            reverse=True
                        )
                        for col_del in cols_to_del_cm05:
                            ws_rc_cm05.delete_cols(col_del)
                        # ── Corregir encabezados combinados tras el borrado ───────
                        # openpyxl no ajusta los merged ranges al borrar columnas;
                        # hay que deshacer todos y volver a combinar con el nuevo ancho.
                        new_max_col = ws_rc_cm05.max_column
                        new_last_col_l = _gcl(new_max_col)

                        # Disolver todos los merges actuales (iteramos sobre copia)
                        for mr in list(ws_rc_cm05.merged_cells.ranges):
                            try:
                                ws_rc_cm05.unmerge_cells(str(mr))
                            except KeyError:
                                # La celda ya fue borrada por delete_cols;
                                # el range ya fue removido del tracking → ignorar
                                pass

                        # Re-combinar filas de título (1–4) con el nuevo ancho
                        for title_row in range(1, HDR_ROW_CM05):  # filas 1,2,3,4,5
                            ws_rc_cm05.merge_cells(f"A{title_row}:{new_last_col_l}{title_row}")

                        # ── Reescribir fórmulas TOTAL GENERAL tras el borrado ─────
                        # (openpyxl NO actualiza referencias al borrar columnas)
                        new_col_hdr = {}
                        for cell in ws_rc_cm05[HDR_ROW_CM05]:
                            if cell.value is not None:
                                new_col_hdr[str(cell.value).lower()] = cell.column

                        money_fmt_rc = "#,##0.00"
                        n_new_cols = ws_rc_cm05.max_column

                        # Reescribir fila TOTAL (SUM de cada columna numérica)
                        for col_i in range(1, n_new_cols + 1):
                            hdr_v = ws_rc_cm05.cell(row=HDR_ROW_CM05, column=col_i).value
                            if hdr_v is None:
                                continue
                            hl2 = str(hdr_v).lower()
                            if hl2 in ('concepto', 'descripcion'):
                                continue  # texto, no se suma
                            col_l = _gcl(col_i)
                            tc = ws_rc_cm05.cell(row=total_row_cm05, column=col_i)
                            tc.value = f"=SUM({col_l}{DATA_START_CM05}:{col_l}{total_row_cm05 - 1})"
                            tc.number_format = money_fmt_rc

                        # Reescribir "Total" de cada fila de datos para que sume Neto+IVA+Deducciones
                        total_col_new = new_col_hdr.get('total')
                        neto_col_new  = new_col_hdr.get('neto')
                        iva_col_new   = new_col_hdr.get('iva')
                        ded_col_new   = new_col_hdr.get('deducciones')

                        if total_col_new and neto_col_new and ded_col_new:
                            total_col_l = _gcl(total_col_new)
                            neto_col_l  = _gcl(neto_col_new)
                            iva_col_l   = _gcl(iva_col_new) if iva_col_new else None
                            ded_col_l   = _gcl(ded_col_new)
                            for row_i in range(DATA_START_CM05, total_row_cm05):
                                if iva_col_l:
                                    formula = f"={neto_col_l}{row_i}+{iva_col_l}{row_i}+{ded_col_l}{row_i}"
                                else:
                                    formula = f"={neto_col_l}{row_i}+{ded_col_l}{row_i}"
                                cell = ws_rc_cm05.cell(row=row_i, column=total_col_new)
                                cell.value = formula
                                cell.number_format = money_fmt_rc

                        output_cm05 = io.BytesIO()
                        wb_cm05.save(output_cm05)
                        output_cm05.seek(0)




                    st.success("✓  Papeles de Trabajo CM05 generados con éxito")

                    from collections import Counter
                    tipos_cm05 = Counter(t.get("Tipo", "") for t in transacciones_cm05)
                    total_xls_rows = mask_header_cm05.sum()
                    not_found_cm05 = total_xls_rows - matched_cm05

                    st.markdown(f"""
                    <div class="stats-row">
                        <div class="stat-chip">
                            <span class="stat-val">{len(transacciones_cm05)}</span>
                            <span class="stat-lbl">Total TXT</span>
                        </div>
                        <div class="stat-chip">
                            <span class="stat-val">{matched_cm05}</span>
                            <span class="stat-lbl">Matcheados</span>
                        </div>
                        <div class="stat-chip">
                            <span class="stat-val">{not_found_cm05}</span>
                            <span class="stat-lbl">No encontrados</span>
                        </div>
                        <div class="stat-chip">
                            <span class="stat-val">{tipos_cm05.get('FC', 0)}</span>
                            <span class="stat-lbl">Facturas</span>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

                    if not_found_cm05 > 0:
                        st.warning(f"**{not_found_cm05}** comprobantes del Excel no fueron encontrados en el TXT")
                        with st.expander(f"Ver detalle de los {not_found_cm05} comprobantes no encontrados"):
                            df_nf_cm05 = pd.DataFrame(not_found_rows_cm05)
                            st.dataframe(df_nf_cm05, use_container_width=True, hide_index=True)

                    st.info(
                        f"**{meta_cm05.get('tipo_reporte', 'N/A')}** · "
                        f"{meta_cm05.get('razon_social', 'Contribuyente')} · "
                        f"{meta_cm05.get('periodo', '')}"
                    )

                    cm05_filename = f"{Path(uploaded_cm05_txt.name).stem}_CM05.xlsx"
                    st.download_button(
                        label="↓  Descargar Papeles de Trabajo CM05",
                        data=output_cm05,
                        file_name=cm05_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )


            except Exception as e:
                st.error(f"Error al procesar: {str(e)}")
                st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)

    elif uploaded_cm05_txt and not uploaded_cm05_xls:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            FALTA EL EXCEL SISTEMA · SUBILO EN EL PASO 02
        </div>
        """, unsafe_allow_html=True)

    elif not uploaded_cm05_txt and uploaded_cm05_xls:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            FALTA EL TXT · SUBILO EN EL PASO 01
        </div>
        """, unsafe_allow_html=True)

    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            SUBÍ EL TXT Y EL EXCEL SISTEMA · PASOS 01 Y 02
        </div>
        """, unsafe_allow_html=True)

elif herramienta == TOOL_CRUCE_DEDUCCIONES:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Cruce de Deducciones
    # Cruza el TXT de Mendez con reportes/padrones de ARBA, AGIP e IVA
    # ───────────────────────────────────────────────────────────────────────────────
    
    st.markdown('<div class="card"><div class="card-label">00 · Configuración del Cruce</div>', unsafe_allow_html=True)
    col1, col2, col3 = st.columns(3)
    with col1:
        organismo = st.selectbox("Organismo:", ["ARBA", "AGIP", "IVA", "Ganancias"], index=0)
    with col2:
        # ARBA suma "Retenciones SIRTAC": cruce aparte con el TXT CT de ARBA.
        tipos_cruce = ["Percepciones", "Retenciones"] + (["Retenciones SIRTAC"] if organismo == "ARBA" else [])
        tipo_cruce_sel = st.selectbox("Tipo de Deducción:", tipos_cruce, index=0)
    with col3:
        periodo_estrategia = st.selectbox("Frecuencia:", ["Mensual", "Varios Periodos"], index=0)
    st.markdown('</div>', unsafe_allow_html=True)

    # Textos según el organismo elegido (títulos, avisos, etiquetas)
    desc_org = {"ARBA": "IIBB BS.AS.", "AGIP": "IIBB CABA", "IVA": "IVA", "Ganancias": "GANANCIAS"}[organismo]
    archivo_org = {"ARBA": "TXT", "AGIP": "CSV", "IVA": "XLS ARCA", "Ganancias": "XLS ARCA"}[organismo]
    # Cruce SIRTAC: sólo retenciones SIRTAC del TXT CT de ARBA contra los conceptos SIRTAC de Mendez.
    solo_sirtac = organismo == "ARBA" and tipo_cruce_sel == "Retenciones SIRTAC"
    if solo_sirtac:
        archivo_org = "TXT retenciones SIRTAC · …CT….txt"

    if organismo == "IVA":
        pass  # Funcionalidad IVA activa

    if periodo_estrategia == "Varios Periodos":
        st.info("🚧 El cruce para **Varios Períodos** simultáneos se encuentra en desarrollo. Temporalmente usá el modo Mensual.")
        st.stop()


    def _es_nota_credito(tipo_comp: str) -> bool:
        """True si el tipo de comprobante es una Nota de Crédito (no confundir con
        'Factura de Crédito Electrónica MiPyME')."""
        t = str(tipo_comp or '').upper().strip()
        if not t or t == 'NAN':
            return False
        return t.startswith('NC') or ('NOTA' in t and ('CRED' in t or 'CRÉD' in t))

    def _split_pv_nro_arca(raw: str, partir: bool = True):
        """Separa PV y Nro del "Número Comprobante" de ARCA (Mis Retenciones/Percepciones),
        que viene con PV y Nro pegados y con ceros. Devuelve (pv, nro) sin ceros a la izquierda.

            "0001-00000100"     → ("1", "100")          con guion: separa por el guion
            "501301360585"      → ("5013", "1360585")    12 díg: PV(4) + Nro(8)
            "0939700004415"     → ("9397", "4415")       13 díg: PV(5) + Nro(8)
            "0050000005102842"  → ("50", "5102842")      16 díg: PV(4) + Nro(12, con 4 ceros de relleno)
            "12345"             → ("", "12345")          corto: sólo Nro
            "0767493003182414"  → ("", "767493003182414") 14-16 díg sin el relleno (bancos,
                                                          seguros, "OTRO COMPROBANTE"): no es PV-Nro
        Con partir=False (retenciones: el número es el de la OP / certificado de cada agente,
        con formato propio) se devuelve el número entero; el matching igual reconoce
        "20260006249" = 2026-6249 de Mendez.
        """
        s = str(raw or '').strip()
        if s.lower() in ('', 'nan', 'none'):
            return '', ''
        if s.endswith('.0'):
            s = s[:-2]
        if '-' in s:
            pv, nro = s.split('-', 1)
            pv, nro = re.sub(r'\D', '', pv), re.sub(r'\D', '', nro)
        else:
            d = re.sub(r'\D', '', s)
            if not partir:
                pv, nro = '', d
            elif len(d) > 13:
                pv, nro = (d[:-12], d[-8:]) if d[-12:-8] == '0000' else ('', d)
            elif len(d) > 8:
                pv, nro = d[:-8], d[-8:]
            else:
                pv, nro = '', d
        return pv.lstrip('0'), nro.lstrip('0') or ('0' if nro else '')

    # ── Función de parsing de AGIP ──────────────────────────────────────────────────
    def parsear_agip_iibb(agip_content: bytes) -> dict:
        import pandas as pd
        import io
        
        text = agip_content.decode("latin-1", errors="replace")
        skip = 1 if text.startswith("sep=") else 0
        df = pd.read_csv(io.StringIO(text), sep=',', skiprows=skip, index_col=False)
        
        percepciones = []
        retenciones = []
        
        cols_map = {}
        for c in df.columns:
            c_low = str(c).lower().strip()
            if 'cuit' in c_low: cols_map['cuit'] = c
            elif 'fecha comprobante' in c_low or 'fecha retencion' in c_low or 'fecha percepcion' in c_low:
                if 'fecha' not in cols_map: cols_map['fecha'] = c
            elif 'n' in c_low and 'comprobante' in c_low and 'tipo' not in c_low: cols_map['nro'] = c
            elif 'tipo' in c_low and 'comprobante' in c_low: cols_map['tipo_comp'] = c
            elif 'monto percibido' in c_low: cols_map['monto_p'] = c
            elif 'monto retenido' in c_low: cols_map['monto_r'] = c
            elif 'razon social' in c_low: cols_map['razon_social'] = c
            
        if 'fecha' not in cols_map:
            for c in df.columns:
                if 'fecha' in str(c).lower().strip(): cols_map['fecha'] = c; break
                
        for idx, row in df.iterrows():
            cuit_raw = str(row.get(cols_map.get('cuit', 'CUIT'), ''))
            cuit_limpio = cuit_raw.replace('-', '').replace('.0', '').strip()
            if not cuit_limpio or cuit_limpio == 'nan':
                continue
                
            # Formatear el CUIT local para que tenga los guiones estándar: 30-70828643-1
            if len(cuit_limpio) == 11 and '-' not in cuit_raw:
                cuit_raw = f"{cuit_limpio[:2]}-{cuit_limpio[2:10]}-{cuit_limpio[10]}"
            
            monto_p_val = row.get(cols_map.get('monto_p', 'Monto Percibido'), 0)
            monto_r_val = row.get(cols_map.get('monto_r', 'Monto Retenido'), 0)
            
            # Limpiar por las dudas si entra como object string
            if isinstance(monto_p_val, str):
                monto_p_val = monto_p_val.replace('.', '').replace(',', '.') if ',' in monto_p_val else monto_p_val
            if isinstance(monto_r_val, str):
                monto_r_val = monto_r_val.replace('.', '').replace(',', '.') if ',' in monto_r_val else monto_r_val
                
            monto_p = float(monto_p_val or 0)
            monto_r = float(monto_r_val or 0)
            rz = str(row.get(cols_map.get('razon_social', 'Razon Social'), ''))

            # Montos negativos (anulaciones / devoluciones) también cuentan: antes
            # sólo se tomaban los positivos y los negativos quedaban en $0.
            if monto_p != 0:
                seccion = "P"
                monto_f = monto_p
            elif monto_r != 0:
                seccion = "R"
                monto_f = monto_r
            else:
                seccion = "R" if 'monto_r' in cols_map else "P"
                monto_f = 0.0

            fecha_s = str(row.get(cols_map.get('fecha', 'Fecha Comprobante'), ''))
            nro_s = str(row.get(cols_map.get('nro', 'N Comprobante'), ''))
            tipo_c = str(row.get(cols_map.get('tipo_comp', 'Tipo Comprobante'), ''))
            # Nota de crédito informada en positivo → negativa, igual que en Mendez
            if monto_f > 0 and _es_nota_credito(tipo_c):
                monto_f = -monto_f

            pv_norm = "0"
            nro_norm = nro_s.strip()
            try:
                nro_norm = str(int(float(nro_norm.replace(',', ''))))
            except ValueError:
                pass
                
            registro = {
                'tipo_reg':    seccion,
                'cod_jur':     '00000',
                'cuit':        cuit_raw,
                'cuit_limpio': cuit_limpio,
                'fecha':       fecha_s,
                'pv':          pv_norm,
                'pv_norm':     pv_norm,
                'nro':         nro_norm,
                'nro_norm':    nro_norm,
                'tipo_comp':   tipo_c.strip(),
                'monto':       monto_f,
                'razon_social': rz
            }
            
            if seccion == "P":
                percepciones.append(registro)
            else:
                retenciones.append(registro)
                
        return {'percepciones': percepciones, 'retenciones': retenciones}

    # ── Función de parsing de IVA ──────────────────────────────────────────────────
    def parsear_iva_xls(iva_content: bytes) -> dict:
        import pandas as pd
        import io
        
        # dtype=str: evita que pandas convierta números grandes a float (notación científica en Nro)
        df = pd.read_excel(io.BytesIO(iva_content), dtype=str)
        df = df.fillna('')
        
        percepciones = []
        retenciones = []
        
        cols_map = {}
        # Pasada 1: criterios estrictos (busca la palabra 'comprobante' en el nombre)
        for c in df.columns:
            c_low = str(c).lower().strip()
            if 'cuit' in c_low: cols_map['cuit'] = c
            elif 'fecha' in c_low and 'comprobante' in c_low: cols_map['fecha'] = c
            elif ('tipo' in c_low or 'descripci' in c_low) and 'comprobante' in c_low: cols_map['tipo_comp'] = c
            elif ('nro' in c_low or 'n°' in c_low or 'numero' in c_low or 'número' in c_low) and 'comprobante' in c_low: cols_map['nro'] = c
            elif 'importe' in c_low: cols_map['monto'] = c
            elif 'razon social' in c_low or 'denominaci' in c_low: cols_map['razon_social'] = c
            elif 'operaci' in c_low: cols_map['operacion'] = c
            # Fecha Ret./Perc.: columna con 'fecha' pero SIN 'comprobante' (ej: "Fecha Ret./Perc.")
            elif 'fecha' in c_low and 'comprobante' not in c_low and 'registra' not in c_low:
                cols_map['fecha_ret'] = c
        # Pasada 2: fallback para columnas sin 'comprobante' (ej: 'Tipo', 'Nro', 'Fecha')
        for c in df.columns:
            c_low = str(c).lower().strip()
            if 'fecha' not in cols_map and 'fecha' in c_low: cols_map['fecha'] = c
            elif 'tipo_comp' not in cols_map and c_low.startswith('tipo'): cols_map['tipo_comp'] = c
            elif 'nro' not in cols_map and ('nro' in c_low or 'n°' in c_low or 'numero' in c_low or 'número' in c_low): cols_map['nro'] = c

        for idx, row in df.iterrows():
            cuit_raw = str(row.get(cols_map.get('cuit', 'CUIT'), '')).strip()
            cuit_limpio = cuit_raw.replace('-', '').replace('.0', '').strip()
            if not cuit_limpio or cuit_limpio == 'nan':
                continue
                
            if len(cuit_limpio) == 11 and '-' not in cuit_raw:
                cuit_raw = f"{cuit_limpio[:2]}-{cuit_limpio[2:10]}-{cuit_limpio[10]}"
            
            # Monto: viene como str por dtype=str, convertir a float manualmente
            monto_str = str(row.get(cols_map.get('monto', 'Importe'), '0')).strip()
            monto_str = monto_str.replace('.', '').replace(',', '.') if ',' in monto_str else monto_str
            try:
                monto_f = float(monto_str or 0)
            except ValueError:
                monto_f = 0.0
            
            op_raw = str(row.get(cols_map.get('operacion', 'Operacion'), 'PERCEPCION'))
            seccion = "R" if 'reten' in op_raw.lower() else "P"

            rz = str(row.get(cols_map.get('razon_social', 'Razon Social'), '')).strip()
            # Nota de crédito informada en positivo → negativa, igual que en Mendez
            _tipo_nc = str(row.get(cols_map.get('tipo_comp', 'Tipo'), '')).strip()
            if monto_f > 0 and _es_nota_credito(_tipo_nc):
                monto_f = -monto_f
            fecha_s = str(row.get(cols_map.get('fecha', 'Fecha'), '')).strip()
            # Fecha de la retención/percepción (distinta a la fecha del comprobante)
            fecha_ret_s = str(row.get(cols_map.get('fecha_ret', ''), '')).strip()
            if fecha_ret_s in ('', 'nan', 'None'):
                fecha_ret_s = ''

            # Nro: viene como str limpio (sin notación científica gracias a dtype=str)
            nro_m = str(row.get(cols_map.get('nro', 'Nro'), '')).strip()
            tipo_c = str(row.get(cols_map.get('tipo_comp', 'Tipo'), '')).strip()

            pv_norm, nro_norm = _split_pv_nro_arca(nro_m, partir=(seccion == "P"))

            registro = {
                'tipo_reg':    seccion,
                'cod_jur':     '00000',
                'cuit':        cuit_raw,
                'cuit_limpio': cuit_limpio,
                'fecha':       fecha_s,
                'fecha_ret':   fecha_ret_s,
                'pv':          pv_norm,
                'pv_norm':     pv_norm,
                'nro':         nro_m,
                'nro_norm':    nro_norm,
                'tipo_comp':   tipo_c,
                'monto':       monto_f,
                'razon_social': rz
            }
            
            if seccion == "P":
                percepciones.append(registro)
            else:
                retenciones.append(registro)
                
        return {'percepciones': percepciones, 'retenciones': retenciones}

    # ── Función de parsing del TXT ARBA ─────────────────────────────────────────────
    def parsear_arba_iibb(content: str, tipo_default: str = None) -> dict:
        """
        Parsea el archivo TXT de ARBA de percepciones/retenciones de IIBB Buenos Aires.

        El archivo puede tener secciones marcadas por cabeceras de texto:
            PERCEPCIONES:  (o la línea contiene 'PERCEP')
            ... líneas de datos ...
            rETENCIONES:   (o la línea contiene 'RETEN')
            ... líneas de datos ...

        Si no se detectan cabeceras, usa tipo_default ('P' o 'R') para todos los registros.

        Formato de cada línea de datos:
            Posición  1- 3: Código jurisdicción (029=Bs.As. percep, 019=Bs.As. reten)
            Posición  4- 5: Código régimen ARBA (ej: 02)
            Posición  6-18: CUIT con guiones (XX-XXXXXXXX-X)
            Posición 19-28: Fecha DD/MM/YYYY
            Posición 29-33: PV sucursal (5 chars)
            Posición 34-52: Número comprobante (19 chars)
            Posición 53-54: Tipo comprobante (FC, FA, CA, R , O , etc.)
            Posición 55+  : Monto con ceros a la izquierda y coma decimal
        """
        percepciones = []
        retenciones  = []
        seccion_activa = tipo_default  # usar default si no hay headers

        for linea in content.splitlines():
            linea_strip = linea.strip()
            if not linea_strip:
                continue

            # Detectar cabecera de seción (case-insensitive, tolera espacios)
            linea_upper = linea_strip.upper()
            if 'PERCEP' in linea_upper and len(linea_strip) < 40:
                seccion_activa = "P"
                continue
            if 'RETEN' in linea_upper and len(linea_strip) < 40:
                seccion_activa = "R"
                continue

            # Ignorar si es muy corta o si empieza con letra (cabecera de texto)
            if seccion_activa is None or len(linea_strip) < 30:
                continue
            # Ignorar líneas que no empiezan con dígito (son cabeceras de texto)
            if not linea_strip[0].isdigit():
                continue

            # TXT de retenciones SIRTAC (CT): otro ancho de campos (prefijo "902" de
            # 3 chars, sucursal de 4, constancia de 16). Siempre son retenciones.
            reg_sirtac = parsear_linea_retencion_arba(linea_strip)
            if reg_sirtac and reg_sirtac['sirtac']:
                reg_sirtac.update({'tipo_reg': 'R', 'tipo_comp': 'SIRTAC'})
                retenciones.append(reg_sirtac)
                continue

            try:
                # Campos comunes a ambas secciones
                # Formato (0-indexed):
                #   [0:5]   → código jurisdicción + régimen (ej: 02902)
                #   [5:18]  → CUIT con guiones: XX-XXXXXXXX-X (13 chars)
                #   [18:28] → Fecha DD/MM/YYYY (10 chars)
                #   [28:33] → PV sucursal (5 chars)
                #   [33:53] → Número comprobante (20 chars)
                #   [53:55] → Tipo comprobante (2 chars: FC, FA, CA, R , O …)
                #   [55:]   → Monto (con ceros a la izq. y coma decimal)
                cod_jur  = linea_strip[0:5]         # ej: "02902"
                cuit     = linea_strip[5:18]         # XX-XXXXXXXX-X
                fecha_s  = linea_strip[18:28]        # DD/MM/YYYY
                pv_s     = linea_strip[28:33]        # 5 chars
                nro_s    = linea_strip[33:53]        # 20 chars  ← era 33:52 (19), corregido
                tipo_c   = linea_strip[53:55].strip()  # FC, FA, CA, R, O…  ← era 52:54
                monto_s  = linea_strip[55:].strip()    # resto = monto  ← era 54:

                # Validar que la fecha tenga formato DD/MM/YYYY (sanity check)
                if len(fecha_s) < 10 or '/' not in fecha_s:
                    continue

                # Detectar formato CR (Constancias de Retención ARBA): tiene un campo
                # extra de 20 dígitos (nro_constancia) antes del importe real.
                # Ejemplo: "00000000000000020912000000628790,62"
                #           ←── 20 dígitos ──→←── monto ────→
                # Si los primeros 20 chars son todos dígitos sin coma → es formato CR.
                if len(monto_s) > 20 and monto_s[:20].isdigit() and ',' not in monto_s[:20]:
                    monto_s = monto_s[20:]

                # Convertir monto: quitar signo si es negativo, normalizar coma→punto
                signo = -1 if monto_s.startswith('-') else 1
                monto_limpio = monto_s.lstrip('-').replace('.', '').replace(',', '.')
                try:
                    monto_f = signo * float(monto_limpio)
                except ValueError:
                    monto_f = 0.0

                # Normalizar CUIT: quitar guiones para el cruce
                cuit_limpio = cuit.replace('-', '').strip()

                # Normalizar PV y nro: quitar ceros a la izquierda
                try:
                    pv_norm = str(int(pv_s))
                except ValueError:
                    pv_norm = pv_s.strip()
                try:
                    nro_norm = str(int(nro_s))
                except ValueError:
                    nro_norm = nro_s.strip()

                registro = {
                    'tipo_reg':    seccion_activa,   # 'P' o 'R'
                    'cod_jur':     cod_jur,          # 5 chars: ej "02902"
                    'cuit':        cuit.strip(),
                    'cuit_limpio': cuit_limpio,
                    'fecha':       fecha_s,
                    'pv':          pv_s.strip(),
                    'pv_norm':     pv_norm,
                    'nro':         nro_s.strip(),
                    'nro_norm':    nro_norm,
                    'tipo_comp':   tipo_c,
                    'monto':       monto_f,
                }

                if seccion_activa == "P":
                    percepciones.append(registro)
                else:
                    retenciones.append(registro)

            except Exception:
                continue   # Línea malformada → ignorar

        return {'percepciones': percepciones, 'retenciones': retenciones}


    # ── Card 01: TXT Mendez ─────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Archivo TXT Mendez (movimientos)</div>', unsafe_allow_html=True)
    uploaded_arba_txt_mendez = st.file_uploader(
        "Arrastrá el TXT de movimientos de Mendez o hacé click para seleccionarlo",
        type=["txt", "prn"],
        label_visibility="visible",
        key="cruce_arba_txt_mendez"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    # ── Card 02: Archivo del organismo ──────────────────────────────────────────────
    st.markdown(f'<div class="card"><div class="card-label">02 · Archivo {organismo} ({archivo_org})</div>', unsafe_allow_html=True)

    uploaded_arba_txt_arba = st.file_uploader(
        f"Arrastrá el archivo de {organismo} o hacé click para seleccionarlo",
        type=["txt", "csv", "xlsx", "xls"],
        label_visibility="visible",
        key="cruce_arba_txt_arba"
    )

    st.markdown('</div>', unsafe_allow_html=True)

    # ── Procesamiento con ambos archivos ────────────────────────────────────────────
    if uploaded_arba_txt_mendez and uploaded_arba_txt_arba:
        st.success(f"**{uploaded_arba_txt_mendez.name}** + **{uploaded_arba_txt_arba.name}** listos para analizar")

        # Configurar parámetro de cruce desde la UI
        tipo_default_arba = "P" if "Percepciones" in tipo_cruce_sel else "R"


        # ── Card 03: Acción ─────────────────────────────────────────────────────────
        st.markdown('<div class="card"><div class="card-label">03 · Procesar</div>', unsafe_allow_html=True)

        if st.button("⬡  Cruzar y exportar Excel"):
            try:
                # ── 1. Parsear TXT Mendez ────────────────────────────────────────────
                with st.spinner("Parseando TXT Mendez..."):
                    txt_mendez_content = uploaded_arba_txt_mendez.getvalue().decode("latin-1", errors="replace")
                    transacciones_arba, meta_arba = parsear_archivo(content=txt_mendez_content)

                    # Extraer mes y año de Mendez desde el encabezado (ej. "Desde 01/03/2026 hasta...")
                    import re
                    mes_anio_mendez = ""
                    if meta_arba and meta_arba.get('periodo'):
                        match_ma = re.search(r'/(\d{2}/\d{4}|\d{2}/\d{2})', meta_arba['periodo'])
                        if match_ma:
                            mes_anio_mendez = match_ma.group(1)


                if not transacciones_arba:
                    st.error("No se encontraron transacciones en el TXT Mendez. Verificá el formato.")
                else:
                    # ── 2. Parsear Archivo de Organismo ───────────────────────────────────
                    with st.spinner(f"Parseando archivo de {organismo}..."):
                        if organismo == "ARBA":
                            arba_content = uploaded_arba_txt_arba.getvalue().decode("latin-1", errors="replace")
                            arba_data    = parsear_arba_iibb(arba_content, tipo_default=tipo_default_arba)
                        elif organismo == "AGIP":
                            agip_content = uploaded_arba_txt_arba.getvalue()
                            arba_data    = parsear_agip_iibb(agip_content)
                        elif organismo in ("IVA", "Ganancias"):
                            iva_content = uploaded_arba_txt_arba.getvalue()
                            arba_data    = parsear_iva_xls(iva_content)

                    # Alias de visualización: IVA/Ganancias → ARCA en títulos y nombres de hojas
                    label_organismo = "ARCA" if organismo in ("IVA", "Ganancias") else organismo

                    percepciones = arba_data['percepciones']
                    retenciones  = arba_data['retenciones']
                    # Filtrar por tipo seleccionado: si el usuario elige "Retenciones"
                    # no incluir percepciones y viceversa (evita falsos cruces si el
                    # archivo del organismo contiene ambos tipos a la vez).
                    if tipo_default_arba == "P":
                        registros_activos = percepciones
                    elif tipo_default_arba == "R":
                        registros_activos = retenciones
                    else:
                        registros_activos = percepciones + retenciones

                    # ARBA: "Retenciones" cruza sólo las comunes y "Retenciones SIRTAC" sólo
                    # las SIRTAC (aunque el TXT subido traiga las dos).
                    if organismo == "ARBA" and tipo_default_arba == "R":
                        registros_activos = [r for r in registros_activos if bool(r.get('sirtac')) == solo_sirtac]

                    if tipo_default_arba == "P":
                        label_tipo = "Percepciones"
                        if organismo == "AGIP":
                            kw_mendez = ("CAP. FED.", "CAP", "FED", "CABA", "AGIP")
                            excl_mendez = ("ADUA", "I.V.A", "IVA", "GCIAS")
                        elif organismo == "IVA":
                            kw_mendez = ("IVA", "I.V.A", "AGREGADO")
                            excl_mendez = ("ADUA", "GCIAS")
                        elif organismo == "Ganancias":
                            kw_mendez = ("GCIAS", "GANANCIAS", "GCIA")
                            excl_mendez = ("ADUA", "I.V.A", "IVA", "SIRCREB", "SIRTAC")
                        else:
                            kw_mendez = ("BS.AS", "BSAS", "BS AS", "BUENOS AIRES")
                            excl_mendez = ("ADUA", "I.V.A", "IVA", "GCIAS")
                    elif tipo_default_arba == "R":
                        label_tipo = "Retenciones"
                        if organismo == "AGIP":
                            kw_mendez = ("CAP. FED.", "CAP", "FED", "CABA", "AGIP")
                            excl_mendez = ("SIRCREB", "SIRTAC", "BCO", "GCIAS", "IVA", "BANCO", "BANCAR")
                        elif organismo == "IVA":
                            kw_mendez = ("IVA", "I.V.A", "AGREGADO")
                            excl_mendez = ("SIRCREB", "SIRTAC", "BCO", "GCIAS", "BANCO", "BANCAR")
                        elif organismo == "Ganancias":
                            kw_mendez = ("GCIAS", "GANANCIAS", "GCIA")
                            excl_mendez = ("SIRCREB", "SIRTAC", "BCO", "IVA", "BANCO", "BANCAR")
                        else:
                            kw_mendez = ("BS.AS", "BSAS", "BS AS", "BUENOS AIRES")
                            excl_mendez = ("SIRCREB", "SIRTAC", "BCO", "GCIAS", "IVA", "BANCO", "BANCAR")
                            if solo_sirtac:
                                label_tipo = "Retenciones SIRTAC"
                    else:
                        label_tipo = "Percepciones + Retenciones"
                        if organismo == "AGIP":
                            kw_mendez = ("CAP. FED.", "CAP", "FED", "CABA", "AGIP")
                            excl_mendez = ("ADUA", "I.V.A", "IVA", "GCIAS", "SIRCREB", "SIRTAC", "BCO", "BANCO")
                        elif organismo == "IVA":
                            kw_mendez = ("IVA", "I.V.A", "AGREGADO")
                            excl_mendez = ("ADUA", "GCIAS", "SIRCREB", "SIRTAC", "BCO", "BANCO")
                        elif organismo == "Ganancias":
                            kw_mendez = ("GCIAS", "GANANCIAS", "GCIA")
                            excl_mendez = ("ADUA", "I.V.A", "IVA", "SIRCREB", "SIRTAC", "BCO", "BANCO")
                        else:
                            kw_mendez = ("BS.AS", "BSAS", "BS AS", "BUENOS AIRES")
                            excl_mendez = ("ADUA", "I.V.A", "IVA", "GCIAS", "SIRCREB", "SIRTAC", "BCO", "BANCO")

                    if not registros_activos:
                        st.warning(
                            f"El archivo de {organismo} no contiene {label_tipo.lower()}. "
                            f"Verificá el archivo o el tipo de deducción elegido."
                        )
                    else:
                        # ── 3. Extraer percepciones/retenciones del organismo de Mendez ─────
                        with st.spinner("Cruzando por CUIT..."):
                            IVA_RATES_SET = {
                                'Tasa 21%', 'T.21%', 'C.F.21%', 'Tasa 27%', 'T.27%',
                                'Tasa 10.5%', 'Tasa 10,5%', 'T.10.5%', 'T.10,5%',
                                'C.F.10.5%', 'C.F.10,5%', 'Tasa 5%', 'T.5%',
                                'Tasa 2.5%', 'Tasa 2,5%', 'T.2.5%', 'T.2,5%',
                                'T.IMP 21%', 'T.IMP 10%', 'Exento', 'R.Monot21', 'R.Mont.10',
                            }
                            def _es_bsas_comp(nombre: str, tipo_reg: str) -> bool:
                                """Filtra sub-conceptos de Mendez que sean del Organismo actual."""
                                if not nombre or nombre in IVA_RATES_SET:
                                    return False
                                nu = nombre.upper()
                                # Retenciones SIRTAC: cualquier concepto que diga "SIRTAC"
                                # (en Mendez no siempre dicen "RET" ni la provincia).
                                if solo_sirtac:
                                    return "SIRTAC" in nu
                                # Debe contener la keyword de tipo (PERC o RET)
                                if tipo_reg == "P" and "PERC" not in nu:
                                    return False
                                if tipo_reg == "R" and "RET" not in nu:
                                    return False
                                if tipo_reg is None:
                                    if "PERC" not in nu and "RET" not in nu:
                                        return False
                                # Debe contener la keyword del organismo
                                if not any(kw in nu for kw in kw_mendez):
                                    return False
                                # Excluir no deseados
                                if any(x in nu for x in excl_mendez):
                                    return False
                                return True

                            # Acumular monto del organismo por CUIT desde Mendez
                            mendez_por_cuit = {}   # cuit_limpio → monto
                            mendez_detalle  = []   # registros para hoja detalle

                            for t in transacciones_arba:
                                cuit_raw = t.get('CUIT', '')
                                cuit_limpio = cuit_raw.replace('-', '').strip()
                                if not cuit_limpio:
                                    continue

                                monto_bsas = 0.0
                                concepto_encontrado = ''

                                # Desde la tasa principal
                                tasa = t.get('Tasa', '')
                                if tasa and _es_bsas_comp(tasa, tipo_default_arba):
                                    monto_bsas += t.get('Neto', 0.0)
                                    concepto_encontrado = tasa

                                # Desde sub-conceptos
                                for s in t.get('SubConceptos', []):
                                    nom = s.get('Concepto', '')
                                    if _es_bsas_comp(nom, tipo_default_arba):
                                        m = s['Neto'] if s.get('Neto', 0) != 0 else s.get('Percepcion', 0)
                                        monto_bsas += m
                                        if not concepto_encontrado:
                                            concepto_encontrado = nom

                                if monto_bsas != 0.0:
                                    # Invertir signo si es Nota de Crédito (NC)
                                    if t.get('Tipo') == 'NC':
                                        monto_bsas = -monto_bsas

                                    mendez_por_cuit[cuit_limpio] = mendez_por_cuit.get(cuit_limpio, 0.0) + monto_bsas

                                    # Separar PV y Nro del número (quitar letra final si existe)
                                    numero_raw = t.get('Numero', '')
                                    if '-' in numero_raw:
                                        pv_m = numero_raw.split('-')[0].lstrip('0') or '0'
                                        nro_m = numero_raw.split('-')[1]
                                    else:
                                        pv_m  = numero_raw[:5].lstrip('0') or '0'
                                        nro_m = numero_raw[5:]
                                    # Quitar letra final del número
                                    if nro_m and nro_m[-1].isalpha():
                                        nro_m = nro_m[:-1]
                                    try:
                                        nro_m = str(int(nro_m))
                                        pv_m  = str(int(pv_m))
                                    except ValueError:
                                        pass
                                    # CUIT con guiones para la hoja
                                    cuit_raw_fmt = cuit_raw if '-' in cuit_raw else (
                                        f"{cuit_raw[:2]}-{cuit_raw[2:10]}-{cuit_raw[10]}" if len(cuit_raw) == 11 else cuit_raw
                                    )
                                    
                                    # Formatear Fecha Mendez
                                    dia_raw = str(t.get('Fecha', '')).strip()
                                    fecha_fmt = dia_raw
                                    if dia_raw.isdigit() and mes_anio_mendez:
                                        fecha_fmt = f"{int(dia_raw):02d}/{mes_anio_mendez}"

                                    mendez_detalle.append({
                                        'CUIT':         cuit_raw_fmt,
                                        'Proveedor':    t.get('Proveedor', ''),
                                        'Fecha Emision': fecha_fmt,
                                        'Tipo Comp.': t.get('Tipo', ''),

                                        'PV':         int(pv_m) if str(pv_m).isdigit() else pv_m,
                                        'Nro':        int(nro_m) if str(nro_m).isdigit() else nro_m,
                                        'Monto':      round(monto_bsas, 2),
                                        # Claves internas para el matching (no van al Excel)
                                        '_pv':        str(pv_m),
                                        '_nro':       str(nro_m),
                                        '_fecha':     fecha_fmt,
                                    })

                            # Acumular monto por CUIT desde el organismo
                            arba_por_cuit = {}   # cuit_limpio → monto
                            for r in registros_activos:
                                ck = r['cuit_limpio']
                                arba_por_cuit[ck] = arba_por_cuit.get(ck, 0.0) + r['monto']

                            # Construir tabla de cruce
                            all_cuits = set(mendez_por_cuit.keys()) | set(arba_por_cuit.keys())
                            # Construir lookup CUIT → proveedor desde Mendez
                            cuit_proveedor = {}
                            for t in transacciones_arba:
                                ck = t.get('CUIT', '').replace('-', '').strip()
                                if ck and ck not in cuit_proveedor:
                                    cuit_proveedor[ck] = t.get('Proveedor', '')

                            # Integrar razon social de AGIP o si está disponible en padrón
                            for r in registros_activos:
                                ck = r['cuit_limpio']
                                if ck not in cuit_proveedor and r.get('razon_social'):
                                    cuit_proveedor[ck] = r['razon_social']

                            # Buscar en el padrón de ARCA los CUITs que no están en Mendez ni en el Padrón
                            cuits_faltantes = [ck for ck in arba_por_cuit.keys() if ck not in cuit_proveedor]
                            if cuits_faltantes and arca_credenciales():
                                from arca_padron import ArcaError
                                prog_text = f"Buscando {len(cuits_faltantes)} proveedores en ARCA..."
                                progress_bar = st.progress(0, text=prog_text)
                                error_arca = None
                                for idx_cf, ck in enumerate(cuits_faltantes):
                                    rz = None
                                    if not error_arca:
                                        try:
                                            rz = obtener_razon_social_arca(ck)
                                        except ArcaError as e:
                                            error_arca = str(e)  # auth/conexión: no seguir consultando
                                    cuit_proveedor[ck] = f"{rz} (ARCA)" if rz else "⚠ SIN PROVEEDOR"
                                    progress_bar.progress((idx_cf + 1) / len(cuits_faltantes), text=prog_text)
                                progress_bar.empty()
                                if error_arca:
                                    st.warning(
                                        f"No se pudieron buscar proveedores en ARCA: {error_arca} "
                                        f"Los CUITs sin nombre quedaron como ⚠ SIN PROVEEDOR."
                                    )
                            elif cuits_faltantes:
                                for ck in cuits_faltantes:
                                    cuit_proveedor[ck] = "⚠ SIN PROVEEDOR"

                            filas_cruce = []
                            for ck in sorted(all_cuits):
                                m_mendez = mendez_por_cuit.get(ck, 0.0)
                                m_arba   = arba_por_cuit.get(ck, 0.0)
                                diff     = round(m_arba - m_mendez, 2)
                                # Formatear CUIT con guiones
                                cuit_fmt = f"{ck[:2]}-{ck[2:10]}-{ck[10]}" if len(ck) == 11 else ck
                                # Estado
                                if diff == 0.0:
                                    count_m = sum(1 for x in mendez_detalle if str(x.get('CUIT', '')).replace('-', '') == ck)
                                    count_a = sum(1 for r in registros_activos if r['cuit_limpio'] == ck)
                                    if count_m == 0 and count_a > 0:
                                        estado = "⚠ Falta en Mendez"
                                    elif count_a == 0 and count_m > 0:
                                        estado = f"⚠ Falta en {organismo}"
                                    elif count_m != count_a:
                                        estado = "⚠ Diferencia"
                                    else:
                                        estado = "✓ OK"
                                elif m_mendez == 0.0:
                                    estado = "⚠ Falta en Mendez"
                                elif m_arba == 0.0:
                                    estado = f"⚠ Falta en {organismo}"
                                else:
                                    estado = "⚠ Diferencia"
                                filas_cruce.append({
                                    'CUIT': cuit_fmt,
                                    'Proveedor': cuit_proveedor.get(ck, ''),
                                    f'Total {organismo} ({label_tipo})': round(m_arba, 2),
                                    'Total Mendez': round(m_mendez, 2),
                                    f'Diferencia ({organismo} - Mendez)': diff,
                                    'Estado': estado,
                                })

                            df_cruce = pd.DataFrame(filas_cruce)
                            # Helper subtotales
                            def agregar_subtotales_cuit(lista_dicts, col_monto='Monto'):
                                if not lista_dicts: return []
                                # Ordenar por CUIT y Fecha
                                lista_dicts.sort(key=lambda x: (x.get('CUIT', ''), x.get('Fecha Emision', '')))
                                filas_out = []
                                last_cuit = None
                                last_prov = ""
                                run_sum = 0.0
                                for r in lista_dicts:
                                    cuit = r.get('CUIT', '')
                                    prov = r.get('Proveedor', '')

                                    if last_cuit is not None and cuit != last_cuit:
                                        sub = {k: '' for k in lista_dicts[0].keys()}
                                        sub['CUIT'] = last_cuit
                                        sub['Proveedor'] = f"{last_prov} (SUBTOTAL)" if last_prov else "(SUBTOTAL)"
                                        sub[col_monto] = run_sum
                                        filas_out.append(sub)
                                        run_sum = 0.0
                                        
                                    if prov and "SIN PROVEEDOR" not in prov:
                                        last_prov = prov
                                    
                                    last_cuit = cuit
                                    run_sum += r.get(col_monto, 0.0)
                                    filas_out.append(r)
                                
                                if last_cuit is not None:
                                    sub = {k: '' for k in lista_dicts[0].keys()}
                                    sub['CUIT'] = last_cuit
                                    sub['Proveedor'] = f"{last_prov} (SUBTOTAL)" if last_prov else "(SUBTOTAL)"
                                    sub[col_monto] = run_sum

                                    filas_out.append(sub)
                                return filas_out

                            # Para IVA/Ganancias: la columna PV se reutiliza para mostrar la Fecha Ret./Perc.
                            # (el Nro ya incluye el número completo sin necesidad de PV separado)
                            _usa_fecha_ret = organismo in ('IVA', 'Ganancias')
                            _pv_col_lbl = 'Fecha Ret./Perc.' if _usa_fecha_ret else 'PV'
                            arba_detalle_list = [
                                {
                                    'CUIT':        r['cuit'],
                                    'Proveedor':   cuit_proveedor.get(r['cuit_limpio'], ''),
                                    'Fecha Emision': r['fecha'],
                                    'Tipo Comp.':    r['tipo_comp'],
                                    _pv_col_lbl:   r.get('fecha_ret', '') if _usa_fecha_ret
                                                   else (int(r['pv_norm']) if str(r['pv_norm']).isdigit() else r['pv_norm']),
                                    # IVA/Ganancias: la columna PV muestra la Fecha Ret./Perc., así que el
                                    # Nro va completo en formato estándar PPPPP-NNNNNNNN.
                                    'Nro':         (f"{int(r['pv_norm']):05d}-{int(r['nro_norm']):08d}"
                                                    if _usa_fecha_ret and str(r['pv_norm']).isdigit()
                                                    and str(r['nro_norm']).isdigit()
                                                    else int(r['nro_norm']) if str(r['nro_norm']).isdigit()
                                                    else r['nro_norm']),
                                    'Monto':       r['monto'],
                                    # Claves internas para el matching (no van al Excel)
                                    '_pv':         str(r.get('pv_norm', '')),
                                    '_nro':        str(r.get('nro_norm', '')),
                                    '_fecha':      r['fecha'],
                                    '_fecha_ret':  r.get('fecha_ret', ''),
                                }
                                for r in registros_activos
                            ]

                            # Consolidar registros del organismo que dividen una percepción
                            # en varios movimientos para el mismo (CUIT, Nro). Excepción: bancos,
                            # que informan percepciones de forma especial y deben mantenerse separados.
                            _grupos = {}
                            _orden = []
                            for _r in arba_detalle_list:
                                _prov = str(_r.get('Proveedor', '')).upper()
                                if 'BANCO' in _prov:
                                    _key = ('_uniq_', id(_r))
                                else:
                                    _key = (str(_r.get('CUIT', '')).replace('-', ''), str(_r.get('Nro', '')))
                                if _key not in _grupos:
                                    _grupos[_key] = []
                                    _orden.append(_key)
                                _grupos[_key].append(_r)
                            _consolidados = []
                            for _k in _orden:
                                _regs = _grupos[_k]
                                if len(_regs) == 1:
                                    _regs[0]['_original_rows'] = [_regs[0]]
                                    _consolidados.append(_regs[0])
                                else:
                                    _base = _regs[0].copy()
                                    _base['Monto'] = round(sum(_x.get('Monto', 0) for _x in _regs), 2)
                                    _base['_original_rows'] = _regs[:]
                                    _consolidados.append(_base)
                            arba_detalle_list = _consolidados

                            # ═════════════════════════════════════════════════════════════
                            # MOTOR DE MATCHING POR COMPROBANTE
                            # 1) Normaliza PV / Nro / fecha de ambas fuentes.
                            # 2) Agrupa Mendez por (CUIT, PV, Nro): un comprobante partido en
                            #    varias líneas o cargado dos veces se compara por su total (el
                            #    organismo ya viene consolidado por CUIT + Nro más arriba).
                            # 3) Arma todas las parejas posibles de cada CUIT, las ordena por
                            #    confianza y asigna la MEJOR (no la primera que aparece):
                            #      N1 · mismo Nro y mismo importe (±$1)        → ✓ Ok
                            #      N2 · mismo Nro, importe distinto            → ⚠ Dif. importe
                            #      N3 · sin Nro, mismo importe, fecha ±5 días  → ✓ Ok (por importe)
                            #    Lo que queda sin pareja                       → ⚠ Falta en …
                            # ═════════════════════════════════════════════════════════════
                            from datetime import datetime as _dt
                            TOL_REDONDEO = 1.00
                            DIAS_FECHA = 5

                            def _fecha_d(s):
                                s = str(s or '').strip()[:10]
                                for _fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d/%m/%y', '%d-%m-%Y'):
                                    try:
                                        return _dt.strptime(s, _fmt).date()
                                    except ValueError:
                                        pass
                                return None

                            def _norm_pv_nro(pv, nro):
                                pv, nro = str(pv or '').strip(), str(nro or '').strip()
                                if '-' in nro:  # "00001-00000100" en un solo campo
                                    pv, nro = nro.split('-', 1)
                                pv = re.sub(r'\D', '', pv).lstrip('0')
                                nro = re.sub(r'\D', '', nro).lstrip('0')
                                return pv, nro

                            def _pv_pegado(a, b):
                                """b trae PV + Nro en un solo número con ceros (ej. 9397-4415 vs 9397000004415)."""
                                return bool(a['pv']) and b['nro'].startswith(a['pv']) and \
                                    b['nro'][len(a['pv']):].lstrip('0') == a['nro']

                            def _score_nro(a, b):
                                """2 = mismo Nro (PV compatible) · 1 = coincidencia parcial · 0 = no coincide."""
                                if not a['nro'] or not b['nro']:
                                    return 0
                                if a['nro'] == b['nro']:
                                    return 2 if (not a['pv'] or not b['pv'] or a['pv'] == b['pv']) else 1
                                if _pv_pegado(a, b) or _pv_pegado(b, a):
                                    return 2
                                corto, largo = sorted((a['nro'], b['nro']), key=len)
                                # PV + Nro juntos en un mismo campo (ej. IVA: 11700025262 vs 25262)
                                if len(corto) >= 5 and largo.endswith(corto):
                                    return 1
                                return 0

                            def _cuit_key(rec):
                                return str(rec.get('CUIT', '')).replace('-', '').strip()

                            def _fmt_cuit(ck):
                                return f"{ck[:2]}-{ck[2:10]}-{ck[10]}" if len(ck) == 11 else ck

                            # Grupos de Mendez por (CUIT, PV, Nro)
                            grupos_men = {}
                            for _r in mendez_detalle:
                                _pv, _nr = _norm_pv_nro(_r.get('_pv'), _r.get('_nro'))
                                _key = (_cuit_key(_r), _pv, _nr) if _nr else ('_uniq_', id(_r))
                                _g = grupos_men.setdefault(_key, {
                                    'cuit': _cuit_key(_r), 'pv': _pv, 'nro': _nr, 'monto': 0.0,
                                    'fechas': [f for f in [_fecha_d(_r.get('_fecha'))] if f], 'recs': [],
                                })
                                _g['monto'] = round(_g['monto'] + _r.get('Monto', 0), 2)
                                _g['recs'].append(_r)
                            grupos_men = list(grupos_men.values())
                            # Grupos del organismo (ya consolidados por CUIT + Nro)
                            grupos_org = []
                            for _r in arba_detalle_list:
                                _pv, _nr = _norm_pv_nro(_r.get('_pv'), _r.get('_nro'))
                                # Fecha del comprobante y, si la hay, fecha de la retención/percepción
                                # (IVA/Ganancias): Mendez puede tener cualquiera de las dos.
                                grupos_org.append({
                                    'cuit': _cuit_key(_r), 'pv': _pv, 'nro': _nr,
                                    'monto': round(_r.get('Monto', 0), 2),
                                    'fechas': [f for f in (_fecha_d(_r.get('_fecha')), _fecha_d(_r.get('_fecha_ret'))) if f],
                                    'recs': [_r],
                                })

                            _men_x_cuit, _org_x_cuit = {}, {}
                            for _g in grupos_men: _men_x_cuit.setdefault(_g['cuit'], []).append(_g)
                            for _g in grupos_org: _org_x_cuit.setdefault(_g['cuit'], []).append(_g)

                            pares = []  # (grupo Mendez, grupo organismo, nivel, diferencia organismo − Mendez)
                            for ck in sorted(all_cuits):
                                gm_list = _men_x_cuit.get(ck, [])
                                go_list = _org_x_cuit.get(ck, [])
                                candidatos = []
                                for im, gm in enumerate(gm_list):
                                    for io_, go in enumerate(go_list):
                                        s = _score_nro(gm, go)
                                        d = round(go['monto'] - gm['monto'], 2)
                                        dias = min((abs((fm - fo).days) for fm in gm['fechas'] for fo in go['fechas']),
                                                   default=None)
                                        if s and abs(d) <= TOL_REDONDEO:
                                            nivel = 1
                                        elif s:
                                            nivel = 2
                                        elif abs(d) < 0.005 and (dias is None or dias <= DIAS_FECHA):
                                            nivel = 3
                                        else:
                                            continue
                                        candidatos.append((nivel, -s, abs(d), 99 if dias is None else dias, im, io_, d))
                                candidatos.sort()
                                usados_m, usados_o = set(), set()
                                for nivel, _s, _ad, _dd, im, io_, d in candidatos:
                                    if im in usados_m or io_ in usados_o:
                                        continue
                                    usados_m.add(im); usados_o.add(io_)
                                    pares.append((gm_list[im], go_list[io_], nivel, d))

                            # En RETENCIONES el organismo informa el Nro del certificado de retención,
                            # no el del comprobante de Mendez: cruzar por importe + fecha es lo normal
                            # y no se manda a revisar. En percepciones sí (debería coincidir el Nro).
                            _ret = (tipo_default_arba == "R")
                            ETQ_NIVEL = {1: '✓ Ok', 2: '⚠ Dif. importe', 3: '✓ Ok' if _ret else '✓ Ok (por importe)'}
                            for gm, go, nivel, d in pares:
                                gm['nivel'] = go['nivel'] = nivel
                                for _r in gm['recs'] + go['recs']:
                                    _r['_estado'] = ETQ_NIVEL[nivel]

                            # Sin pareja → hojas "DE MAS EN …"
                            lista_m_dif, lista_a_dif = [], []
                            for _g in grupos_men:
                                if 'nivel' not in _g:
                                    for _r in _g['recs']:
                                        _r['_estado'] = f'⚠ Falta en {organismo}'
                                        _c = _r.copy(); _c['CUIT'] = _fmt_cuit(_g['cuit'])
                                        lista_m_dif.append(_c)
                            for _g in grupos_org:
                                if 'nivel' not in _g:
                                    for _r in _g['recs']:
                                        _r['_estado'] = '⚠ Falta en Mendez'
                                        for _orig in _r.get('_original_rows', [_r]):
                                            _c = _orig.copy(); _c['CUIT'] = _fmt_cuit(_g['cuit'])
                                            lista_a_dif.append(_c)
                            lista_m_dif.sort(key=lambda x: x['CUIT'])
                            lista_a_dif.sort(key=lambda x: x['CUIT'])

                            # Parejas a revisar → hoja "A REVISAR" (ambos importes en la misma fila)
                            def _nro_txt(g):
                                return f"{g['pv']}-{g['nro']}" if g['pv'] and g['nro'] else (g['nro'] or '')
                            MOTIVOS = {
                                1: 'Diferencia de redondeo',
                                2: 'Mismo comprobante, importe distinto',
                                3: 'Coincide sólo por importe (sin Nro)',
                            }
                            lista_revisar = []
                            for gm, go, nivel, d in pares:
                                if nivel == 1 and abs(d) < 0.005:
                                    continue
                                if nivel == 3 and _ret:
                                    continue
                                motivo = MOTIVOS[nivel]
                                if len(gm['recs']) > 1:
                                    motivo = f"Cargado {len(gm['recs'])} veces en Mendez"
                                lista_revisar.append({
                                    'CUIT': _fmt_cuit(gm['cuit']),
                                    'Proveedor': cuit_proveedor.get(gm['cuit'], ''),
                                    'Motivo': motivo,
                                    'Nro Mendez': _nro_txt(gm),
                                    f'Nro {label_organismo}': _nro_txt(go),
                                    'Fecha Mendez': gm['recs'][0].get('Fecha Emision', ''),
                                    f'Fecha {label_organismo}': go['recs'][0].get('Fecha Emision', ''),
                                    'Importe Mendez': gm['monto'],
                                    f'Importe {label_organismo}': go['monto'],
                                })
                            lista_revisar.sort(key=lambda x: (x['CUIT'], x['Motivo']))

                            # ── Estado por CUIT: un único criterio para pantalla y Excel ──
                            # ✓ OK sólo si los totales coinciden y TODOS sus comprobantes
                            # quedaron emparejados sin advertencias. La fórmula del Excel
                            # replica esta lógica contando los "⚠" de las hojas de detalle.
                            _cnt_men, _cnt_org, _warn = {}, {}, {}
                            for _r in mendez_detalle:
                                _c = _cuit_key(_r)
                                _cnt_men[_c] = _cnt_men.get(_c, 0) + 1
                                if str(_r.get('_estado', '')).startswith('⚠'):
                                    _warn[_c] = _warn.get(_c, 0) + 1
                            for _r in arba_detalle_list:
                                _c = _cuit_key(_r)
                                _cnt_org[_c] = _cnt_org.get(_c, 0) + 1
                                if str(_r.get('_estado', '')).startswith('⚠'):
                                    _warn[_c] = _warn.get(_c, 0) + 1

                            def _estado_cuit(ck):
                                m_m = round(mendez_por_cuit.get(ck, 0.0), 2)
                                m_a = round(arba_por_cuit.get(ck, 0.0), 2)
                                if round(m_a - m_m, 2) == 0 and _warn.get(ck, 0) == 0:
                                    return "✓ OK"
                                if _cnt_men.get(ck, 0) == 0:
                                    return "⚠ Falta en Mendez"
                                if _cnt_org.get(ck, 0) == 0:
                                    return f"⚠ Falta en {organismo}"
                                return "⚠ Diferencia"

                            for _fila in filas_cruce:
                                _fila['Estado'] = _estado_cuit(_fila['CUIT'].replace('-', ''))
                            estado_cuit_fmt = {_fila['CUIT']: _fila['Estado'] for _fila in filas_cruce}

                            cols_out_men = ['CUIT', 'Proveedor', 'Fecha Emision', 'Tipo Comp.', 'PV', 'Nro', 'Monto']
                            cols_out_org = ['CUIT', 'Proveedor', 'Fecha Emision', 'Tipo Comp.', _pv_col_lbl, 'Nro', 'Monto']
                            df_mas_mendez = pd.DataFrame(lista_m_dif)[cols_out_men] if lista_m_dif else pd.DataFrame(columns=cols_out_men)
                            df_mas_org    = pd.DataFrame(lista_a_dif)[cols_out_org] if lista_a_dif else pd.DataFrame(columns=cols_out_org)

                            df_cruce      = pd.DataFrame(filas_cruce)
                            df_mendez_det = pd.DataFrame(agregar_subtotales_cuit(mendez_detalle))
                            df_arba_det   = pd.DataFrame(agregar_subtotales_cuit(arba_detalle_list))

                            if df_mendez_det.empty:
                                df_mendez_det = pd.DataFrame(columns=['CUIT', 'Proveedor', 'Fecha Emision', 'Tipo Comp.', 'PV', 'Nro', 'Monto'])
                                df_mendez_det['Estado'] = ''
                            else:
                                df_mendez_det['Estado'] = df_mendez_det['_estado'].fillna('').astype(str).replace('nan', '')
                                df_mendez_det.drop(columns=['_idx', '_estado', '_pv', '_nro', '_fecha'], inplace=True, errors='ignore')
                            df_mendez_det['Cantidad'] = ''

                            if df_arba_det.empty:
                                df_arba_det = pd.DataFrame(columns=['CUIT', 'Proveedor', 'Fecha Emision', 'Tipo Comp.', 'PV', 'Nro', 'Monto'])
                                df_arba_det['Estado'] = ''
                            else:
                                df_arba_det['Estado'] = df_arba_det['_estado'].fillna('').astype(str).replace('nan', '')
                                df_arba_det.drop(columns=['_idx', '_estado', '_original_rows', '_pv', '_nro', '_fecha', '_fecha_ret'], inplace=True, errors='ignore')
                            df_arba_det['Cantidad'] = ''



                        # ── 4. Stats ─────────────────────────────────────────────────
                        total_ok    = (df_cruce['Estado'] == '✓ OK').sum()
                        total_diff  = len(df_cruce) - total_ok
                        monto_total_arba   = sum(r['monto'] for r in registros_activos)
                        monto_total_mendez = sum(mendez_por_cuit.values())

                        st.success(f"✓  Cruce {organismo} · **{label_tipo}** completado")

                        st.markdown(f"""
                        <div class="stats-row">
                            <div class="stat-chip">
                                <span class="stat-val">{len(all_cuits):,}</span>
                                <span class="stat-lbl">CUITs totales</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val" style="color:#4ae8a0;">{total_ok:,}</span>
                                <span class="stat-lbl">Sin diferencia</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val" style="color:#f87171;">{total_diff:,}</span>
                                <span class="stat-lbl">Con diferencia</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val">{len(registros_activos):,}</span>
                                <span class="stat-lbl">Reg. {organismo}</span>
                            </div>
                            <div class="stat-chip">
                                <span class="stat-val" style="color:#facc15;">{len(lista_revisar):,}</span>
                                <span class="stat-lbl">A revisar</span>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)
                        # ── 5. Generar Excel de 3 hojas ──────────────────────────────
                        with st.spinner("Generando Excel..."):
                            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
                            from openpyxl.formatting.rule import CellIsRule, FormulaRule
                            from openpyxl.utils import get_column_letter

                            output_cruce = io.BytesIO()
                            with pd.ExcelWriter(output_cruce, engine='openpyxl') as writer:

                                # — Helper estilos ——————————————————————————————————————
                                HDR_FONT   = Font(bold=True, size=10, color='FFFFFF')
                                CTR        = Alignment(horizontal='center', vertical='center', wrap_text=True)
                                THIN       = Border(
                                    left=Side(style='thin', color='252935'),
                                    right=Side(style='thin', color='252935'),
                                    top=Side(style='thin', color='252935'),
                                    bottom=Side(style='thin', color='252935'),
                                )
                                FILL_TITLE = PatternFill('solid', fgColor='2F5496')
                                FILL_HDR_P = PatternFill('solid', fgColor='7B2D8B')   # violeta percepciones
                                FILL_HDR_R = PatternFill('solid', fgColor='C00000')   # rojo retenciones
                                FILL_HDR   = FILL_HDR_P if tipo_default_arba != "R" else FILL_HDR_R
                                FILL_OK    = PatternFill('solid', fgColor='E2EFDA')   # verde claro
                                FILL_DIFF  = PatternFill('solid', fgColor='FCE4D6')   # rojo claro
                                FILL_ZEBRA = PatternFill('solid', fgColor='F2F2F2')
                                FMT_MONEY  = '_-"$"* #,##0.00_-;[Red]-"$"* #,##0.00_-;_-"$"* "-"??_-;_-@_-'
                                razon      = meta_arba.get('razon_social', 'CONTRIBUYENTE').upper()
                                periodo    = meta_arba.get('periodo', '')

                                def _encabezado(ws, n_cols, titulo2, info3):
                                    lc = get_column_letter(n_cols)
                                    ws.merge_cells(f'A1:{lc}1')
                                    ws['A1'] = razon
                                    ws['A1'].font = Font(bold=True, size=13, color='FFFFFF')
                                    ws['A1'].fill = FILL_TITLE
                                    ws['A1'].alignment = CTR
                                    ws.row_dimensions[1].height = 22
                                    ws.merge_cells(f'A2:{lc}2')
                                    ws['A2'] = titulo2
                                    ws['A2'].font = Font(bold=True, size=12, color='FFFFFF')
                                    ws['A2'].fill = FILL_HDR
                                    ws['A2'].alignment = CTR
                                    ws.row_dimensions[2].height = 20
                                    ws.merge_cells(f'A3:{lc}3')
                                    ws['A3'] = info3
                                    ws['A3'].font = Font(bold=True, size=10, color='2F5496')
                                    ws['A3'].alignment = CTR
                                    ws.row_dimensions[3].height = 16

                                def _estilizar_hdr(ws, hdr_row, n_cols, fill=None):
                                    f = fill or FILL_HDR
                                    for c in range(1, n_cols + 1):
                                        cell = ws.cell(row=hdr_row, column=c)
                                        cell.font = HDR_FONT; cell.fill = f
                                        cell.alignment = CTR; cell.border = THIN

                                def _autofit_ws(ws, n_cols):
                                    for c in range(1, n_cols + 1):
                                        max_len = 0
                                        col_letter = get_column_letter(c)
                                        for row in ws.iter_rows(min_col=c, max_col=c):
                                            for cell in row:
                                                try:
                                                    if cell.value:
                                                        max_len = max(max_len, len(str(cell.value)))
                                                except:
                                                    pass
                                        ws.column_dimensions[col_letter].width = min(max_len + 3, 40)

                                # ══════ Hoja 1: CRUCE x CUIT (toda formulada) ══════════
                                # Las hojas de detalle deben crearse ANTES para que las
                                # referencias SUMIF/VLOOKUP funcionen
                                CRUCE_HEADERS = [
                                    'CUIT',
                                    'Proveedor',
                                    f'Total {organismo} ({label_tipo})',
                                    'Total Mendez',
                                    f'Diferencia ({organismo} - Mendez)',
                                    'Estado',
                                ]
                                n1 = len(CRUCE_HEADERS)
                                last_arba_row = max(len(df_arba_det) + 5, 6)
                                last_men_row  = max(len(df_mendez_det) + 5, 6)
                                _est_col_m = get_column_letter(list(df_mendez_det.columns).index('Estado') + 1)
                                _est_col_a = get_column_letter(list(df_arba_det.columns).index('Estado') + 1)

                                ws1 = writer.book.create_sheet('Cruce x CUIT', 0)
                                _encabezado(ws1, n1,
                                    f'CRUCE {organismo} · {label_tipo.upper()}',
                                    f'CUIT: {meta_arba.get("cuit_empresa","")} | {periodo} | {len(all_cuits)} CUITs'
                                )
                                ws1.row_dimensions[4].height = 4
                                for c_i, h in enumerate(CRUCE_HEADERS, start=1):
                                    cell = ws1.cell(row=5, column=c_i, value=h)
                                    cell.font = HDR_FONT; cell.fill = FILL_HDR
                                    cell.alignment = CTR; cell.border = THIN

                                cuits_sorted = sorted(all_cuits)
                                for row_i, ck in enumerate(cuits_sorted, start=6):
                                    cuit_fmt = f"{ck[:2]}-{ck[2:10]}-{ck[10]}" if len(ck) == 11 else ck

                                    # A: CUIT (valor estático)
                                    ws1.cell(row_i, 1).value = cuit_fmt

                                    # B: Proveedor → VLOOKUP desde Detalle Mendez, fallback Detalle ARBA
                                    ws1.cell(row_i, 2).value = (
                                        f"=IFERROR(VLOOKUP(A{row_i},'Detalle Mendez'!$A$6:$B${last_men_row},2,0),"
                                        f"IFERROR(VLOOKUP(A{row_i},'Detalle {organismo}'!$A$6:$B${last_arba_row},2,0),\"\"))"
                                    )

                                    # C: Total ARBA → SUMIFS Detalle ARBA excluyendo subtotal
                                    ws1.cell(row_i, 3).value = (
                                        f"=SUMIFS('Detalle {organismo}'!$G$6:$G${last_arba_row},"
                                        f"'Detalle {organismo}'!$A$6:$A${last_arba_row},A{row_i},"
                                        f"'Detalle {organismo}'!$B$6:$B${last_arba_row},\"<>*(SUBTOTAL)*\")"
                                    )
                                    ws1.cell(row_i, 3).number_format = FMT_MONEY

                                    # D: Total Mendez → SUMIFS Detalle Mendez excluyendo subtotal
                                    ws1.cell(row_i, 4).value = (
                                        f"=SUMIFS('Detalle Mendez'!$G$6:$G${last_men_row},"
                                        f"'Detalle Mendez'!$A$6:$A${last_men_row},A{row_i},"
                                        f"'Detalle Mendez'!$B$6:$B${last_men_row},\"<>*(SUBTOTAL)*\")"
                                    )
                                    ws1.cell(row_i, 4).number_format = FMT_MONEY


                                    # E: Diferencia → =C-D
                                    ws1.cell(row_i, 5).value = f'=C{row_i}-D{row_i}'
                                    ws1.cell(row_i, 5).number_format = FMT_MONEY

                                    # F: Estado → misma lógica que _estado_cuit: ✓ OK si los totales
                                    #    coinciden y no hay comprobantes con "⚠" en los detalles.
                                    def _cnt(hoja, last, extra=""):
                                        return (
                                            f"COUNTIFS('{hoja}'!$A$6:$A${last},A{row_i},"
                                            f"'{hoja}'!$B$6:$B${last},\"<>*(SUBTOTAL)*\"{extra})"
                                        )
                                    _hm, _ho = 'Detalle Mendez', f'Detalle {organismo}'
                                    _warn_f = (
                                        _cnt(_hm, last_men_row, f",'{_hm}'!${_est_col_m}$6:${_est_col_m}${last_men_row},\"⚠*\"")
                                        + "+" +
                                        _cnt(_ho, last_arba_row, f",'{_ho}'!${_est_col_a}$6:${_est_col_a}${last_arba_row},\"⚠*\"")
                                    )
                                    ws1.cell(row_i, 6).value = (
                                        f'=IF(AND(ROUND(E{row_i},2)=0,{_warn_f}=0),"✓ OK",'
                                        f'IF({_cnt(_hm, last_men_row)}=0,"⚠ Falta en Mendez",'
                                        f'IF({_cnt(_ho, last_arba_row)}=0,"⚠ Falta en {organismo}","⚠ Diferencia")))'
                                    )

                                    # El color lo da el formato condicional según el Estado
                                    for c in range(1, n1 + 1):
                                        cell = ws1.cell(row_i, c)
                                        cell.alignment = CTR
                                        cell.border = THIN

                                # Fila TOTAL GENERAL
                                tot_row = len(cuits_sorted) + 6
                                FILL_TOT = PatternFill('solid', fgColor='D9E1F2')
                                for c_i in range(1, n1 + 1):
                                    cell = ws1.cell(tot_row, c_i)
                                    cell.fill = FILL_TOT; cell.border = THIN; cell.alignment = CTR
                                ws1.cell(tot_row, 1).value = 'TOTAL GENERAL'
                                ws1.cell(tot_row, 1).font = Font(bold=True, size=10)
                                for c_i in (3, 4, 5):
                                    col_l = get_column_letter(c_i)
                                    cell = ws1.cell(tot_row, c_i)
                                    cell.value = f'=SUM({col_l}6:{col_l}{tot_row-1})'
                                    cell.number_format = FMT_MONEY
                                    cell.font = Font(bold=True)
                                ws1.row_dimensions[tot_row].height = 18
                                _autofit_ws(ws1, n1)

                                FILL_YELLOW = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
                                FILL_RED    = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
                                FILL_ORANGE = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')

                                f_dif = FormulaRule(formula=['$F6="⚠ Diferencia"'], stopIfTrue=False, fill=FILL_YELLOW)
                                f_fal_org = FormulaRule(formula=[f'$F6="⚠ Falta en {organismo}"'], stopIfTrue=False, fill=FILL_RED)
                                f_fal_men = FormulaRule(formula=['$F6="⚠ Falta en Mendez"'], stopIfTrue=False, fill=FILL_ORANGE)
                                f_ok = FormulaRule(formula=['$F6="✓ OK"'], stopIfTrue=False, fill=FILL_OK)

                                _cf_last_1 = max(len(cuits_sorted) + 5, 6)
                                ws1.conditional_formatting.add(f'A6:F{_cf_last_1}', f_ok)
                                ws1.conditional_formatting.add(f'A6:F{_cf_last_1}', f_dif)
                                ws1.conditional_formatting.add(f'A6:F{_cf_last_1}', f_fal_org)
                                ws1.conditional_formatting.add(f'A6:F{_cf_last_1}', f_fal_men)
                                
                                # ══════ Hoja 2: DE MAS EN MENDEZ ═══════════════════════════
                                def _escribir_por_cuit(ws, lista_dif, titulo, subtitulo, col_labels=None):
                                    """Escribe mini-tablas por CUIT: encabezado rojo + datos + TOTAL + fila vacía.
                                    col_labels: dict opcional {key_col: label_display} para renombrar cabeceras."""
                                    # Las COLS_DIF usan las claves reales del dict de datos
                                    # (para IVA la clave 'PV' ya viene como 'Fecha Ret./Perc.' en los datos)
                                    primera = lista_dif[0] if lista_dif else {}
                                    COLS_DIF = [k for k in ['CUIT', 'Proveedor', 'Fecha Emision', 'Tipo Comp.', 'PV', 'Fecha Ret./Perc.', 'Nro', 'Monto'] if k in primera]
                                    if not COLS_DIF:
                                        COLS_DIF = ['CUIT', 'Proveedor', 'Fecha Emision', 'Tipo Comp.', 'PV', 'Nro', 'Monto']
                                    n_dif     = len(COLS_DIF)
                                    idx_monto = COLS_DIF.index('Monto') + 1
                                    idx_nro   = COLS_DIF.index('Nro') + 1
                                    col_m_l   = get_column_letter(idx_monto)
                                    # Labels de cabecera: usa col_labels si se provee, si no el nombre de clave
                                    _labels   = col_labels or {}

                                    _encabezado(ws, n_dif, titulo, subtitulo)
                                    ws.row_dimensions[4].height = 4

                                    # Agrupar por CUIT manteniendo orden de aparición
                                    grupos = {}
                                    for r in lista_dif:
                                        grupos.setdefault(r['CUIT'], []).append(r)

                                    cur = 5  # fila de inicio
                                    for cuit_v, registros in grupos.items():
                                        # — Mini encabezado rojo ——————————————————————
                                        for ci, h in enumerate(COLS_DIF, 1):
                                            cell = ws.cell(cur, ci, value=_labels.get(h, h))
                                            cell.font = HDR_FONT
                                            cell.fill = PatternFill('solid', fgColor='C00000')
                                            cell.alignment = CTR
                                            cell.border = THIN
                                        cur += 1

                                        data_start = cur
                                        # — Filas de detalle ——————————————————————————
                                        for ri, rec in enumerate(registros):
                                            fill = FILL_ZEBRA if ri % 2 == 1 else None
                                            for ci, col in enumerate(COLS_DIF, 1):
                                                val  = rec.get(col, '')
                                                cell = ws.cell(cur, ci, value=val)
                                                cell.alignment = CTR
                                                cell.border = THIN
                                                if fill: cell.fill = fill
                                                if ci == idx_monto:
                                                    cell.number_format = FMT_MONEY
                                                if ci == idx_nro:
                                                    # Forzar texto para evitar notación científica
                                                    cell.number_format = '@'
                                                    cell.value = str(val) if val != '' else ''
                                            cur += 1
                                        data_end = cur - 1

                                        # — Fila TOTAL ————————————————————————————————
                                        for ci in range(1, n_dif + 1):
                                            cell = ws.cell(cur, ci)
                                            cell.fill      = PatternFill('solid', fgColor='D9E1F2')
                                            cell.border    = THIN
                                            cell.alignment = CTR
                                            cell.font      = Font(bold=True)
                                        ws.cell(cur, 1).value = 'TOTAL'
                                        cel_tot = ws.cell(cur, idx_monto)
                                        cel_tot.value         = f'=SUM({col_m_l}{data_start}:{col_m_l}{data_end})'
                                        cel_tot.number_format = FMT_MONEY
                                        cel_tot.font          = Font(bold=True)
                                        cur += 2  # TOTAL + 1 fila vacía

                                    _autofit_ws(ws, n_dif)

                                if lista_m_dif:
                                    ws_mas_m = writer.book.create_sheet('DE MAS EN MENDEZ(CONTROLAR)')
                                    _escribir_por_cuit(
                                        ws_mas_m, lista_m_dif,
                                        'DE MAS EN MENDEZ(CONTROLAR)',
                                        f'Comprobantes enfrentados para CUITs con diferencias | {periodo}'
                                    )

                                # ══════ Hoja 2.5: DE MAS EN ORGANISMO ═══════════════════════════
                                if lista_a_dif:
                                    hoja_org_name = f'DE MAS EN {label_organismo[:10]}(PROCESAR)'
                                    ws_mas_o = writer.book.create_sheet(hoja_org_name)
                                    _escribir_por_cuit(
                                        ws_mas_o, lista_a_dif,
                                        f'DE MAS EN {label_organismo}(PROCESAR)',
                                        f'Comprobantes enfrentados para CUITs con diferencias | {periodo}'
                                    )


                                # Añadir formato condicional amarillo a diferencias





                                # ══════ Hoja 2.6: A REVISAR ══════════════════════════════════
                                # Parejas emparejadas con advertencia: mismo comprobante con importe
                                # distinto, coincidencia sólo por importe o diferencia de redondeo.
                                FILL_REVISAR = PatternFill('solid', fgColor='FFEB9C')
                                if lista_revisar:
                                    ws_rev = writer.book.create_sheet('A REVISAR')
                                    cols_rev = list(lista_revisar[0].keys()) + [f'Diferencia ({label_organismo} - Mendez)']
                                    n_rev = len(cols_rev)
                                    _encabezado(ws_rev, n_rev, 'A REVISAR · COMPROBANTES EMPAREJADOS CON ADVERTENCIA',
                                                f'{len(lista_revisar)} parejas | {periodo}')
                                    ws_rev.row_dimensions[4].height = 4
                                    for ci, h in enumerate(cols_rev, 1):
                                        ws_rev.cell(5, ci, value=h)
                                    _estilizar_hdr(ws_rev, 5, n_rev)
                                    i_imp_m = cols_rev.index('Importe Mendez') + 1
                                    i_imp_o = cols_rev.index(f'Importe {label_organismo}') + 1
                                    lm, lo = get_column_letter(i_imp_m), get_column_letter(i_imp_o)
                                    for ri, rec in enumerate(lista_revisar, start=6):
                                        for ci, h in enumerate(cols_rev[:-1], 1):
                                            c = ws_rev.cell(ri, ci, value=rec.get(h, ''))
                                            if h.startswith('Nro'):
                                                c.number_format = '@'
                                        ws_rev.cell(ri, n_rev, value=f'={lo}{ri}-{lm}{ri}')
                                        if rec['Motivo'].startswith('Mismo comprobante'):
                                            fill_r = PatternFill('solid', fgColor='FFF2CC')
                                        elif rec['Motivo'].startswith('Coincide'):
                                            fill_r = FILL_REVISAR
                                        else:
                                            fill_r = None
                                        for ci in range(1, n_rev + 1):
                                            c = ws_rev.cell(ri, ci)
                                            c.alignment = CTR
                                            c.border = THIN
                                            if ci in (i_imp_m, i_imp_o, n_rev):
                                                c.number_format = FMT_MONEY
                                            if fill_r:
                                                c.fill = fill_r
                                    _autofit_ws(ws_rev, n_rev)

                                # ══════ Hoja 3: DETALLE ORGANISMO ═══════════════════════════
                                df_arba_det.to_excel(writer, sheet_name=f'Detalle {organismo}', index=False, startrow=4)
                                ws2 = writer.sheets[f'Detalle {organismo}']
                                n2 = len(df_arba_det.columns)
                                _encabezado(ws2, n2,
                                    f'DETALLE {organismo} · {label_tipo.upper()}',
                                    f'{len(registros_activos)} registros | {periodo}'
                                )
                                ws2.row_dimensions[4].height = 4
                                _estilizar_hdr(ws2, 5, n2)
                                # Para IVA: la columna PV del DataFrame ya se llama 'Fecha Ret./Perc.'
                                # (el nombre viene de _pv_col_lbl); no hace falta renombrar la celda.

                                idx_monto_arba = list(df_arba_det.columns).index('Monto') + 1
                                idx_prov_arba  = list(df_arba_det.columns).index('Proveedor') + 1
                                idx_match_arba = list(df_arba_det.columns).index('Estado') + 1
                                idx_cant_arba  = list(df_arba_det.columns).index('Cantidad') + 1
                                last_men_r     = max(len(mendez_detalle) + 6, 7) # aprox para countifs
                                _col_m_a = get_column_letter(idx_monto_arba)
                                _col_p_a = get_column_letter(idx_prov_arba)
                                _last_a  = len(df_arba_det) + 5  # última fila de datos (base 1)

                                for row_i in range(6, _last_a + 1):
                                    is_sub = str(ws2.cell(row=row_i, column=idx_prov_arba).value).endswith('(SUBTOTAL)')
                                    fill = FILL_ZEBRA if (row_i % 2 == 0) else None
                                    if is_sub:
                                        fill = PatternFill('solid', fgColor='D9E1F2')
                                        ws2.row_dimensions[row_i].outlineLevel = 0
                                        # Subtotal formulado: suma comprobantes del CUIT excluyendo la propia fila subtotal
                                        ws2.cell(row=row_i, column=idx_monto_arba).value = (
                                            f'=SUMIFS(${_col_m_a}$6:${_col_m_a}${_last_a},'
                                            f'$A$6:$A${_last_a},A{row_i},'
                                            f'${_col_p_a}$6:${_col_p_a}${_last_a},"<>*(SUBTOTAL)*")'
                                        )
                                    else:
                                        ws2.row_dimensions[row_i].outlineLevel = 1
                                        ws2.row_dimensions[row_i].hidden = True

                                    # Estado: subtotales → VLOOKUP al resumen por CUIT; filas individuales → pre-computado
                                    if is_sub:
                                        # Valor fijo = estado del CUIT (una fórmula al Cruce sería circular)
                                        ws2.cell(row=row_i, column=idx_match_arba).value = estado_cuit_fmt.get(
                                            ws2.cell(row=row_i, column=1).value, '')
                                    ws2.cell(row=row_i, column=idx_cant_arba).value = (
                                        f'=IF(COUNTIF(B{row_i}, "*(SUBTOTAL)*")>0, '
                                        f'COUNTIFS($A$6:$A${_last_a}, A{row_i}, $B$6:$B${_last_a}, "<>*(SUBTOTAL)*"), '
                                        f'"")'
                                    )

                                    for c in range(1, n2 + 1):
                                        cell = ws2.cell(row=row_i, column=c)
                                        cell.alignment = CTR; cell.border = THIN
                                        if fill: cell.fill = fill
                                        if is_sub: cell.font = Font(bold=True)
                                        if c == idx_monto_arba: cell.number_format = FMT_MONEY

                                # ── Fila TOTAL GENERAL organismo ──────────────────────
                                _tot_a = _last_a + 1
                                for ci in range(1, n2 + 1):
                                    cell = ws2.cell(_tot_a, ci)
                                    cell.fill = FILL_TITLE
                                    cell.font = Font(bold=True, size=10, color='FFFFFF')
                                    cell.alignment = CTR; cell.border = THIN
                                ws2.cell(_tot_a, 1).value = 'TOTAL GENERAL'
                                _cel_tot_a = ws2.cell(_tot_a, idx_monto_arba)
                                _cel_tot_a.value = (
                                    f'=SUMIFS({_col_m_a}6:{_col_m_a}{_last_a},'
                                    f'{_col_p_a}6:{_col_p_a}{_last_a},"<>*(SUBTOTAL)*")'
                                )
                                _cel_tot_a.number_format = FMT_MONEY
                                _cel_tot_a.font = Font(bold=True, color='FFFFFF')
                                ws2.row_dimensions[_tot_a].height = 18
                                _autofit_ws(ws2, n2)
                                
                                
                                FILL_YELLOW = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
                                FILL_ORANGE = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')
                                FILL_OK     = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
                                str_col = openpyxl.utils.get_column_letter(idx_match_arba)
                                r_dif = FormulaRule(formula=[f'${str_col}6="⚠ Diferencia"'], stopIfTrue=False, fill=FILL_YELLOW)
                                r_men = FormulaRule(formula=[f'${str_col}6="⚠ Falta en Mendez"'], stopIfTrue=False, fill=FILL_ORANGE)
                                r_ok  = FormulaRule(formula=[f'${str_col}6="✓ Ok"'], stopIfTrue=False, fill=FILL_OK)
                                _cf_last_a = max(len(df_arba_det) + 5, 6)
                                ws2.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n2)}{_cf_last_a}', r_dif)
                                ws2.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n2)}{_cf_last_a}', r_men)
                                ws2.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n2)}{_cf_last_a}', r_ok)
                                ws2.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n2)}{_cf_last_a}',
                                    FormulaRule(formula=[f'${str_col}6="⚠ Dif. importe"'], stopIfTrue=False, fill=FILL_YELLOW))
                                ws2.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n2)}{_cf_last_a}',
                                    FormulaRule(formula=[f'${str_col}6="✓ Ok (por importe)"'], stopIfTrue=False, fill=FILL_REVISAR))
                                ws2.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n2)}{_cf_last_a}',
                                    FormulaRule(formula=[f'${str_col}6="⚠ Falta en {organismo}"'], stopIfTrue=False, fill=FILL_ORANGE))




                                # ══════ Hoja 4: DETALLE MENDEZ ══════════════════════════
                                df_mendez_det.to_excel(writer, sheet_name='Detalle Mendez', index=False, startrow=4)
                                ws3 = writer.sheets['Detalle Mendez']
                                n3 = len(df_mendez_det.columns)
                                _encabezado(ws3, n3,
                                    f'DETALLE MENDEZ · {desc_org} · {label_tipo.upper()}',
                                    f'{len(mendez_detalle)} registros con {label_tipo.lower()} de {desc_org} | {periodo}'
                                )
                                ws3.row_dimensions[4].height = 4
                                _estilizar_hdr(ws3, 5, n3, fill=PatternFill('solid', fgColor='2E75B6'))
                                
                                idx_monto_men = list(df_mendez_det.columns).index('Monto') + 1
                                idx_prov_men  = list(df_mendez_det.columns).index('Proveedor') + 1
                                idx_match_men = list(df_mendez_det.columns).index('Estado') + 1
                                idx_cant_men  = list(df_mendez_det.columns).index('Cantidad') + 1
                                _col_m_m = get_column_letter(idx_monto_men)
                                _col_p_m = get_column_letter(idx_prov_men)
                                _last_m  = len(df_mendez_det) + 5  # última fila de datos (base 1)

                                for row_i in range(6, _last_m + 1):
                                    is_sub = str(ws3.cell(row=row_i, column=idx_prov_men).value).endswith('(SUBTOTAL)')
                                    fill = FILL_ZEBRA if (row_i % 2 == 0) else None
                                    if is_sub:
                                        fill = PatternFill('solid', fgColor='D9E1F2')
                                        ws3.row_dimensions[row_i].outlineLevel = 0
                                        # Subtotal formulado: suma comprobantes del CUIT excluyendo la propia fila subtotal
                                        ws3.cell(row=row_i, column=idx_monto_men).value = (
                                            f'=SUMIFS(${_col_m_m}$6:${_col_m_m}${_last_m},'
                                            f'$A$6:$A${_last_m},A{row_i},'
                                            f'${_col_p_m}$6:${_col_p_m}${_last_m},"<>*(SUBTOTAL)*")'
                                        )
                                    else:
                                        ws3.row_dimensions[row_i].outlineLevel = 1
                                        ws3.row_dimensions[row_i].hidden = True

                                    # Estado: subtotales → VLOOKUP al resumen por CUIT; filas individuales → pre-computado
                                    if is_sub:
                                        # Valor fijo = estado del CUIT (una fórmula al Cruce sería circular)
                                        ws3.cell(row=row_i, column=idx_match_men).value = estado_cuit_fmt.get(
                                            ws3.cell(row=row_i, column=1).value, '')
                                    ws3.cell(row=row_i, column=idx_cant_men).value = (
                                        f'=IF(COUNTIF(B{row_i}, "*(SUBTOTAL)*")>0, '
                                        f'COUNTIFS($A$6:$A${_last_m}, A{row_i}, $B$6:$B${_last_m}, "<>*(SUBTOTAL)*"), '
                                        f'"")'
                                    )

                                    for c in range(1, n3 + 1):
                                        cell = ws3.cell(row=row_i, column=c)
                                        cell.alignment = CTR; cell.border = THIN
                                        if fill: cell.fill = fill
                                        if is_sub: cell.font = Font(bold=True)
                                        if c == idx_monto_men: cell.number_format = FMT_MONEY

                                # ── Fila TOTAL GENERAL Mendez ─────────────────────────
                                _tot_m = _last_m + 1
                                for ci in range(1, n3 + 1):
                                    cell = ws3.cell(_tot_m, ci)
                                    cell.fill = PatternFill('solid', fgColor='2E75B6')
                                    cell.font = Font(bold=True, size=10, color='FFFFFF')
                                    cell.alignment = CTR; cell.border = THIN
                                ws3.cell(_tot_m, 1).value = 'TOTAL GENERAL'
                                _cel_tot_m = ws3.cell(_tot_m, idx_monto_men)
                                _cel_tot_m.value = (
                                    f'=SUMIFS({_col_m_m}6:{_col_m_m}{_last_m},'
                                    f'{_col_p_m}6:{_col_p_m}{_last_m},"<>*(SUBTOTAL)*")'
                                )
                                _cel_tot_m.number_format = FMT_MONEY
                                _cel_tot_m.font = Font(bold=True, color='FFFFFF')
                                ws3.row_dimensions[_tot_m].height = 18
                                _autofit_ws(ws3, n3)
                                

                                FILL_YELLOW = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
                                FILL_RED    = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
                                FILL_OK     = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
                                str_col_m = openpyxl.utils.get_column_letter(idx_match_men)
                                r_dif_m = FormulaRule(formula=[f'${str_col_m}6="⚠ Diferencia"'], stopIfTrue=False, fill=FILL_YELLOW)
                                r_org_m = FormulaRule(formula=[f'${str_col_m}6="⚠ Falta en {organismo}"'], stopIfTrue=False, fill=FILL_RED)
                                r_ok_m  = FormulaRule(formula=[f'${str_col_m}6="✓ Ok"'], stopIfTrue=False, fill=FILL_OK)
                                _cf_last_m = max(len(df_mendez_det) + 5, 6)
                                ws3.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n3)}{_cf_last_m}', r_dif_m)
                                ws3.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n3)}{_cf_last_m}', r_org_m)
                                ws3.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n3)}{_cf_last_m}', r_ok_m)
                                ws3.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n3)}{_cf_last_m}',
                                    FormulaRule(formula=[f'${str_col_m}6="⚠ Dif. importe"'], stopIfTrue=False, fill=FILL_YELLOW))
                                ws3.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n3)}{_cf_last_m}',
                                    FormulaRule(formula=[f'${str_col_m}6="✓ Ok (por importe)"'], stopIfTrue=False, fill=FILL_REVISAR))
                                ws3.conditional_formatting.add(f'A6:{openpyxl.utils.get_column_letter(n3)}{_cf_last_m}',
                                    FormulaRule(formula=[f'${str_col_m}6="⚠ Falta en Mendez"'], stopIfTrue=False, fill=FILL_ORANGE))





                            output_cruce.seek(0)

                        # ── Descarga ─────────────────────────────────────────────────
                        nombre_base = Path(uploaded_arba_txt_mendez.name).stem
                        st.download_button(
                            label=f"↓  Descargar Excel de Cruce {organismo}",
                            data=output_cruce,
                            file_name=f"{nombre_base}_Cruce{organismo}{'SIRTAC' if solo_sirtac else ''}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

            except Exception as e:
                st.error(f"Error al procesar: {str(e)}")
                st.exception(e)

        st.markdown('</div>', unsafe_allow_html=True)


    elif uploaded_arba_txt_mendez and not uploaded_arba_txt_arba:
        st.markdown(f"""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            FALTA EL ARCHIVO {organismo.upper()} · SUBILO EN EL PASO 02
        </div>
        """, unsafe_allow_html=True)

    elif not uploaded_arba_txt_mendez and uploaded_arba_txt_arba:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            FALTA EL TXT MENDEZ · SUBILO EN EL PASO 01
        </div>
        """, unsafe_allow_html=True)

    else:
        st.markdown(f"""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            SUBÍ AMBOS ARCHIVOS · TXT MENDEZ + ARCHIVO {organismo.upper()}
        </div>
        """, unsafe_allow_html=True)

elif herramienta == TOOL_IMPORTACION:
    from extractor_movimientos import APOC_PATH as APOC_PATH_IMP
    def _slug_concepto_imp(desc: str) -> str:
        s = re.sub(r'[\\/:*?"<>|]', '', desc).strip()
        s = re.sub(r'\s+', '_', s)
        return s or 'Concepto'

    def _prefijo_desde_zip(zip_filename: str) -> str:
        stem = Path(zip_filename).stem
        m = re.match(r'^(.*)_(\d{8})_(\d{3,4})$', stem)
        if m:
            return f"{m.group(1)}_{m.group(2)}"
        return stem

    def _localizar_cuit_col_imp(df):
        for c in df.columns:
            cl = c.strip().lower()
            if ('nro' in cl or 'mero' in cl) and 'doc' in cl and ('vendedor' in cl or 'comprador' in cl):
                return c
        for c in df.columns:
            if c.strip().lower() == 'cuit':
                return c
        return None

    def _find_col_imp(df, keywords):
        """Primera columna cuyo header (lower) contiene todas las keywords."""
        for c in df.columns:
            cl = c.strip().lower()
            if all(k in cl for k in keywords):
                return c
        return None

    def _parse_monto_imp(serie):
        """Serie de strings formato argentino ('1.234,56') → float (NaN si vacío)."""
        return pd.to_numeric(
            serie.astype(str).str.replace('.', '', regex=False).str.replace(',', '.', regex=False),
            errors='coerce',
        )

    @st.cache_data(show_spinner=False)
    def _base_apoc_cached(mtime):
        return cargar_base_apoc()

    _apoc_mtime = APOC_PATH_IMP.stat().st_mtime if APOC_PATH_IMP.exists() else None
    df_apoc_base, apoc_generado = _base_apoc_cached(_apoc_mtime) if _apoc_mtime else (None, None)

    with st.expander(
        "Base APOC de ARCA (facturas apócrifas)"
        + (f" · generada el {apoc_generado} · {len(df_apoc_base):,} CUITs" if df_apoc_base is not None else " · no cargada"),
        expanded=df_apoc_base is None,
    ):
        if df_apoc_base is None:
            st.info("No hay base APOC cargada: el chequeo de CUITs apócrifos está desactivado.")
        else:
            try:
                _gen_dt = pd.to_datetime(apoc_generado, format='%d/%m/%Y')
                if (pd.Timestamp.today() - _gen_dt).days > 30:
                    st.warning("La base tiene más de 30 días. Conviene actualizarla.")
            except Exception:
                pass
        if st.button("↻  Actualizar desde ARCA", key="apoc_update"):
            try:
                with st.spinner("Descargando base APOC desde ARCA..."):
                    n, gen = descargar_base_apoc()
                _base_apoc_cached.clear()
                st.success(f"Base actualizada: {n:,} CUITs (generada el {gen}).")
                st.rerun()
            except Exception as e:
                st.error(f"No se pudo descargar desde ARCA ({e}). Podés subir el archivo manualmente abajo.")
        apoc_manual = st.file_uploader(
            "O subí el FacturasApocrifas.zip / .txt manualmente",
            type=["zip", "txt"], key="apoc_manual",
        )
        if apoc_manual is not None and st.button("Guardar archivo subido", key="apoc_save"):
            try:
                n, gen = guardar_base_apoc(apoc_manual.getvalue())
                _base_apoc_cached.clear()
                st.success(f"Base guardada: {n:,} CUITs (generada el {gen}).")
                st.rerun()
            except Exception as e:
                st.error(f"Archivo inválido: {e}")

    st.markdown('<div class="card"><div class="card-label">01 · Archivo TXT Mendez</div>', unsafe_allow_html=True)
    uploaded_txt_imp = st.file_uploader(
        "Subí el TXT/PRN de movimientos del sistema Mendez",
        type=["txt", "prn"],
        key="imp_txt"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="card"><div class="card-label">02 · Archivo ARCA (.zip)</div>', unsafe_allow_html=True)
    uploaded_arca_imp = st.file_uploader(
        "Subí el .zip del Portal IVA de ARCA",
        type=["zip"],
        key="imp_arca"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_txt_imp is not None and uploaded_arca_imp is not None:
        st.markdown('<div class="card"><div class="card-label">03 · Procesar</div>', unsafe_allow_html=True)
        if st.button("⬡  Generar ZIPs por Concepto", use_container_width=True):
            try:
                from collections import Counter

                with st.spinner("Parseando TXT Mendez..."):
                    txt_content = uploaded_txt_imp.getvalue().decode("latin-1")
                    transacciones_imp, meta_imp = parsear_archivo(content=txt_content)

                if not transacciones_imp:
                    st.error("No se encontraron transacciones en el TXT Mendez.")
                    st.stop()

                cuit_counters = {}
                for t in transacciones_imp:
                    cuit_norm = re.sub(r'[^0-9]', '', str(t.get('CUIT') or ''))
                    if not cuit_norm:
                        continue
                    concepto = t.get('Concepto')
                    if concepto in (None, '', 0):
                        continue
                    numero = str(t.get('Numero') or '').strip()
                    if not numero or not numero[-1].isalpha():
                        continue
                    cuit_counters.setdefault(cuit_norm, Counter())[concepto] += 1

                concepto_por_cuit = {
                    cuit: counter.most_common(1)[0][0]
                    for cuit, counter in cuit_counters.items()
                }

                with st.spinner("Leyendo ZIP de ARCA..."):
                    with zipfile.ZipFile(io.BytesIO(uploaded_arca_imp.getvalue())) as zf_in:
                        archivos_arca = [f for f in zf_in.namelist() if not f.endswith('/')]
                        if not archivos_arca:
                            st.error("El .zip de ARCA está vacío.")
                            st.stop()
                        target_arca = archivos_arca[0]
                        raw_arca = zf_in.open(target_arca).read()

                csv_text_arca = raw_arca.decode('latin-1')
                sep_arca = ';' if csv_text_arca.count(';') > csv_text_arca.count(',') else ','
                df_arca_raw = pd.read_csv(
                    io.StringIO(csv_text_arca),
                    sep=sep_arca,
                    dtype=str,
                    keep_default_na=False,
                    na_values=[],
                    on_bad_lines='skip',
                )

                cuit_col_arca = _localizar_cuit_col_imp(df_arca_raw)
                if cuit_col_arca is None:
                    st.error("No se encontró la columna de CUIT del proveedor en el CSV de ARCA.")
                    st.stop()

                df_arca_raw['_cuit_norm'] = df_arca_raw[cuit_col_arca].astype(str).apply(
                    lambda v: re.sub(r'[^0-9]', '', v)
                )
                df_arca_raw['_concepto'] = df_arca_raw['_cuit_norm'].map(concepto_por_cuit)

                # ── Verificación: CUITs en la base de facturas apócrifas (solo avisa) ──
                df_apoc_hit = pd.DataFrame()
                if df_apoc_base is not None:
                    apoc_idx = df_apoc_base.drop_duplicates('CUIT').set_index('CUIT')
                    mask_apoc = df_arca_raw['_cuit_norm'].isin(apoc_idx.index)
                    if mask_apoc.any():
                        cols_id_apoc = []
                        for kws in (['tipo', 'comprobante'], ['punto', 'venta'], ['mero', 'comprobante'], ['denominaci']):
                            c = _find_col_imp(df_arca_raw, kws)
                            if c is not None and c not in cols_id_apoc:
                                cols_id_apoc.append(c)
                        if cuit_col_arca not in cols_id_apoc:
                            cols_id_apoc.append(cuit_col_arca)
                        col_tot_apoc = _find_col_imp(df_arca_raw, ['importe', 'total'])
                        if col_tot_apoc is not None:
                            cols_id_apoc.append(col_tot_apoc)
                        df_apoc_hit = df_arca_raw.loc[mask_apoc, cols_id_apoc + ['_cuit_norm']].copy()
                        for _c in ['Fecha Condición Apócrifo', 'Fecha Publicación', 'Descripción']:
                            df_apoc_hit[_c] = df_apoc_hit['_cuit_norm'].map(apoc_idx[_c])
                        df_apoc_hit = df_apoc_hit.drop(columns=['_cuit_norm'])

                # ── Verificación: Importe Total NO debe coincidir con un Neto Gravado ──
                # (síntoma de IVA no sumado al cargar el comprobante). Solo avisa.
                df_flagged = pd.DataFrame()
                col_total = _find_col_imp(df_arca_raw, ['importe', 'total'])
                netos_chequear = [
                    ('10,5%', _find_col_imp(df_arca_raw, ['neto', 'gravado', '10,5'])),
                    ('21%', _find_col_imp(df_arca_raw, ['neto', 'gravado', '21'])),
                    ('27%', _find_col_imp(df_arca_raw, ['neto', 'gravado', '27'])),
                ]
                netos_chequear = [(al, c) for al, c in netos_chequear if c is not None]
                if col_total is not None and netos_chequear:
                    total_num = _parse_monto_imp(df_arca_raw[col_total])
                    alic_match = pd.Series([''] * len(df_arca_raw), index=df_arca_raw.index)
                    neto_match = pd.Series([float('nan')] * len(df_arca_raw), index=df_arca_raw.index)
                    flag_mask = pd.Series(False, index=df_arca_raw.index)
                    for alic, col in netos_chequear:
                        neto_num = _parse_monto_imp(df_arca_raw[col])
                        coincide = (total_num > 0) & (neto_num > 0) & ((total_num - neto_num).abs() < 0.01)
                        nuevos = coincide & (~flag_mask)
                        alic_match.loc[nuevos] = alic
                        neto_match.loc[nuevos] = neto_num.loc[nuevos]
                        flag_mask = flag_mask | coincide
                    if flag_mask.any():
                        cols_id = []
                        for kws in (['tipo', 'comprobante'], ['punto', 'venta'], ['mero', 'comprobante'], ['denominaci']):
                            c = _find_col_imp(df_arca_raw, kws)
                            if c is not None and c not in cols_id:
                                cols_id.append(c)
                        if cuit_col_arca not in cols_id:
                            cols_id.append(cuit_col_arca)
                        df_flagged = df_arca_raw.loc[flag_mask, cols_id + [col_total]].copy()
                        df_flagged['Alícuota Neto'] = alic_match.loc[flag_mask].values
                        df_flagged['Neto Gravado'] = neto_match.loc[flag_mask].values

                prefijo_zip = _prefijo_desde_zip(uploaded_arca_imp.name)

                container_buf = io.BytesIO()
                stats_rows = []
                with zipfile.ZipFile(container_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for concepto_val, grupo in df_arca_raw.groupby('_concepto', dropna=False):
                        grupo_export = grupo.drop(columns=['_concepto', '_cuit_norm'])
                        csv_io = io.StringIO()
                        grupo_export.to_csv(csv_io, sep=sep_arca, index=False, lineterminator='\n')
                        csv_bytes_out = csv_io.getvalue().encode('latin-1', errors='replace')

                        if pd.isna(concepto_val) or concepto_val is None:
                            nombre_base = f"{prefijo_zip}_0000"
                            label = "0000 · SIN CONCEPTO (revisar manualmente)"
                        else:
                            cod_int = int(concepto_val)
                            cod_padded = f"{cod_int:04d}"
                            descripcion = CONCEPTOS_MAP.get(str(cod_int), f'Concepto {cod_int}')
                            nombre_base = f"{prefijo_zip}_{cod_padded}"
                            label = f"{cod_padded} · {descripcion}"

                        zip_name = f"{nombre_base}.zip"
                        csv_inner_name = f"{nombre_base} (montos expresados en pesos).csv"

                        inner_buf = io.BytesIO()
                        with zipfile.ZipFile(inner_buf, 'w', zipfile.ZIP_DEFLATED) as zin:
                            zin.writestr(csv_inner_name, csv_bytes_out)
                        zout.writestr(zip_name, inner_buf.getvalue())

                        stats_rows.append({
                            'Concepto': label,
                            'Comprobantes': len(grupo_export),
                            'ZIP': zip_name,
                        })

                container_name = uploaded_arca_imp.name

                total_arca = len(df_arca_raw)
                total_cruzados = int(df_arca_raw['_concepto'].notna().sum())
                total_sin = total_arca - total_cruzados
                total_zips = len(stats_rows)

                st.success(
                    f"{total_zips} ZIPs generados · "
                    f"{total_cruzados}/{total_arca} comprobantes cruzados · "
                    f"{total_sin} sin concepto"
                )

                if not df_apoc_hit.empty:
                    st.warning(
                        f"⚠ {len(df_apoc_hit)} comprobante(s) de {df_apoc_hit[cuit_col_arca].nunique()} "
                        f"CUIT(s) que figuran en la base de facturas APÓCRIFAS de ARCA"
                    )
                    with st.expander("Comprobantes de CUITs apócrifos", expanded=True):
                        st.dataframe(df_apoc_hit, use_container_width=True, hide_index=True)

                if not df_flagged.empty:
                    st.warning(
                        f"⚠ {len(df_flagged)} comprobante(s) con Importe Total = Neto Gravado "
                        f"(IVA no sumado · revisar carga del contribuyente)"
                    )
                    with st.expander("Comprobantes con posible error de carga", expanded=True):
                        st.dataframe(df_flagged, use_container_width=True, hide_index=True)

                stats_df = pd.DataFrame(stats_rows).sort_values(by='Comprobantes', ascending=False)
                with st.expander("Detalle de ZIPs generados", expanded=True):
                    st.dataframe(stats_df, use_container_width=True, hide_index=True)

                st.download_button(
                    label=f"↓  Descargar {container_name}",
                    data=container_buf.getvalue(),
                    file_name=container_name,
                    mime="application/zip",
                    use_container_width=True,
                )

            except Exception as e:
                st.error(f"Error al procesar: {e}")
        st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            SUBÍ AMBOS ARCHIVOS · TXT MENDEZ + ZIP ARCA
        </div>
        """, unsafe_allow_html=True)

elif herramienta == TOOL_VENTAS_CITI:
    def _periodo_desde_zip_citi(zip_filename: str) -> str:
        stem = Path(zip_filename).stem
        m = re.search(r'(\d{6})', stem)
        if m:
            p = m.group(1)
            return f"{p[:4]}-{p[4:6]}"
        return 'sin_periodo'

    st.markdown('<div class="card"><div class="card-label">01 · Archivo ARCA (.zip Portal IVA - Ventas)</div>', unsafe_allow_html=True)
    uploaded_arca_citi = st.file_uploader(
        "Subí el .zip del Portal IVA de ARCA con los comprobantes de ventas",
        type=["zip"],
        key="citi_arca",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_arca_citi is not None:
        st.markdown('<div class="card"><div class="card-label">02 · Procesar</div>', unsafe_allow_html=True)
        if st.button("⬡  Generar Excel + ZIP CITI Ventas", use_container_width=True):
            try:
                with st.spinner("Leyendo ZIP del Portal IVA..."):
                    with zipfile.ZipFile(io.BytesIO(uploaded_arca_citi.getvalue())) as zf_in:
                        archivos = [f for f in zf_in.namelist() if not f.endswith('/') and f.lower().endswith('.csv')]
                        if not archivos:
                            st.error("El .zip no contiene ningún CSV.")
                            st.stop()
                        csv_name = archivos[0]
                        raw = zf_in.open(csv_name).read()

                csv_text = raw.decode('latin-1')
                sep = ';' if csv_text.count(';') > csv_text.count(',') else ','
                df_arca = pd.read_csv(
                    io.StringIO(csv_text),
                    sep=sep,
                    dtype=str,
                    keep_default_na=False,
                    na_values=[],
                    on_bad_lines='skip',
                )

                with st.spinner("Normalizando montos y fechas..."):
                    df_norm = normalizar_csv_ventas_arca(df_arca)

                with st.spinner("Consolidando B por día (las A van una por comprobante)..."):
                    df_cons = consolidar_ventas_citi(df_norm)

                if df_cons.empty:
                    st.error("No se encontraron filas para consolidar.")
                    st.stop()

                ventas_lineas = generar_citi_ventas_lineas(df_cons)
                alic_lineas = generar_citi_alicuotas_lineas(df_cons)

                periodo = _periodo_desde_zip_citi(uploaded_arca_citi.name)

                # Excel
                excel_buf = io.BytesIO()
                crear_excel_ventas_citi(df_cons, periodo, excel_buf, df_original=df_norm)
                excel_bytes = excel_buf.getvalue()

                # ZIP con los dos TXT
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
                    zout.writestr('VENTAS.txt', '\r\n'.join(ventas_lineas).encode('latin-1'))
                    zout.writestr('ALICUOTAS.txt', '\r\n'.join(alic_lineas).encode('latin-1'))
                zip_bytes = zip_buf.getvalue()

                st.session_state['citi_excel_bytes'] = excel_bytes
                st.session_state['citi_zip_bytes'] = zip_bytes
                st.session_state['citi_periodo'] = periodo

                # Métricas de verificación
                sum_total_csv = float(df_norm['importe_total'].sum())
                sum_total_cons = float(df_cons['importe_total'].sum())
                sum_iva_csv = float(df_norm['total_iva'].sum())
                sum_iva_cons = float(df_cons['total_iva'].sum())

                ok_total = abs(sum_total_csv - sum_total_cons) < 0.01

                st.success(
                    f"{len(df_cons)} consolidados · {int(df_cons['cant_cbtes'].sum())} comprobantes originales · "
                    f"{len(ventas_lineas)} líneas VENTAS.txt · {len(alic_lineas)} líneas ALICUOTAS.txt"
                )

                with st.expander("Verificación de totales", expanded=True):
                    col1, col2 = st.columns(2)
                    col1.metric("Σ Importe Total CSV", f"{sum_total_csv:,.2f}")
                    col2.metric(
                        "Σ Importe Total Consolidado",
                        f"{sum_total_cons:,.2f}",
                        delta=f"{sum_total_cons - sum_total_csv:+.2f}",
                    )
                    if ok_total:
                        st.success("✓ Totales coinciden al centavo")
                    else:
                        st.warning("⚠ Diferencia detectada — revisar datos del CSV")

                    st.caption(f"Σ Total IVA · CSV: {sum_iva_csv:,.2f}  |  Consolidado: {sum_iva_cons:,.2f}")
                    st.caption(f"Largo VENTAS.txt: {len(ventas_lineas[0])} chars (debe ser 266)")
                    st.caption(f"Largo ALICUOTAS.txt: {len(alic_lineas[0])} chars (debe ser 62)")

            except ValueError as ve:
                st.error(f"Error de validación: {ve}")
            except Exception as e:
                st.error(f"Error al procesar: {e}")
                import traceback
                st.code(traceback.format_exc())
        st.markdown('</div>', unsafe_allow_html=True)

        if 'citi_excel_bytes' in st.session_state and 'citi_zip_bytes' in st.session_state:
            st.markdown('<div class="card"><div class="card-label">03 · Descargar</div>', unsafe_allow_html=True)
            periodo = st.session_state.get('citi_periodo', 'sin_periodo')
            col1, col2 = st.columns(2)
            with col1:
                st.download_button(
                    label=f"↓  Excel resumen ({periodo})",
                    data=st.session_state['citi_excel_bytes'],
                    file_name=f"citi_ventas_{periodo}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            with col2:
                st.download_button(
                    label=f"↓  .zip CITI ({periodo})",
                    data=st.session_state['citi_zip_bytes'],
                    file_name=f"citi_ventas_{periodo}.zip",
                    mime="application/zip",
                    use_container_width=True,
                )
            st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.markdown("""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            SUBÍ EL .ZIP DEL PORTAL IVA · VENTAS
        </div>
        """, unsafe_allow_html=True)

elif herramienta == TOOL_RETENCIONES:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Importacion Retenciones IVA / Ganancias (XLS ARCA -> .zip Portal IVA)
    # ───────────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="card"><div class="card-label">01 · Tipo de retención</div>', unsafe_allow_html=True)
    tipo_ret = st.radio(
        "Elegí el impuesto a procesar:",
        options=["IVA", "Ganancias", RET_ARBA],
        horizontal=True,
        key="ret_tipo",
    )
    if tipo_ret == RET_ARBA:
        # ARBA: siempre 99 (otros comprobantes, sin letra). Con 80 Addisyc lo toma como letra A.
        tipo_cbte_pos = "99"
        st.caption("Tipo de Comprobante: **99** (sin letra). Los importes negativos van como Nota de Crédito (tipo 3).")
    else:
        tipo_cbte_pos = st.radio(
            "Tipo de Comprobante (importes positivos):",
            options=["99", "80"],
            horizontal=True,
            key="ret_tipo_cbte",
            help="Los importes negativos se emiten siempre como Nota de Crédito (tipo 3).",
        )
    # Si cambia el tipo de retención o el tipo de comprobante, limpiar resultados
    # previos para no mostrar descargas viejas.
    if (st.session_state.get('ret_last_tipo') != tipo_ret
            or st.session_state.get('ret_last_tipo_cbte') != tipo_cbte_pos):
        for k in ('ret_zip_bytes', 'ret_zip_name', 'ret_count', 'ret_periodo', 'ret_tipo_generado',
                  'ret_arba_resultados'):
            st.session_state.pop(k, None)
        st.session_state['ret_last_tipo'] = tipo_ret
        st.session_state['ret_last_tipo_cbte'] = tipo_cbte_pos
    if tipo_ret == RET_ARBA:
        col_imp_lbl = st.radio(
            "Columna del importe en el CSV:",
            options=[COL_ARBA_IIBB, COL_ARBA_NAC],
            horizontal=True,
            key="ret_arba_col",
            help="Además de 'Importe Total', la retención se informa en esta columna del CSV del Portal IVA.",
        )
    st.markdown('</div>', unsafe_allow_html=True)

    base_prov = render_base_proveedores()

    if tipo_ret == RET_ARBA:
        render_importacion_retenciones_arba(tipo_cbte_pos, 'nac' if col_imp_lbl == COL_ARBA_NAC else 'iibb', base_prov)
        st.stop()

    st.markdown(f'<div class="card"><div class="card-label">02 · Archivo {tipo_ret} (.xls / .xlsx)</div>', unsafe_allow_html=True)
    st.caption(f"Subí el XLS de Mis Retenciones de {tipo_ret} descargado de ARCA.")
    uploaded_ret = st.file_uploader(
        f"{tipo_ret}.xls",
        type=["xls", "xlsx"],
        label_visibility="collapsed",
        key=f"ret_xls_{tipo_ret.lower()}",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_ret:
        # ── 03 · Agentes de retención que faltan dar de alta en Addisyc ──────────
        df_ret, agentes_ret = None, {}
        try:
            df_ret = parsear_arca_retenciones_xls(uploaded_ret.getvalue())
            for c, rz in zip(df_ret['CUIT Agente Ret./Perc.'], df_ret['Denominación o Razón Social']):
                ck = re.sub(r'\D', '', re.sub(r'\.0$', '', str(c).strip()))
                if len(ck) == 11:
                    agentes_ret.setdefault(ck, '' if pd.isna(rz) else str(rz).strip())
        except ValueError as ve:
            st.error(f"Error de validación: {ve}")
        except Exception as e:
            st.error(f"Error al leer el XLS: {e}")
        if agentes_ret:
            st.markdown('<div class="card"><div class="card-label">03 · Proveedores en Addisyc</div>', unsafe_allow_html=True)
            mostrar_alta_proveedores(agentes_ret, base_prov)
            st.markdown('</div>', unsafe_allow_html=True)

    if uploaded_ret and df_ret is not None:
        st.markdown('<div class="card"><div class="card-label">04 · Generar .zip Portal IVA</div>', unsafe_allow_html=True)

        if st.button("⬡  Generar .zip"):
            try:
                with st.spinner(f"Procesando retenciones de {tipo_ret}..."):
                    df = df_ret
                    csv_text, periodo = transformar_retenciones_a_csv_arca(df, tipo_cbte_pos)
                    zip_bytes, zip_name = generar_zip_retenciones_arca(csv_text, periodo)
                    st.session_state['ret_zip_bytes'] = zip_bytes
                    st.session_state['ret_zip_name'] = zip_name
                    st.session_state['ret_count'] = len(df)
                    st.session_state['ret_periodo'] = periodo
                    st.session_state['ret_tipo_generado'] = tipo_ret

                # Los agentes nuevos se dan por cargados en Addisyc: se suman a la base.
                try:
                    n_alta, error_base, en_gh = agregar_a_base(agentes_ret.keys(), f"retenciones {tipo_ret}")
                    if error_base:
                        st.warning(f"No se pudieron guardar los CUIT nuevos en GitHub: {error_base}")
                    elif n_alta:
                        st.success(f"✓ {n_alta} proveedores nuevos agregados a la base de Addisyc"
                                   + (" (guardado en GitHub)" if en_gh else ""))
                except Exception as e:
                    st.warning(f"No se pudo actualizar la base de proveedores: {e}")

                st.success("✓ .zip generado correctamente")
                st.markdown(
                    f'<div class="stats-row">'
                    f'<div class="stat-chip"><div class="stat-val">{len(df)}</div><div class="stat-lbl">RET. {tipo_ret.upper()}</div></div>'
                    f'<div class="stat-chip"><div class="stat-val">{periodo}</div><div class="stat-lbl">PERIODO</div></div>'
                    f'<div class="stat-chip"><div class="stat-val">{tipo_cbte_pos}</div><div class="stat-lbl">TIPO CBTE</div></div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            except ValueError as ve:
                st.error(f"Error de validación: {ve}")
            except Exception as e:
                st.error(f"Error al procesar: {e}")
                import traceback
                st.code(traceback.format_exc())

        st.markdown('</div>', unsafe_allow_html=True)

        if 'ret_zip_bytes' in st.session_state:
            st.markdown('<div class="card"><div class="card-label">05 · Descargar</div>', unsafe_allow_html=True)
            tipo_dl = st.session_state.get('ret_tipo_generado', tipo_ret)
            st.download_button(
                label=f"↓  .zip Retenciones {tipo_dl} ({st.session_state['ret_periodo']})",
                data=st.session_state['ret_zip_bytes'],
                file_name=st.session_state['ret_zip_name'],
                mime="application/zip",
                use_container_width=True,
                key="dl_ret",
            )
            st.markdown('</div>', unsafe_allow_html=True)
    elif not uploaded_ret:
        st.markdown(f"""
        <div style="
            text-align: center;
            padding: 2rem 1rem;
            font-family: 'Space Mono', monospace;
            font-size: 0.72rem;
            color: #6b7280;
            letter-spacing: 0.12em;
        ">
            SUBÍ EL XLS · {tipo_ret.upper()}
        </div>
        """, unsafe_allow_html=True)


elif herramienta == TOOL_CONSULTA_CUIT:
    # ───────────────────────────────────────────────────────────────────────────────
    # HERRAMIENTA: Consulta de CUIT en el padrón de ARCA (ws_sr_constancia_inscripcion)
    # ───────────────────────────────────────────────────────────────────────────────
    from arca_padron import consultar_cuit, validar_cuit, formatear_cuit, ArcaError

    arca_cert, arca_key, arca_cuit_rep = arca_credenciales() or (None, None, None)

    if not arca_cert:
        st.info(
            "**Falta configurar el certificado de ARCA.**\n\n"
            "1. Generá la clave y el pedido: `openssl genrsa -out arca.key 2048` y "
            "`openssl req -new -key arca.key -subj \"/C=AR/O=Estudio/CN=movimientos/serialNumber=CUIT 30XXXXXXXXX\" -out arca.csr`.\n"
            "2. En ARCA → *Administración de Certificados Digitales*: creá un alias, subí el `.csr` y descargá el `.crt`.\n"
            "3. En ARCA → *Administrador de Relaciones de Clave Fiscal*: nueva relación → WebServices → "
            "*Consulta de Constancia de Inscripción* (`ws_sr_constancia_inscripcion`) → representante: el alias del certificado.\n"
            "4. Cargá en los **Secrets** de Streamlit (o en `.streamlit/secrets.toml` en local) la sección `[arca]` "
            "con `cuit_representada`, `cert` (contenido del `.crt`) y `key` (contenido del `.key`)."
        )
    else:
        st.markdown('<div class="card"><div class="card-label">01 · CUIT a consultar</div>', unsafe_allow_html=True)
        cuit_in = st.text_input("CUIT", value="", placeholder="Ej: 30-12345678-9", key="consulta_cuit_in")
        btn_cuit = st.button("⬡  Consultar en ARCA", key="consulta_cuit_btn")
        st.markdown('</div>', unsafe_allow_html=True)

        if btn_cuit:
            try:
                cuit_ok = validar_cuit(cuit_in)
            except ValueError as e:
                st.error(str(e))
                cuit_ok = None
            if cuit_ok:
                try:
                    with st.spinner("Consultando el padrón de ARCA..."):
                        st.session_state["consulta_cuit_res"] = consultar_cuit(
                            cuit_ok, arca_cert, arca_key, arca_cuit_rep
                        )
                except ArcaError as e:
                    st.session_state.pop("consulta_cuit_res", None)
                    st.error(f"ARCA: {e}")
                except Exception as e:
                    st.session_state.pop("consulta_cuit_res", None)
                    st.error(f"Error al consultar: {e}")

        res = st.session_state.get("consulta_cuit_res")
        if res:
            st.markdown('<div class="card"><div class="card-label">02 · Resultado</div>', unsafe_allow_html=True)
            st.markdown(f"### {res['nombre'] or '(sin nombre)'}")
            st.caption(f"CUIT {formatear_cuit(res['cuit'])}")
            st.markdown(f"""
            <div class="stats-row">
                <div class="stat-chip">
                    <span class="stat-val" style="font-size:0.95rem">{res['condicion_iva']}</span>
                    <span class="stat-lbl">Condición IVA</span>
                </div>
                <div class="stat-chip">
                    <span class="stat-val" style="font-size:0.95rem">{res['tipo_persona'] or '-'}</span>
                    <span class="stat-lbl">Tipo de persona</span>
                </div>
                <div class="stat-chip">
                    <span class="stat-val" style="font-size:0.95rem">{res['estado_clave'] or '-'}</span>
                    <span class="stat-lbl">Estado CUIT</span>
                </div>
            </div>
            """, unsafe_allow_html=True)

            dom = res["domicilio"]
            partes_dom = [dom["direccion"], dom["localidad"],
                          f"CP {dom['cod_postal']}" if dom["cod_postal"] else "", dom["provincia"]]
            st.markdown("**Domicilio fiscal:** " + (" · ".join(p for p in partes_dom if p) or "no informado"))
            if res["monotributo"] and res["monotributo"].get("categoria"):
                st.markdown(f"**Categoría monotributo:** {res['monotributo']['categoria']}")

            if res["actividades"]:
                st.markdown("**Actividades (CLAE)**")
                st.dataframe(pd.DataFrame([{
                    "": "★ Principal" if i == 0 else "",
                    "Código": a["id"], "Actividad": a["descripcion"],
                    "Orden": a["orden"], "Desde": a["periodo"],
                } for i, a in enumerate(res["actividades"])]), hide_index=True, use_container_width=True)

            if res["impuestos"]:
                st.markdown("**Impuestos**")
                st.dataframe(pd.DataFrame([{
                    "Código": i["id"], "Impuesto": i["descripcion"],
                    "Estado": i["estado"], "Desde": i["periodo"],
                } for i in res["impuestos"]]), hide_index=True, use_container_width=True)

            if res["errores"]:
                st.warning("ARCA informó observaciones:\n\n" + "\n".join(f"- {e}" for e in res["errores"]))
            st.markdown('</div>', unsafe_allow_html=True)
