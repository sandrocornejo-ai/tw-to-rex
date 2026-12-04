#!/usr/bin/env python3
"""
imp_sin_lic.py — Imponible sin licencia (IMP SIN LIC)

Para cada FICHA del mes en proceso con DIAS LICENCIA > 0, busca hacia atrás
en los meses anteriores el primer mes en que la misma FICHA tuvo
DIAS LICENCIA == 0. En ese mes suma los haberes afectos (según
Equivalencias Tw.xlsx) y toma el menor entre esa suma y el
topeImp_pesos_afp del mes encontrado (parametrosMesuales.xlsx).

Si no encuentra ningún mes sin licencia, el imponible puede ingresarse a
mano; si no se ingresa, queda "Imp no encontrado" y el SIS se calcula con
el Sueldo Base del listado de empleados (si viene vacío, con Base contrato).
Si tampoco hay Sueldo Base ni Base contrato, IMP SL SIS queda "Imp no
encontrado": la Etapa 2 deja la ficha completa fuera de la salida y la
informa en "Fichas sin imponible <MES AAAA>.xlsx" para que el cliente
informe el último imponible sin licencia.

Salidas:
  * Copia del archivo de entrada con la columna IMP SIN LIC insertada
    inmediatamente a la derecha de DIAS LICENCIA (cero por defecto).
  * Informe ImpSinLic<MES AAAA>.xlsx con RUT, FICHA, CONTRATO,
    SUELDO CONTRATO (Sueldo Base del listado de empleados), DIAS LICENCIA, ULT IMP SIN LIC e IMP IMP SIS = (ULT IMP SIN LIC / 30) * DIAS LICENCIA
    (DIAS LICENCIA limitado a 30).

Uso por línea de comandos (sin ingreso manual):
    python imp_sin_lic.py "JULIO 2026.xlsx"                  (EST)
    python imp_sin_lic.py "CIERRE TWRRHH MAYO 2026.xlsx" TWRRHH
  La empresa (EST / TWRRHH) se detecta sola si no se indica. Busca los meses
  anteriores, Equivalencias, parámetros y empleados en la misma carpeta.
"""

import io
import os
import re
import sys
import glob
import calendar
import datetime as dt

import openpyxl
from openpyxl.styles import Font, PatternFill

import excel_rapido as er

COL_DIAS_LIC   = 'DIAS LICENCIA'
COL_NUEVA      = 'IMP SIN LIC'
COL_SIS        = 'IMP SL SIS'
NO_ENCONTRADO  = 'Imp no encontrado'
FILA_ENCABEZADO = 8          # en el archivo mensual de TW

# Nombres alternativos de columnas clave según la empresa de TW
# (TWEST usa el primero; TWRRHH usa los alias).
ALIAS_COLUMNAS = {
    'DIAS LICENCIA': ('DIAS LICENCIA', 'DIAS LICENCIA MEDICA', 'DÍAS LICENCIA',
                      'DÍAS LICENCIA MÉDICA'),
    'LIQUIDO': ('LIQUIDO', 'LIQUIDO A PAGO', 'LÍQUIDO', 'LÍQUIDO A PAGO'),
    'FICHA': ('FICHA',),
    'RUT': ('RUT',),
}


def col_clave(hdr, clave, obligatoria=True):
    """Índice de la columna `clave` en hdr, probando sus alias.
    Si no está y es obligatoria, lanza un ValueError con un mensaje claro."""
    for alias in ALIAS_COLUMNAS.get(clave, (clave,)):
        if alias in hdr:
            return hdr.index(alias)
    if not obligatoria:
        return None
    raise ValueError(
        f"El archivo mensual no tiene la columna '{clave}' en la fila "
        f"{FILA_ENCABEZADO} (se buscó: {', '.join(ALIAS_COLUMNAS.get(clave, (clave,)))}).")

# ─────────────────────────────────────────────────────────────────
#  Perfiles por empresa de TeamWork
# ─────────────────────────────────────────────────────────────────
# Cada empresa de TW entrega el mismo informe con otros nombres de columna.
# El perfil traduce los nombres al vocabulario de TWEST (el que usa todo el
# código) al leer el archivo mensual y el archivo de Equivalencias; los
# archivos no se modifican. EST queda exactamente como antes (perfil vacío).
PERFIL_DEFECTO = 'EST'
PERFILES = {
    'EST': {
        'nombre': 'Teamwork EST',
        'id_empresa': None,            # sin filtro en EmpleadosTW
        'renombrar': {},
        'duplicadas': {},
        'vacaciones_en_imponible': False,
        'excluir_exentos_cuadratura': set(),
        'contrato_por_fecha': False,   # si una ficha se repite, gana la última fila
        'equivalencias': 'Equivalencias Tw.xlsx',
    },
    'TWRRHH': {
        'nombre': 'Teamwork RRHH',
        'id_empresa': 'TWRRHH',        # 17 fichas TWRRHH existen también en TWC
        'renombrar': {                 # nombre TWRRHH -> nombre TWEST
            'DIAS LICENCIA MEDICA': 'DIAS LICENCIA',
            'LIQUIDO A PAGO': 'LIQUIDO',
            'FONASA 7%': 'FONASA',
            'VALOR ISAPRE': 'ISAPRE',
            'NOMBRE ISAPRE': 'INST SALUD',
            'IMPUESTO DOBLE CONTRATO': 'IMPUESTO UNICO DOBLE CONTRATO',
            'APV (REGIMEN A)': 'APV REG (A)',
            'APV OTRA INST.': 'OTROS APV',
            'SUELDO VACACIONES': 'SUELDO POR VACACIONES',
            'TOTAL HABERES IMPONIBLES': 'BASE TOTAL IMPONIBLE',
            'F. INICIO': 'FECHA INICIO',
            'F. TERMINO': 'FECHA TERMINO',
        },
        # columna repetida: 1ª aparición, 2ª aparición
        'duplicadas': {'SEGURO CESANTIA': ('SEG SES TRAB', 'SEGURO CESANTIA EMPLEADOR')},
        'vacaciones_en_imponible': True,     # SUELDO VACACIONES está en el imponible
        # SOBREGIRO queda fuera de T. HABERES NO IMPONIBLES, pero sí cuenta para
        # el líquido (con líquido 0, sobregiro = descuentos - haberes), igual que EST
        'excluir_exentos_cuadratura': set(),
        'contrato_por_fecha': True,          # ficha 2026030427 tiene 2 contratos
        'equivalencias': 'Equivalencias TWRRHH.xlsx',
    },
}


def perfil_de(perfil=None):
    if perfil and perfil not in PERFILES:
        raise ValueError(f"Perfil de empresa desconocido: {perfil}")
    return PERFILES[perfil or PERFIL_DEFECTO]


def normalizar_encabezado(hdr, perfil=None):
    """Encabezado del archivo mensual traducido a los nombres de TWEST."""
    p = perfil_de(perfil)
    ren, dup = p['renombrar'], p['duplicadas']
    if not ren and not dup:
        return list(hdr)
    vistos, out = {}, []
    for h in hdr:
        if h in dup:
            k = vistos.get(h, 0)
            vistos[h] = k + 1
            out.append(dup[h][k] if k < len(dup[h]) else h)
        else:
            out.append(ren.get(h, h))
    return out


def nombre_equivalencia(col, perfil=None):
    """Nombre de una fila de Equivalencias traducido igual que el encabezado."""
    p = perfil_de(perfil)
    if col in p['duplicadas']:
        return p['duplicadas'][col][0]
    return p['renombrar'].get(col, col)


def detectar_perfil(hdr):
    """Perfil que corresponde a un encabezado (para avisar si no calza)."""
    h = set(hdr)
    if 'LIQUIDO A PAGO' in h or 'DIAS LICENCIA MEDICA' in h:
        return 'TWRRHH'
    if 'LIQUIDO' in h or 'DIAS LICENCIA' in h:
        return 'EST'
    return None


def perfil_de_archivo(fuente):
    """Perfil detectado en la fila de encabezado de un archivo mensual."""
    try:
        _, _, it = _filas_tw(fuente)
        cab = [next(it, ()) for _ in range(FILA_ENCABEZADO)]
        return detectar_perfil([str(h).strip() for h in cab[-1] if h is not None])
    except Exception:
        return None


def clave_ficha(v):
    """FICHA como texto ('2026010130', no '2026010130.0')."""
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


# Haberes afectos que TeamWork resta de la base imponible
# (los tres últimos son los nombres de TWRRHH)
HABERES_NEGATIVOS = {
    'DESCTO. HORAS ATRASO',
    'DESCTO. HORAS ATRASO PT',
    'HORAS NO TRABAJADAS $',
    'DESC. PAGO EN EXC. IMPONIBLE',
    '$ HORAS NO TRABAJADAS',
    'HORAS NO TRAB. PT',
    'DES.PAGO EXCESO IMPO.',
}

MESES_ES = {
    'ENERO': 1, 'FEBRERO': 2, 'MARZO': 3, 'ABRIL': 4, 'MAYO': 5, 'JUNIO': 6,
    'JULIO': 7, 'AGOSTO': 8, 'SEPTIEMBRE': 9, 'OCTUBRE': 10, 'NOVIEMBRE': 11,
    'DICIEMBRE': 12,
}
NOMBRE_MES = {v: k for k, v in MESES_ES.items()}

INFORME_HEADERS = ['RUT', 'FICHA', 'CONTRATO', 'SUELDO CONTRATO', 'INICIO CONTRATO',
                   'DIAS LICENCIA', 'ULT IMP SIN LIC', 'IMP IMP SIS']


# ─────────────────────────────────────────────────────────────────
#  Auxiliares
# ─────────────────────────────────────────────────────────────────

def n(v):
    if v is None:
        return 0.0
    try:
        return float(str(v).replace(',', '.').strip())
    except Exception:
        return 0.0


def normalizar_rut(raw):
    """'099.999.999-9' -> '99999999-9'"""
    if not raw:
        return ''
    s = str(raw).strip().upper().replace('.', '').replace(' ', '')
    if '-' in s:
        cuerpo, dv = s.rsplit('-', 1)
        return f"{cuerpo.lstrip('0')}-{dv}"
    return s.lstrip('0')


def parsear_periodo(texto):
    """'Mes a procesar: JULIO 2026' -> '2026-07'"""
    up = str(texto or '').upper()
    for nombre, num in MESES_ES.items():
        if nombre in up:
            m = re.search(r'(\d{4})', up)
            if m:
                return f"{m.group(1)}-{num:02d}"
    return None


def nombre_periodo(periodo):
    """'2026-07' -> 'JULIO 2026'"""
    y, m = periodo.split('-')
    return f"{NOMBRE_MES[int(m)]} {y}"


def _wb(fuente, read_only=True):
    if isinstance(fuente, (bytes, bytearray)):
        fuente = io.BytesIO(fuente)
    return openpyxl.load_workbook(fuente, read_only=read_only, data_only=True)


def _avisar(avance, i, total, cada=200):
    """Informa el avance (0..1) cada `cada` filas, si hay callback y total conocido."""
    if avance and total and i % cada == 0:
        avance(min(i / total, 1.0))


def _es_hoja_tw(cab):
    """cab: primeras filas de una hoja. ¿Es la hoja de liquidaciones de TW?"""
    fila2 = str(cab[1][0]) if len(cab) > 1 and cab[1] and cab[1][0] is not None else ''
    return bool(parsear_periodo(fila2) or (len(cab) >= FILA_ENCABEZADO and 'FICHA' in
                [str(c).strip() for c in cab[FILA_ENCABEZADO - 1] if c]))


def _filas_tw(fuente):
    """(indice_hoja, total_filas, iterador) de la hoja de liquidaciones de TW."""
    return er.leer_hoja(fuente, _es_hoja_tw)


def _hoja_tw(wb):
    """Hoja con 'Mes a procesar' en la fila 2 o FICHA en el encabezado."""
    for ws in wb.worksheets:
        cab = list(ws.iter_rows(min_row=1, max_row=FILA_ENCABEZADO, values_only=True))
        fila2 = str(cab[1][0]) if len(cab) > 1 and cab[1] else ''
        if parsear_periodo(fila2) or (len(cab) >= FILA_ENCABEZADO and 'FICHA' in
                                      [str(c).strip() for c in cab[-1] if c]):
            return ws
    return wb.active


# ─────────────────────────────────────────────────────────────────
#  Carga de referencias
# ─────────────────────────────────────────────────────────────────

def cargar_haberes_afectos(equiv_fuente, perfil=None):
    """Nombres de columnas TW clasificadas como 'Haber afecto' (con los
    nombres traducidos según el perfil)."""
    wb = _wb(equiv_fuente)
    ws = wb.worksheets[0]
    cols = set()
    for row in ws.iter_rows(values_only=True):
        if not row or not row[0] or row[0] == 'Nombre columna':
            continue
        id_c = str(row[1] or '').strip()
        tipo = str(row[2] or '').strip()
        if tipo == 'Haber afecto' and id_c != 'No aplica concepto':
            cols.add(nombre_equivalencia(str(row[0]).strip(), perfil))
    wb.close()
    if perfil_de(perfil)['vacaciones_en_imponible']:
        cols.add('SUELDO POR VACACIONES')
    return cols


def cargar_topes(params_fuente):
    """{'2026-07': topeImp_pesos_afp, ...}"""
    wb = _wb(params_fuente)
    rows = wb.active.iter_rows(values_only=True)
    hdr = [str(h).strip() if h else '' for h in next(rows)]
    i_tope = hdr.index('topeImp_pesos_afp')
    topes = {}
    for r in rows:
        if r and r[0]:
            topes[str(r[0]).strip()] = n(r[i_tope])
    wb.close()
    return topes


def fecha(v):
    """Fecha de EmpleadosTW ('01-05-2019', '01/05/2019', datetime) o None."""
    if v in (None, ''):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()[:10]
    for f in ('%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d'):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def elegir_contrato(lista, periodo):
    """Contrato de la ficha vigente en el período ('AAAA-MM'). Entre varios
    vigentes, el de inicio más reciente; si ninguno está vigente, el último
    que haya comenzado antes del fin de mes."""
    if len(lista) == 1 or not periodo:
        return lista[-1]
    y, m = map(int, periodo.split('-'))
    ini_mes = dt.date(y, m, 1)
    fin_mes = dt.date(y, m, calendar.monthrange(y, m)[1])
    vig = [c for c in lista
           if (c['inicio'] is None or c['inicio'] <= fin_mes)
           and (c['termino'] is None or c['termino'] >= ini_mes)]
    cand = vig or [c for c in lista if c['inicio'] and c['inicio'] <= fin_mes] or lista
    return max(cand, key=lambda c: c['inicio'] or dt.date.min)


def cargar_contratos(emp_fuente, avance=None, perfil=None, periodo=None):
    """{FICHA ('Nombre del contrato'): {'contrato': 'Contrato', 'sueldo_base': 'Sueldo Base'}}
    Con perfil TWRRHH solo toma los contratos de esa empresa (Id empresa) y,
    si una ficha tiene varios, el vigente en `periodo` ('AAAA-MM').
    avance(fraccion): opcional, informa el avance de la lectura (0..1)."""
    p = perfil_de(perfil)
    _, total, it = er.leer_hoja(emp_fuente)
    next(it, None)                                   # fila 1: título
    hdr = [str(h).strip() if h else '' for h in (next(it, None) or [])]
    i_fic = next(hdr.index(c) for c in ('Nombre del contrato', 'Nombre contr.',
                                        'Nombre contrato') if c in hdr)
    i_con = next(hdr.index(c) for c in ('Contrato', 'N° Contrato', 'Nº Contrato',
                                        'N° contrato') if c in hdr)
    i_sb = hdr.index('Sueldo Base') if 'Sueldo Base' in hdr else None
    i_bc = hdr.index('Base contrato') if 'Base contrato' in hdr else None
    i_rut = next((hdr.index(c) for c in ('Rut', 'RUT', 'Rut Empleado') if c in hdr), None)
    i_emp = next((hdr.index(c) for c in ('Id empresa', 'Empresa') if c in hdr), None)
    i_ini = next((hdr.index(c) for c in ('Fecha Inicio Contrato', 'Fecha inicio',
                                         'Fecha Inicio') if c in hdr), None)
    i_ter = next((hdr.index(c) for c in ('Fecha Termino Contrato', 'Fecha término',
                                         'Fecha Termino') if c in hdr), None)
    empresa = p['id_empresa']
    if empresa and i_emp is None:
        raise ValueError("El listado de empleados no tiene la columna 'Id empresa': "
                         f"no se pueden separar los contratos de {empresa}.")
    val = lambda r, i: r[i] if i is not None and i < len(r) else None
    por_ficha = {}
    for k, r in enumerate(it):
        _avisar(avance, k, total, 2000)
        if not r or r[i_fic] is None:
            continue
        if empresa and str(val(r, i_emp) or '').strip() != empresa:
            continue
        c = r[i_con]
        if isinstance(c, float) and c.is_integer():
            c = int(c)
        # Sueldo Base; si viene vacío o en 0, Base contrato de la misma fila
        sb = n(val(r, i_sb))
        if sb <= 0:
            sb = n(val(r, i_bc))
        rut = normalizar_rut(r[i_rut]) if i_rut is not None and i_rut < len(r) else ''
        d = {'contrato': c, 'sueldo_base': sb, 'rut': rut, 'inicio': fecha(val(r, i_ini))}
        if p['contrato_por_fecha']:
            d.update(termino=fecha(val(r, i_ter)))
            por_ficha.setdefault(clave_ficha(r[i_fic]), []).append(d)
        else:
            por_ficha[clave_ficha(r[i_fic])] = [d]
    return {f: elegir_contrato(lst, periodo) for f, lst in por_ficha.items()}


def leer_mes(fuente, haberes_afectos, avance=None, perfil=None):
    """Lee un archivo mensual de TW.
    Retorna {'periodo': 'AAAA-MM', 'fichas': {FICHA: {...}}}.
    avance(fraccion): opcional, informa el avance de la lectura (0..1)."""
    _, total, it = _filas_tw(fuente)
    cab = [next(it, ()) for _ in range(FILA_ENCABEZADO)]
    periodo = parsear_periodo(cab[1][0] if cab[1] else '')
    hdr = normalizar_encabezado([str(h).strip() if h is not None else '' for h in cab[-1]],
                                perfil)
    i_fic, i_rut = col_clave(hdr, 'FICHA'), col_clave(hdr, 'RUT')
    i_lic = col_clave(hdr, COL_DIAS_LIC)
    i_nom = hdr.index('NOMBRE') if 'NOMBRE' in hdr else None
    afectos = [(i, c) for i, c in enumerate(hdr) if c in haberes_afectos]

    fichas = {}
    for k, r in enumerate(it):
        _avisar(avance, k, total)
        if not r or i_fic >= len(r) or r[i_fic] in (None, ''):
            continue
        suma = 0.0
        for i, c in afectos:
            v = n(r[i]) if i < len(r) else 0.0
            suma += -v if c in HABERES_NEGATIVOS else v
        fichas[clave_ficha(r[i_fic])] = {
            'rut': normalizar_rut(r[i_rut]),
            'dias_lic': n(r[i_lic]),
            'suma_afectos': suma,
            'nombre': r[i_nom] if i_nom is not None and i_nom < len(r) else None,
        }
    return {'periodo': periodo, 'fichas': fichas}


# ─────────────────────────────────────────────────────────────────
#  Cálculo
# ─────────────────────────────────────────────────────────────────

def calcular(mes_actual, meses_previos, topes, contratos):
    """mes_actual / meses_previos: resultados de leer_mes().
    Retorna (resultados, advertencias). Un resultado por FICHA con licencia:
      {rut, ficha, contrato, dias_lic, imp (float|None), mes_origen, suma_afectos, tope}
    """
    advertencias = []
    previos = sorted([m for m in meses_previos if m['periodo'] and
                      m['periodo'] < mes_actual['periodo']],
                     key=lambda m: m['periodo'], reverse=True)

    resultados = []
    for ficha, d in mes_actual['fichas'].items():
        if d['dias_lic'] <= 0:
            continue
        emp = contratos.get(ficha) or {}
        res = {'rut': d['rut'], 'ficha': ficha, 'contrato': emp.get('contrato', ''),
               'nombre': d.get('nombre'),
               'sueldo_base': emp.get('sueldo_base', 0.0),
               'inicio_contrato': emp.get('inicio'),
               'dias_lic': d['dias_lic'], 'imp': None, 'mes_origen': None,
               'suma_afectos': None, 'tope': None}
        if ficha not in contratos:
            advertencias.append(f"FICHA {ficha}: no encontrada en el listado de empleados")
        for m in previos:
            x = m['fichas'].get(ficha)
            if x is None or x['dias_lic'] != 0:
                continue
            tope = topes.get(m['periodo'], 0)
            if not tope:
                advertencias.append(f"FICHA {ficha}: sin topeImp_pesos_afp para "
                                    f"{m['periodo']}, se usa la suma sin tope")
            suma = x['suma_afectos']
            res.update(imp=float(round(min(suma, tope) if tope else suma)),
                       mes_origen=m['periodo'], suma_afectos=suma, tope=tope)
            break
        resultados.append(res)
    return resultados, advertencias


MAX_DIAS_SIS = 30


def sis_final(r, imp):
    """IMP SL SIS / IMP IMP SIS de un resultado.
    Con imponible: (imponible / 30) * min(DIAS LICENCIA, 30).
    Con 'Imp no encontrado': (Sueldo Base del listado de empleados / 30)
    * min(DIAS LICENCIA, 30). Sin sueldo base: 'Imp no encontrado'."""
    v = imp_imp_sis(imp, r['dias_lic'])
    if v is None and n(r.get('sueldo_base')) > 0:
        v = imp_imp_sis(n(r['sueldo_base']), r['dias_lic'])
    return NO_ENCONTRADO if v is None else v


def imp_imp_sis(imp, dias_lic):
    """(imp / 30) * DIAS LICENCIA, con DIAS LICENCIA limitado a 30."""
    if not isinstance(imp, (int, float)):
        return None
    return round(imp / 30 * min(dias_lic, MAX_DIAS_SIS))


# ─────────────────────────────────────────────────────────────────
#  Archivos de salida
# ─────────────────────────────────────────────────────────────────

def _entrada_rapida(fuente, por_ficha, imp_manual, avance=None):
    """Igual que generar_entrada_con_columna pero editando el XML (segundos).
    Retorna None si el archivo no se puede tratar así."""
    idx, _, it = _filas_tw(fuente)
    filas = list(it)
    if len(filas) < FILA_ENCABEZADO:
        return None
    hdr = [str(h).strip() if h is not None else '' for h in filas[FILA_ENCABEZADO - 1]]
    i_lic = col_clave(hdr, COL_DIAS_LIC, obligatoria=False)
    i_fic = col_clave(hdr, 'FICHA', obligatoria=False)
    if i_lic is None or i_fic is None:
        return None
    valores = {}
    for nfila, r in enumerate(filas[FILA_ENCABEZADO:], start=FILA_ENCABEZADO + 1):
        ficha = r[i_fic] if i_fic < len(r) else None
        if ficha in (None, ''):
            continue
        res = por_ficha.get(clave_ficha(ficha))
        if res is None:
            valores[nfila] = (0, 0)
        else:
            imp = imp_final(res, imp_manual)
            valores[nfila] = (imp, sis_final(res, imp))
    sub = (lambda f: avance(0.1 + 0.9 * f)) if avance else None
    if avance:
        avance(0.1)
    return er.insertar_columnas(fuente, idx, i_lic + 1, FILA_ENCABEZADO,
                                (COL_NUEVA, COL_SIS), valores, ancho_min=14, avance=sub)


def generar_entrada_con_columna(fuente, resultados, imp_manual=None, avance=None):
    """Copia del archivo mensual con dos columnas nuevas inmediatamente a la
    derecha de DIAS LICENCIA:
      IMP SIN LIC = imponible del último mes sin licencia (0 si no hay licencia)
      IMP SL SIS  = (IMP SIN LIC / 30) * min(DIAS LICENCIA, 30)
    Las fichas con licencia sin imponible quedan con 'Imp no encontrado' en
    IMP SIN LIC, e IMP SL SIS se calcula con el Sueldo Base del listado de
    empleados: (Sueldo Base / 30) * min(DIAS LICENCIA, 30).
    avance(fraccion): opcional. Abrir y guardar el Excel no se puede medir, así
    que solo se informa el recorrido de filas (de 0,4 a 0,6)."""
    imp_manual = imp_manual or {}
    por_ficha = {r['ficha']: r for r in resultados}

    rapido = _entrada_rapida(fuente, por_ficha, imp_manual, avance)
    if rapido is not None:
        return rapido

    wb = _wb(fuente, read_only=False)
    ws = _hoja_tw(wb)
    hdr = [str(c.value).strip() if c.value is not None else ''
           for c in ws[FILA_ENCABEZADO]]
    col_lic = col_clave(hdr, COL_DIAS_LIC) + 1     # 1-based
    col_fic = col_clave(hdr, 'FICHA') + 1
    col_imp, col_sis = col_lic + 1, col_lic + 2

    ws.insert_cols(col_imp, amount=2)
    # insertar columnas no corre las celdas combinadas que están a la derecha
    for rango in list(ws.merged_cells.ranges):
        if rango.min_col >= col_imp:
            rango.shift(col_shift=2)

    ref = ws.cell(FILA_ENCABEZADO, col_lic)
    letra = openpyxl.utils.get_column_letter
    ancho = ws.column_dimensions[letra(col_lic)].width
    for col, titulo in ((col_imp, COL_NUEVA), (col_sis, COL_SIS)):
        enc = ws.cell(FILA_ENCABEZADO, col, titulo)
        if ref.has_style:
            enc._style = ref._style
        ws.column_dimensions[letra(col)].width = max(ancho or 0, 14)

    if avance:
        avance(0.4)
    for r in range(FILA_ENCABEZADO + 1, ws.max_row + 1):
        if avance and r % 200 == 0:
            avance(0.4 + 0.2 * r / ws.max_row)
        ficha = ws.cell(r, col_fic).value
        if ficha in (None, ''):
            continue
        res = por_ficha.get(clave_ficha(ficha))
        if res is None:
            imp, sis = 0, 0
        else:
            imp = imp_final(res, imp_manual)
            sis = sis_final(res, imp)
        for col, v in ((col_imp, imp), (col_sis, sis)):
            c = ws.cell(r, col, v)
            if isinstance(v, (int, float)):
                c.number_format = '#,##0'

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generar_informe(resultados, imp_manual=None):
    """Informe ImpSinLic. imp_manual: {FICHA: monto} ingresado por el usuario."""
    imp_manual = imp_manual or {}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'ImpSinLic'
    ws.append(INFORME_HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='1E5591')
    for r in resultados:
        imp = imp_final(r, imp_manual)
        sis = sis_final(r, imp)
        dias = int(r['dias_lic']) if float(r['dias_lic']).is_integer() else r['dias_lic']
        sueldo = round(n(r.get('sueldo_base')))
        ws.append([r['rut'], r['ficha'], r['contrato'], sueldo, r.get('inicio_contrato'),
                   dias, imp, sis])
    for fila in ws.iter_rows(min_row=2, min_col=4, max_col=8):
        for c in fila:
            if isinstance(c.value, (int, float)):
                c.number_format = '#,##0'
            elif isinstance(c.value, dt.date):
                c.number_format = 'DD-MM-YYYY'
    for col, w in zip('ABCDEFGH', (14, 14, 11, 18, 16, 14, 18, 16)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────
#  Informe de fichas que no están en el listado de empleados
# ─────────────────────────────────────────────────────────────────

SIN_LISTADO_COLS = ['RUT', 'FICHA', 'NOMBRE', 'Area de Negocio', 'AGENCIA', 'CARGO',
                    'FECHA INICIO', 'FECHA TERMINO', 'ESTADO', 'DIAS TRABAJADOS',
                    'DIAS LICENCIA', 'SUELDO DEL MES', 'LIQUIDO']
SIN_LISTADO_HEADERS = SIN_LISTADO_COLS + ['FICHAS DEL RUT EN EL LISTADO']


def sin_listado(mes_fuente, contratos, perfil=None):
    """Fichas del mes que no están en el listado de empleados, con sus datos
    del archivo de TeamWork y las otras fichas que el mismo RUT sí tiene en
    el listado (ayuda a detectar un cambio de ficha)."""
    por_rut = {}
    for ficha, d in contratos.items():
        if d.get('rut'):
            por_rut.setdefault(d['rut'], []).append(ficha)
    _, _, it = _filas_tw(mes_fuente)
    cab = [next(it, ()) for _ in range(FILA_ENCABEZADO)]
    hdr = normalizar_encabezado([str(h).strip() if h is not None else '' for h in cab[-1]],
                                perfil)
    i_fic, i_rut = col_clave(hdr, 'FICHA'), col_clave(hdr, 'RUT')
    idx = [(c, hdr.index(c)) for c in SIN_LISTADO_COLS if c in hdr]
    filas = []
    for r in it:
        if not r or i_fic >= len(r) or r[i_fic] in (None, ''):
            continue
        ficha = clave_ficha(r[i_fic])
        if ficha in contratos:
            continue
        f = {c: (r[i] if i < len(r) else None) for c, i in idx}
        f['RUT'] = normalizar_rut(r[i_rut])
        f['FICHA'] = ficha
        f['FICHAS DEL RUT EN EL LISTADO'] = ', '.join(sorted(por_rut.get(f['RUT'], []))) or '—'
        filas.append(f)
    return filas


def generar_informe_sin_listado(filas, periodo):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Sin listado'
    ws.append([f"Fichas de {nombre_periodo(periodo)} que no están en el listado de empleados "
               f"(EmpleadosTW): {len(filas)}"])
    ws['A1'].font = Font(bold=True, size=12)
    ws.append(SIN_LISTADO_HEADERS)
    for c in ws[2]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='1E5591')
    for f in filas:
        ws.append([f.get(c) for c in SIN_LISTADO_HEADERS])
    for fila in ws.iter_rows(min_row=3, min_col=10, max_col=13):
        for c in fila:
            if isinstance(c.value, (int, float)):
                c.number_format = '#,##0'
    anchos = (13, 14, 34, 14, 18, 22, 13, 13, 20, 10, 10, 14, 14, 28)
    for i, w in enumerate(anchos, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = 'A3'
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────
#  Informe para el cliente: fichas con licencia sin imponible sin
#  licencia ni sueldo base (quedan fuera del archivo de salida)
# ─────────────────────────────────────────────────────────────────

SIN_IMPONIBLE_HEADERS = ['PERÍODO', 'RUT', 'FICHA', 'NOMBRE', 'N° CONTRATO', 'FECHA INICIO',
                         'DIAS LICENCIA', 'ÚLTIMO IMPONIBLE SIN LICENCIA', 'MES DEL IMPONIBLE']
SIN_IMPONIBLE_A_LLENAR = 2          # las 2 últimas columnas las completa el cliente


def es_no_encontrado(v):
    return isinstance(v, str) and v.strip() == NO_ENCONTRADO


def generar_informe_sin_imponible(filas, periodo):
    """filas: dicts con las claves de SIN_IMPONIBLE_HEADERS (las del cliente, vacías)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Sin imponible'
    ws.append([f"Trabajadores con licencia en {nombre_periodo(periodo)} sin imponible "
               f"sin licencia ni sueldo base: {len(filas)}"])
    ws['A1'].font = Font(bold=True, size=12)
    ws.append(["Por favor informe, para cada trabajador, el último imponible de un mes "
               "sin licencia y el mes al que corresponde (columnas en amarillo)."])
    ws.append(SIN_IMPONIBLE_HEADERS)
    n_cols = len(SIN_IMPONIBLE_HEADERS)
    for k, c in enumerate(ws[3], start=1):
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='1E5591')
    amarillo = PatternFill('solid', fgColor='FFF2CC')
    for f in filas:
        ws.append([f.get(h) for h in SIN_IMPONIBLE_HEADERS])
        for c in ws[ws.max_row][n_cols - SIN_IMPONIBLE_A_LLENAR:]:
            c.fill = amarillo
    for fila in ws.iter_rows(min_row=4, min_col=n_cols - 1, max_col=n_cols - 1):
        for c in fila:
            c.number_format = '#,##0'
    for i, w in enumerate((10, 13, 14, 34, 12, 13, 13, 30, 20), start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = 'A4'
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────
#  Informe: fichas que usarán el sueldo base de EmpleadosTW (sin último
#  imponible sin licencia), para que se informe el sueldo base actual
#  y el último imponible de un mes sin licencia
# ─────────────────────────────────────────────────────────────────

REVISAR_SB_HEADERS = ['PERÍODO', 'RUT', 'FICHA', 'NOMBRE', 'CONTRATO', 'DIAS LICENCIA',
                      'SUELDO BASE EMPLEADOSTW', 'INICIO CONTRATO',
                      'SUELDO BASE ACTUAL', 'ÚLTIMO IMPONIBLE SIN LICENCIA', 'MES DEL IMPONIBLE']
REVISAR_SB_A_LLENAR = 3


def fichas_con_sueldo_base(resultados):
    """Fichas con licencia sin último imponible sin licencia que tienen sueldo base."""
    return [r for r in resultados if r['imp'] is None and n(r.get('sueldo_base')) > 0]


def generar_informe_revisar_sueldo(resultados, periodo):
    filas = fichas_con_sueldo_base(resultados)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Revisar sueldo base'
    ws.append([f"Trabajadores con licencia en {nombre_periodo(periodo)} sin un mes anterior "
               f"sin licencia: {len(filas)}. Se usará el sueldo base de EmpleadosTW."])
    ws['A1'].font = Font(bold=True, size=12)
    ws.append(["Por favor informe el sueldo base actual y el último imponible de un mes sin "
               "licencia, con el mes al que corresponde (columnas en amarillo)."])
    ws.append(REVISAR_SB_HEADERS)
    n_cols = len(REVISAR_SB_HEADERS)
    for c in ws[3]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='1E5591')
    amarillo = PatternFill('solid', fgColor='FFF2CC')
    for r in filas:
        dias = int(r['dias_lic']) if float(r['dias_lic']).is_integer() else r['dias_lic']
        ws.append([periodo, r['rut'], r['ficha'], r.get('nombre'), r['contrato'], dias,
                   round(n(r.get('sueldo_base'))), r.get('inicio_contrato'), None, None, None])
        fila = ws[ws.max_row]
        fila[7].number_format = 'DD-MM-YYYY'
        for c in fila[n_cols - REVISAR_SB_A_LLENAR:]:
            c.fill = amarillo
        for c in (fila[6], fila[8], fila[9]):
            c.number_format = '#,##0'
    for i, w in enumerate((10, 13, 14, 34, 10, 13, 22, 16, 20, 30, 20), start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = 'A4'
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def nombre_revisar_sueldo(periodo):
    return f"Revisar sueldo base {nombre_periodo(periodo)}.xlsx"


def nombre_sin_imponible(periodo):
    return f"Fichas sin imponible {nombre_periodo(periodo)}.xlsx"


def nombre_sin_listado(periodo):
    return f"Fichas sin listado {nombre_periodo(periodo)}.xlsx"


def imp_final(r, imp_manual=None):
    """Imponible calculado, o el manual, o 'Imp no encontrado'."""
    if r['imp'] is not None:
        return int(r['imp'])
    m = (imp_manual or {}).get(r['ficha'])
    if m not in (None, '') and n(m) > 0:
        return int(round(n(m)))
    return NO_ENCONTRADO


# ─────────────────────────────────────────────────────────────────
#  Cuadratura del líquido (sobre el archivo de entrada procesado)
# ─────────────────────────────────────────────────────────────────

# Haberes afectos que en Equivalencias no figuran como "Haber afecto"
HABERES_AFECTOS_EXTRA = {'SUELDO POR VACACIONES'}
COLS_EXCLUIDAS_CUADRATURA = {'LIQUIDO'}
TOLERANCIA_CUADRATURA = 1
CUADRATURA_HEADERS = ['RUT', 'FICHA', 'HABERES AFECTOS', 'HABERES EXENTOS', 'TOTAL HABERES',
                      'DESC. LEGALES', 'DESCUENTOS', 'TOTAL DESCUENTOS',
                      'LIQUIDO CALCULADO', 'LIQUIDO TW', 'DIFERENCIA']


def cargar_tipos(equiv_fuente, perfil=None):
    """{columna TW: tipo} según Equivalencias (nombres traducidos según el perfil)."""
    wb = _wb(equiv_fuente)
    tipos = {}
    for row in wb.worksheets[0].iter_rows(values_only=True):
        if row and row[0] and row[0] != 'Nombre columna':
            tipos[nombre_equivalencia(str(row[0]).strip(), perfil)] = str(row[2] or '').strip()
    wb.close()
    return tipos


def cuadratura_liquido(fuente, equiv_fuente, avance=None, perfil=None):
    """Por ficha: LIQUIDO = (haberes afectos + exentos) - (desc. legales + descuentos).
    Retorna lista de dicts con los totales y la diferencia contra LIQUIDO."""
    tipos = cargar_tipos(equiv_fuente, perfil)
    excl_ex = perfil_de(perfil)['excluir_exentos_cuadratura']
    _, total, it = _filas_tw(fuente)
    cab = [next(it, ()) for _ in range(FILA_ENCABEZADO)]
    hdr = normalizar_encabezado([str(h).strip() if h is not None else '' for h in cab[-1]],
                                perfil)

    def cols(tipo):
        return [(i, c) for i, c in enumerate(hdr)
                if tipos.get(c) == tipo and c not in COLS_EXCLUIDAS_CUADRATURA]
    c_af = cols('Haber afecto') + [(i, c) for i, c in enumerate(hdr)
                                   if c in HABERES_AFECTOS_EXTRA and tipos.get(c) != 'Haber afecto']
    c_ex = [(i, c) for i, c in cols('Haber exento') if c not in excl_ex]
    c_dl, c_de = cols('Descuento Legal'), cols('Descuento')
    i_fic, i_rut = col_clave(hdr, 'FICHA'), col_clave(hdr, 'RUT')
    i_liq = col_clave(hdr, 'LIQUIDO')

    def suma(r, cs, negativos=False):
        t = 0.0
        for i, c in cs:
            v = n(r[i]) if i < len(r) else 0.0
            t += -v if (negativos and c in HABERES_NEGATIVOS) else v
        return t

    filas = []
    for k, r in enumerate(it):
        _avisar(avance, k, total)
        if not r or i_fic >= len(r) or r[i_fic] in (None, ''):
            continue
        ha, he = suma(r, c_af, True), suma(r, c_ex)
        dl, de = suma(r, c_dl), suma(r, c_de)
        calc = ha + he - dl - de
        liq = n(r[i_liq])
        filas.append({'rut': normalizar_rut(r[i_rut]), 'ficha': clave_ficha(r[i_fic]),
                      'ha': round(ha), 'he': round(he), 'dl': round(dl), 'de': round(de),
                      'calc': round(calc), 'liq': round(liq), 'dif': round(liq - calc)})
    return filas


def generar_cuadratura(filas, periodo):
    """Excel con hoja Resumen, Diferencias y Detalle."""
    wb = openpyxl.Workbook()
    azul = PatternFill('solid', fgColor='1E5591')
    rojo = PatternFill('solid', fgColor='F8D7DA')
    dif = [f for f in filas if abs(f['dif']) > TOLERANCIA_CUADRATURA]

    ws = wb.active
    ws.title = 'Resumen'
    tot = lambda k: sum(f[k] for f in filas)
    resumen = [
        ('Mes', nombre_periodo(periodo)),
        ('Regla', 'LIQUIDO = (haberes afectos + exentos) - (desc. legales + descuentos)'),
        ('Fichas', len(filas)),
        ('Cuadran', len(filas) - len(dif)),
        ('No cuadran', len(dif)),
        ('Total haberes afectos', tot('ha')),
        ('Total haberes exentos', tot('he')),
        ('Total desc. legales', tot('dl')),
        ('Total descuentos', tot('de')),
        ('Líquido calculado', tot('calc')),
        ('Líquido TW', tot('liq')),
        ('Diferencia', tot('liq') - tot('calc')),
    ]
    for k, v in resumen:
        ws.append([k, v])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
        if isinstance(v, (int, float)):
            ws.cell(ws.max_row, 2).number_format = '#,##0'
    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 70

    for titulo, datos in (('Diferencias', dif), ('Detalle', filas)):
        w = wb.create_sheet(titulo)
        w.append(CUADRATURA_HEADERS)
        for c in w[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = azul
        for f in datos:
            w.append([f['rut'], f['ficha'], f['ha'], f['he'], f['ha'] + f['he'],
                      f['dl'], f['de'], f['dl'] + f['de'], f['calc'], f['liq'], f['dif']])
            if abs(f['dif']) > TOLERANCIA_CUADRATURA:
                for c in w[w.max_row]:
                    c.fill = rojo
        for fila in w.iter_rows(min_row=2, min_col=3):
            for c in fila:
                c.number_format = '#,##0'
        for i in range(1, len(CUADRATURA_HEADERS) + 1):
            w.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 16
        w.freeze_panes = 'A2'

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def nombre_cuadratura(periodo):
    return f"Cuadratura {nombre_periodo(periodo)}.xlsx"


# ─────────────────────────────────────────────────────────────────
#  Reconocimiento automático de los archivos cargados
# ─────────────────────────────────────────────────────────────────

TIPOS_POR_NOMBRE = [            # (tipo, fragmentos del nombre en minúsculas)
    ('salida', ('imp sin lic', 'impsinlic', 'salida_rex')),   # resultados previos: se ignoran
    ('equiv',  ('equivalencia',)),
    ('params', ('parametro',)),
    ('cot',    ('cot_afp', 'cot afp', 'cotafp')),
    ('asig',   ('asig inst', 'asig_inst', 'asiginst')),
    ('emp',    ('emplead',)),
]


def periodo_de_archivo(fuente):
    """Período ('AAAA-MM') de un archivo mensual de TW, o None si no lo es."""
    try:
        wb = _wb(fuente)
        for ws in wb.worksheets:
            cab = list(ws.iter_rows(min_row=1, max_row=2, values_only=True))
            if len(cab) > 1 and cab[1]:
                p = parsear_periodo(cab[1][0]) if 'MES A PROCESAR' in \
                    str(cab[1][0] or '').upper() else None
                if p:
                    wb.close()
                    return p
        wb.close()
    except Exception:
        pass
    return None


def tipo_por_nombre(nombre):
    base = os.path.basename(nombre).lower()
    for tipo, frags in TIPOS_POR_NOMBRE:
        if any(f in base for f in frags):
            return tipo
    return None


def nombre_informe(periodo):
    return f"ImpSinLic {nombre_periodo(periodo)}.xlsx"


def nombre_entrada(periodo):
    return f"{nombre_periodo(periodo)} IMP SIN LIC.xlsx"


# ─────────────────────────────────────────────────────────────────
#  Línea de comandos
# ─────────────────────────────────────────────────────────────────

def _buscar(carpeta, *patrones):
    for p in patrones:
        r = sorted(glob.glob(os.path.join(carpeta, p)))
        r = [x for x in r if not os.path.basename(x).startswith('~$')]
        if r:
            return r[0]
    raise FileNotFoundError(f"No se encontró {patrones[0]} en {carpeta}")


def main(ruta_mes, perfil=None):
    carpeta = os.path.dirname(os.path.abspath(ruta_mes))
    perfil = perfil or perfil_de_archivo(ruta_mes) or PERFIL_DEFECTO
    print(f"Empresa: {perfil_de(perfil)['nombre']}")
    print("Cargando referencias…")
    afectos   = cargar_haberes_afectos(_buscar(carpeta, perfil_de(perfil)['equivalencias']),
                                       perfil)
    topes     = cargar_topes(_buscar(carpeta, 'parametrosMe*suales.xlsx'))

    print(f"Leyendo {os.path.basename(ruta_mes)}…")
    actual = leer_mes(ruta_mes, afectos, perfil=perfil)
    contratos = cargar_contratos(_buscar(carpeta, 'EmpleadosTW.xlsx', 'empleadostw.xlsx'),
                                 perfil=perfil, periodo=actual['periodo'])

    previos = []
    y, m = map(int, actual['periodo'].split('-'))
    while True:                                   # mes anterior, el anterior…
        m -= 1
        if m == 0:
            y, m = y - 1, 12
        # "JULIO 2026.xlsx" (EST) o "CIERRE TWRRHH ABRIL 2026.xlsx" (TWRRHH)
        cand = [x for x in glob.glob(os.path.join(carpeta, '*.xlsx'))
                if f"{NOMBRE_MES[m]} {y}" in os.path.basename(x).upper()
                and not os.path.basename(x).startswith('~$')
                and tipo_por_nombre(x) is None]
        if not cand:
            break
        ruta = sorted(cand, key=len)[0]
        print(f"Leyendo {os.path.basename(ruta)}…")
        previos.append(leer_mes(ruta, afectos, perfil=perfil))

    resultados, adv = calcular(actual, previos, topes, contratos)
    for a in adv:
        print("  ⚠", a)

    salida_ent = os.path.join(carpeta, nombre_entrada(actual['periodo']))
    salida_inf = os.path.join(carpeta, nombre_informe(actual['periodo']))
    with open(salida_inf, 'wb') as f:
        f.write(generar_informe(resultados))
    print("Generando copia con IMP SIN LIC / IMP SL SIS…")
    with open(salida_ent, 'wb') as f:
        f.write(generar_entrada_con_columna(ruta_mes, resultados))

    nf = sum(1 for r in resultados if r['imp'] is None)
    print(f"Con licencia: {len(resultados)} | encontrados: {len(resultados) - nf} "
          f"| no encontrados: {nf}")
    print(f"✓ {salida_inf}\n✓ {salida_ent}")


if __name__ == '__main__':
    if len(sys.argv) not in (2, 3):
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) == 3 else None)
