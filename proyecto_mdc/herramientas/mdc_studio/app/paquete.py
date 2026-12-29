"""Cambios automáticos («paquetes»): una receta de cambios que la app aplica sola, de punta a punta.

Una receta dice QUÉ cambiar; la app hace el resto en orden, sin abrir Excel:
  1. Propagar  las ediciones del Indep (maestro) a los otros MdC, solo donde estaban iguales al Indep. Los valores
               propios de cada escenario no se tocan: se informan como conflicto.
  2. Palancas  IPC, tasas por banda, sueldos, FTE, horas, tipo de cambio, IA… (las de escenario.py), cada una con
               los MdC a los que aplica.
  3. Margen fijo (global o por LS), si la receta lo fija: entra en el mismo recálculo.
  4. Recalcular solo los MdC que cambiaron (Excel o LibreOffice, el mismo recálculo de la app).
  5. Margen por precio objetivo: el margen que deja cada MdC en su precio objetivo (un precio fijo o «el precio de
               antes ± x %»). Es exacto: precio = coste / (1 − margen − impuestos), así que se resuelve sin recalcular.
  6. Anexo 7   actualiza los bloques de los MdC tocados (02 ← Indep, 03 ← Bloques, 04 ← combinaciones, 05 ← Integral).
  7. Confirmar recálculo final (opcional): todo queda con valores reales y listo para descargar sin esperas.
Cada paso queda en el Registro con la etiqueta «Paquete «nombre»». «Deshacer» revierte el paquete completo y devuelve
el Anexo a como estaba. Las recetas se guardan en el proyecto (paquetes.json) y cada ejecución deja su reporte
(paquetes_historial.json, y un Excel descargable).
"""
import datetime
import os
import re
import shutil
import threading
import time
import uuid

from . import metricas
from . import estructura as ESTR
import propagacion as PR  # noqa: E402  (herramientas/, puesto en sys.path por estructura)
from . import archivos as AR
from .anexo_vivo import ALIAS, COLS, GA, AnexoVivo
from .escenario import Escenarios
from .model import canon, is_formula, md5, now_iso
from .xlsx_io import ERRORS as ERRORES
from .sim import ALCANCE_LS, LS_NOMBRES

RECETAS_JSON = 'paquetes.json'
HIST_JSON = 'paquetes_historial.json'
HOJAS_NO_PROPAGAR = re.compile(r'^0\d_')               # hojas del Anexo dentro del MdC: cada MdC tiene su bloque
HOJAS_TRABAJO = {'Hoja1', 'Hoja2', 'Hoja3', 'Resumen'}
VINCULO = re.compile(r'\[\d+\]')                        # fórmula con vínculo externo: el índice cambia entre libros
MARGEN_MIN, MARGEN_MAX = -0.30, 0.70                    # fuera de esto el objetivo se considera inalcanzable
PASOS = [('propagar', 'Propagar desde el Indep'), ('palancas', 'Palancas'), ('margen_fijo', 'Margen fijo'),
         ('recalculo', 'Recalcular los MdC tocados'), ('margen_objetivo', 'Margen por precio objetivo'),
         ('anexo', 'Actualizar el Anexo 7'), ('confirmar', 'Confirmar con recálculo final')]


def _num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def _f(x):
    return float(x) if _num(x) else None


def _ncol(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def _alias(c):
    return ALIAS.get(c, c)


def _als(codes):
    return ', '.join(_alias(c) for c in codes)


def _codigos(ws):
    """MdC del libro presentes en el proyecto (los 6 del Anexo primero, luego cualquier otro)."""
    return [c for c in GA.MDC if c in ws.codes] + [c for c in ws.codes if c not in GA.MDC]


def _alcance(code):
    return ALCANCE_LS.get(code, list(range(1, 11)))


# ====================================================================== valores vigentes (los que ve el usuario)
def _vigente(ws, code, sheet, addr):
    """Valor que muestra la grilla: última versión recalculada, con el margen simulado exacto si está pendiente."""
    if code not in ws.codes:
        return None
    row = ws.unified(sheet)['cells'].get(addr)
    return row[ws.codes.index(code)][1] if row else None


def margenes_vigentes(ws, code):
    return [_f(_vigente(ws, code, 'DASHBOARD', f'C{8 + i}')) for i in range(1, 11)]


def precio_vigente(ws, code):
    """Precio total de los 5 años de las LS que cotiza ese escenario (PRICING!H16:H25)."""
    vs = [_f(_vigente(ws, code, 'PRICING', f'H{15 + i}')) for i in _alcance(code)]
    return sum(v for v in vs if v is not None) if any(v is not None for v in vs) else None


def _lector_base(ws, code, sheet):
    """Lee valores base (último recálculo vigente u original, sin ediciones pendientes) de una hoja: una sola
    consulta por hoja (Simulador.base valida el recálculo en cada celda y es ~100 veces más lento)."""
    vals, _ = ws._values_override(code, sheet)
    if vals is not None:
        return vals.get
    d = ws._sheet(ws.by_code(code), sheet) or {}
    return lambda a: (d.get(a) or (None, None))[1]


def base_ls(ws, code):
    """Lo que necesita el margen exacto: modo del DASHBOARD y, por LS, margen, impuestos y precio total base."""
    db, cf, pr = (_lector_base(ws, code, s) for s in ('DASHBOARD', 'CONFIGURATION', 'PRICING'))
    ls = [{'margen': _f(db(f'C{8 + i}')), 'impuesto': (_f(cf('C79')) or 0) + (_f(cf(f'C{85 + i}')) or 0),
           'total': _f(pr(f'H{15 + i}'))} for i in range(1, 11)]
    return {'code': code, 'exacto': db('C19') == 'MARGEN', 'ls': ls}


def resumen_margen(ms):
    ms = [m for m in ms if m is not None]
    if not ms:
        return None
    lo, hi = min(ms), max(ms)
    return {'min': lo, 'max': hi, 'unico': abs(hi - lo) < 1e-12}


# ====================================================================== margen por precio objetivo (exacto)
def resolver_margen(ls, alcance, objetivo):
    """Desplaza el margen de TODAS las LS lo mismo (d) para que el precio de las LS del alcance sea `objetivo`.
    ls: [{'margen': m0, 'impuesto': t, 'total': T}] de LS1..LS10 con los valores base (recalculados).
    Precio de cada LS con margen m: T·(1 − m0 − t)/(1 − m − t). Si todas las LS tienen el mismo margen, queda un
    margen único (el caso normal); si tenían márgenes propios, se conservan las diferencias.
    -> (márgenes nuevos LS1..LS10, precio resultante)."""
    usados = [(l['total'], l['margen'], l['impuesto'] or 0) for i, l in enumerate(ls, 1)
              if i in alcance and _num(l.get('total')) and l['total'] and _num(l.get('margen'))]
    if not usados:
        raise ValueError('no tiene precios por línea de servicio para calcular el margen')
    if not _num(objetivo) or objetivo <= 0:
        raise ValueError('el precio objetivo debe ser un número positivo')
    precio = lambda d: sum(T * (1 - m0 - t) / (1 - (m0 + d) - t) for T, m0, t in usados)
    m0s = [l['margen'] for l in ls if _num(l.get('margen'))]
    d_lo = MARGEN_MIN - min(m0s)
    d_hi = min(min(1 - m0 - t for _T, m0, t in usados) - 1e-9, MARGEN_MAX - max(m0s))
    if d_lo >= d_hi:
        raise ValueError('los márgenes actuales están fuera de rango')
    p_lo, p_hi = precio(d_lo), precio(d_hi)
    if not p_lo <= objetivo <= p_hi:
        raise ValueError(f'el objetivo pide un margen fuera de {MARGEN_MIN:.0%} a {MARGEN_MAX:.0%} '
                         f'(con este coste el precio va de {p_lo:,.0f} a {p_hi:,.0f})')
    lo, hi = d_lo, d_hi
    for _ in range(200):                                    # el precio crece con el margen: bisección
        mid = (lo + hi) / 2
        if precio(mid) < objetivo:
            lo = mid
        else:
            hi = mid
        if hi - lo < 1e-15:
            break
    d = (lo + hi) / 2
    return [(l['margen'] + d) if _num(l.get('margen')) else None for l in ls], precio(d)


def precio_con_margenes(ls, alcance, nuevos):
    tot = 0.0
    for i, (l, m1) in enumerate(zip(ls, nuevos), 1):
        if i in alcance and _num(l.get('total')) and _num(l.get('margen')) and m1 is not None:
            t = l['impuesto'] or 0
            tot += l['total'] * (1 - l['margen'] - t) / (1 - m1 - t)
    return tot


def cambios_margen(code, margenes):
    """Celdas de DASHBOARD con la convención del MdC Mg25 (la misma de Simulador.aplicar_margen):
    D6 = margen global, C9 = =D6 y C10:C18 = =$C$9, salvo las LS con margen propio."""
    vals = [m for m in margenes if m is not None]
    if not vals:
        return []
    cuenta = {}
    for m in vals:
        k = round(m, 12)
        cuenta[k] = cuenta.get(k, 0) + 1
    glob = max(cuenta, key=lambda k: (cuenta[k], -abs(k - round(vals[0], 12))))
    por_ls = {i: m for i, m in enumerate(margenes, 1) if m is not None and abs(m - glob) > 1e-12}
    hereda = '=$C$9' if 1 not in por_ls else '=$D$6'
    out = [{'code': code, 'sheet': 'DASHBOARD', 'addr': 'D6', 'content': float(glob)},
           {'code': code, 'sheet': 'DASHBOARD', 'addr': 'C9', 'content': '=D6' if 1 not in por_ls else float(por_ls[1])}]
    for i in range(2, 11):
        out.append({'code': code, 'sheet': 'DASHBOARD', 'addr': f'C{8 + i}',
                    'content': float(por_ls[i]) if i in por_ls else hereda})
    return out


# ====================================================================== propagación desde el maestro (registro)
def _igual(a, b):
    if is_formula(a) != is_formula(b):
        return False
    ca, cb = canon(a), canon(b)
    return ca == cb or PR.mismo_numero(ca, cb)          # la misma igualdad numérica que propagar_cambios


def propagacion(ws, origen='IND', destinos=None):
    """Lo editado en el registro del origen, llevado a los destinos con la regla de herramientas/propagacion.py:
    misma fila y columna que en el origen (identidad estructural, medida en los originales) y el destino en sincronía
    con el origen antes del cambio (tenía el valor original del origen o uno intermedio del Registro).
    -> {'cambios': {d: [cambio]}, 'conteo': {d: {...}}, 'conflictos': [[d, hoja, celda, origen, destino]],
        'sin_calce': [[d, hoja, celda, motivo]]}"""
    vacio = {'cambios': {}, 'conteo': {}, 'conflictos': [], 'sin_calce': [], 'celdas_origen': 0}
    if origen not in ws.codes:
        return vacio
    destinos = [d for d in (destinos or ws.codes) if d in ws.codes and d != origen]
    ed = ws.ediciones(origen)
    celdas = [(s, a, v) for s, cs in ed.items() if not (HOJAS_NO_PROPAGAR.match(s) or s in HOJAS_TRABAJO)
              for a, v in cs.items() if not (isinstance(v, str) and VINCULO.search(v))]
    previos = {}                                          # (hoja, celda) -> valores que tuvo el origen en el Registro
    for e in ws.journal:
        for c in e['cells']:
            if c['code'] == origen:
                previos.setdefault((c['sheet'], c['addr']), []).extend((c['before'], c['after']))
    cambios = {d: [] for d in destinos}
    conteo = {d: {'propaga': 0, 'igual': 0, 'conflicto': 0, 'corrida': 0, 'sin_calce': 0, 'sin_hoja': 0} for d in destinos}
    conflictos, sin_calce, calces = [], [], {}
    est = ESTR.del_proyecto(ws) if 'T123' in destinos else None   # Integral medido contra el Indep (no lista fija)
    for s, a, v in sorted(celdas):
        antes = [ws.original_content(origen, s, a)] + [x for x in previos.get((s, a), []) if not _igual(x, v)]
        m = re.fullmatch(r'([A-Z]+)(\d+)', a)
        for d in destinos:
            if d not in ws.meta.get(s, {}).get('present', []):
                conteo[d]['sin_hoja'] += 1
                continue
            if d == 'T123' and s == 'Dimensionamiento':
                if m and (est.k(int(m.group(2)), _ncol(m.group(1))) if est else (0 if _ncol(m.group(1)) < 13 else None)) != 0:
                    conteo[d]['corrida'] += 1                # en el Integral esa celda no calza con la del Indep
                    continue
                motivo = None                                # el Dimensionamiento del Integral se mide por tramos (arriba)
            else:
                if (d, s) not in calces:
                    calces[(d, s)] = ESTR.calce(ws, origen, d, s)
                motivo = calces[(d, s)].motivo_celda(a) if calces[(d, s)] else 'sin hoja'
            actual = ws.contenido_actual(d, s, a)
            estado = PR.decidir(antes, v, actual, _igual, motivo)
            if estado == PR.SIN_CALCE:
                conteo[d]['sin_calce'] += 1
                sin_calce.append([d, s, a, motivo])
            elif estado == PR.YA_IGUAL:
                conteo[d]['igual'] += 1
            elif isinstance(ws.original_content(d, s, a), dict):
                conteo[d]['conflicto'] += 1                  # fórmula matricial: solo en Excel
                conflictos.append([d, s, a, v, 'fórmula matricial'])
            elif estado == PR.SE_PROPAGA:
                cambios[d].append({'code': d, 'sheet': s, 'addr': a, 'content': v})
                conteo[d]['propaga'] += 1
            else:
                conteo[d]['conflicto'] += 1
                conflictos.append([d, s, a, v, actual])
    return {'cambios': cambios, 'conteo': conteo, 'conflictos': conflictos, 'sin_calce': sin_calce,
            'celdas_origen': len(celdas)}


# ====================================================================== control de salida: errores nuevos
HOJAS_CONTROL = ('DASHBOARD', 'PRICING', 'Dimensionamiento', 'BC RATES', 'PARAMETERS', 'CONFIGURATION')


def _es_error(v):
    return isinstance(v, str) and v in ERRORES


def errores_mdc(ws, code):
    """Celdas con error (#…) en las hojas clave: archivo de entrada vs. salida recalculada. Lo que ya venía con error
    en la entrada no es un problema de la salida: solo cuentan las celdas que el paquete dejó con error.
    -> {'entrada', 'salida', 'nuevos', 'hojas': {hoja: nuevos}}, o None si ese MdC no tiene recálculo vigente
    (sin cambios o sin recalcular: no hay salida distinta que revisar)."""
    m = ws.by_code(code)
    hojas = HOJAS_CONTROL + ((GA.MDC[code][1],) if code in GA.MDC else ())
    n0 = n1 = 0
    nuevos = {}
    for s in hojas:
        vals, _ = ws._values_override(code, s)
        if vals is None:
            if ws.recalc_vigente(code) is None:
                return None
            continue                                       # esa hoja no existe en este MdC
        e0 = {a for a, cv in (ws._sheet(m, s) or {}).items() if _es_error(cv[1])}
        e1 = {a for a, v in vals.items() if _es_error(v)}
        n0, n1 = n0 + len(e0), n1 + len(e1)
        if e1 - e0:
            nuevos[s] = len(e1 - e0)
    return {'entrada': n0, 'salida': n1, 'nuevos': sum(nuevos.values()), 'hojas': nuevos}


# ====================================================================== Anexo: foto de los bloques
def foto_anexo(path):
    """{código: {fila: {col: valor}}} de H:P (y D) de cada bloque, leído del archivo; en '_errores', las celdas con
    error (#…) de todo el libro («Hoja!A1»), para separar lo que ya venía de lo que deja el paquete."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {'_errores': set()}
    try:
        for hoja in wb.worksheets:
            for fila in hoja.iter_rows():
                for c in fila:
                    if _es_error(c.value):
                        out['_errores'].add(f'{hoja.title}!{c.coordinate}')
        for code, (_p, hoja, r0, r1) in GA.MDC.items():
            if hoja not in wb.sheetnames:
                continue
            filas = {}
            for r, fila in enumerate(wb[hoja].iter_rows(min_row=r0, max_row=r1, min_col=4, max_col=16, values_only=True), r0):
                d = dict(zip('DEFGHIJKLMNOP', fila))
                filas[r] = {k: d.get(k) for k in 'D' + COLS}
            out[code] = filas
    finally:
        wb.close()
    return out


def comparar_bloques(antes, despues, codes=None):
    res = []
    for code, (_p, hoja, r0, r1) in GA.MDC.items():
        if codes is not None and code not in codes:
            continue
        a, b = antes.get(code) or {}, despues.get(code) or {}
        vars_, cambiadas, negativos, fuera, sa, sb = [], 0, [], [], 0.0, 0.0
        neg0, fuera0 = set(), set()                       # los que ya venían así en el archivo de entrada
        for r in range(r0, r1 + 1):
            fa, fb = a.get(r) or {}, b.get(r) or {}
            if not fb.get('D'):
                continue
            ha, hb = fa.get('H'), fb.get('H')
            if _num(ha):
                sa += ha
            if _num(hb):
                sb += hb
            if any(not (_num(fa.get(c)) and _num(fb.get(c)) and abs(fa[c] - fb[c]) <= 1e-9 * max(1, abs(fa[c])))
                   and fa.get(c) != fb.get(c) for c in COLS):
                cambiadas += 1
            if _num(ha) and _num(hb) and ha:
                vars_.append(hb / ha - 1)
            if any(_num(fb.get(c)) and fb[c] < 0 for c in 'IKMO'):
                negativos.append(fb['D'])
            if any(_num(fb.get(c)) and not 0 <= fb[c] <= 1 for c in 'IKM'):
                fuera.append(fb['D'])
            if any(_num(fa.get(c)) and fa[c] < 0 for c in 'IKMO'):
                neg0.add(fa.get('D'))
            if any(_num(fa.get(c)) and not 0 <= fa[c] <= 1 for c in 'IKM'):
                fuera0.add(fa.get('D'))
        cambio = [v for v in vars_ if abs(v) > 1e-12]
        res.append({'code': code, 'alias': _alias(code), 'hoja': hoja, 'filas': f'{r0}-{r1}', 'lineas': cambiadas,
                    'fee_antes': sa, 'fee_despues': sb, 'var_total': (sb / sa - 1) if sa else None,
                    'var_min': min(cambio) if cambio else 0.0, 'var_max': max(cambio) if cambio else 0.0,
                    'negativos': negativos, 'fuera_rango': fuera,
                    'negativos_nuevos': [x for x in negativos if x not in neg0],
                    'fuera_nuevos': [x for x in fuera if x not in fuera0]})
    return res


# ====================================================================== el componente
class Paquetes:
    def __init__(self):
        self.lock = threading.Lock()
        self.job = self._job_vacio()
        self.esc = Escenarios()

    @staticmethod
    def _job_vacio():
        return {'running': False, 'fase': '', 'msg': '', 'error': None, 'resultado': None, 'pasos': [], 'id': None,
                'cancelar': False, 't0': None}

    def ocupado(self):
        return bool(self.job['running'])

    # ------------------------------------------------------------------ catálogo (lo que necesita la vista)
    def catalogo(self, ws):
        codes = _codigos(ws)
        motor = ws.recalculador()
        mdcs = []
        for c in codes:
            ms = margenes_vigentes(ws, c)
            mdcs.append({'code': c, 'alias': _alias(c), 'alcance': _alcance(c), 'margenes': ms,
                         'margen': resumen_margen(ms), 'precio': precio_vigente(ws, c),
                         'exacto': base_ls(ws, c)['exacto'], 'en_anexo': c in GA.MDC,
                         'horas_tasa': _f(_lector_base(ws, c, 'CALCULA_TASA3')('AE15')),
                         'horas_mdc': _f(_lector_base(ws, c, 'COUNTRY DATA')('C12'))})
        return {'mdcs': mdcs, 'palancas': self.esc.palancas(ws), 'ls_nombres': LS_NOMBRES,
                'recetas': self.recetas(ws), 'historial': self.historial(ws),
                'recalculador': motor, 'anexo': self._anexo(ws) is not None,
                'pendientes': ws.codigos_pendientes(), 'tiempos': self._tiempos(ws, codes, motor),
                'propagar': {c: n for c, n in self._ediciones_maestro(ws).items()}, 'estado': self.estado(ws)}

    @staticmethod
    def _ediciones_maestro(ws):
        if 'IND' not in ws.codes:
            return {}
        ed = ws.ediciones('IND')
        return {'IND': sum(len(v) for s, v in ed.items() if not (HOJAS_NO_PROPAGAR.match(s) or s in HOJAS_TRABAJO))}

    @staticmethod
    def _anexo(ws):
        try:
            return AnexoVivo(ws).ruta()
        except ValueError:
            return None

    @staticmethod
    def _tiempos(ws, codes, motor):
        t = ws._tiempos()
        return {c: t.get(f'{motor}:{c}', 240 if motor == 'Excel' else 150) for c in codes}

    def _eta(self, ws, codes, motor):
        """Segundos estimados para recalcular esos MdC con el motor de la app (en paralelo)."""
        if not codes:
            return 0
        t = self._tiempos(ws, codes, motor)
        wk = ws._workers(len(codes), 'LibreOffice' if motor == 'LibreOffice' else 'Excel')
        return round(max(max(t[c] for c in codes), sum(t[c] for c in codes) / wk)) + 10

    # ------------------------------------------------------------------ receta → cambios
    def normalizar(self, ws, receta):
        r = dict(receta or {})
        todos = _codigos(ws)
        sel = lambda xs: [c for c in (xs if xs is not None else todos) if c in ws.codes]
        r['nombre'] = (str(r.get('nombre') or '').strip() or 'Sin nombre')[:80]
        p = dict(r.get('propagar') or {})
        r['propagar'] = {'activo': bool(p.get('activo')), 'origen': 'IND',
                         'destinos': [c for c in sel(p.get('destinos')) if c != 'IND']}
        cat = {x['id']: x for x in self.esc.catalogo(ws)}
        pals = []
        for x in r.get('palancas') or []:
            if not isinstance(x, dict) or x.get('id') not in cat:
                continue
            cfg = {k: x[k] for k in ('pct', 'ls', 'valores', 'valor') if k in x}
            if not self.esc.describir(ws, {'palancas': {x['id']: cfg}}):
                continue                                       # vacía
            pals.append({'id': x['id'], **cfg, 'codes': sel(x.get('codes'))})
        r['palancas'] = pals
        m = dict(r.get('margen') or {})
        modo = m.get('modo') if m.get('modo') in ('mantener', 'fijar', 'objetivo') else 'mantener'
        mg = {'modo': modo, 'codes': sel(m.get('codes'))}
        if modo == 'fijar':
            if not _num(m.get('valor')):
                raise ValueError('Margen fijo: escriba el margen (p. ej. 23 %).')
            mg['valor'] = float(m['valor'])
            mg['por_ls'] = {int(k): float(v) for k, v in (m.get('por_ls') or {}).items() if _num(v)}
            for v in [mg['valor'], *mg['por_ls'].values()]:
                if not MARGEN_MIN <= v <= MARGEN_MAX:
                    raise ValueError(f'Margen fuera de rango ({MARGEN_MIN:.0%} a {MARGEN_MAX:.0%}).')
        elif modo == 'objetivo':
            tipo = m.get('tipo') if m.get('tipo') in ('variacion', 'precio') else 'variacion'
            mg['tipo'] = tipo
            if tipo == 'variacion':
                mg['variacion'] = float(m.get('variacion') or 0)
                if not -0.5 <= mg['variacion'] <= 0.5:
                    raise ValueError('Precio objetivo: la variación debe estar entre −50 % y +50 %.')
            else:
                precios = {c: float(v) for c, v in (m.get('precios') or {}).items() if c in ws.codes and _num(v) and v > 0}
                mg['codes'] = [c for c in mg['codes'] if c in precios]
                if not mg['codes']:
                    raise ValueError('Precio objetivo: escriba el precio de al menos un MdC.')
                mg['precios'] = precios
            mg['redondear'] = bool(m.get('redondear'))
        r['margen'] = mg
        r['anexo'] = r.get('anexo', True) is not False
        r['confirmar'] = r.get('confirmar', True) is not False
        return r

    def _cambios_palanca(self, ws, p):
        cfg = {k: p[k] for k in ('pct', 'ls', 'valores', 'valor') if k in p}
        out = []
        for c in p['codes']:
            out += self.esc.cambios(ws, c, {'palancas': {p['id']: cfg}})
        return out

    def _desc_palanca(self, ws, p):
        cfg = {k: p[k] for k in ('pct', 'ls', 'valores', 'valor') if k in p}
        return self.esc.describir(ws, {'palancas': {p['id']: cfg}})

    @staticmethod
    def _margenes_fijos(mg):
        return [mg['por_ls'].get(i, mg['valor']) for i in range(1, 11)]

    @staticmethod
    def _formulas_pisadas(ws, cambios):
        """Cuántas celdas con fórmula quedarían como valor fijo (dejan de seguir a su origen)."""
        n = 0
        for ch in cambios:
            antes = ws.contenido_actual(ch['code'], ch['sheet'], ch['addr'])
            if is_formula(antes) and not is_formula(ch['content']):
                n += 1
        return n

    # ------------------------------------------------------------------ vista previa (no toca nada)
    def previsualizar(self, ws, receta):
        r = self.normalizar(ws, receta)
        avisos, bloqueos = [], []
        out = {'receta': r, 'pasos': []}
        tocados, costos = set(), set()        # costos: MdC con cambios que no son solo margen (piden recálculo)
        # 1. propagar
        if r['propagar']['activo']:
            pr = propagacion(ws, 'IND', r['propagar']['destinos'])
            n = sum(len(v) for v in pr['cambios'].values())
            tocados |= {d for d, v in pr['cambios'].items() if v}
            costos |= {d for d, v in pr['cambios'].items() if v}
            out['propagacion'] = {'conteo': pr['conteo'], 'conflictos': pr['conflictos'][:300],
                                  'n_conflictos': len(pr['conflictos']), 'celdas_origen': pr['celdas_origen'],
                                  'sin_calce': pr['sin_calce'][:300], 'n_sin_calce': len(pr['sin_calce'])}
            out['pasos'].append({'id': 'propagar', 'celdas': n,
                                 'detalle': f'{n} celdas a {_als(d for d, v in pr["cambios"].items() if v) or "ningún MdC"}'
                                            + (f' · {len(pr["conflictos"])} conflictos (no se tocan)' if pr['conflictos'] else '')})
            if not pr['celdas_origen']:
                avisos.append('El Indep no tiene ediciones en el registro: no hay nada que propagar.')
        # 2. palancas
        pals = []
        for p in r['palancas']:
            try:
                ch = self._cambios_palanca(ws, p)
            except ValueError as e:                      # p. ej. FTE en un Integral sin correspondencia demostrada
                bloqueos.append(str(e))
                ch = []
            por = {}
            for x in ch:
                por[x['code']] = por.get(x['code'], 0) + 1
            tocados |= set(por)
            costos |= set(por)
            pis = self._formulas_pisadas(ws, ch)
            pals.append({'id': p['id'], 'descripcion': self._desc_palanca(ws, p), 'codes': p['codes'], 'por_mdc': por,
                         'celdas': len(ch), 'formulas_pisadas': pis})
            if not ch:
                avisos.append(f'{self._desc_palanca(ws, p)}: no cambia nada en los MdC elegidos.')
            if pis:
                avisos.append(f'{self._desc_palanca(ws, p)}: {pis} celdas con fórmula quedarán como valor fijo.')
            if p['id'] in ('horas_tasa', 'horas_mdc'):
                cat = next((x for x in self.esc.palancas(ws) if x['id'] == p['id']), None)
                if cat:
                    fuera = [c for c in cat['mdcs'] if c not in p['codes']]
                    vals = {round(cat['valores'][c][0], 4) for c in fuera if _num((cat['valores'].get(c) or [None])[0])}
                    if fuera and vals and vals != {round(float(p['valor']), 4)}:
                        avisos.append(f'{cat["label"]}: {_als(fuera)} quedarían con otro supuesto de horas.')
            if p['id'] == 'fte' and 'T123' in p['codes']:
                est = ESTR.del_proyecto(ws)
                if est is not None and not est.alineada():
                    avisos.append('FTE en el Integral: ' + est.texto() + ' La palanca sigue esa estructura.')
        out['palancas'] = pals
        if pals:
            out['pasos'].append({'id': 'palancas', 'celdas': sum(p['celdas'] for p in pals),
                                 'detalle': ' · '.join(f'{p["descripcion"]} ({p["celdas"]} celdas)' for p in pals)})
        # 3. margen
        mg = r['margen']
        filas = []
        motor = ws.recalculador()
        for c in mg['codes'] if mg['modo'] != 'mantener' else []:
            ms0, p0 = margenes_vigentes(ws, c), precio_vigente(ws, c)
            fila = {'code': c, 'alias': _alias(c), 'margen_antes': resumen_margen(ms0), 'precio_antes': p0,
                    'margen_despues': None, 'precio_despues': None, 'objetivo': None, 'estimado': False, 'error': None}
            m = base_ls(ws, c)
            try:
                if not m['exacto']:
                    raise ValueError('su DASHBOARD!C19 no está en modo MARGEN: el precio no sigue la fórmula exacta')
                if mg['modo'] == 'fijar':
                    nuevos = self._margenes_fijos(mg)
                else:
                    obj = mg['precios'][c] if mg['tipo'] == 'precio' else (p0 or 0) * (1 + mg['variacion'])
                    fila['objetivo'] = obj
                    nuevos, _ = resolver_margen(m['ls'], _alcance(c), obj)
                    if mg.get('redondear'):
                        nuevos = [round(x, 4) if x is not None else None for x in nuevos]
                fila['margen_despues'] = resumen_margen(nuevos)
                fila['precio_despues'] = precio_con_margenes(m['ls'], _alcance(c), nuevos)
                fila['estimado'] = c in costos               # su coste cambia: se rehace tras recalcular
            except ValueError as e:
                fila['error'] = str(e)
                (bloqueos if mg['modo'] == 'objetivo' else avisos).append(f'{_alias(c)}: {e}')
            pis = [a for s, cs in ws.ediciones(c).items() if s == GA.MDC.get(c, (0, ''))[1]
                   for a in cs if a[0] in COLS and not is_formula(cs[a])]
            if pis:
                avisos.append(f'{_alias(c)}: {len(pis)} precios fijados a mano en su hoja de servicio ({", ".join(sorted(pis)[:4])}'
                              f'{"…" if len(pis) > 4 else ""}) no siguen el margen.')
            filas.append(fila)
            tocados.add(c)
        out['margen'] = filas
        if mg['modo'] == 'fijar':
            out['pasos'].append({'id': 'margen_fijo', 'celdas': 11 * len(mg['codes']),
                                 'detalle': f'{mg["valor"]:.2%}'.replace('.', ',') + (f' (+{len(mg["por_ls"])} LS con margen propio)' if mg['por_ls'] else '')
                                            + f' en {_als(mg["codes"])}'})
        # 4. recálculo
        pend_antes = set(ws.codigos_pendientes())
        # lo pendiente de antes se recalcula junto; el margen fijo entra en ese mismo recálculo
        reales = [c for c in _codigos(ws) if c in pend_antes or c in costos
                  or (costos and mg['modo'] == 'fijar' and c in mg['codes'])]
        out['recalcular'] = reales
        if reales:
            if not motor:
                bloqueos.append('Hace falta Excel o LibreOffice para recalcular las palancas en este equipo.')
            out['pasos'].append({'id': 'recalculo', 'celdas': 0, 'eta': self._eta(ws, reales, motor),
                                 'detalle': f'{_als(reales)} con {motor or "—"}'})
        if mg['modo'] == 'objetivo':
            out['pasos'].append({'id': 'margen_objetivo', 'celdas': 11 * len(mg['codes']),
                                 'detalle': ('precio de antes ' + (f'{mg["variacion"]:+.1%}'.replace('.', ',') if mg['variacion'] else 'sin cambio')
                                             if mg['tipo'] == 'variacion' else 'precio fijo por MdC') + f' en {_als(mg["codes"])}'})
        # 5. Anexo
        anexo = self._anexo(ws)
        bloques = [c for c in _codigos(ws) if c in tocados and c in GA.MDC]
        if r['anexo'] and anexo and bloques:
            out['pasos'].append({'id': 'anexo', 'celdas': 0, 'detalle': 'bloques de ' + _als(bloques)})
        elif r['anexo']:
            avisos.append('El proyecto no tiene Anexo 7: se omite ese paso.')
        # 6. confirmar
        if r['confirmar'] and tocados:
            out['pasos'].append({'id': 'confirmar', 'celdas': 0, 'eta': self._eta(ws, [c for c in _codigos(ws) if c in tocados], motor),
                                 'detalle': f'{_als(c for c in _codigos(ws) if c in tocados)} con {motor or "—"}'})
            if not motor:
                avisos.append('Sin Excel ni LibreOffice no se puede confirmar con un recálculo final.')
        if not tocados:
            bloqueos.append('La receta no cambia nada: agregue palancas, un margen o la propagación.')
        out['tocados'] = [c for c in _codigos(ws) if c in tocados]
        out['eta'] = sum(p.get('eta', 5) for p in out['pasos'])
        out['avisos'], out['bloqueos'] = avisos, bloqueos
        if self.ocupado():
            bloqueos.append('Ya hay un paquete en curso.')
        trabajo = self._trabajo_en_curso(ws)
        if trabajo:
            bloqueos.append(trabajo)
        return out

    @staticmethod
    def _trabajo_en_curso(ws):
        if not ws.ready:
            return 'La app aún está leyendo los MdC.'
        if ws.index_job.running:
            return 'Hay un indexado en curso.'
        if ws.recalc_job.running:
            return 'Hay un recálculo en curso: espere a que termine (barra de arriba).'
        return None

    # ------------------------------------------------------------------ ejecutar (en segundo plano)
    def estado(self, ws=None):
        j = {k: v for k, v in self.job.items() if k != 'cancelar'}
        if j['running'] and ws is not None and ws.recalc_job.running and j['fase'] in ('recalculo', 'confirmar'):
            rc = ws.recalc_job.as_dict()
            j['recalculo'] = {'pct': rc['pct'], 'eta': rc['eta'], 'items': rc['items'], 'motor': rc['motor']}
        if j['t0'] and j['running']:
            j['transcurrido'] = round(time.time() - j['t0'])
        return j

    def ejecutar(self, ws, receta, al_empezar=None, al_terminar=None):
        prev = self.previsualizar(ws, receta)
        if prev['bloqueos']:
            raise ValueError(' '.join(prev['bloqueos']))
        r = prev['receta']
        with self.lock:
            if self.job['running']:
                raise RuntimeError('Ya hay un paquete en curso.')
            rid = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
            self.job = {**self._job_vacio(), 'running': True, 'fase': 'preparando', 'msg': 'Preparando…', 'id': rid,
                        't0': time.time(), 'nombre': r['nombre'],
                        'pasos': [{'id': i, 'titulo': t, 'estado': 'espera', 'detalle': '', 'seg': None}
                                  for i, t in PASOS if any(p['id'] == i for p in prev['pasos'])]}
        if al_empezar:
            al_empezar(ws)
        threading.Thread(target=metricas.tarea('Cambios automáticos: ejecutar', self._correr), args=(ws, r, rid, al_terminar), daemon=True).start()
        return self.estado(ws)

    def cancelar(self, ws):
        if not self.job['running']:
            return False
        self.job['cancelar'] = True
        if ws.recalc_job.running:
            ws.cancelar_recalc()
        return True

    def _paso(self, pid, estado, detalle=None):
        for p in self.job['pasos']:
            if p['id'] == pid:
                if estado == 'corriendo':
                    p['_t'] = time.time()
                    self.job['fase'], self.job['msg'] = pid, p['titulo'] + '…'
                elif p.get('_t'):
                    p['seg'] = round(time.time() - p.pop('_t'))
                p['estado'] = estado
                if detalle is not None:
                    p['detalle'] = detalle
                return p
        return None

    def _corte(self):
        if self.job['cancelar']:
            raise InterruptedError('Cancelado por el usuario: lo hecho hasta aquí queda en el Registro '
                                   '(puede deshacerlo desde el historial del paquete).')

    def _recalcular(self, ws, nota):
        ws.clasificar_inertes()
        pend = ws.codigos_pendientes()
        if not pend:
            return []
        if not ws.puede_recalcular():
            raise RuntimeError('No hay Excel ni LibreOffice para recalcular.')
        ws.recalc_job.error = None
        ws.recalc_parcial(nota)
        if ws.recalc_job.error:
            raise RuntimeError(f'El recálculo falló: {ws.recalc_job.error}')
        if self.job['cancelar']:
            self._corte()
        quedan = ws.codigos_pendientes()
        if quedan:
            raise RuntimeError(f'Quedaron sin recalcular: {_als(quedan)}')
        return pend

    def _correr(self, ws, r, rid, al_terminar):
        j = self.job
        etiqueta = f'Paquete «{r["nombre"]}»'
        codes = _codigos(ws)
        rec = {'id': rid, 'nombre': r['nombre'], 'fecha': now_iso(), 'receta': r, 'entradas': [], 'avisos': [],
               'anexo': None, 'deshecho': None}
        antes = {c: {'margenes': margenes_vigentes(ws, c), 'precio': precio_vigente(ws, c)} for c in codes}
        anexo = self._anexo(ws) if r['anexo'] else None
        foto0 = foto_anexo(anexo) if anexo else None
        tocados, objetivos = set(), {}

        def registrar(cambios, desc):
            if not cambios:
                return None
            e = ws.edit(cambios[0]['sheet'], cambios, label=f'{etiqueta} · {desc}')
            if e:
                rec['entradas'].append(e['id'])
                tocados.update(c['code'] for c in e['cells'])
            return e
        try:
            # 1. propagar desde el Indep
            if r['propagar']['activo'] and self._paso('propagar', 'corriendo'):
                pr = propagacion(ws, 'IND', r['propagar']['destinos'])
                n = 0
                for d, ch in pr['cambios'].items():
                    e = registrar(ch, f'Propagar Indep → {_alias(d)} ({len(ch)} celdas)')
                    n += len(e['cells']) if e else 0
                rec['propagacion'] = {'conteo': pr['conteo'], 'conflictos': pr['conflictos'][:500], 'sin_calce': pr['sin_calce'][:500]}
                self._paso('propagar', 'listo', f'{n} celdas' + (f' · {len(pr["conflictos"])} conflictos sin tocar' if pr['conflictos'] else ''))
            self._corte()
            # 2. palancas
            if r['palancas'] and self._paso('palancas', 'corriendo'):
                partes = []
                for p in r['palancas']:
                    desc = self._desc_palanca(ws, p)
                    e = registrar(self._cambios_palanca(ws, p), f'{desc} en {_als(p["codes"])}')
                    partes.append(f'{desc}: {len(e["cells"]) if e else 0} celdas')
                self._paso('palancas', 'listo', ' · '.join(partes))
            self._corte()
            # 3. margen fijo (entra en el mismo recálculo)
            mg = r['margen']
            if mg['modo'] == 'fijar' and self._paso('margen_fijo', 'corriendo'):
                ch = [x for c in mg['codes'] for x in cambios_margen(c, self._margenes_fijos(mg))]
                registrar(ch, f'Margen {mg["valor"]:.2%}'.replace('.', ',') + f' en {_als(mg["codes"])}')
                self._paso('margen_fijo', 'listo', f'{_als(mg["codes"])}')
            self._corte()
            # 4. recálculo de lo que cambió costos
            if any(p['id'] == 'recalculo' for p in j['pasos']):
                self._paso('recalculo', 'corriendo')
                hechos = self._recalcular(ws, 'Recálculo automático')
                self._paso('recalculo', 'listo', _als(hechos) if hechos else 'nada pendiente')
            self._corte()
            # 5. margen por precio objetivo (exacto sobre el coste ya recalculado)
            if mg['modo'] == 'objetivo' and self._paso('margen_objetivo', 'corriendo'):
                ch, partes = [], []
                for c in mg['codes']:
                    m = base_ls(ws, c)
                    obj = mg['precios'][c] if mg['tipo'] == 'precio' else (antes[c]['precio'] or 0) * (1 + mg['variacion'])
                    try:
                        if not m['exacto']:
                            raise ValueError('su DASHBOARD!C19 no está en modo MARGEN')
                        nuevos, _p = resolver_margen(m['ls'], _alcance(c), obj)
                        if mg.get('redondear'):
                            nuevos = [round(x, 4) if x is not None else None for x in nuevos]
                    except ValueError as e:
                        rec['avisos'].append(f'{_alias(c)}: {e}')
                        partes.append(f'{_alias(c)}: ✗')
                        continue
                    objetivos[c] = obj
                    ch += cambios_margen(c, nuevos)
                    rm = resumen_margen(nuevos)
                    partes.append(f'{_alias(c)} {rm["min"]:.2%}'.replace('.', ',') if rm['unico']
                                  else f'{_alias(c)} {rm["min"]:.2%}–{rm["max"]:.2%}'.replace('.', ','))
                txt = (f'precio de antes {mg["variacion"]:+.1%}'.replace('.', ',') if mg['tipo'] == 'variacion' and mg['variacion']
                       else 'mantener el precio de antes' if mg['tipo'] == 'variacion' else 'precio fijo')
                registrar(ch, f'Margen para {txt}')
                self._paso('margen_objetivo', 'listo' if ch else 'error', ' · '.join(partes))
            self._corte()
            # 6. Anexo 7
            if anexo and any(p['id'] == 'anexo' for p in j['pasos']):
                self._paso('anexo', 'corriendo')
                bl = [c for c in GA.MDC if c in tocados and c in ws.codes]
                if bl:
                    res = AnexoVivo(ws).actualizar(bl)
                    rec['anexo'] = {'archivo': os.path.basename(anexo), 'respaldo': res.get('respaldo'),
                                    'omitidos': res.get('omitidos', [])}
                    self._paso('anexo', 'listo', f'{res.get("celdas", 0)} celdas en ' + (_als(h['code'] for h in res.get('hechos', [])) or 'ningún bloque')
                               + (f' · sin recalcular: {_als(o["code"] for o in res["omitidos"])}' if res.get('omitidos') else ''))
                else:
                    self._paso('anexo', 'omitido', 'ningún bloque cambió')
            self._corte()
            # 7. confirmar con recálculo final
            if r['confirmar'] and any(p['id'] == 'confirmar' for p in j['pasos']):
                self._paso('confirmar', 'corriendo')
                if not ws.puede_recalcular():
                    self._paso('confirmar', 'omitido', 'sin Excel ni LibreOffice')
                else:
                    hechos = self._recalcular(ws, 'Recálculo automático')
                    det = _als(hechos) if hechos else 'ya estaba al día'
                    if anexo and hechos:
                        res = AnexoVivo(ws).actualizar([c for c in hechos if c in GA.MDC])
                        if rec['anexo'] is None:
                            rec['anexo'] = {'archivo': os.path.basename(anexo), 'respaldo': res.get('respaldo'), 'omitidos': []}
                        if res.get('celdas'):
                            det += f' · Anexo: {res["celdas"]} celdas ajustadas al valor real'
                    self._paso('confirmar', 'listo', det)
            rec['confirmado'] = bool(r['confirmar']) and not ws.codigos_pendientes()
        except InterruptedError as e:
            rec['avisos'].append(str(e))
            j['error'] = str(e)
        except Exception as e:  # noqa: BLE001 (se muestra en la vista)
            j['error'] = str(e)
            rec['avisos'].append(f'Error: {e}')
            for p in j['pasos']:
                if p['estado'] == 'corriendo':
                    self._paso(p['id'], 'error', str(e))
        finally:
            for p in j['pasos']:
                if p['estado'] == 'espera':
                    p['estado'] = 'omitido'
            try:
                rec.update(self._reporte(ws, antes, objetivos, foto0, anexo, tocados))
            except Exception as e:  # noqa: BLE001 (el reporte es informativo)
                rec['avisos'].append(f'No se pudo armar el reporte: {e}')
            if anexo and os.path.exists(anexo) and rec.get('anexo'):
                rec['anexo']['md5'] = md5(anexo)          # para saber al deshacer si alguien lo tocó después
            rec['pasos'] = [{k: v for k, v in p.items() if not k.startswith('_')} for p in j['pasos']]
            rec['seg'] = round(time.time() - j['t0'])
            rec['error'] = j['error']
            rec['tocados'] = [c for c in codes if c in tocados]
            # la salida es el juego completo: cada MdC (tocado o no, igual a su entrada si no cambió) y el Anexo
            rec['descargar'] = [f'mdc:{c}' for c in _codigos(ws)] + (['anexo'] if anexo and os.path.exists(anexo) else [])
            hist = ws._load_json(HIST_JSON, []) or []
            hist.append(rec)
            ws._save_json(HIST_JSON, hist[-30:])
            j['resultado'] = rec
            j['fase'], j['msg'] = ('error' if j['error'] else 'listo'), ('Terminó con avisos' if j['error'] else 'Listo')
            j['running'] = False
            if al_terminar:
                try:
                    al_terminar(ws)
                except Exception:  # noqa: BLE001
                    pass

    def _reporte(self, ws, antes, objetivos, foto0, anexo, tocados):
        mdcs = []
        for c in _codigos(ws):
            a = antes.get(c) or {}
            ms1, p1 = margenes_vigentes(ws, c), precio_vigente(ws, c)
            p0 = a.get('precio')
            obj = objetivos.get(c)
            mdcs.append({'code': c, 'alias': _alias(c), 'tocado': c in tocados, 'alcance': _alcance(c),
                         'margen_antes': resumen_margen(a.get('margenes') or []), 'margen_despues': resumen_margen(ms1),
                         'margenes_antes': a.get('margenes'), 'margenes_despues': ms1,
                         'precio_antes': p0, 'precio_despues': p1,
                         'var': (p1 / p0 - 1) if _num(p0) and _num(p1) and p0 else None,
                         'objetivo': obj, 'dif_objetivo': (p1 - obj) if _num(obj) and _num(p1) else None,
                         'real': c not in ws.codigos_pendientes()})
            try:
                mdcs[-1]['errores'] = errores_mdc(ws, c)
            except Exception as e:  # noqa: BLE001 (el control es informativo)
                mdcs[-1]['errores'] = None
                print('control de errores', c, e)
        out = {'mdcs': mdcs}
        if anexo and foto0 is not None and os.path.exists(anexo):
            foto1 = foto_anexo(anexo)
            out['bloques'] = comparar_bloques(foto0, foto1, [c for c in GA.MDC if c in ws.codes])
            e0, e1 = foto0.get('_errores') or set(), foto1['_errores']
            out['anexo_errores'] = {'entrada': len(e0), 'salida': len(e1), 'nuevos': len(e1 - e0),
                                    'celdas': sorted(e1 - e0)[:50]}
        return out

    # ------------------------------------------------------------------ deshacer un paquete completo
    def deshacer(self, ws, rid):
        if self.ocupado():
            raise RuntimeError('Hay un paquete en curso.')
        hist = ws._load_json(HIST_JSON, []) or []
        rec = next((h for h in hist if h.get('id') == rid), None)
        if rec is None:
            raise ValueError('No se encontró ese paquete en el historial.')
        if rec.get('deshecho'):
            raise ValueError('Ese paquete ya se deshizo.')
        vivas = {e['id'] for e in ws.journal}
        revertidas = 0
        for eid in reversed(rec.get('entradas') or []):
            if eid in vivas:
                ws.revert(eid)
                revertidas += 1
        anexo_txt = 'el Anexo no se había tocado'
        ax = rec.get('anexo') or {}
        if ax.get('respaldo'):
            path = self._anexo(ws)
            resp = os.path.join(ws.orig_dir, AR.RETIRADOS, ax['respaldo'], ax.get('archivo') or '')
            if not path or os.path.basename(path) != ax.get('archivo'):
                anexo_txt = 'el Anexo del proyecto cambió de archivo: no se tocó'
            elif not os.path.exists(resp):
                anexo_txt = 'ya no está la copia del Anexo de antes del paquete'
            elif ax.get('md5') and md5(path) != ax['md5']:
                anexo_txt = ('el Anexo se modificó después del paquete: no se restauró (use «Actualizar» en la vista '
                             'Anexo 7 cuando terminen los recálculos)')
            else:
                lote = datetime.datetime.now().strftime('%Y%m%d_%H%M%S') + '_deshacer'
                d = os.path.join(ws.orig_dir, AR.RETIRADOS, lote)
                os.makedirs(d, exist_ok=True)
                shutil.copy2(path, os.path.join(d, os.path.basename(path)))     # por si se quiere volver
                tmp = path + '.restaurando'
                shutil.copy2(resp, tmp)
                os.replace(tmp, path)
                h2 = ws._load_json('anexo_historial.json', []) or []
                h2.append({'fecha': lote, 'bloques': [], 'celdas': 0, 'motivo': f'deshacer paquete {rec["nombre"]}',
                           'respaldo': f'_retirados/{lote}/{os.path.basename(path)}'})
                ws._save_json('anexo_historial.json', h2[-50:])
                anexo_txt = 'el Anexo volvió a como estaba antes del paquete'
        rec['deshecho'] = now_iso()
        ws._save_json(HIST_JSON, hist)
        return {'ok': True, 'revertidas': revertidas, 'anexo': anexo_txt}

    # ------------------------------------------------------------------ recetas guardadas e historial
    @staticmethod
    def recetas(ws):
        return ws._load_json(RECETAS_JSON, []) or []

    def guardar_receta(self, ws, receta, rid=None):
        r = self.normalizar(ws, receta)
        lst = self.recetas(ws)
        rid = rid or uuid.uuid4().hex[:8]
        lst = [x for x in lst if x.get('id') != rid]
        lst.append({'id': rid, 'nombre': r['nombre'], 'receta': receta, 'actualizada': now_iso()})
        ws._save_json(RECETAS_JSON, lst)
        return {'id': rid, 'recetas': lst}

    def borrar_receta(self, ws, rid):
        lst = [x for x in self.recetas(ws) if x.get('id') != rid]
        ws._save_json(RECETAS_JSON, lst)
        return {'recetas': lst}

    @staticmethod
    def historial(ws, n=15):
        hist = ws._load_json(HIST_JSON, []) or []
        return [{k: h.get(k) for k in ('id', 'nombre', 'fecha', 'seg', 'error', 'deshecho', 'tocados', 'confirmado')}
                | {'entradas': len(h.get('entradas') or [])} for h in reversed(hist[-n:])]

    @staticmethod
    def registro(ws, rid):
        hist = ws._load_json(HIST_JSON, []) or []
        rec = next((h for h in hist if h.get('id') == rid), None)
        if rec is None:
            raise ValueError('No se encontró ese paquete en el historial.')
        return rec

    # ------------------------------------------------------------------ reporte en Excel
    def reporte_xlsx(self, ws, rid, destino):
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        rec = self.registro(ws, rid)
        wb = openpyxl.Workbook()
        h = wb.active
        h.title = 'Resumen'
        neg = Font(bold=True)
        cab = PatternFill('solid', fgColor='DDEBF7')
        h.append([f'Paquete de cambios «{rec["nombre"]}»'])
        h['A1'].font = Font(bold=True, size=14)
        h.append(['Fecha', rec.get('fecha')])
        h.append(['Duración (s)', rec.get('seg')])
        h.append(['Valores', 'recalculados (reales)' if rec.get('confirmado') else 'margen exacto; resto según último recálculo'])
        if rec.get('deshecho'):
            h.append(['Deshecho el', rec['deshecho']])
        h.append([])
        h.append(['Paso', 'Estado', 'Detalle', 'Segundos'])
        for c in h[h.max_row]:
            c.font, c.fill = neg, cab
        for p in rec.get('pasos') or []:
            h.append([p.get('titulo'), p.get('estado'), p.get('detalle'), p.get('seg')])
        if rec.get('avisos'):
            h.append([])
            h.append(['Avisos'])
            h[f'A{h.max_row}'].font = neg
            for a in rec['avisos']:
                h.append([a])
        h.column_dimensions['A'].width = 34
        h.column_dimensions['B'].width = 14
        h.column_dimensions['C'].width = 90
        for row in h.iter_rows(min_col=3, max_col=3):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical='top')

        m = wb.create_sheet('Precios por MdC')
        m.append(['MdC', 'LS que cotiza', 'Margen antes', 'Margen después', 'Precio 5 años antes', 'Precio 5 años después',
                  'Variación', 'Objetivo', 'Diferencia con el objetivo', 'Valor', 'Celdas con error nuevas',
                  'Ya venían con error (entrada)'])
        for c in m[1]:
            c.font, c.fill = neg, cab
        for x in rec.get('mdcs') or []:
            fm = lambda r: None if not r else (r['min'] if r['unico'] else f'{r["min"]:.2%} – {r["max"]:.2%}')
            m.append([x['alias'], ', '.join(map(str, x['alcance'])), fm(x['margen_antes']), fm(x['margen_despues']),
                      x['precio_antes'], x['precio_despues'], x['var'], x['objetivo'], x['dif_objetivo'],
                      'real' if x.get('real') else 'margen exacto, por confirmar',
                      (x.get('errores') or {}).get('nuevos', '—'), (x.get('errores') or {}).get('entrada', '—')])
        for r in range(2, m.max_row + 1):
            for col in 'CD':
                if isinstance(m[f'{col}{r}'].value, float):
                    m[f'{col}{r}'].number_format = '0.00%'
            for col in 'EFHI':
                m[f'{col}{r}'].number_format = '#,##0.00'
            m[f'G{r}'].number_format = '+0.00%;-0.00%;0.00%'
        for col, w in zip('ABCDEFGHIJKL', (12, 16, 16, 16, 20, 20, 12, 20, 22, 26, 18, 22)):
            m.column_dimensions[col].width = w

        if rec.get('bloques'):
            b = wb.create_sheet('Anexo por bloque')
            b.append(['Bloque', 'Hoja', 'Filas', 'Líneas que cambiaron', 'Σ Fee A1 antes', 'Σ Fee A1 después',
                      'Variación Σ Fee A1', 'Variación mínima', 'Variación máxima', 'Deflactores negativos nuevos',
                      'Deflactores fuera de 0..1 nuevos', 'Ya venían así (entrada)'])
            for c in b[1]:
                c.font, c.fill = neg, cab
            for x in rec['bloques']:
                b.append([x['alias'], x['hoja'], x['filas'], x['lineas'], x['fee_antes'], x['fee_despues'], x['var_total'],
                          x['var_min'], x['var_max'], ', '.join(map(str, x.get('negativos_nuevos', x['negativos']))) or '—',
                          ', '.join(map(str, x.get('fuera_nuevos', x['fuera_rango']))) or '—',
                          len(set(x['negativos']) | set(x['fuera_rango'])) - len(set(x.get('negativos_nuevos', x['negativos'])) | set(x.get('fuera_nuevos', x['fuera_rango'])))])
            for r in range(2, b.max_row + 1):
                for col in 'EF':
                    b[f'{col}{r}'].number_format = '#,##0.00'
                for col in 'GHI':
                    b[f'{col}{r}'].number_format = '+0.00%;-0.00%;0.00%'
            for col, w in zip('ABCDEFGHIJKL', (12, 18, 8, 12, 18, 18, 12, 12, 12, 30, 30, 20)):
                b.column_dimensions[col].width = w

        cel = wb.create_sheet('Celdas cambiadas')
        cel.append(['Paso', 'MdC', 'Hoja', 'Celda', 'Antes', 'Después'])
        for c in cel[1]:
            c.font, c.fill = neg, cab
        por_id = {e['id']: e for e in ws.journal}
        for eid in rec.get('entradas') or []:
            e = por_id.get(eid)
            if not e:
                continue
            paso = (e.get('label') or '').split(' · ', 1)[-1]
            for x in e['cells']:
                cel.append([paso, _alias(x['code']), x['sheet'], x['addr'],
                            '' if x['before'] is None else (x['before'] if _num(x['before']) else str(x['before'])),
                            '' if x['after'] is None else (x['after'] if _num(x['after']) else str(x['after']))])
        for col, w in zip('ABCDEF', (50, 10, 22, 8, 24, 24)):
            cel.column_dimensions[col].width = w
        if (rec.get('propagacion') or {}).get('conflictos'):
            k = wb.create_sheet('Conflictos (no tocados)')
            k.append(['MdC', 'Hoja', 'Celda', 'Valor en el Indep', 'Valor propio del escenario'])
            for c in k[1]:
                c.font, c.fill = neg, cab
            for d, s, a, v, act in rec['propagacion']['conflictos']:
                k.append([_alias(d), s, a, v if _num(v) else str(v), act if _num(act) else str(act)])
        wb.save(destino)
        return destino


# ====================================================================== API (se monta en server.py)
from fastapi import APIRouter, HTTPException, Request  # noqa: E402
from .hilos import en_hilo
from fastapi.responses import FileResponse  # noqa: E402

PAQ = Paquetes()
router = APIRouter(prefix='/api/paquete')


def _srv():
    from . import server                                  # import tardío: server importa este módulo
    return server


async def _body(req):
    return (await req.json()) if (await req.body()) else {}


def _pausar_auto(w):
    """El paquete hace sus propios recálculos: el recálculo automático no debe adelantarse."""
    auto = _srv().AUTO
    if auto.timer:
        auto.timer.cancel()
        auto.cuando = None


def _reanudar_auto(w):
    _srv().AUTO.programar()                              # si quedó algo pendiente (p. ej. sin confirmar), sigue solo


@router.get('')
def paquete_catalogo():
    return PAQ.catalogo(_srv().need_ready())


@router.post('/previsualizar')
@en_hilo
async def paquete_previsualizar(req: Request):
    w = _srv().need_ready()
    try:
        return PAQ.previsualizar(w, await _body(req))
    except ValueError as e:
        raise HTTPException(400, str(e))


@router.post('/ejecutar')
@en_hilo
async def paquete_ejecutar(req: Request):
    S = _srv()
    w = S.need_ready()
    b = await _body(req)
    if S.LIB is not None and S.LIB.job['running']:
        raise HTTPException(409, 'Hay una tarea del Libro en curso; espere a que termine.')
    if S.DESC is not None and S.DESC.job['running']:
        raise HTTPException(409, 'Se está preparando una descarga; espere a que termine.')
    try:
        return PAQ.ejecutar(w, b, al_empezar=_pausar_auto, al_terminar=_reanudar_auto)
    except ValueError as e:
        raise HTTPException(400, str(e))
    except RuntimeError as e:
        raise HTTPException(409, str(e))


@router.get('/estado')
def paquete_estado():
    return PAQ.estado(_srv().ws())


@router.post('/cancelar')
def paquete_cancelar():
    return {'ok': PAQ.cancelar(_srv().ws())}


@router.post('/deshacer')
@en_hilo
async def paquete_deshacer(req: Request):
    S = _srv()
    w = S.need_ready()
    b = await _body(req)
    if w.recalc_job.running:
        raise HTTPException(409, 'Hay un recálculo en curso; espere a que termine.')
    try:
        r = PAQ.deshacer(w, b.get('id'))
    except ValueError as e:
        raise HTTPException(400, str(e))
    except RuntimeError as e:
        raise HTTPException(409, str(e))
    S.AUTO.programar()
    r['pendientes'] = w.codigos_pendientes()            # se recalculan solos para volver a los valores de antes
    return r


@router.post('/receta')
async def paquete_guardar_receta(req: Request):
    b = await _body(req)
    try:
        return PAQ.guardar_receta(_srv().need_ready(), b.get('receta') or {}, b.get('id'))
    except ValueError as e:
        raise HTTPException(400, str(e))


@router.post('/receta/borrar')
async def paquete_borrar_receta(req: Request):
    b = await _body(req)
    return PAQ.borrar_receta(_srv().ws(), b.get('id'))


@router.get('/historial/{rid}')
def paquete_registro(rid: str):
    try:
        return PAQ.registro(_srv().ws(), rid)
    except ValueError as e:
        raise HTTPException(404, str(e))


@router.get('/reporte')
def paquete_reporte(id: str):
    w = _srv().ws()
    if not re.fullmatch(r'\d{8}_\d{6}', id or ''):
        raise HTTPException(400, 'Paquete no válido.')
    d = os.path.join(w.out_dir, '_paquetes')
    os.makedirs(d, exist_ok=True)
    try:
        rec = PAQ.registro(w, id)
        p = PAQ.reporte_xlsx(w, id, os.path.join(d, f'Paquete_{id}.xlsx'))
    except ValueError as e:
        raise HTTPException(404, str(e))
    nombre = re.sub(r'[^\w\- ]+', '', rec.get('nombre') or '').strip().replace(' ', '_')[:40] or 'paquete'
    return FileResponse(p, filename=f'Reporte_{nombre}_{id}.xlsx',
                        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
