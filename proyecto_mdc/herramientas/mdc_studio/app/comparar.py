"""Vista Comparar.

1. Un MdC contra otra versión (p. ej. el Independiente actual contra uno anterior subido «para comparar»,
   o contra uno retirado): diferencias por hoja de contenido (fórmulas y constantes; los vínculos externos se
   comparan por nombre de archivo, no por su número [n]) y de valor guardado (misma fórmula, otro resultado),
   agrupadas en bloques de filas contiguas con el concepto de la fila; y efecto en precios (valores guardados de
   las hojas de servicio del Anexo dentro del MdC y del total del contrato).
2. El Dimensionado de Mesa de Ayuda (.xlsm, calculadora Service Desk) contra las filas de Mesa de Ayuda y Mesa Móvil
   del Dimensionamiento de un MdC: FTE por año, lado a lado.

Las fuentes se identifican como «mdc:<archivo>» (originales), «cmp:<archivo>» (_comparar) y
«ret:<lote>/<archivo>» (_retirados). Nada se escribe en los archivos.
"""
import collections
import os
import re
import warnings

import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI

from . import archivos as AR

warnings.filterwarnings('ignore')
HOJAS_SERVICIO = {'02_Servicios': (8, 42), '03_Bloques': (8, 42), '04_Combinaciones': (8, 77), '05_Integral': (8, 42)}


# ------------------------------------------------------------------ fuentes
def fuentes(ws):
    out = []
    for m in ws.mdcs:
        out.append({'id': 'mdc:' + m['file'], 'grupo': 'En el proyecto', 'tipo': 'mdc', 'code': m['code'], 'file': m['file']})
    lst = AR.listar(ws)
    for a in lst['archivos']:
        if a['tipo'] == 'dimensionado':
            out.append({'id': 'mdc:' + a['file'], 'grupo': 'En el proyecto', 'tipo': 'dimensionado', 'code': None, 'file': a['file']})
    for a in lst.get('comparar', []):
        if a['tipo'] in ('mdc', 'dimensionado'):
            out.append({'id': 'cmp:' + a['file'], 'grupo': 'Para comparar', 'tipo': a['tipo'], 'code': a.get('escenario'), 'file': a['file']})
    for r in lst['retirados']:
        p = os.path.join(ws.orig_dir, AR.RETIRADOS, r['lote'], r['file'])
        if not os.path.isfile(p):
            continue
        cl = AR.clasificar(p)
        if cl['tipo'] in ('mdc', 'dimensionado'):
            out.append({'id': f'ret:{r["lote"]}/{r["file"]}', 'grupo': f'Retirados ({r["lote"]})', 'tipo': cl['tipo'],
                        'code': AR._escenario_de(ws, r['file']) if cl['tipo'] == 'mdc' else None, 'file': r['file']})
    return out


def ruta(ws, fid):
    tipo, _, resto = (fid or '').partition(':')
    base = os.path.abspath(ws.orig_dir)
    if tipo == 'mdc':
        p = os.path.join(ws.orig_dir, AR.nombre_seguro(resto))
    elif tipo == 'cmp':
        p = os.path.join(ws.orig_dir, AR.COMPARAR, AR.nombre_seguro(resto))
    elif tipo == 'ret':
        p = os.path.join(ws.orig_dir, AR.RETIRADOS, resto)
    else:
        raise ValueError('Fuente no válida')
    p = os.path.normpath(os.path.abspath(p))
    if not p.startswith(base + os.sep) or not os.path.isfile(p):
        raise ValueError('Archivo no disponible')
    return p


# ------------------------------------------------------------------ 1. MdC contra otra versión
def _vinculos(path):
    import sys
    herr = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
    if herr not in sys.path:
        sys.path.insert(0, herr)
    import revisar_libro as RL
    return {n: RL.nombre_archivo(d) for n, d in RL.vinculos(path).items()}


def _norm_formula(f):
    """Misma fórmula escrita distinto (Excel vs LibreOffice): sin comillas de hoja, sin prefijos _xlfn./_xlws.,
    sin espacios y con un número entero sin «.0»."""
    f = f.replace("'", '').replace('_xlfn.', '').replace('_xlws.', '').replace(' ', '')
    f = re.sub(r'(?<![\w.])(\d+)\.0(?![\d])', r'\1', f)
    f = f.upper().replace('FALSE()', 'FALSE').replace('TRUE()', 'TRUE')
    return f


def _leer(path, log):
    vmap = _vinculos(path)
    wb = openpyxl.load_workbook(path, read_only=True)
    out = collections.OrderedDict()
    for ws in wb:
        d = {}
        for i, fila in enumerate(ws.iter_rows(values_only=True), 1):
            for j, v in enumerate(fila, 1):
                if v is None:
                    continue
                v = getattr(v, 'text', v)
                if isinstance(v, str) and v.startswith('='):
                    if '[' in v:
                        v = re.sub(r'\[(\d+)\]', lambda m: '[' + vmap.get(int(m.group(1)), '?') + ']', v)
                    v = _norm_formula(v)
                if isinstance(v, float) and v.is_integer():
                    v = int(v)
                d[f'{L(j)}{i}'] = v
        out[ws.title] = d
    wb.close()
    return out


def _valores(path, hojas):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for h, (r0, r1) in hojas.items():
        if h not in wb.sheetnames:
            continue
        out[h] = {i: row for i, row in enumerate(wb[h].iter_rows(min_row=r0, max_row=r1, min_col=1, max_col=16, values_only=True), r0)}
    tot = {}
    for h, c in (('PRICING', 'H27'), ('DASHBOARD', 'D20')):
        if h in wb.sheetnames:
            r, col = int(c[1:]), CI(c[0])
            tot[f'{h}!{c}'] = next(wb[h].iter_rows(min_row=r, max_row=r, min_col=col, max_col=col, values_only=True))[0]
    wb.close()
    return out, tot


def _igual(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return abs(a - b) <= 1e-9 * max(1, abs(a))
    return a == b


def _tema(hoja, celda):
    col = re.sub(r'\d', '', celda)
    fila = int(re.sub(r'\D', '', celda))
    if hoja == 'Dimensionamiento' and 3 <= fila <= 79:
        if col == 'I':
            return 'Sueldos'
        if col in ('F', 'H'):
            return 'Cantidad / FTE'
        if (len(col), col) >= (1, 'S') and (len(col), col) <= (2, 'CC'):
            return 'Curva mensual de FTE'
        return 'Dimensionamiento (otros)'
    if hoja == 'Costos Relacionados':
        return 'Costos relacionados'
    if hoja == 'PARAMETERS':
        return 'Parámetros (IPC, etc.)'
    if hoja in ('DASHBOARD',):
        return 'Margen'
    if re.match(r'^0\d_', hoja):
        return 'Hojas del Anexo dentro del MdC'
    return 'Motor: ' + hoja


def _leer_valores(path):
    """{hoja: {celda: valor guardado}} (lo que muestra Excel; las fórmulas no se evalúan)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for ws in wb:
        d = {}
        for i, fila in enumerate(ws.iter_rows(values_only=True), 1):
            for j, v in enumerate(fila, 1):
                if v is None:
                    continue
                if isinstance(v, float) and v.is_integer():
                    v = int(v)
                elif not isinstance(v, (int, float, str, bool)):
                    v = str(v)
                d[f'{L(j)}{i}'] = v
        out[ws.title] = d
    wb.close()
    return out


def _corto(v):
    return v if v is None or isinstance(v, (int, float)) else str(v)[:160]


def _etiqueta(hoja_contenido, fila):
    """Concepto de la fila: el primer texto (no fórmula) entre las columnas A y H."""
    for col in 'ABCDEFGH':
        v = hoja_contenido.get(f'{col}{fila}')
        if isinstance(v, str) and v.strip() and not v.startswith('='):
            return v.strip()[:80]
    return ''


MAX_FILAS = 15000           # celdas que se mandan a la pantalla (los conteos y los bloques cuentan todas)


def comparar_mdc_aparte(pa, pb):
    """comparar_mdc para correr en otro proceso (procesos.en_proceso): sin bitácora, que no cruza procesos."""
    return comparar_mdc(pa, pb, log=lambda m: None)


def comparar_mdc(pa, pb, log=print):
    log(f'Leyendo A: {os.path.basename(pa)}')
    A = _leer(pa, log)
    VA = _leer_valores(pa)
    log(f'Leyendo B: {os.path.basename(pb)}')
    B = _leer(pb, log)
    VB = _leer_valores(pb)
    log('Comparando contenido y valores…')
    por_hoja, filas, temas, bloques = [], [], collections.Counter(), []
    n_valor = n_formula = 0
    solo = {'A': [h for h in A if h not in B], 'B': [h for h in B if h not in A]}
    for h in [x for x in A if x in B]:
        x, y, vx, vy = A[h], B[h], VA.get(h, {}), VB.get(h, {})
        dif = []
        for c in set(x) | set(y) | set(vx) | set(vy):
            dv = not _igual(vx.get(c), vy.get(c))
            if dv or not _igual(x.get(c), y.get(c)):
                dif.append((c, dv))
        if not dif:
            continue
        pos = {c: (int(re.sub(r'\D', '', c)), CI(re.sub(r'\d', '', c))) for c, _ in dif}
        dif.sort(key=lambda t: pos[t[0]])
        por_hoja.append([h, len(dif)])
        blq = None
        for c, dv in dif:
            fila, col = pos[c]
            if blq is None or fila > blq['f1'] + 1:              # bloque: filas contiguas (admite 1 fila en blanco)
                blq = {'hoja': h, 'f0': fila, 'f1': fila, 'c0': col, 'c1': col, 'n': 0, 'n_valor': 0,
                       'tema': _tema(h, c), 'etiqueta': _etiqueta(x, fila) or _etiqueta(y, fila), 'dmax': None}
                bloques.append(blq)
            blq['f1'] = fila
            blq['c0'], blq['c1'] = min(blq['c0'], col), max(blq['c1'], col)
            blq['n'] += 1
            a, b = vx.get(c), vy.get(c)
            if dv:
                blq['n_valor'] += 1
                n_valor += 1
                if isinstance(a, (int, float)) and isinstance(b, (int, float)) and a and not isinstance(a, bool):
                    d = b / a - 1
                    if blq['dmax'] is None or abs(d) > abs(blq['dmax']):
                        blq['dmax'] = d
            else:
                n_formula += 1
            t = _tema(h, c)
            temas[t] += 1
            if len(filas) < MAX_FILAS:
                filas.append([h, c, t, _corto(x.get(c)), _corto(y.get(c)), _corto(a), _corto(b), len(bloques) - 1,
                              1 if dv else 0, _etiqueta(x, fila) or _etiqueta(y, fila)])
    for i, b in enumerate(bloques):
        b['id'] = i
        b['rango'] = f'{L(b["c0"])}{b["f0"]}:{L(b["c1"])}{b["f1"]}' if (b['f0'], b['c0']) != (b['f1'], b['c1']) else f'{L(b["c0"])}{b["f0"]}'
    log('Comparando precios guardados…')
    va, ta = _valores(pa, HOJAS_SERVICIO)
    vb, tb = _valores(pb, HOJAS_SERVICIO)
    precios = []
    for h in HOJAS_SERVICIO:
        for r, ra in va.get(h, {}).items():
            rb = vb.get(h, {}).get(r)
            if not rb or ra[3] is None:
                continue
            fa, fb = ra[7], rb[7]                        # H = Fee A1
            if isinstance(fa, (int, float)) and isinstance(fb, (int, float)) and not _igual(fa, fb):
                precios.append([h, r, ra[0], ra[3], ra[4], fa, fb, (fb / fa - 1) if fa else None])
    totales = [[k, ta.get(k), tb.get(k)] for k in sorted(set(ta) | set(tb))]
    # filas: [hoja, celda, tema, contenido A, contenido B, valor A, valor B, bloque, ¿cambia el valor?, concepto]
    return {'a': os.path.basename(pa), 'b': os.path.basename(pb), 'n_celdas': sum(n for _, n in por_hoja),
            'n_valor': n_valor, 'n_formula': n_formula, 'version': 2,
            'por_hoja': sorted(por_hoja, key=lambda x: -x[1]), 'temas': temas.most_common(), 'solo_en': solo,
            'filas': filas, 'bloques': bloques, 'precios': precios, 'totales': totales}


# ------------------------------------------------------------------ 2. Dimensionado de Mesa contra el MdC
def leer_dimensionado(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_vba=False)
    if 'Calculo BAU' not in wb.sheetnames:
        raise ValueError('El archivo no tiene la hoja «Calculo BAU»: no parece el Dimensionado de Mesa.')
    roles = []
    for row in wb['Calculo BAU'].iter_rows(min_row=4, max_row=20, max_col=18, values_only=True):
        nombre = row[2]
        if not nombre or nombre == 0 or not isinstance(nombre, str):
            continue
        fte = [row[i] if isinstance(row[i], (int, float)) else 0 for i in (3, 6, 9, 12, 15)]
        costo = [row[i] if isinstance(row[i], (int, float)) else 0 for i in (5, 8, 11, 14, 17)]
        roles.append({'rol': nombre, 'fte': fte, 'costo_mes': costo})
    resumen = {}
    if 'Resumen' in wb.sheetnames:
        for row in wb['Resumen'].iter_rows(min_row=3, max_row=26, min_col=3, max_col=9, values_only=True):
            if isinstance(row[0], str) and any(isinstance(v, (int, float)) for v in row[1:6]):
                resumen[row[0].strip()] = [v if isinstance(v, (int, float)) else None for v in row[1:7]]
    wb.close()
    return {'roles': roles, 'resumen': resumen}


def mesa_mdc(path, code=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb['Dimensionamiento']
    filas = []
    for i, row in enumerate(ws.iter_rows(min_row=3, max_row=24, min_col=1, max_col=81, values_only=True), 3):
        sub, perfil, tipo = row[3], row[4], row[6]
        meses = [v if isinstance(v, (int, float)) else 0 for v in row[21:81]]   # V..CC = mes 1..60
        anios = [sum(meses[k * 12:(k + 1) * 12]) / 12 for k in range(5)]
        filas.append({'fila': i, 'servicio': sub, 'perfil': perfil, 'tipo': tipo, 'fte_inicial': row[5], 'anios': anios})
    wb.close()
    return filas


def comparar_dimensionado(p_dim, p_mdc, code=None):
    dim = leer_dimensionado(p_dim)
    mdc = mesa_mdc(p_mdc, code)
    tot_dim = [sum(r['fte'][k] for r in dim['roles']) for k in range(5)]
    grupos = collections.OrderedDict()
    for f in mdc:
        grupos.setdefault(f['servicio'] or '—', []).append(f)
    tot_grupo = {g: [sum(f['anios'][k] for f in fs) for k in range(5)] for g, fs in grupos.items()}
    l1_dim = next((r['fte'] for r in dim['roles'] if str(r['rol']).strip().lower() == 'l1 agent'), None)
    l1_mdc = [sum(f['anios'][k] for f in mdc if str(f['perfil'] or '').strip().lower() == 'analista nivel 1') for k in range(5)]
    return {'dimensionado': os.path.basename(p_dim), 'mdc': os.path.basename(p_mdc), 'code': code,
            'roles': dim['roles'], 'resumen': dim['resumen'], 'tot_dim': tot_dim,
            'filas_mdc': mdc, 'tot_grupo': tot_grupo,
            'equivalencias': [{'dim': 'L1 Agent', 'mdc': 'Analista nivel 1 (filas 12-14)', 'fte_dim': l1_dim, 'fte_mdc': l1_mdc}],
            'aviso_t123': code == 'T123'}
