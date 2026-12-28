"""Motor de la vista «Comparativa»: dos rondas de MdC (Ronda X contra Ronda Z) y el porqué de cada cambio.

Que un valor cambie es normal. Lo que se mira es si el cambio tiene explicación:
  ✓  el cambio se entiende (número que pasó a fórmula, misma corrección en todos los MdC, FTE repartidos entre
     perfiles, costo que se movió de hoja, precio que sigue a sus FTE, tasas, costos y margen, comentario del equipo).
  ▲  algo no cuadra (fórmula perdida, error o vacío nuevo, fila a medias, un MdC sin el cambio de los demás, datos
     pegados desde otro MdC, número que se aleja mucho, vínculo a una versión vieja) o no se encontró el motivo.

Aquí solo se analiza; archivos, API y Excel están en rondas.py. Nada se escribe en los MdC.
"""
import collections
import os
import re
import statistics
import sys
import warnings

from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

from . import xlsx_io
from .comparar import _igual, _norm_formula, _vinculos

warnings.filterwarnings('ignore')
VERSION = 1                                              # subir si cambia lo que guarda leer_libro
INFORME = 2                                              # subir si cambia lo que trae el informe (pide volver a comparar)
DM, CR, PR, CF, HNP, DB, PA = ('Dimensionamiento', 'Costos Relacionados', 'PRICING', 'CASH FLOW (€)', 'HNP COSTS',
                               'DASHBOARD', 'PARAMETERS')
PRINCIPALES = [DM, CR, PR, CF, HNP]                      # las que trabaja el equipo; van primero
SERVICIO = ['02_Servicios', '03_Bloques', '04_Combinaciones', '05_Integral']
CLAVE = PRINCIPALES + [DB, PA] + SERVICIO
TAR = 'Tarifas (hojas 02 a 05)'                            # las cuatro hojas de servicio se muestran juntas
ORDEN = {h: i for i, h in enumerate(PRINCIPALES + [TAR, DB, PA])}
BLOQUE = {'IND': ('02_Servicios', 8, 42), 'BLQ': ('03_Bloques', 8, 42), 'B12': ('04_Combinaciones', 8, 17),
          'B13': ('04_Combinaciones', 18, 48), 'B23': ('04_Combinaciones', 49, 77), 'T123': ('05_Integral', 8, 42)}
NOMBRE = {'IND': 'Independiente', 'BLQ': 'Bloques', 'B12': 'End User + Canales', 'B13': 'End User + Infra',
          'B23': 'Canales + Infra', 'T123': 'Integral'}
CODIGOS = list(NOMBRE)
LEJOS = 2.0                                              # un dato que se multiplica o divide por esto «se aleja mucho»
MESES = 60
CELDA = re.compile(r'([A-Z]{1,3})(\d+)$')
REF = re.compile(r"(?:(\[[^\]]+\])?([A-ZÁÉÍÓÚÑ0-9_ ()€.&+\-]*?)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(])")


# ------------------------------------------------------------------ utilidades
def es_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def num(v):
    return v if es_num(v) else 0


def es_f(v):
    return isinstance(v, str) and v.startswith('=')


def es_error(v):
    return isinstance(v, str) and v in xlsx_io.ERRORS


_pos = {}


def pos(a):
    """'AB12' -> (12, 28)"""
    p = _pos.get(a)
    if p is None:
        m = CELDA.match(a)
        p = _pos[a] = (int(m.group(2)), ci(m.group(1)))
    return p


def sin_vinculo(f):
    """Fórmula comparable entre MdC: sin el archivo del vínculo y sin el «+» inicial."""
    if not isinstance(f, str):
        return f
    f = re.sub(r'\[[^\]]*\]', '[]', f)
    return '=' + f[2:] if f.startswith('=+') else f


def clase(a, b):
    t = ''.join('-' if v is None or v == '' else 'f' if es_f(v) else 'n' if es_num(v) else 't' for v in (a, b))
    return 'vinculo' if t == 'ff' and sin_vinculo(a) == sin_vinculo(b) else t


def rangos(celdas, tope=6):
    """Celdas -> texto corto de rangos: «F235:P235, E236 y 3 más»."""
    filas = collections.defaultdict(list)
    for a in celdas:
        r, c = pos(a)
        filas[r].append(c)
    tramos = {}                                           # (c0, c1) -> filas
    for r in sorted(filas):
        cs = sorted(filas[r])
        i = 0
        while i < len(cs):
            j = i
            while j + 1 < len(cs) and cs[j + 1] == cs[j] + 1:
                j += 1
            tramos.setdefault((cs[i], cs[j]), []).append(r)
            i = j + 1
    out = []
    for (c0, c1), rs in tramos.items():
        i = 0
        while i < len(rs):
            j = i
            while j + 1 < len(rs) and rs[j + 1] == rs[j] + 1:
                j += 1
            a, b = f'{gl(c0)}{rs[i]}', f'{gl(c1)}{rs[j]}'
            out.append((rs[i], c0, a if a == b else f'{a}:{b}'))
            i = j + 1
    out = [x[2] for x in sorted(out)]
    return ', '.join(out[:tope]) + (f' y {len(out) - tope} {"tramo" if len(out) - tope == 1 else "tramos"} más' if len(out) > tope else '')


def n_txt(v, dec=2):
    """Número en formato local: 1.234,5"""
    if not es_num(v):
        return '(vacío)' if v is None or v == '' else str(v)[:40]
    if abs(v) >= 1000:
        dec = 0
    t = f'{v:,.{dec}f}'
    if '.' in t:
        t = t.rstrip('0').rstrip('.')
    return t.replace(',', '¤').replace('.', ',').replace('¤', '.')


def pct(x, signo=True):
    x = 0 if abs(x) < 0.0005 else x                       # sin «-0,0%»
    return (f'{x * 100:+.1f}' if signo and x else f'{x * 100:.1f}').replace('.', ',') + '%'


def plural(n, uno, varios):
    return f'{n_txt(n)} {uno if n == 1 else varios}'


def lista(xs, tope=4):
    xs = list(xs)
    if len(xs) > tope:
        return ', '.join(xs[:tope]) + f' y {len(xs) - tope} más'
    y = ' e ' if xs and re.match(r'[Ii](?!e)', xs[-1]) else ' y '
    return ', '.join(xs[:-1]) + (y if len(xs) > 1 else '') + xs[-1] if xs else ''


def nombres(codes):
    return lista([NOMBRE.get(c, c) for c in codes], 6)


def nombre_vinculo(f):
    """«MdC_…_Independiente_Mg25.xlsx» -> «Independiente Mg25»"""
    from .model import KNOWN, norm_nombre
    low = norm_nombre(f)
    cod = next((c for p, c, _n, _x in KNOWN if p in low), None)
    m = margen_nombre(f)
    corto = re.sub(r'(?i)^mdc_desarrolloservicios_2026_v4\.0-2_bbva_?(\d{8}_)?(ver[\d.]+_)?', '', f)[:40] or 'otro archivo'
    return f'{NOMBRE.get(cod, corto)}{f" Mg{m}" if m else ""}{" (OLD)" if "old" in f.lower() else ""}'


def margen_nombre(f):
    m = re.search(r'Mg\s*(\d{2})', f or '', re.I)
    return int(m.group(1)) if m else None


def formula_corta(f):
    if not isinstance(f, str):
        return f
    return re.sub(r'\[([^\]]+)\]', lambda m: '[' + nombre_vinculo(m.group(1)) + ']', f)


def limpiar_comentario(t):
    t = t or ''
    m = re.search(r'(?:^|\n)\s*(?:Comentario|Comment):\s*\n?(.*)', t, re.S)
    if m and ('encadenado' in t[:200] or 'hreaded' in t[:200]):
        t = re.sub(r'\n\s*(?:Respuesta|Reply):\s*\n?\s*', ' ↳ ', m.group(1))
    return re.sub(r'\s+', ' ', t).strip()


# ------------------------------------------------------------------ 1. lectura (un proceso por archivo)
def leer_libro(path, salida=None):
    """{'H': {hoja: {celda: (contenido, valor)}}, 'com': {hoja: {celda: texto}}, 'vinculos': [archivos]}"""
    from . import cachepk
    if salida and os.path.exists(salida):
        return salida
    vm = _vinculos(path)
    data = xlsx_io.read_workbook(path)
    paths = xlsx_io.sheet_xml_paths(path)
    H, com = {}, {}
    for h, s in data.items():
        d = {}
        for a, (f, v) in s['cells'].items():
            if isinstance(f, dict):
                f = f['array']
            if es_f(f):
                if '[' in f:
                    f = re.sub(r'\[(\d+)\]', lambda m: '[' + vm.get(int(m.group(1)), '?') + ']', f)
                f = _norm_formula(f)
            d[a] = (f, v)
        H[h] = d
        try:
            c = {a: limpiar_comentario(x['texto']) for a, x in xlsx_io.comentarios_hoja(path, paths[h]).items()}
        except Exception:                                 # noqa: BLE001 (los comentarios son un extra)
            c = {}
        if c:
            com[h] = c
    out = {'H': H, 'com': com, 'vinculos': sorted(set(vm.values()))}
    if salida is None:
        return out
    cachepk.guardar(out, salida)
    return salida


def _expandir(m, hoja):
    """Referencia -> (hoja, r0, r1, c0, c1) o None si apunta a otro archivo."""
    if m.group(1):
        return None
    h = (m.group(2) or hoja).upper().replace(' ', '')
    r0, c0 = int(m.group(4)), ci(m.group(3))
    if m.group(5):
        r1, c1 = int(m.group(6)), ci(m.group(5))
    else:
        r1, c1 = r0, c0
    return h, r0, r1, c0, c1


def _lectores(H, borradas):
    """Celdas vaciadas que otras fórmulas siguen leyendo: {(hoja, celda): n fórmulas}."""
    por_hoja = collections.defaultdict(dict)
    for h, a in borradas:
        por_hoja[h.upper().replace(' ', '')][pos(a)] = (h, a)
    n = collections.Counter()
    for h, d in H.items():
        propia = h.upper().replace(' ', '')
        for a, (f, _v) in d.items():
            if not es_f(f) or (propia not in por_hoja and not any(x + '!' in f for x in por_hoja)):
                continue
            for m in REF.finditer(f):
                try:
                    e = _expandir(m, propia)
                except ValueError:
                    continue
                cand = e and por_hoja.get(e[0])
                if not cand:
                    continue
                for (r, c), k in cand.items():
                    if e[1] <= r <= e[2] and e[3] <= c <= e[4]:
                        n[k] += 1
    return dict(n)


def comparar_par(ra, rb, salida=None):
    """Diferencias de un MdC entre las dos rondas (proceso aparte). ra / rb: caché de leer_libro."""
    from . import cachepk
    A, B = cachepk.leer(ra), cachepk.leer(rb)
    ed, recalc, errores, nuevas = {}, {}, {}, []
    for h, y in B['H'].items():
        x = A['H'].get(h)
        if x is None:
            nuevas.append(h)
            continue
        e, n, er = {}, 0, []
        for a in x.keys() | y.keys():
            ca, va = x.get(a, (None, None))
            cb, vb = y.get(a, (None, None))
            if not _igual(ca, cb):
                e[a] = (ca, va, cb, vb)
            elif not _igual(va, vb):
                n += 1
            if es_error(vb) and not es_error(va) and 'CELL(' not in str(cb):   # CELL("filename") da error sin Excel
                er.append((a, va, vb))
        if e:
            ed[h] = e
        if n:
            recalc[h] = n
        if er:
            errores[h] = er
    borradas = [(h, a) for h, e in ed.items() for a, (ca, _v, cb, _w) in e.items()
                if ca is not None and (cb is None or cb == '') and (es_f(ca) or es_num(ca))]
    com = {h: {a: t for a, t in c.items() if A['com'].get(h, {}).get(a) != t and t not in A['com'].get(h, {}).values()}
           for h, c in B['com'].items()}
    out = {'ed': ed, 'recalc': recalc, 'errores': errores, 'lectores': _lectores(B['H'], borradas) if borradas else {},
           'A': {h: A['H'][h] for h in CLAVE if h in A['H']}, 'B': {h: B['H'][h] for h in CLAVE if h in B['H']},
           'com': {h: c for h, c in com.items() if c},
           'hojas_nuevas': nuevas, 'hojas_quitadas': [h for h in A['H'] if h not in B['H']],
           'vinculos': [_usados(A['H']), _usados(B['H'])]}
    if salida:
        cachepk.guardar(out, salida)
        return salida
    return out


def _usados(H):
    """Archivos a los que de verdad apuntan las fórmulas de las hojas clave: {archivo: n celdas}."""
    n = collections.Counter()
    for h in CLAVE:
        for f, _v in H.get(h, {}).values():
            if es_f(f) and '[' in f:
                n.update(set(re.findall(r'\[([^\]]+)\]', f)))
    return dict(n)


def recorte(ruta):
    """Solo las hojas clave de un libro leído (MdC de referencia o Anexo)."""
    from . import cachepk
    d = cachepk.leer(ruta)
    return {h: d['H'][h] for h in CLAVE if h in d['H']}


# ------------------------------------------------------------------ 2. zonas con sentido
def val(H, hoja, a):
    return H.get(hoja, {}).get(a, (None, None))[1]


def con(H, hoja, a):
    return H.get(hoja, {}).get(a, (None, None))[0]


def zona_dim(r, c):
    if r < 3:
        return 'cab', 'Encabezados y palancas (filas 1-2)'
    if r > 79:
        return 'pie', 'Totales y cálculos al pie (fila 80 en adelante)'
    if c in (6, 8):
        return 'fte', 'Cantidad de FTE por perfil (F, H)'
    if 9 <= c <= 12:
        return 'sal', 'Salarios (I:L)'
    if c in (17, 18):
        return 'tasa', 'Tasas por hora (Q:R)'
    if 19 <= c <= 21:
        return 'trans', 'Rampa de transición, meses −3 a −1 (S:U)'
    if c == 22:
        return 'mes1', 'FTE del mes 1 (V)'
    if 23 <= c <= 81:
        return 'curva', 'Curva mensual de FTE, meses 2 a 60 (W:CC)'
    return 'txt', 'Perfil, bandas y notas (A:E, G, M:P)'


def zona_costos(r, c):
    if r >= 228:
        return ('linea', 'One shot y total mensual por línea de servicio (filas 229-238)') if r <= 238 else \
            ('control', 'Cuadres y cálculos al pie (fila 239 en adelante)')
    if r < 7:
        return 'cab', 'Encabezados'
    if c in (5, 6, 7, 9, 10, 11):
        return 'precio', 'Precio unitario de los ítems (E:K)'
    if 12 <= c <= 16:
        return 'cant', 'Cantidad de cada ítem por año (L:P)'
    if 17 <= c <= 21:
        return 'imp', 'Importes one shot, anual y mensual (Q:U)'
    if c >= 22:
        return 'mes', 'Detalle mensual de los ítems (V en adelante)'
    return 'txt', 'Vertical, línea, torre e ítem (A:D, H)'


TITULOS = {(PR, 33): 'Facturación por año: % y monto', (HNP, 85): 'Montos de SETUP por línea (columna G)',
           (CF, 32): 'Ingresos mensuales (fila 32)', (PA, 229): 'IPC por año'}


def zonas(pares):
    """{(hoja, clave): {'titulo', 'mdc': {code: {celda: (contA, valA, contB, valB)}}}}"""
    Z = {}

    def agrega(h, k, titulo, code, a, e):
        Z.setdefault((h, k), {'titulo': titulo, 'mdc': {}})['mdc'].setdefault(code, {})[a] = e
    genericas = collections.defaultdict(set)
    for code, p in pares.items():
        for h, e in p['ed'].items():
            for a, x in e.items():
                r, c = pos(a)
                if h == DM:
                    agrega(h, *zona_dim(r, c), code, a, x)
                elif h == CR:
                    agrega(h, *zona_costos(r, c), code, a, x)
                elif h in SERVICIO:
                    if h != BLOQUE.get(code, (h,))[0]:
                        agrega(TAR, 'copias', 'Bloques de otros MdC guardados dentro del libro', code, a, x)
                        continue
                    agrega(TAR, *(('fee', 'Fees y deflactores (A:Q)') if c <= 17 else
                                ('ref', 'Columnas de referencia a la derecha (tarifas de la ronda anterior)')), code, a, x)
                elif h in CLAVE:
                    genericas[h].add(r)
                else:
                    agrega(h, 'todo', 'Hoja auxiliar', code, a, x)
    for h, rs in genericas.items():                       # filas seguidas (admite 2 en blanco) = una zona
        tramo, rs = {}, sorted(rs)
        ini = rs[0]
        for i, r in enumerate(rs):
            if i and r > rs[i - 1] + 3:
                ini = r
            tramo[r] = ini
        fin = {}
        for r, i in tramo.items():
            fin[i] = max(fin.get(i, 0), r)
        for code, p in pares.items():
            for a, x in p['ed'].get(h, {}).items():
                i = tramo[pos(a)[0]]
                fijo = next((t for (hh, f), t in TITULOS.items() if hh == h and i <= f <= fin[i]), None)
                tit = fijo or _titulo_fila(p['B'].get(h, {}), i) or _titulo_fila(p['A'].get(h, {}), i) or 'Datos'
                agrega(h, f'f{i}', f'{tit} (fila{"" if fin[i] == i else "s"} {i}{"" if fin[i] == i else f"-{fin[i]}"})'
                       if not fijo else fijo, code, a, x)
    return Z


def _titulo_fila(d, r):
    for k in range(r, max(0, r - 3), -1):
        for c in 'ABCDEFGH':
            v = d.get(f'{c}{k}', (None, None))[1]
            if isinstance(v, str) and len(v.strip()) > 2 and not es_error(v):
                return re.sub(r'\s+', ' ', v).strip()[:60]
    return ''


def etiqueta(H, hoja, r, code=None):
    """Concepto de la fila."""
    d = H.get(BLOQUE[code][0] if hoja == TAR and code in BLOQUE else hoja, {})
    t = lambda c: str(d.get(f'{c}{r}', (None, None))[1] or '').strip()     # noqa: E731
    if hoja == DM:
        s = ' · '.join(x for x in (t('D')[:34], t('E')[:48], t('G')) if x)
    elif hoja == CR:
        s = t('C')[:45] if 229 <= r <= 238 else ' · '.join(x for x in (t('C')[:30], t('D')[:50]) if x)
    elif hoja in SERVICIO or hoja == TAR:
        s = ' · '.join(x for x in (t('D')[:24], t('E')[:50]) if x)
    else:
        s = next((v for v in map(t, 'ABCDEFGH') if len(v) > 2 and not re.fullmatch(r'[\d.,E-]+', v)), '')[:60]
    return re.sub(r'\s+', ' ', s)


# ------------------------------------------------------------------ 3. FTE, costos y precio por línea
def col_tasa(H, r):
    """Columna de la tasa en la fila: Q, o M en las filas que el Integral trae corridas 4 columnas a la izquierda."""
    m, n, o, p = (val(H, DM, f'{c}{r}') for c in 'MNOP')     # en su sitio, M es la banda («3K - 4K») y O la validación
    return 13 if es_num(m) and es_num(n) and (m > 3 or es_num(o) and es_num(p)) else 17


def mes1_de(H, r):
    return col_tasa(H, r) + 5


def filas_dim(H):
    d = H.get(DM, {})
    return [r for r in range(3, 80) if isinstance(d.get(f'E{r}', (0, None))[1], str)]


def curva(H, r, m1=None):
    d, m1 = H.get(DM, {}), m1 or mes1_de(H, r)
    return [num(d.get(f'{gl(c)}{r}', (0, 0))[1]) for c in range(m1, m1 + MESES)]


def por_anio(xs):
    return [sum(xs[i * 12:i * 12 + 12]) / 12 for i in range(MESES // 12)]


def _lineas(H):
    """Por línea de servicio: precio, margen, FTE promedio y base de costo (personas con tasa Q o R, costos, one shot)."""
    d, out = H.get(DM, {}), collections.OrderedDict()
    filas = collections.defaultdict(list)
    for r in filas_dim(H):
        filas[str(val(H, DM, f'C{r}') or '').strip()].append(r)
    for k in range(10):
        n = str(val(H, PR, f'B{16 + k}') or '').strip()
        if not n:
            continue
        rs = filas.get(n, [])
        horas = {r: sum(num(d.get(f'{gl(c)}{r}', (0, 0))[1]) for c in range(19, 82)) for r in rs}                 # las hojas LS leen S:CC tal cual, esté o no corrida la fila
        cr = H.get(CR, {})
        costo = sum(num(cr.get(f'{gl(c)}{229 + k}', (0, 0))[1]) for c in range(5, 5 + MESES))
        setup = num(val(H, HNP, f'G{85 + k}'))            # one shot cobrado en la transición (no está en los meses)
        out[n] = {'precio': num(val(H, PR, f'H{16 + k}')), 'margen': num(val(H, DB, f'C{9 + k}')),
                  'fte': sum(sum(curva(H, r)) for r in rs) / MESES, 'horas': horas,
                  'tasas': {t: {r: num(d.get(f'{gl(col_tasa(H, r) + i)}{r}', (0, 0))[1]) for r in rs} for i, t in enumerate('QR')},
                  'costo': costo + setup}
    return out


def explicar_lineas(A, B):
    """¿El precio de cada línea sigue a sus FTE, tasas, costos y margen? El costo del modelo es proporcional a
    horas × tasa + costos relacionados: si esa proporción se mantiene entre rondas, el cambio queda explicado."""
    la, lb = _lineas(A), _lineas(B)
    out = []
    for n, b in lb.items():
        a = la.get(n)
        if not a or not a['precio'] or not b['precio']:
            continue
        mejor = None
        for t in 'QR':
            ba = sum(a['tasas'][t].get(r, 0) * h for r, h in a['horas'].items()) * 160
            bb = sum(b['tasas'][t].get(r, 0) * h for r, h in b['horas'].items()) * 160
            if ba + a['costo'] <= 0 or bb + b['costo'] <= 0 or a['margen'] >= 1 or b['margen'] >= 1:
                continue
            ka = a['precio'] * (1 - a['margen']) / (ba + a['costo'])
            kb = b['precio'] * (1 - b['margen']) / (bb + b['costo'])
            res = abs(kb / ka - 1)
            if mejor is None or res < mejor[0]:
                mejor = (res, t, ba, bb, ka)
        d = b['precio'] / a['precio'] - 1
        fila = {'linea': n, 'a': a['precio'], 'b': b['precio'], 'd': d, 'fte_a': a['fte'], 'fte_b': b['fte'],
                'margen_a': a['margen'], 'margen_b': b['margen'], 'partes': None, 'explicado': None}
        if mejor:
            res, t, ba, bb, ka = mejor
            base = ba + a['costo']
            ta, tb = a['tasas'][t], b['tasas'][t]
            fte = sum(ta.get(r, 0) * (b['horas'].get(r, 0) - a['horas'].get(r, 0)) for r in set(a['horas']) | set(b['horas'])) * 160
            f = ka / (1 - a['margen'])
            fm = ka / (1 - b['margen'])
            partes = {'FTE': fte * f, 'tasas': (bb - ba - fte) * f, 'costos relacionados': (b['costo'] - a['costo']) * f,
                      'margen': (bb + b['costo']) * (fm - f)}
            partes['otros'] = b['precio'] - a['precio'] - sum(partes.values())
            fila['partes'] = {k: round(v) for k, v in partes.items()}
            if base and 0.2 < ka < 5:
                fila['explicado'] = res <= 0.03 or abs(d) < 0.01
        out.append(fila)
    return out


def causa_txt(partes, total, precio):
    """«FTE −1,64 M y costos relacionados +0,1 M» con lo que pesa al menos 10% del movimiento."""
    if not partes:
        return ''
    xs = sorted(((k, v) for k, v in partes.items() if abs(v) >= max(0.1 * abs(total), 0.001 * precio)), key=lambda t: -abs(t[1]))
    return lista([f'{k} {"+" if v > 0 else "−"}{monto(abs(v))}' for k, v in xs[:3]])


def monto(v):
    if abs(v) >= 1e6:
        return n_txt(v / 1e6) + ' M'
    return n_txt(v / 1e3, 0) + ' mil' if abs(v) >= 1e4 else n_txt(v, 0)


# ------------------------------------------------------------------ 4. FTE: ¿cambio o reparto?
def reparto(filas_a, filas_b, etiq):
    """filas: {fila: FTE promedio}; etiq: {fila: (servicio, perfil, línea)}. Empareja lo que baja con lo que sube en el
    mismo perfil o en la misma línea/servicio. -> (pares, sobrantes {fila: dif}, neto)"""
    dif = {r: filas_b.get(r, 0) - filas_a.get(r, 0) for r in set(filas_a) | set(filas_b)}
    dif = {r: d for r, d in dif.items() if abs(d) > 0.01}
    pares = []
    for criterio in (1, 0, 2):                            # mismo perfil, mismo servicio, misma línea
        for r in sorted((x for x in dif if dif[x] < 0), key=lambda x: dif[x]):
            for s in sorted((x for x in dif if dif[x] > 0), key=lambda x: -dif[x]):
                if dif[r] >= -0.01:
                    break
                ea, eb = etiq.get(r), etiq.get(s)
                if dif[s] <= 0.01 or not ea or not eb or not ea[criterio] or ea[criterio] != eb[criterio]:
                    continue
                q = min(-dif[r], dif[s])
                if q < 0.5 * max(-dif[r], dif[s]):        # tamaños muy distintos: no es un traspaso
                    continue
                dif[r] += q
                dif[s] -= q
                pares.append((r, s, q, ('el mismo perfil', 'el mismo servicio', 'la misma línea')[(1, 0, 2).index(criterio)]))
    sobra = {r: d for r, d in dif.items() if abs(d) > 0.01}
    return pares, sobra, sum(filas_b.values()) - sum(filas_a.values())


# ------------------------------------------------------------------ 5. análisis
def cl_txt(v):
    return re.sub(r'\s+', ' ', str(v if v is not None else '')).strip().lower()


def es_nombre(hoja, clave, p):
    """¿La celda es el nombre, nivel o tipo de un servicio, perfil o ítem?"""
    r, c = p
    return (hoja == DM and clave == 'txt' and c in (3, 4, 5, 7)) or (hoja == CR and clave == 'txt' and 7 <= r < 228 and c in (2, 3, 4, 8)) or \
        (hoja == TAR and clave == 'fee' and 3 <= c <= 6) or (hoja == PR and c == 2 and 16 <= r <= 25)


class Cambio:
    def __init__(self, hoja, clave, titulo, mdc=None):
        self.hoja, self.clave, self.titulo = hoja, clave, titulo
        self.mdc = mdc or {}                              # code -> {celda: (cA, vA, cB, vB)}
        self.ok, self.alertas, self.que = [], [], ''

    def si(self, texto, origen='app', mdc=None):
        for o in self.ok:
            if o['texto'] == texto:
                if o['mdc'] and mdc:
                    o['mdc'] = sorted(set(o['mdc']) | set(mdc), key=_orden)
                else:
                    o['mdc'] = None
                return
        self.ok.append({'origen': origen, 'texto': texto, 'mdc': sorted(mdc, key=_orden) if mdc else None})

    def no(self, texto, mdc, celdas=(), nivel='media'):
        """mdc: código o lista. nivel: alta (error probable) / media (por revisar)."""
        mdc = [mdc] if isinstance(mdc, str) else sorted(mdc, key=_orden)
        for x in self.alertas:
            if x['texto'] == texto:
                x['mdc'] = sorted(set(x['mdc']) | set(mdc), key=_orden)
                return
        self.alertas.append({'nivel': nivel, 'texto': texto, 'mdc': mdc, 'celdas': sorted(celdas, key=pos)[:400]})

    def dato(self, codes):
        malos = {m for x in self.alertas for m in x['mdc']}
        celdas = {c: len(e) for c, e in self.mdc.items()}
        estado = {c: 'alerta' if c in malos else 'ok' if c in self.mdc else '' for c in codes}
        return {'id': f'{self.hoja}|{self.clave}', 'hoja': self.hoja, 'zona': self.titulo, 'que': self.que,
                'estado': 'alerta' if self.alertas else 'ok', 'por_mdc': estado, 'celdas': celdas,
                'rangos': {c: rangos(e) for c, e in self.mdc.items() if e},
                'razones': sorted(self.ok, key=lambda o: o['texto'].startswith('Son textos')), 'alertas': sorted(self.alertas, key=lambda x: x['nivel'] != 'alta'),
                'derivado': self.clave in ('precio', 'tarifas', 'resumen_fte'), 'principal': self.hoja in PRINCIPALES}


def _orden(c):
    return CODIGOS.index(c) if c in CODIGOS else 99


def _mayoria(k):
    return max(3, -(-k * 6 // 10))                        # 60% y al menos 3


class Analisis:
    def __init__(self, pares, refs=None, anexo=None, archivos=None, nombres_ronda=('Ronda A', 'Ronda B')):
        """pares: {code: comparar_par(...)}; refs: {etiqueta: recorte} (MdC de la ronda nueva fuera de la comparación,
        p. ej. el Integral Mg20); anexo: (recorte A, recorte B); archivos: ({code: nombre}, {code: nombre})."""
        self.p = collections.OrderedDict(sorted(pares.items(), key=lambda t: _orden(t[0])))
        self.refs, self.anexo, self.rondas = refs or {}, anexo or (None, None), nombres_ronda
        self.archivos = archivos or ({}, {})
        self.codes, self.cambios = list(self.p), []
        self.malas_fte = collections.defaultdict(set)     # code -> filas de Dimensionamiento con alerta
        self.fte_de = {}                                  # (code, fila) -> (¿por revisar?, por qué), para «Qué se editó»
        self.corrido = {c: self._corrimiento(c) for c in self.codes}

    # -------------------------------------------------- por zona
    def correr(self):
        for (h, k), z in zonas(self.p).items():
            c = Cambio(h, k, z['titulo'], z['mdc'])
            self._zona(c)
            self.cambios.append(c)
        self._fte()
        self._errores()
        self._vinculos()
        self.lineas = {c: explicar_lineas(p['A'], p['B']) for c, p in self.p.items()}
        self._precio()
        self.fees = self._fees()
        self._anexo()
        from .ediciones import Ediciones                  # import tardío: ediciones usa este módulo
        self.ediciones = Ediciones(self).correr()
        for c in self.cambios:
            self._cerrar(c)
        self.cambios.sort(key=lambda c: (ORDEN.get(c.hoja, 50), c.hoja, _clave_orden(c.clave)))
        return self.resultado()

    def _corrimiento(self, code):
        """Filas de Dimensionamiento que se realinearon: antes la tasa estaba en M y ahora está en Q."""
        A, B = self.p[code]['A'], self.p[code]['B']
        return {r for r in filas_dim(B) if col_tasa(A, r) != col_tasa(B, r)}

    def _venia_de(self, code, a, e):
        """Valor anterior de la celda; en una fila realineada, el de 4 columnas a la izquierda. -> (contenido, valor)"""
        r, c = pos(a)
        if r in self.corrido.get(code, ()) and 13 <= c <= 22:
            a = f'{gl(c - 4)}{r}'
            return con(self.p[code]['A'], DM, a), val(self.p[code]['A'], DM, a)
        return e[a][0], e[a][1]

    def _formula_en_otros(self, hoja, a, code):
        """¿En la ronda nueva esa celda es fórmula en el Independiente o en la mitad de los demás?"""
        otros = [c for c in self.codes if c != code]
        fs = [c for c in otros if es_f(con(self.p[c]['B'], hoja, a))]
        if hoja not in CLAVE:
            return None
        return 'IND' in fs or (len(fs) * 2 >= len(otros) and bool(fs)) if otros else True

    def _iguales(self, hoja, a, code):
        """MdC cuyo valor nuevo de la celda es el mismo."""
        v = val(self.p[code]['B'], hoja, a)
        return [c for c in self.codes if c != code and v is not None and _igual(val(self.p[c]['B'], hoja, a), v)]

    def _zona(self, z):
        h, k = z.hoja, len(self.codes)
        comunes = collections.Counter(t for e in z.mdc.values() for t in {clase(x[0], x[2]) for x in e.values()})
        if h in CLAVE:
            self._falta_en(z)
        for code, e in z.mdc.items():
            cl = collections.defaultdict(list)
            for a, (ca, va, cb, vb) in e.items():
                cl[clase(ca, cb)].append(a)
            self._perdidas(z, code, e, cl)
            self._borradas(z, code, e, cl)
            self._ligadas(z, code, e, cl)
            self._formulas(z, code, e, cl)
            self._numeros(z, code, e, cl)
            texto = [a for t in ('tt', '-t', 't-', 'nt', 'tn') for a in cl.get(t, [])]
            nombra = [a for a in texto if cl_txt(e[a][0]) != cl_txt(e[a][2]) and es_nombre(h, z.clave, pos(a))]
            texto = [a for a in texto if a not in set(nombra)]
            if nombra:
                z.si('Cambió el nombre, nivel o tipo de algún servicio, perfil o ítem: está uno por uno en «Qué se editó»', mdc=[code])
            if texto and not (h == DM and self.corrido.get(code) and z.clave in ('txt', 'tasa', 'trans', 'mes1', 'sal')):
                z.si('Son textos, encabezados o notas: no mueven números', mdc=[code])
            nuevos = [a for t in ('-n', '-f', 'tf') for a in cl.get(t, [])]
            if nuevos and z.clave not in ('trans', 'mes1'):
                z.si('Se agregaron datos donde antes no había nada' + (f' (igual en {plural(comunes["-n"] or comunes["-f"], "MdC", "MdC")})'
                     if max(comunes['-n'], comunes['-f']) > 1 else ''), mdc=[code])
            if h == DM and self.corrido.get(code) and z.clave in ('txt', 'tasa', 'trans', 'mes1', 'sal'):
                n = self.corrido[code]
                z.si(f'Se realinearon las columnas M:V en {plural(len(n), "fila", "filas")} que estaban corridas 4 a la izquierda', mdc=[code])
        if h == DM:
            if z.clave == 'mes1':
                self._mes1(z)
            if z.clave in ('curva', 'mes1'):
                self._saltos(z)
        if h == TAR and z.clave == 'copias':
            z.si('Son copias de los bloques de otros MdC; no entran en el precio de este')
        if h == TAR and z.clave == 'ref':
            z.si('Es una foto de las tarifas de la ronda anterior, para comparar; no entra al cálculo')
        self._comentarios(z)

    # fórmula -> número
    def _perdidas(self, z, code, e, cl):
        fn = cl.get('fn', [])
        if not fn:
            return
        if z.hoja in CLAVE and len(self.codes) > 1:
            mal = [a for a in fn if self._formula_en_otros(z.hoja, a, code)]
        else:
            mal = list(fn)
        if z.hoja == DM:                                  # fila realineada: ya era un número, solo se movió
            mal = [a for a in mal if es_f(self._venia_de(code, a, e)[0]) or not _igual(self._venia_de(code, a, e)[1], e[a][3])]
        bien = [a for a in fn if a not in set(mal)]
        if bien:
            igual = sum(1 for a in bien if self._iguales(z.hoja, a, code))
            z.si('Queda escrito a mano' + (', con el mismo valor que en otros MdC' if igual * 2 >= len(bien) else
                                           ' también en los demás MdC'), mdc=[code])
        if not mal:
            return
        va = {a: self._venia_de(code, a, e)[1] if z.hoja == DM else e[a][1] for a in mal}
        mismo = [a for a in mal if _igual(va[a], e[a][3]) or (es_num(va[a]) and es_num(e[a][3])
                                                             and abs(va[a] - e[a][3]) <= 1e-4 * max(1, abs(va[a])))]
        otro = [a for a in mal if a not in set(mismo)]
        if mismo:
            uno = len(mismo) == 1
            z.no(f'Pegado como valores: {plural(len(mismo), "celda perdió", "celdas perdieron")} la fórmula y {"conserva" if uno else "conservan"} '
                 f'el número ({rangos(mismo, 3)}). Si cambia el origen ya no se {"actualiza" if uno else "actualizan"}', code, mismo, 'media')
        if otro:
            x = max(otro, key=lambda a: abs(num(e[a][3]) - num(va[a])))
            z.no(f'{plural(len(otro), "fórmula reemplazada", "fórmulas reemplazadas")} por un número distinto ({rangos(otro, 3)}); '
                 f'p. ej. {x}: {n_txt(va[x])} → {n_txt(e[x][3])}', code, otro, 'alta')

    # fórmula o número -> vacío
    def _borradas(self, z, code, e, cl):
        f = cl.get('f-', []) + cl.get('n-', [])
        if not f or (z.hoja == DM and self.corrido.get(code)):
            return
        p = self.p[code]
        valen = [a for a in f if num(e[a][1]) or (e[a][1] not in (None, '', 0) and not es_error(e[a][1]))]
        if z.hoja == DM and z.clave == 'trans':           # la rampa se ajusta mes a mes: vacío = 0 personas
            z.si('Meses sin personas de transición quedan en blanco', mdc=[code])
            return
        if not valen:
            z.si('Se limpiaron celdas que valían 0 o estaban en blanco', mdc=[code])
            return
        if z.hoja in CLAVE and len(self.codes) > 1 and all(
                con(self.p[c][l], z.hoja, a) in (None, '') for a in valen for c in self.codes if c != code for l in 'AB'):
            z.si('Queda vacía, como ya estaba en los demás MdC', mdc=[code])
            return
        destino = self._movido(z, code, e, valen)
        if destino:
            z.si(f'No se perdió: lo que calculaba {rangos(valen, 2)} ahora entra en {destino}', mdc=[code])
            return
        leidas = [a for a in valen if p['lectores'].get((z.hoja, a))]
        if leidas:
            total = sum(num(e[a][1]) for a in leidas)
            z.no(f'{plural(len(leidas), "celda quedó vacía", "celdas quedaron vacías")} y otras fórmulas todavía '
                 f'{"la" if len(leidas) == 1 else "las"} leen ({rangos(leidas, 3)}); antes {"valía" if len(leidas) == 1 else "sumaban"} {n_txt(total)}', code, leidas, 'alta')
        else:
            z.si('Se borraron celdas que ninguna fórmula usa', mdc=[code])

    def _movido(self, z, code, e, celdas):
        """Lo que leían las fórmulas borradas reaparece en fórmulas nuevas o editadas de otra zona."""
        refs = set()
        for a in celdas:
            if es_f(e[a][0]):
                refs |= {(x[0], x[1], x[3]) for m in REF.finditer(e[a][0]) for x in [_expandir(m, z.hoja.upper().replace(' ', ''))] if x}
        if not refs:
            return ''
        hallado, donde = set(), collections.defaultdict(list)
        for h, ed in self.p[code]['ed'].items():
            propia = h.upper().replace(' ', '')
            for a, (ca, _va, cb, _vb) in ed.items():
                if not es_f(cb):
                    continue
                viejo = {(x[0], x[1], x[3]) for m in REF.finditer(ca) for x in [_expandir(m, propia)] if x} if es_f(ca) else set()
                for m in REF.finditer(cb):
                    x = _expandir(m, propia)
                    k = x and (x[0], x[1], x[3])
                    if k in refs and k not in viejo:
                        hallado.add(k)
                        donde[h].append(a)
        if len(hallado) * 10 < len(refs) * 7:
            return ''
        h = max(donde, key=lambda x: len(donde[x]))
        return f'{h} {rangos(donde[h], 2)}'

    # número -> fórmula
    def _ligadas(self, z, code, e, cl):
        nf = cl.get('nf', [])
        if not nf:
            return
        hs = collections.Counter()
        for a in nf:
            f = e[a][2]
            for m in re.finditer(r"([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ0-9_]*)!", f):
                hs[m.group(1)] += 1
            if '[' in f:
                hs['otro MdC por vínculo'] += 1
        orig = {'DIMENSIONAMIENTO': 'Dimensionamiento', 'COSTOSRELACIONADOS': 'Costos Relacionados'}
        de = [orig.get(x, x) for x, _ in hs.most_common(2)]
        z.si('Números que pasaron a ser fórmula' + (f': ahora siguen a {lista(de)}' if de else ', ya no se escriben a mano'), mdc=[code])
        lejos = [a for a in nf if self._lejos(e[a][1], e[a][3])]
        solos = [a for a in lejos if len([c for c in self._iguales(z.hoja, a, code)]) * 2 < len(self.codes) - 1]
        self._avisar_lejos(z, code, e, solos, 'al ligarse a la fórmula')

    def _lejos(self, a, b):
        if not es_num(a) or not es_num(b) or not a or abs(b - a) < 1:
            return False
        if b == 0:
            return abs(a) >= 1
        q = b / a
        return q < 0 or q >= LEJOS or q <= 1 / LEJOS

    def _avisar_lejos(self, z, code, e, celdas, modo):
        def tambien(a):
            xs = [(val(self.p[c]['A'], z.hoja, a), val(self.p[c]['B'], z.hoja, a)) for c in self.codes]
            return sum((num(y) > num(x)) == (num(e[a][3]) > num(e[a][1])) for x, y in xs if self._lejos(x, y))
        comun = [a for a in celdas if z.hoja in CLAVE and len(self.codes) > 2 and tambien(a) >= _mayoria(len(self.codes))]
        for a in comun[:2]:
            et = etiqueta(self.p[code]['B'], z.hoja, pos(a)[0])
            z.si(f'{a}{f" «{et}»" if et else ""} cambia mucho, pero igual en la mayoría de los MdC', mdc=[code])
        celdas = [a for a in celdas if a not in set(comun)]
        if not celdas:
            return
        x = max(celdas, key=lambda a: abs(num(e[a][3]) - num(e[a][1])))
        et = etiqueta(self.p[code]['B'], z.hoja, pos(x)[0])
        z.no(f'{plural(len(celdas), "número se aleja", "números se alejan")} mucho {modo} ({rangos(celdas, 3)}); p. ej. {x}'
             f'{f" «{et}»" if et else ""}: {n_txt(e[x][1])} → {n_txt(e[x][3])}', code, celdas, 'media')

    # fórmula -> otra fórmula
    def _formulas(self, z, code, e, cl):
        ff = cl.get('ff', [])
        if ff:
            igual = [a for a in ff if sum(1 for c in self.codes if c != code and z.hoja in CLAVE
                                          and sin_vinculo(con(self.p[c]['B'], z.hoja, a)) == sin_vinculo(e[a][2]))]
            n = len({c for c in z.mdc if any(clase(x[0], x[2]) == 'ff' for x in z.mdc[c].values())})
            if len(igual) * 2 >= len(ff) and n > 1:
                todas = {a: x for m in z.mdc.values() for a, x in m.items() if clase(x[0], x[2]) == 'ff'}
                z.si(f'Misma corrección de fórmula en {n} MdC: {self._diferencia(todas, list(todas))}',
                     mdc=[c for c in z.mdc if any(clase(x[0], x[2]) == 'ff' for x in z.mdc[c].values())])
            else:
                lejos = [a for a in ff if self._lejos(e[a][1], e[a][3])]
                self._avisar_lejos(z, code, e, lejos, 'con la fórmula nueva')
                if not lejos:
                    z.si(f'Fórmula corregida: {self._diferencia(e, ff)}; el resultado queda en el mismo orden de magnitud', mdc=[code])
        vin = cl.get('vinculo', [])
        if vin:
            z.si('Misma fórmula, solo cambia a qué archivo apunta el vínculo', mdc=[code])

    @staticmethod
    def _diferencia(e, celdas):
        """Qué se quitó y qué se puso en la fórmula más repetida (parte distinta)."""
        n = collections.Counter()
        ej = {}
        propias = [a for a in celdas if not re.fullmatch(r'=\+?\$?[A-Z]{1,3}\$?\d+', e[a][2])]   # no «=L32»: es arrastre
        for a in sorted(propias or celdas, key=pos):
            x, y = e[a][0], e[a][2]
            i = 0
            while i < min(len(x), len(y)) and x[i] == y[i]:
                i += 1
            j = 0
            while j < min(len(x), len(y)) - i and x[-1 - j] == y[-1 - j]:
                j += 1
            quita, pone = x[i:len(x) - j], y[i:len(y) - j]
            k = (re.sub(r'\d+', '#', re.sub(r'\$?[A-Z]{1,3}\$?\d+', '@', quita)), re.sub(r'\d+', '#', re.sub(r'\$?[A-Z]{1,3}\$?\d+', '@', pone)))
            n[k] += 1
            ej.setdefault(k, (a, quita, pone, x, y))
        a, quita, pone, x, y = ej[n.most_common(1)[0][0]]
        f = lambda t: formula_corta(t if len(t) <= 70 else t[:67] + '…')   # noqa: E731
        if not quita and pone:
            return f'se le suma «{f(pone)}» (p. ej. {a})'
        if quita and not pone:
            return f'se le quita «{f(quita)}» (p. ej. {a})'
        if len(x) > 60 and len(quita) > 0.6 * len(x):
            return f'ahora es «{f(y)}» (p. ej. {a})'
        return f'«{f(quita)}» → «{f(pone)}» (p. ej. {a})' if len(quita) > 2 and len(pone) > 2 else f'«{f(x)}» → «{f(y)}» (p. ej. {a})'

    # número -> otro número
    def _numeros(self, z, code, e, cl):
        nn = cl.get('nn', []) + (cl.get('-n', []) if z.clave in ('trans', 'mes1') else [])
        if not nn or (z.hoja == TAR and z.clave in ('ref', 'copias')) or (z.hoja == DM and z.clave in ('mes1', 'curva')):
            return                                        # mes 1 y curva se miran fila a fila en _fte y _mes1
        if z.hoja not in CLAVE:
            otros = [c for c in z.mdc if c != code and all(_igual(z.mdc[c].get(a, (0, 0, 0, None))[3], e[a][3]) for a in nn)]
            iguales = nn if len(otros) * 2 >= len(self.codes) - 1 and otros else []
        else:
            iguales = [a for a in nn if len(self._iguales(z.hoja, a, code)) * 2 >= len(self.codes) - 1 and len(self.codes) > 1]
        if iguales:
            z.si('Mismo dato nuevo en el resto de los MdC' if len(self.codes) > 2 else 'Mismo dato nuevo en el otro MdC', mdc=[code])
        solos = [a for a in nn if a not in set(iguales)]
        if not solos or (z.hoja == DM and self.corrido.get(code)) or z.clave == 'fte':
            return                                        # las cantidades de FTE se explican en _fte (reparto)
        lejos = [a for a in solos if self._lejos(e[a][1], e[a][3])]
        self._avisar_lejos(z, code, e, lejos, 'solo en este MdC')
        resto = [a for a in solos if a not in set(lejos)]
        if resto and len(self.codes) > 1:
            x = max(resto, key=lambda a: abs(num(e[a][3]) / num(e[a][1]) - 1) if num(e[a][1]) else 0)
            et = etiqueta(self.p[code]['B'], z.hoja, pos(x)[0])
            z.no(f'{plural(len(resto), "dato escrito a mano cambió", "datos escritos a mano cambiaron")} solo en este MdC y no se ve el '
                 f'motivo ({rangos(resto, 3)}); p. ej. {x}{f" «{et}»" if et else ""}: {n_txt(e[x][1])} → {n_txt(e[x][3])}', code, resto, 'media')

    # cambio que tienen casi todos y falta en uno
    def _falta_en(self, z):
        k = len(self.codes)
        if k < 3:
            return
        falta, mano, ejemplo = collections.defaultdict(list), collections.defaultdict(list), {}
        for a in sorted({a for e in z.mdc.values() for a in e}, key=pos):
            B = {c: con(self.p[c]['B'], z.hoja, a) for c in self.codes}
            n = collections.Counter(sin_vinculo(f) for f in B.values() if es_f(f))
            if not n or (z.hoja == DM and z.clave in ('trans', 'mes1', 'curva')):
                continue
            f, cuantos = n.most_common(1)[0]
            if cuantos < _mayoria(k):
                continue
            hicieron = [c for c in self.codes if a in z.mdc.get(c, {}) and sin_vinculo(B[c]) == f]
            if len(hicieron) < 2:
                continue                                  # no es un cambio de esta ronda
            for c in self.codes:
                x, antes = B[c], con(self.p[c]['A'], z.hoja, a)
                if sin_vinculo(x) == f or not _igual(x, antes):
                    continue                              # ya lo tiene, o lo cambió a su manera
                if es_f(x):
                    if sum(sin_vinculo(con(self.p[h]['A'], z.hoja, a)) == sin_vinculo(x) for h in hicieron) < 2:
                        continue                          # partía de otra fórmula: no es el mismo caso
                    falta[c].append(a)
                else:
                    (mano if es_num(x) else falta)[c].append(a)
                ejemplo.setdefault((c, es_num(x)), (a, f))
        for c, cs in falta.items():
            a, f = ejemplo[(c, False)]
            z.no(f'Le falta el cambio que sí tienen los demás en {rangos(cs, 4)}; en los otros {a} es '
                 f'«{formula_corta(f)[:70]}»', c, cs, 'alta' if z.clave == 'linea' else 'media')
            z.mdc.setdefault(c, {})
        for c, cs in mano.items():
            a, f = ejemplo[(c, True)]
            z.no(f'{plural(len(cs), "celda sigue escrita", "celdas siguen escritas")} a mano en {rangos(cs, 4)}; en los demás MdC ya '
                 f'{"es" if len(cs) == 1 else "son"} fórmula (p. ej. {a} «{formula_corta(f)[:70]}»)', c, cs, 'media')
            z.mdc.setdefault(c, {})

    # mes 1 distinto de la cantidad / pegado de otro MdC
    def _mes1(self, z):
        col = {}
        for c in self.codes:
            col[c] = {r: val(self.p[c]['B'], DM, f'V{r}') for r in filas_dim(self.p[c]['B'])}
        fuentes = {NOMBRE[c] + ' de esta ronda': col[c] for c in self.codes}
        fuentes.update({n: {r: val(H, DM, f'V{r}') for r in filas_dim(H)} for n, H in self.refs.items()})
        fuentes.update({f'{NOMBRE[c]} de la ronda anterior': {r: val(self.p[c]['A'], DM, f'V{r}') for r in filas_dim(self.p[c]['A'])}
                        for c in self.codes})
        for c, e in z.mdc.items():
            A, B = self.p[c]['A'], self.p[c]['B']
            mal = []
            for r in filas_dim(B):
                v, q = val(B, DM, f'V{r}'), val(B, DM, f'H{r}')
                if not es_num(v) and v is not None or not es_num(q):
                    continue
                antes = val(A, DM, f'V{r}')
                if r not in self.corrido[c] and abs(num(v) - q) > 0.01 and not _igual(v, antes) and abs(num(antes) - num(val(A, DM, f'H{r}'))) <= 0.01:
                    mal.append((r, q, num(v)))
            if mal:
                self.malas_fte[c] |= {r for r, _q, _v in mal}
                x = max(mal, key=lambda t: abs(t[1] - t[2]))
                z.no(f'En {plural(len(mal), "perfil", "perfiles")} el mes 1 ya no coincide con su cantidad: p. ej. fila {x[0]} '
                     f'«{etiqueta(B, DM, x[0])}» tiene {n_txt(x[1])} y el mes 1 dice {n_txt(x[2])}. Los meses 2 a 60 salen del '
                     f'mes 1, así que arrastra todo el contrato', c, [f'V{r}' for r, _q, _v in mal], 'alta')
            escritos = [pos(a)[0] for a, x in e.items() if es_num(x[2])]
            if len(escritos) < 10:
                continue
            antes = {r: val(A, DM, f'V{r}') for r in filas_dim(B)}
            parecidas = []
            for n, f in fuentes.items():
                if n == NOMBRE[c] + ' de esta ronda':
                    continue
                rs = [r for r in col[c] if es_num(col[c][r]) or es_num(f.get(r))]
                ig = sum(abs(num(col[c][r]) - num(f.get(r))) < 1e-6 for r in rs)
                ant = sum(abs(num(antes.get(r)) - num(f.get(r))) < 1e-6 for r in rs)
                if rs and ig >= 0.95 * len(rs) and ant < ig - 2:
                    parecidas.append((ig, ig - ant, n))
            escribio = {NOMBRE[x] + ' de esta ronda' for x in z.mdc if any(es_num(y[2]) for y in z.mdc[x].values())}
            parecidas = [p for p in parecidas if p[2] not in escribio] or parecidas
            if parecidas:
                ig, _d, n = max(parecidas)
                for x in [x for x in z.alertas if x['mdc'] == [c] and 'la fórmula y' in x['texto'] or x['mdc'] == [c] and 'por un número' in x['texto']]:
                    z.alertas.remove(x)                   # es lo mismo, dicho con su causa
                z.no(f'La columna del mes 1 es idéntica a la del {n} ({ig} filas) y perdió sus fórmulas: parece pegada desde ahí', c,
                     [f'V{r}' for r in escritos], 'alta')

    # cambio de año fuera de lugar
    def _saltos(self, z):
        def saltos(H, r):
            x = curva(H, r, 22)
            return {i + 1 for i in range(1, MESES) if abs(x[i] - x[i - 1]) > 1e-9}

        def marcas(H):
            n = collections.Counter(m for r in filas_dim(H) for m in saltos(H, r))
            return {m for m, k in n.items() if k >= 5}
        buenas = {13, 25, 37, 49}
        for c, e in z.mdc.items():
            B = marcas(self.p[c]['B'])
            raro = {m for m in B - buenas if m > 2}
            if len(raro) >= 2 and len(raro) > len(B & buenas):
                dif = collections.Counter(min((m - b for b in buenas), key=abs) for m in raro).most_common(1)[0][0]
                z.no(f'Los cambios de año caen en los meses {lista(map(str, sorted(raro)), 5)} en vez de 13, 25, 37 y 49: la curva '
                     f'está corrida {abs(dif)} {"meses antes" if dif < 0 else "meses después"}', c, (), 'alta')

    def _comentarios(self, z):
        """Notas nuevas del equipo en la misma zona."""
        vistos = {}
        for c, p in self.p.items():
            for a, t in p['com'].get(BLOQUE[c][0] if z.hoja == TAR and c in BLOQUE else z.hoja, {}).items():
                r, col = pos(a)
                if z.hoja == DM:
                    ok = zona_dim(r, col)[0] == z.clave
                elif z.hoja == CR:
                    ok = zona_costos(r, col)[0] == z.clave
                elif z.hoja == TAR:
                    ok = z.clave in ('ref', 'fee') and (col > 17) == (z.clave == 'ref')
                else:
                    ok = any(pos(x)[0] - 3 <= r <= pos(x)[0] + 1 for x in z.mdc.get(c, {}))
                if ok and len(t) > 12:
                    vistos.setdefault(t, (c, a))
        for t, (c, a) in list(vistos.items())[:4]:
            z.si(f'{a}: «{t[:280]}»', 'equipo', [c])

    # -------------------------------------------------- transversales
    def _fte(self):
        """FTE promedio por perfil: ¿cambio real, reparto entre perfiles parecidos o error de la curva?"""
        z = Cambio(DM, 'resumen_fte', 'FTE promedio por perfil en los 5 años')
        info, netos = {}, {}
        for c, p in self.p.items():
            fa = {r: sum(curva(p['A'], r)) / MESES for r in filas_dim(p['A'])}
            fb = {r: sum(curva(p['B'], r)) / MESES for r in filas_dim(p['B'])}
            et = {r: tuple(str(val(p['B'], DM, f'{x}{r}') or '').strip().lower() for x in 'DEC') for r in fb}
            netos[c] = (sum(fa.values()), sum(fb.values()))
            info[c] = (fa, fb) + reparto(fa, fb, et)
        sobra_en = collections.Counter((r, round(d, 2)) for x in info.values() for r, d in x[3].items())
        for c, (fa, fb, pares, sobra, neto) in info.items():
            B = self.p[c]['B']
            cambiaron = {f'V{r}' for r in fa if abs(fa[r] - fb.get(r, 0)) > 0.01}
            if not cambiaron:
                continue
            z.mdc[c] = {f'V{r}': (None, round(fa[int(r)], 4), None, round(fb.get(int(r), 0), 4)) for r in (a[1:] for a in cambiaron)}
            malas = self.malas_fte.get(c, set())
            limpios = [p for p in pares if p[0] not in malas and p[1] not in malas]
            for r, s, q, por in limpios[:4]:
                z.si(f'Reparto de {n_txt(q)} FTE entre {por}: baja «{etiqueta(B, DM, r)}» (fila {r}) y sube «{etiqueta(B, DM, s)}» '
                     f'(fila {s}); el total no cambia', mdc=[c])
            for r, s, q, por in limpios:
                self.fte_de[c, r] = (False, f'Reparto: {n_txt(q)} FTE pasan a «{etiqueta(B, DM, s)}» (fila {s})')
                self.fte_de[c, s] = (False, f'Reparto: {n_txt(q)} FTE vienen de «{etiqueta(B, DM, r)}» (fila {r})')
            comun = [r for r, d in sobra.items() if r not in malas and sobra_en[(r, round(d, 2))] * 2 > len(self.codes)]
            self.fte_de.update({(c, r): (False, 'Mismo ajuste en la mayoría de los MdC') for r in comun})
            if comun:
                z.si(f'Mismo ajuste en la mayoría de los MdC: {self._filas_txt(B, fa, fb, comun)}')
            arrastre = [r for r in fa if f'V{r}' in cambiaron and r in malas]
            self.fte_de.update({(c, r): (True, 'El mes 1 ya no coincide con la cantidad del perfil y arrastra todos los meses') for r in arrastre})
            if arrastre:
                z.no(f'{plural(len(arrastre), "perfil cambia", "perfiles cambian")} por el mes 1, que ya no coincide con la cantidad: '
                     f'{self._filas_txt(B, fa, fb, arrastre)}. El total pasa de {n_txt(netos[c][0])} a {n_txt(netos[c][1])} FTE',
                     c, [f'V{r}' for r in arrastre], 'alta')
            resto = [r for r in sobra if r not in malas and r not in comun]
            con_cant = [r for r in resto if not _igual(val(self.p[c]['A'], DM, f'H{r}'), val(B, DM, f'H{r}'))]
            self.fte_de.update({(c, r): (False, 'Cambió la cantidad del perfil') for r in con_cant})
            if con_cant:
                z.si(f'Cambió la cantidad del perfil: {self._filas_txt(B, fa, fb, con_cant)}', mdc=[c])
            resto = [r for r in resto if r not in con_cant]
            corr = [r for r in resto if r in self.corrido[c]]
            self.fte_de.update({(c, r): (False, 'Se realinearon sus columnas (estaban corridas 4 a la izquierda)') for r in corr})
            if corr:
                z.si(f'El promedio de {plural(len(corr), "perfil", "perfiles")} se mueve porque se realinearon sus columnas', mdc=[c])
            resto = [r for r in resto if r not in corr]
            self.fte_de.update({(c, r): (True, 'Cambiaron los meses solo en este MdC, sin que cambie su cantidad') for r in resto})
            if len(resto) == 1:
                r = resto[0]
                xa, xb = curva(self.p[c]['A'], r), curva(B, r)
                m = next((i for i in range(MESES) if abs(xa[i] - xb[i]) > 1e-9), 0)
                z.no(f'Cambió la curva solo en este MdC y los demás no lo tienen: fila {r} «{etiqueta(B, DM, r)}», desde el mes {m + 1} pasa de '
                     f'{n_txt(xa[m])} a {n_txt(xb[m])} FTE', c, [f'V{r}'], 'media')
            elif resto:
                z.no(f'{plural(len(resto), "perfil cambia", "perfiles cambian")} solo en este MdC sin que cambie su cantidad: '
                     f'{self._filas_txt(B, fa, fb, resto)}', c, [f'V{r}' for r in resto], 'media')
        if z.mdc:
            z.que = 'FTE promedio: ' + '; '.join(f'{NOMBRE[c]} {n_txt(a)} → {n_txt(b)}' for c, (a, b) in netos.items() if c in z.mdc)
            self.cambios.append(z)
        self.netos = netos

    @staticmethod
    def _filas_txt(B, fa, fb, rs):
        rs = sorted(rs, key=lambda r: -abs(fb.get(r, 0) - fa.get(r, 0)))
        return lista([f'fila {r} «{etiqueta(B, DM, r)}» {n_txt(fa.get(r, 0))} → {n_txt(fb.get(r, 0))}' for r in rs], 3)

    def _errores(self):
        for c, p in self.p.items():
            for h, er in p['errores'].items():
                z = next((x for x in self.cambios if x.hoja == h and x.clave == 'errores'), None)
                if z is None:
                    z = Cambio(h, 'errores', 'Errores de Excel nuevos')
                    self.cambios.append(z)
                z.mdc[c] = {a: (None, va, None, vb) for a, va, vb in er}
                z.no(f'{plural(len(er), "celda da", "celdas dan")} ahora error ({lista(sorted({x[2] for x in er}))}) en {rangos([x[0] for x in er], 3)}',
                     c, [x[0] for x in er], 'alta')

    def _vinculos(self):
        """¿A qué versión apuntan los vínculos entre MdC?"""
        z = Cambio('Vínculos entre MdC', 'archivos', 'Archivos a los que apuntan las fórmulas')
        detalle = []
        for c, p in self.p.items():
            ua, ub = p['vinculos']
            if not ua and not ub:
                continue
            if ua != ub:
                z.mdc[c] = {}
            propio = margen_nombre(self.archivos[1].get(c))
            viejos = {f: n for f, n in ub.items() if n > ua.get(f, 0) and (
                'old' in f.lower() or (propio and margen_nombre(f) and margen_nombre(f) != propio))}
            if viejos:
                z.mdc.setdefault(c, {})
                z.no(f'Más celdas que antes leen una versión vieja: {lista([f"{nombre_vinculo(f)} ({n} celdas, antes {ua.get(f, 0)})" for f, n in sorted(viejos.items(), key=lambda t: -t[1])])}',
                     c, (), 'alta' if sum(viejos.values()) > 20 else 'media')
            if ub:
                detalle.append(f'{NOMBRE[c]} lee {lista([nombre_vinculo(f) for f, _n in sorted(ub.items(), key=lambda t: -t[1])], 2)}')
        if z.mdc:
            z.que = '; '.join(detalle[:6])
            igual = collections.defaultdict(list)
            for c, p in self.p.items():
                propio = margen_nombre(self.archivos[1].get(c))
                for f, n in p['vinculos'][1].items():
                    if n <= p['vinculos'][0].get(f, 0) and propio and margen_nombre(f) not in (None, propio):
                        igual[nombre_vinculo(f)].append(c)
            for n, cs in sorted(igual.items(), key=lambda t: -len(t[1]))[:3]:
                z.si(f'{nombres(cs)}: {"sigue" if len(cs) == 1 else "siguen"} leyendo {n}, igual que en la ronda anterior')
            z.si('Ningún otro MdC pasó a leer una versión más vieja que antes')
            self.cambios.append(z)

    def _precio(self):
        """Precio por línea: ✓ si sigue a FTE, tasas, costos y margen; ▲ si no, o si la causa ya es una alerta."""
        z = Cambio(PR, 'precio', 'Precio por línea de servicio (H16:H25)')
        dif = collections.defaultdict(dict)
        for c, fs in self.lineas.items():
            for f in fs:
                dif[f['linea']][c] = f['d']
        for c, fs in self.lineas.items():
            mov = [f for f in fs if abs(f['d']) >= 0.002]
            if not mov:
                continue
            B = self.p[c]['B']
            fila = {str(val(B, PR, f'B{16 + k}') or '').strip(): 16 + k for k in range(10)}
            z.mdc[c] = {f'H{fila[f["linea"]]}': (None, f['a'], None, f['b']) for f in mov if f['linea'] in fila}
            malas = collections.Counter(str(val(B, DM, f'C{r}') or '').strip() for r in self.malas_fte.get(c, ()))
            bien = []
            for f in sorted(mov, key=lambda f: -abs(f['b'] - f['a'])):
                total = f['b'] - f['a']
                por = causa_txt(f['partes'], total, f['a'])
                otros = [d for k, d in dif[f['linea']].items() if k != c]
                med = statistics.median(otros) if len(otros) >= 2 else 0
                lejos = len(otros) >= 2 and abs(f['d'] - med) > 0.10 and abs(f['d']) > abs(med)
                txt = f'«{f["linea"][:38]}» {pct(f["d"])}' + (f' por {por}' if por else '')
                celda = [f'H{fila[f["linea"]]}'] if f['linea'] in fila else []
                f['estado'] = 'ok'
                if malas.get(f['linea']) and f['partes'] and abs(f['partes']['FTE']) > 0.3 * abs(total) and abs(f['d']) > 0.01:
                    z.no(f'{txt}: los FTE vienen del mes 1 que no coincide con la cantidad', c, celda, 'alta')
                    f['estado'] = 'alerta'
                elif lejos:
                    z.no(f'{txt}; en los demás MdC esta línea cambia {pct(med)}', c, celda, 'alta')
                    f['estado'] = 'alerta'
                elif f['explicado'] is False and abs(f['d']) > 0.03:
                    z.no(f'{txt}: FTE, tasas, costos y margen no alcanzan a explicarlo', c, celda, 'media')
                    f['estado'] = 'alerta'
                else:
                    bien.append(txt)
            if bien:
                z.si(f'{NOMBRE[c]}: {lista(bien, 3)}', mdc=[c])
        if z.mdc:
            self.cambios.append(z)

    def _fees(self):
        """Tarifa del año 1 de cada servicio en el bloque propio de cada MdC."""
        fees, dif = {}, collections.defaultdict(dict)
        for c, p in self.p.items():
            if c not in BLOQUE:
                continue
            h, r0, r1 = BLOQUE[c]
            fs = []
            for r in range(r0, r1 + 1):
                a, b = val(p['A'], h, f'H{r}'), val(p['B'], h, f'H{r}')
                if not es_num(a) or not es_num(b) or not a:
                    continue
                rfp, perfil = str(val(p['B'], h, f'D{r}') or ''), str(val(p['B'], h, f'E{r}') or '')
                k = f'{rfp}|{perfil}'.lower()
                fs.append({'fila': r, 'rfp': rfp, 'perfil': perfil[:70], 'servicio': str(val(p['B'], h, f'C{r}') or '')[:60],
                           'a': a, 'b': b, 'd': b / a - 1, 'k': k, 'fte_a': val(p['A'], h, f'G{r}'), 'fte_b': val(p['B'], h, f'G{r}')})
                dif[k][c] = b / a - 1
            fees[c] = fs
        z = Cambio(TAR, 'tarifas', 'Tarifa del año 1 por servicio')
        for c, fs in fees.items():
            mov = [f for f in fs if abs(f['d']) >= 0.002]
            if mov:
                z.mdc[c] = {f'H{f["fila"]}': (None, f['a'], None, f['b']) for f in mov}
            lejos, normales = [], []
            for f in fs:
                otros = [d for k, d in dif[f['k']].items() if k != c]
                med = statistics.median(otros) if len(otros) >= 2 else None
                f['otros'] = med
                raro = abs(f['d'] - med) > 0.10 if med is not None else abs(f['d']) > 0.25
                f['estado'] = 'alerta' if raro and abs(f['d']) > max(0.05, abs(med or 0)) else 'ok'
                (lejos if f['estado'] == 'alerta' else normales).append(f)
            if lejos:
                lejos.sort(key=lambda f: -abs(f['d'] - (f['otros'] or 0)))
                z.no(f'{NOMBRE[c]}: ' + lista([f'{f["rfp"]} {pct(f["d"])}' + (f' (en los demás {pct(f["otros"])})' if f['otros'] is not None else '')
                                               for f in lejos], 4), c, [f'H{f["fila"]}' for f in lejos], 'alta')
            mn = [f['d'] for f in normales if abs(f['d']) >= 0.002]
            if mn:
                z.si(f'{NOMBRE[c]}: {plural(len(mn), "tarifa se mueve", "tarifas se mueven")} entre {pct(min(mn))} y {pct(max(mn))}, '
                     f'como en los demás MdC o dentro de lo normal', mdc=[c])
        if z.mdc:
            self.cambios.append(z)
        return fees

    def _anexo(self):
        """El Anexo de la ronda nueva contra el bloque de cada MdC."""
        self.estado_anexo = None
        X = self.anexo[1]
        if not X:
            return
        z = Cambio('Anexo 7', 'cuadre', 'Tarifas del Anexo contra cada MdC')
        for c, p in self.p.items():
            if c not in BLOQUE:
                continue
            h, r0, r1 = BLOQUE[c]
            mal = []
            for r in range(r0, r1 + 1):
                for col in 'HJLNP':
                    a, b = val(X, h, f'{col}{r}'), val(p['B'], h, f'{col}{r}')
                    if es_num(b) and abs(num(a) - b) > max(0.01, 1e-4 * abs(b)):
                        mal.append(f'{col}{r}')
            z.mdc[c] = {}
            if mal:
                z.no(f'{NOMBRE[c]}: {plural(len(mal), "tarifa del Anexo no coincide", "tarifas del Anexo no coinciden")} con el MdC ({h} {rangos(mal, 2)})',
                     c, mal, 'alta')
            else:
                z.si(f'{NOMBRE[c]}: las tarifas del Anexo son las del MdC', mdc=[c])
        self.cambios.append(z)

    # -------------------------------------------------- cierre
    def _cerrar(self, z):
        n = sum(len(e) for e in z.mdc.values())
        if not z.que:
            cl = collections.Counter(clase(x[0], x[2]) for e in z.mdc.values() for x in e.values())
            unir = {'tt': 'texto', '-t': 'texto', 't-': 'texto', 'nt': 'texto', 'ft': 'texto', 'tn': '-n', 'tf': '-f'}
            tot = collections.Counter()
            for k, v in cl.items():
                tot[unir.get(k, k)] += v
            pal = {'texto': 'texto', 'nf': 'número → fórmula', 'fn': 'fórmula → número', 'nn': 'número nuevo', 'ff': 'fórmula cambiada',
                   '-n': 'dato agregado', '-f': 'fórmula agregada', 'f-': 'fórmula borrada',
                   'n-': 'dato borrado', 'vinculo': 'vínculo cambiado'}
            if z.clave in ('precio', 'tarifas'):
                z.que = f'{plural(n, "valor se mueve", "valores se mueven")} en {plural(len(z.mdc), "MdC", "MdC")}'
            elif z.clave == 'errores':
                z.que = plural(n, 'celda con error', 'celdas con error')
            elif z.clave == 'cuadre':
                z.que = 'Se comparan los años 1 a 5 de cada servicio'
            else:
                z.que = f'{plural(n, "celda", "celdas")}: ' + ', '.join(f'{pal.get(k, "otros")} {n_txt(v)}' for k, v in tot.most_common(3))
        con_razon = {m for o in z.ok for m in (o['mdc'] or self.codes)}
        ya = {m for x in z.alertas for m in x['mdc']}
        sueltos = [c for c, e in z.mdc.items() if e and c not in con_razon and c not in ya]
        if sueltos:
            if z.hoja == DM and z.clave in ('mes1', 'curva', 'fte'):
                z.si('El efecto en personas se explica en «FTE promedio por perfil»', mdc=sueltos)
            else:
                z.no('No se encontró el motivo del cambio', sueltos, (), 'media')

    def resultado(self):
        codes = self.codes
        mdcs = []
        for c, p in self.p.items():
            A, B = p['A'], p['B']
            anios = lambda H: [round(sum(x), 2) for x in zip(*[por_anio(curva(H, r)) for r in filas_dim(H)])] or [0] * 5  # noqa: E731
            cf = lambda H: [sum(num(val(H, CF, f'{gl(k)}32')) for k in range(12 + 12 * i, 24 + 12 * i)) for i in range(5)]   # noqa: E731
            pa, pb = num(val(A, PR, 'H27')), num(val(B, PR, 'H27'))
            partes = collections.Counter()
            for f in self.lineas[c]:
                partes.update(f['partes'] or {'otros': f['b'] - f['a']})
            mdcs.append({'code': c, 'name': NOMBRE.get(c, c), 'a': self.archivos[0].get(c), 'b': self.archivos[1].get(c),
                         'precio_a': pa, 'precio_b': pb, 'd': pb / pa - 1 if pa else None,
                         'margen_a': val(A, CF, 'D20'), 'margen_b': val(B, CF, 'D20'),
                         'fte_a': anios(A), 'fte_b': anios(B), 'cash_a': cf(A), 'cash_b': cf(B),
                         'oneshot_a': sum(num(val(A, CR, f'D{r}')) for r in range(229, 239)),
                         'oneshot_b': sum(num(val(B, CR, f'D{r}')) for r in range(229, 239)),
                         'partes': {k: round(v) for k, v in partes.items()},
                         'porque': causa_txt(dict(partes), pb - pa, pa) if pa and abs(pb - pa) > 0.0005 * pa else '',
                         'alertas': sum(1 for z in self.cambios for x in z.alertas if c in x['mdc']),
                         'editadas': sum(len(e) for e in p['ed'].values()), 'recalculadas': sum(p['recalc'].values()),
                         'hojas_nuevas': p['hojas_nuevas'], 'hojas_quitadas': p['hojas_quitadas'],
                         'lineas': self.lineas[c]})
        notas, vistas = [], set()
        for c, p in self.p.items():
            for h, cs in p['com'].items():
                for a, t in cs.items():
                    if t not in vistas and len(t) > 12:
                        vistas.add(t)
                        notas.append({'mdc': c, 'hoja': h, 'celda': a, 'texto': t[:600]})
        datos = [z.dato(codes) for z in self.cambios]
        return {'titulares': titulares(datos, len(codes)), 'version': VERSION, 'rondas': list(self.rondas), 'mdcs': mdcs, 'cambios': datos,
                'fees': {c: [{k: v for k, v in f.items() if k != 'k'} for f in fs] for c, fs in self.fees.items()},
                'notas_equipo': notas[:80], 'n_notas': len(notas), 'anexo': bool(self.anexo[1]), 'ediciones': self.ediciones,
                'n_ok': sum(d['estado'] == 'ok' for d in datos), 'n_alerta': sum(d['estado'] != 'ok' for d in datos)}

    def celdas(self, tope=1500):
        """{id del cambio: {code: [[celda, concepto, contA, valA, contB, valB, ¿alerta?]]}} para ver el detalle."""
        out = {}
        for z in self.cambios:
            d = {}
            mal = collections.defaultdict(set)
            for x in z.alertas:
                for m in x['mdc']:
                    mal[m] |= set(x['celdas'])
            for c in set(z.mdc) | set(mal):
                e = dict(z.mdc.get(c, {}))
                for a in mal[c] - set(e):                 # celdas que debieron cambiar y siguen igual
                    if z.hoja in CLAVE and c in self.p:
                        ca, va = self.p[c]['A'].get(z.hoja, {}).get(a, (None, None))
                        cb, vb = self.p[c]['B'].get(z.hoja, {}).get(a, (None, None))
                        e[a] = (ca, va, cb, vb)
                H = self.p[c]['B'] if c in self.p else {}
                et = {}
                fs = []
                for a in sorted(e, key=lambda a: (a not in mal[c], pos(a)))[:tope]:
                    r = pos(a)[0]
                    if r not in et:
                        et[r] = etiqueta(H, z.hoja, r, c)
                    ca, va, cb, vb = e[a]
                    fs.append([a, et[r], formula_corta(ca), va, formula_corta(cb), vb, int(a in mal[c])])
                if fs:
                    d[c] = {'n': len(e), 'filas': fs}
            out[f'{z.hoja}|{z.clave}'] = d
        return out


def titulares(cambios, k):
    """Lo principal en pocas frases: lo que hay que revisar (primero la causa, después su efecto) y lo que ya se entiende."""
    def juntar(xs):                                       # mismo tipo de aviso en varios MdC = una sola frase
        out = collections.OrderedDict()
        for x in xs:
            g = out.setdefault(re.sub(r'\d+', '#', x['texto'])[:20], {**x, 'mdc': set(), 'n': 0})
            g['mdc'] |= set(x['mdc'] or [])
            g['n'] += 1
        for g in out.values():
            g['mdc'] = sorted(g['mdc'], key=_orden)
            if g['n'] > 1 and 'nivel' in g:
                g['texto'] = f'{g["texto"]} (es el caso de {NOMBRE.get(g["de"], g["de"])}; los otros son parecidos)'
        return list(out.values())
    ficha = lambda z: {'id': z['id'], 'hoja': z['hoja'], 'zona': z['zona']}      # noqa: E731
    rev = []
    for i, z in enumerate(cambios):
        for j, g in enumerate(juntar([{**x, 'de': x['mdc'][0]} for x in z['alertas']])[:3]):
            rev.append((g['nivel'] != 'alta', z['derivado'], not z['principal'], i, j, {**ficha(z), **{q: g[q] for q in ('mdc', 'texto', 'nivel')}}))
    revisar = [x[-1] for x in sorted(rev, key=lambda t: t[:5])[:9]]
    clave = ('Misma corrección', 'No se perdió', 'pasaron a ser')
    flojo = ('Son textos', 'Mismo dato', 'Meses sin', 'Queda escrito')
    bien = []
    for z in sorted((z for z in cambios if z['razones'] and not z['derivado']),
                    key=lambda z: (not z['principal'], -sum(bool(v) for v in z['por_mdc'].values()), -sum(z['celdas'].values()))):
        g = max(juntar(z['razones']), key=lambda o: (any(x in o['texto'] for x in clave), not o['texto'].startswith(flojo), len(o['mdc'] or range(k))))
        if z['alertas'] and g['texto'].startswith(flojo):
            continue
        if len(bien) < 7 and (not g['mdc'] or len(g['mdc']) * 2 >= k):
            bien.append({**ficha(z), 'mdc': g['mdc'], 'texto': g['texto']})
    return {'revisar': revisar, 'entendido': bien}


def _clave_orden(k):
    orden = ['resumen_fte', 'fte', 'mes1', 'curva', 'trans', 'tasa', 'sal', 'linea', 'cant', 'precio', 'imp', 'mes', 'tarifas', 'fee']
    return (orden.index(k) if k in orden else 50, int(k[1:]) if re.fullmatch(r'f\d+', k) else 0, k)


if __name__ == '__main__':                                # python -m app.comparativa a.xlsx b.xlsx
    print({h: len(e) for h, e in comparar_par(leer_libro(sys.argv[1], 'a.pkl'), leer_libro(sys.argv[2], 'b.pkl'))['ed'].items()})
