"""«Qué se editó» de la Comparativa: servicios, perfiles e ítems de costo, uno por uno y por su nombre.

Las filas de las dos rondas se emparejan por lo que son (servicio, perfil y nivel; torre e ítem), no por su número: si se
insertó una fila, las demás siguen siendo las mismas. De cada uno se dice qué se agregó, quitó, renombró o editó, con su
antes y después, en qué MdC, y si se entiende:
  ✓  quedó igual en todos los MdC que lo llevan, se repartió entre perfiles parecidos, o sigue a otra hoja por fórmula.
  ▲  falta en algún MdC, cambió el nombre o el nivel pero no su salario ni su tarifa, o es un dato que ya está por revisar
     en la tabla de cambios.
Recibe el Analisis ya corrido (comparativa.py). No escribe nada en los MdC.
"""
import collections
import difflib
import re
import unicodedata

from . import comparativa as K
from .comparar import _igual

DM, CR, PR, TAR = K.DM, K.CR, K.PR, K.TAR
FILAS_CR = range(7, 228)
TIPOS = ('servicio', 'perfil', 'item')
ORDEN_ACC = {'quitado': 0, 'agregado': 1, 'cambiado': 2, 'editado': 3}


def llano(v):
    """Texto comparable: sin tildes, mayúsculas, signos ni espacios de más."""
    t = unicodedata.normalize('NFKD', str(v if v is not None else '')).encode('ascii', 'ignore').decode().lower()
    return re.sub(r'[^a-z0-9]+', ' ', t).strip()


def corto(v, n=60):
    """Primer renglón del texto: los ítems traen la ficha técnica completa debajo."""
    t = re.split(r'[\r\n●]', str(v if v is not None else '').strip())[0]
    t = re.sub(r'\s+', ' ', t).strip(' :-')
    return t if len(t) <= n else t[:n - 1].rstrip() + '…'


def antes_despues(a, b):
    """Los dos textos en corto; si el primer renglón es igual, solo el trozo que cambió."""
    x, y = (re.sub(r'\s+', ' ', str(v if v is not None else '')).strip() for v in (a, b))
    if not x or not y or corto(a) != corto(b):
        return corto(a) or '(vacío)', corto(b) or '(vacío)'
    i = 0
    while i < min(len(x), len(y)) and x[i] == y[i]:
        i += 1
    i = x.rfind(' ', 0, i) + 1
    return tuple(('…' if i else '') + t[i:i + 60] + ('…' if len(t) > i + 60 else '') for t in (x, y))


# ------------------------------------------------------------------ emparejar filas
def emparejar(A, B):
    """A, B: [(fila, clave, grupo, nombre)]. -> [(fila A o None, fila B o None)] en el orden de B.
    Iguales primero; lo que queda, por nombre parecido dentro del mismo grupo; después, por estar en el mismo lugar."""
    ka, kb = [x[1] for x in A], [x[1] for x in B]
    pares, sa, sb = [], [], []
    for op, i0, i1, j0, j1 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        if op == 'equal':
            pares += [(A[i0 + n][0], B[j0 + n][0]) for n in range(i1 - i0)]
            continue
        xs, ys = A[i0:i1], B[j0:j1]
        if len(xs) == len(ys):                            # mismo hueco y misma cantidad: se editó la fila
            pares += [(x[0], y[0]) for x, y in zip(xs, ys)]
        else:
            sa += xs
            sb += ys
    cand = []
    for x in sa:
        for y in sb:
            if x[1] == y[1]:                              # la misma, cambiada de lugar
                cand.append((2, x, y))
            elif x[2] == y[2]:
                q = difflib.SequenceMatcher(None, x[3], y[3]).ratio()
                if q >= 0.6:
                    cand.append((q, x, y))
    ya = set()
    for _q, x, y in sorted(cand, key=lambda t: (-t[0], abs(t[1][0] - t[2][0]))):
        if ('a', x[0]) not in ya and ('b', y[0]) not in ya:
            ya |= {('a', x[0]), ('b', y[0])}
            pares.append((x[0], y[0]))
    pares += [(x[0], None) for x in sa if ('a', x[0]) not in ya]
    pares += [(None, y[0]) for y in sb if ('b', y[0]) not in ya]
    return sorted(pares, key=lambda p: (p[1] if p[1] is not None else p[0], p[1] is None))


class _Ficha:
    """Un servicio, perfil o ítem con lo que le pasó en cada MdC."""
    def __init__(self, tipo, nombre, donde, hoja, zona):
        self.tipo, self.nombre, self.donde, self.hoja, self.zona = tipo, nombre, donde, hoja, zona
        self.mdc = {}                                     # code -> {'filas': (ra, rb), 'campos': {campo: (a, b, texto a, texto b)}}
        self.estado, self.alertas, self.razones, self.peso = {}, [], [], 0

    def nota(self, code, mal, texto, grupo=None):
        """grupo: la misma razón dicha sin el detalle de esta fila, para juntar las que se repiten."""
        xs = self.alertas if mal else self.razones
        self.estado[code] = 'alerta' if mal or self.estado.get(code) == 'alerta' else 'ok'
        for x in xs:
            if x['texto'] == texto:
                if code not in x['mdc']:
                    x['mdc'] = sorted(x['mdc'] + [code], key=K._orden)
                return
        xs.append({'texto': texto, 'mdc': [code], 'grupo': grupo or texto})


class Ediciones:
    def __init__(self, an):
        self.an, self.codes = an, an.codes
        self.marcadas = collections.defaultdict(dict)     # (code, hoja) -> {celda: (alerta, cambio)}
        for z in an.cambios:
            for x in z.alertas:
                for c in x['mdc']:
                    for a in x['celdas']:
                        self.marcadas[c, z.hoja].setdefault(a, (x, z))
        self.fichas, self.total = [], {t: set() for t in TIPOS}

    def correr(self):
        self._perfiles()
        self._items()
        self._servicios()
        self._lineas()
        out = {t: [] for t in TIPOS}
        for f in self.fichas:
            d = self._dato(f)
            if d:
                out[f.tipo].append(d)
        for t, xs in out.items():
            xs.sort(key=lambda d: (d['estado'] != 'alerta', ORDEN_ACC[d['accion']], -d['peso']))
        self._avisar(out)
        self._revisar_dobles(out)
        todos = [d for t in TIPOS for d in out[t]]
        return {**out, 'total': {t: len(self.total[t]) for t in TIPOS}, 'n_alerta': sum(d['estado'] == 'alerta' for d in todos),
                'n': len(todos), 'frases': {t: self._frase(t, out[t]) for t in TIPOS},
                'grupos': {t: self._grupos(t, out[t]) for t in TIPOS}}

    @staticmethod
    def _revisar_dobles(out):
        """«Está entre las celdas marcadas» sobra si ya se dijo algo más preciso de los mismos MdC."""
        for xs in out.values():
            for d in xs:
                vago = [x for x in d['alertas'] if x['texto'].startswith('Está entre')]
                for x in vago:
                    otros = {m for y in d['alertas'] if y not in vago for m in y['mdc']}
                    if set(x['mdc']) <= otros:
                        d['alertas'].remove(x)

    @staticmethod
    def _grupos(tipo, xs):
        """Lo mismo en 3 o más filas = una frase arriba: «45 perfiles: la tarifa era fórmula y ahora es un número»."""
        g = collections.OrderedDict()
        for d in xs:
            for estado, notas in (('alerta', d['alertas']), ('ok', d['razones'])):
                for x in notas:
                    q = g.setdefault((estado, x['grupo']), {'estado': estado, 'texto': x['grupo'], 'mdc': set(), 'filas': [], 'nombres': []})
                    q['mdc'] |= set(x['mdc'])
                    if d['id'] not in q['filas']:
                        q['filas'].append(d['id'])
                        q['nombres'].append(d['nombre'])
        out = [{'id': f'edg|{tipo}|{llano(q["texto"])[:80]}', 'estado': q['estado'], 'texto': q['texto'], 'mdc': sorted(q['mdc'], key=K._orden),
                'n': len(q['filas']), 'nombres': q['nombres'][:3]} for q in g.values() if len(q['filas']) >= 3]
        al = sorted((q for q in out if q['estado'] == 'alerta'), key=lambda q: -q['n'])
        return al + sorted((q for q in out if q['estado'] == 'ok'), key=lambda q: -q['n'])[:3]

    # -------------------------------------------------- común
    def _filas(self, tipo, hoja, zona, leer, filas, nombre, donde):
        """Arma las fichas de un tipo. leer(H, r) -> (clave, grupo, nombre llano) o None si la fila no es de ese tipo."""
        por_clave = collections.OrderedDict()
        for c in self.codes:
            A, B = self.an.p[c]['A'], self.an.p[c]['B']
            xs = [[(r, *k) for r in filas(c, H) for k in [leer(c, H, r)] if k] for H in (A, B)]
            vistas = collections.Counter()
            clave = {('a', x[0]): x[1] for x in xs[0]} | {('b', x[0]): x[1] for x in xs[1]}
            for ra, rb in emparejar(*xs):
                k = clave['a', ra] if ra is not None else clave['b', rb]
                vistas[k] += 1
                kk = (k, vistas[k])                       # dos filas iguales en un MdC = la primera, la segunda…
                if rb is not None and hoja != PR:         # las líneas de PRICING no son servicios cotizables
                    self.total[tipo].add(kk)
                f = por_clave.get(kk)
                if not f:
                    H, r = (A, ra) if ra is not None else (B, rb)
                    f = por_clave[kk] = _Ficha(tipo, nombre(c, H, r), donde(c, H, r), hoja, zona)
                f.mdc[c] = {'filas': (ra, rb), 'campos': collections.OrderedDict()}
        self.fichas += por_clave.values()
        return por_clave.values()

    def _campo(self, f, c, campo, a, b, ta=None, tb=None):
        if ta is None:
            ta, tb = antes_despues(a, b) if isinstance(a, str) or isinstance(b, str) else (K.n_txt(a), K.n_txt(b))
        if ta == tb and not isinstance(a, str):
            ta, tb = K.n_txt(a, 4), K.n_txt(b, 4)
        f.mdc[c]['campos'][campo] = (a, b, ta, tb)

    def _textos(self, f, c, hojas, cols):
        """Campos de texto: {campo: columna}."""
        (ra, rb), p = f.mdc[c]['filas'], self.an.p[c]
        for campo, col in cols.items():
            a, b = K.val(p['A'], hojas, f'{col}{ra}'), K.val(p['B'], hojas, f'{col}{rb}')
            if str(a or '').strip() != str(b or '').strip():
                self._campo(f, c, campo, str(a or ''), str(b or ''))

    def _coherente(self, f, campo, que, genero='o'):
        """¿El cambio quedó igual en todos los MdC que llevan la ficha? Solo se reclama a los que partían del mismo dato."""
        con = [c for c in f.mdc if campo in f.mdc[c]['campos']]
        if not con:
            return
        llevan = [c for c in f.mdc if None not in f.mdc[c]['filas']]
        dato = {c: f.mdc[c]['campos'][campo][:2] if c in con else (f.mdc[c].setdefault('fijo', {}).get(campo),) * 2 for c in llevan}
        norm = {c: tuple(llano(v) if isinstance(v, str) else v for v in d) for c, d in dato.items()}
        iguales = lambda x, y: x == y or _igual(x, y)                                       # noqa: E731
        juntos = lambda *xs: K.nombres(sorted(xs, key=K._orden))                             # noqa: E731
        for c in con:
            b = norm[c][1]
            como = [o for o in llevan if o != c and iguales(norm[o][1], b)]
            atras = [o for o in llevan if o not in con and iguales(norm[o][0], norm[c][0]) and not iguales(norm[o][1], b)]
            distinto = [o for o in con if o != c and iguales(norm[o][0], norm[c][0]) and not iguales(norm[o][1], b)]
            antes = [o for o in como if o not in con]     # ya lo tenían: este se puso al día
            if antes and len(llevan) > 1:
                f.nota(c, False, f'{que[0].upper()}{que[1:]} quedó igual que en {K.nombres(antes)}', f'{que[0].upper()}{que[1:]} quedó igual que en otros MdC que ya lo tenían así')
            elif len(llevan) == 1:
                f.nota(c, False, f'Cambió {que}; es el único MdC que se compara con este dato')
            elif not atras and not distinto:
                f.nota(c, False, f'{que[0].upper()}{que[1:]} quedó igual en todos los MdC que lo llevan' if len(como) == len(llevan) - 1 else
                       f'{que[0].upper()}{que[1:]} ya era distint{genero} en este MdC y se actualizó')
            elif len(como) * 2 >= len(llevan) - 1 and como:
                f.nota(c, False, f'{que[0].upper()}{que[1:]} cambió igual en {juntos(c, *como)}')
                for o in atras + distinto:
                    f.nota(o, True, f'{que[0].upper()}{que[1:]} cambió en {juntos(c, *como)} y aquí {"no" if o in atras else "quedó distint" + genero}',
                           f'{que[0].upper()}{que[1:]} cambió en otros MdC y aquí no quedó igual')
            elif not any(sum(iguales(norm[p][1], norm[o][1]) for p in llevan) * 2 >= len(llevan) for o in distinto):   # si no, ya se dijo desde los otros
                f.nota(c, True, f'{que[0].upper()}{que[1:]} {"quedó en 0" if b == 0 else "cambió"} solo en {juntos(c, *como)}; en {juntos(*atras, *distinto)} '
                                f'{"sigue como antes" if atras and not distinto else "no quedó igual"}')

    def _marca(self, f, c, hoja, celdas):
        """Si alguna de sus celdas ya está con ▲ en la tabla de cambios, la ficha también."""
        m = self.marcadas.get((c, hoja), {})
        for a in celdas:
            if a in m:
                x, z = m[a]
                f.ver = z
                filas = {K.pos(q)[0] for q in x['celdas']}
                if len(filas) <= 2:
                    f.nota(c, True, x['texto'])
                else:
                    f.nota(c, True, f'Está entre las celdas marcadas ▲ en «{z.titulo}»')
                return True
        return False

    # -------------------------------------------------- perfiles (Dimensionamiento)
    def _perfiles(self):
        v = lambda H, a: K.val(H, DM, a)                                                     # noqa: E731

        def leer(c, H, r):
            g, n = llano(f'{v(H, f"C{r}") or ""}|{v(H, f"D{r}") or ""}'), llano(v(H, f'E{r}'))
            return (f'{g}|{n}|{llano(v(H, f"G{r}"))}', g, n)
        fichas = self._filas('perfil', DM, 'txt', leer, lambda c, H: K.filas_dim(H),
                             lambda c, H, r: ' · '.join(x for x in (corto(v(H, f'E{r}'), 70), corto(v(H, f'G{r}'), 14)) if x),
                             lambda c, H, r: corto(v(H, f'D{r}') or v(H, f'C{r}'), 50))
        for f in fichas:
            for c, m in f.mdc.items():
                (ra, rb), A, B = m['filas'], self.an.p[c]['A'], self.an.p[c]['B']
                ca, cb = (K.curva(H, r) if r else [0] * K.MESES for H, r in ((A, ra), (B, rb)))
                pa, pb = sum(ca) / K.MESES, sum(cb) / K.MESES
                f.peso = max(f.peso, abs(pb - pa))
                if not ra or not rb:
                    self._campo(f, c, 'FTE promedio', pa, pb)
                    continue
                self._textos(f, c, DM, {'Perfil': 'E', 'Nivel': 'G', 'Servicio': 'D', 'Línea': 'C'})
                ta, tb = K.col_tasa(A, ra), K.col_tasa(B, rb)
                nums = {'Salario': (f'I{ra}', f'I{rb}'), 'Prestación alimentaria': (f'J{ra}', f'J{rb}'),
                        'Tarifa actual': (f'{K.gl(ta)}{ra}', f'{K.gl(tb)}{rb}'), 'Tarifa nueva': (f'{K.gl(ta + 1)}{ra}', f'{K.gl(tb + 1)}{rb}')}
                for campo, (x, y) in nums.items():
                    a, b = K.num(v(A, x)), K.num(v(B, y))
                    m.setdefault('fijo', {})[campo] = b
                    if abs(a - b) > 0.005:
                        self._campo(f, c, campo, a, b)
                        if K.es_f(K.con(A, DM, x)) and not K.es_f(K.con(B, DM, y)):
                            f.nota(c, True, f'{"El" if campo == "Salario" else "La"} {campo.lower()} era fórmula y ahora es un número escrito a mano')
                ha, hb = K.num(v(A, f'H{ra}')), K.num(v(B, f'H{rb}'))
                if abs(ha - hb) > 1e-6:
                    self._campo(f, c, 'Cantidad', ha, hb)
                if max(abs(x - y) for x, y in zip(ca, cb)) > 0.005:
                    fijo = ha and hb and all(abs(y - x * hb / ha) < 0.01 or abs(y - x - hb + ha) < 0.01 for x, y in zip(ca, cb)) and abs(ha - hb) > 1e-6
                    if not fijo:                          # si no, la cantidad ya lo dice
                        self._campo(f, c, 'Meses', pa, pb, *self._tramos(ca, cb))
            self._rampa(f)
            self._identidad(f, 'perfil', ('Perfil', 'Nivel', 'Servicio', 'Línea'))
            for campo, q in (('Salario', 'el salario'), ('Prestación alimentaria', 'la prestación alimentaria'),
                             ('Tarifa actual', 'la tarifa actual'), ('Tarifa nueva', 'la tarifa nueva')):
                self._coherente(f, campo, q, 'a' if q.startswith('la') else 'o')
            for c, m in f.mdc.items():
                self._cambio_de_perfil(f, c)
                if {'Cantidad', 'Meses'} & set(m['campos']) and None not in m['filas']:
                    self._fte(f, c)

    def _rampa(self, f):
        """FTE de los meses −3 a −1 (transición)."""
        for c, m in f.mdc.items():
            (ra, rb), p = m['filas'], self.an.p[c]
            if not ra or not rb:
                continue
            xs = [[K.num(K.val(p[q], DM, f'{K.gl(K.col_tasa(p[q], r) + k)}{r}')) for k in (2, 3, 4)] for q, r in (('A', ra), ('B', rb))]
            if max(abs(x - y) for x, y in zip(*xs)) > 0.005:
                self._campo(f, c, 'Transición (meses −3, −2 y −1)', None, None, *(' / '.join(K.n_txt(x) for x in q) + ' FTE' for q in xs))
                if not self._marca(f, c, DM, [f'{x}{rb}' for x in 'STU']):
                    f.nota(c, False, 'Se ajustó la rampa de transición')

    @staticmethod
    def _tramos(a, b):
        """Curva mensual en palabras: «3 desde el mes 37» -> «2 desde el mes 37»."""
        t = []
        for i, (x, y) in enumerate(zip(a, b)):
            if abs(x - y) <= 0.005:
                continue
            if t and t[-1][1] == i and abs(t[-1][2] - x) < 0.005 and abs(t[-1][3] - y) < 0.005:
                t[-1][1] = i + 1
            else:
                t.append([i, i + 1, x, y])
        if len(t) == 1:
            i, j, x, y = t[0]
            cu = '' if j - i == K.MESES else f' (mes {j})' if j - i == 1 else f' (meses {i + 1} a {j})'
            return f'{K.n_txt(x)} FTE', f'{K.n_txt(y)} FTE{cu}'
        n = sum(j - i for i, j, _x, _y in t)
        dec = 2 if abs(sum(a) - sum(b)) / K.MESES >= 0.005 else 3
        return f'{K.n_txt(sum(a) / K.MESES, dec)} FTE en promedio', f'{K.n_txt(sum(b) / K.MESES, dec)} FTE en promedio (cambian {n} meses)'

    def _cambio_de_perfil(self, f, c):
        """Otro nombre o nivel con el mismo salario y la misma tarifa: hay que preguntar."""
        cs = f.mdc[c]['campos']
        otro = [x for x in ('Perfil', 'Nivel') if x in cs and llano(cs[x][0]) != llano(cs[x][1])]
        if otro and not {'Salario', 'Tarifa actual', 'Tarifa nueva'} & set(cs):
            q = 'el nombre y el nivel' if len(otro) == 2 else 'el nombre' if otro[0] == 'Perfil' else 'el nivel'
            f.nota(c, True, f'Cambió {q} del perfil, pero no su salario ni su tarifa')

    def _fte(self, f, c):
        ra, rb = f.mdc[c]['filas']
        mal, texto = (self.an.fte_de.get((c, rb)) if ra == rb else None) or (None, None)
        A, B = self.an.p[c]['A'], self.an.p[c]['B']
        fuera = lambda H, r: abs(K.curva(H, r)[0] - K.num(K.val(H, DM, f'H{r}'))) > 0.01                # noqa: E731
        if texto:
            f.nota(c, mal, texto)
        elif K.curva(A, ra)[0] != K.curva(B, rb)[0] and fuera(B, rb) and not fuera(A, ra):
            f.nota(c, True, 'El mes 1 ya no coincide con la cantidad del perfil')
        elif self._marca(f, c, DM, [f'V{rb}', f'H{rb}'] + [f'{K.gl(k)}{rb}' for k in range(23, 82)]):
            pass
        elif 'Cantidad' in f.mdc[c]['campos']:
            f.nota(c, False, 'Cambió la cantidad del perfil y los meses la siguen')
        else:
            f.nota(c, False, 'Se movieron los meses; el promedio de los 5 años casi no cambia')

    # -------------------------------------------------- ítems (Costos Relacionados)
    def _items(self):
        v = lambda H, a: K.val(H, CR, a)                                                     # noqa: E731

        def leer(c, H, r):
            if not isinstance(v(H, f'D{r}'), str) or not v(H, f'D{r}').strip():
                return None
            g, n = llano(f'{v(H, f"B{r}") or ""}|{v(H, f"C{r}") or ""}'), llano(v(H, f'D{r}'))
            return (f'{g}|{n}|{llano(v(H, f"H{r}"))}', g, n)
        fichas = self._filas('item', CR, 'txt', leer, lambda c, H: FILAS_CR, lambda c, H, r: corto(v(H, f'D{r}'), 80),
                             lambda c, H, r: corto(v(H, f'C{r}') or v(H, f'B{r}'), 50))
        costo = lambda H, r: sum(K.num(v(H, f'{K.gl(k)}{r}')) for k in range(21, 85)) if r else 0   # noqa: E731  one shot + meses −3 a 60
        for f in fichas:
            for c, m in f.mdc.items():
                (ra, rb), A, B = m['filas'], self.an.p[c]['A'], self.an.p[c]['B']
                m['costo'] = (costo(A, ra), costo(B, rb))
                if not ra or not rb:
                    self._campo(f, c, 'Costo en 5 años', *m['costo'])
                    f.peso = max(f.peso, abs(m['costo'][1] - m['costo'][0]))
                    continue
                self._textos(f, c, CR, {'Ítem': 'D', 'Tipo de cobro': 'H', 'Torre': 'C', 'Línea': 'B'})
                for campo, col in (('Precio USD', 'E'), ('Precio S/', 'F'), ('Precio EUR', 'G')):
                    a, b = v(A, f'{col}{ra}'), v(B, f'{col}{rb}')
                    m.setdefault('fijo', {})[campo] = K.num(b)
                    if abs(K.num(a) - K.num(b)) > 0.005:
                        self._campo(f, c, campo, K.num(a), K.num(b), K.n_txt(a), K.n_txt(b))
                tocada = [x for x in 'LMNOP' if not _igual(K.sin_vinculo(K.con(A, CR, f'{x}{ra}')), K.sin_vinculo(K.con(B, CR, f'{x}{rb}')))]
                qa, qb = ([K.num(v(H, f'{x}{r}')) for x in 'LMNOP'] for H, r in ((A, ra), (B, rb)))
                if tocada and max(abs(x - y) for x, y in zip(qa, qb)) > 0.005:   # si nadie tocó la celda, solo se recalculó
                    self._cantidad(f, c, qa, qb, tocada, rb)
                if m['campos']:
                    f.peso = max(f.peso, abs(m['costo'][1] - m['costo'][0]))
            self._identidad(f, 'ítem', ('Ítem', 'Tipo de cobro', 'Torre', 'Línea'))
            for campo in ('Precio USD', 'Precio S/', 'Precio EUR'):
                self._coherente(f, campo, 'el precio')
            self._mismo_criterio(f)

    def _cantidad(self, f, c, qa, qb, tocada, rb):
        plano = lambda q: max(q) - min(q) < 0.005                                            # noqa: E731
        if plano(qa) and plano(qb):
            t = [K.n_txt(q[0]) + ' por año' for q in (qa, qb)]
        else:
            t = [K.n_txt(sum(q)) + ' en 5 años' for q in (qa, qb)]
            if t[0] == t[1]:
                t = [' / '.join(K.n_txt(x) for x in q) for q in (qa, qb)]
        self._campo(f, c, 'Cantidad', sum(qa), sum(qb), *t)
        f.mdc[c]['anios'] = [[round(x, 4) for x in q] for q in (qa, qb)]
        self._marca(f, c, CR, [f'{x}{rb}' for x in 'LMNOP'])
        ra, A, B = f.mdc[c]['filas'][0], self.an.p[c]['A'], self.an.p[c]['B']
        x = next((x for x in tocada if K.es_f(K.con(B, CR, f'{x}{rb}'))), tocada[0])
        a, b = K.con(A, CR, f'{x}{ra}'), K.con(B, CR, f'{x}{rb}')
        corta = lambda q: K.formula_corta(q)[:70]                                            # noqa: E731
        if K.es_f(b):
            f.nota(c, False, f'La fórmula pasó de «{corta(a)}» a «{corta(b)}» ({x}{rb})' if K.es_f(a) else
                   f'Dejó de estar escrita a mano: ahora es «{corta(b)}» ({x}{rb})',
                   'Se corrigió la fórmula de la cantidad' if K.es_f(a) else 'La cantidad dejó de estar escrita a mano: ahora es fórmula')
        elif K.es_f(a):
            f.nota(c, True, f'Era fórmula y ahora es un número escrito a mano ({x}{rb})', 'La cantidad era fórmula y ahora es un número escrito a mano')
        else:
            otros = [o for o in f.mdc if o != c and f.mdc[o]['filas'][1] and all(
                _igual(K.val(self.an.p[o]['B'], CR, f'{y}{f.mdc[o]["filas"][1]}'), K.val(B, CR, f'{y}{rb}')) for y in tocada)]
            if otros or len(f.mdc) == 1:
                f.nota(c, False, 'Cantidad escrita a mano' + (f', igual que en {K.nombres(otros)}' if otros else ''),
                       'Cantidad escrita a mano, igual en varios MdC')
            else:
                f.nota(c, True, 'Cantidad escrita a mano solo en este MdC')

    def _mismo_criterio(self, f):
        """La cantidad se calculaba igual en varios MdC y en unos cambió la fórmula y en otros no."""
        que = {}                                          # code -> [(antes, ahora)] de los años 1 a 5
        for c, m in f.mdc.items():
            ra, rb = m['filas']
            if ra and rb:
                que[c] = [tuple(K.sin_vinculo(K.con(self.an.p[c][q], CR, f'{x}{r}')) for q, r in (('A', ra), ('B', rb))) for x in 'LMNOP']
        for i, x in enumerate('LMNOP'):
            cambia = [c for c in que if not _igual(*que[c][i]) and K.es_f(que[c][i][1]) and 'Cantidad' in f.mdc[c]['campos']]
            queda = [c for c in que if _igual(*que[c][i]) and que[c][i][0] not in (None, '') and any(_igual(que[c][i][0], que[o][i][0]) for o in cambia)]
            if not cambia or not queda:
                continue
            lider = 'IND' in cambia or len(cambia) >= len(queda)                             # el Independiente es el maestro
            nuevo = K.formula_corta(que[cambia[0]][i][1])[:60]
            for c in queda if lider else cambia:
                viejo = que[c][i][0] if lider else que[queda[0]][i][0]
                viejo = f'«{K.formula_corta(viejo)[:60]}»' if K.es_f(viejo) else f'escrita a mano ({K.n_txt(viejo)})'
                fila = f.mdc[c]['filas'][1]
                f.nota(c, True, f'Aquí sigue {viejo} en {x}{fila}; en {K.nombres(cambia)} ahora es «{nuevo}»' if lider else
                       f'Solo cambió en {K.nombres(cambia)} ({x}{fila}); en {K.nombres(queda)} sigue {viejo}',
                       'La cantidad se calcula como antes y en otros MdC ya cambió' if lider else 'La cantidad cambió solo aquí')
            return                                        # con un año basta para explicarlo

    # -------------------------------------------------- servicios cotizables (hojas 02 a 05)
    def _servicios(self):
        hoja = {c: K.BLOQUE[c][0] for c in self.codes if c in K.BLOQUE}
        v = lambda c, H, a: K.val(H, hoja[c], a)                                             # noqa: E731

        def filas(c, H):
            if c not in hoja:
                return []
            _h, r0, r1 = K.BLOQUE[c]
            return range(r0, (r1 if c in ('B12', 'B13') else r1 + 30) + 1)                   # el de abajo puede crecer

        def leer(c, H, r):
            g, n = llano(v(c, H, f'D{r}')), llano(v(c, H, f'E{r}'))
            return (f'{g}|{n}', g, n) if g and n else None
        fichas = self._filas('servicio', TAR, 'fee', leer, filas, lambda c, H, r: corto(v(c, H, f'E{r}'), 80),
                             lambda c, H, r: ' · '.join(corto(v(c, H, f'{x}{r}'), 40) for x in 'DC' if v(c, H, f'{x}{r}')))
        for f in fichas:
            for c, m in f.mdc.items():
                (ra, rb), A, B = m['filas'], self.an.p[c]['A'], self.an.p[c]['B']
                ga, gb = (K.num(v(c, H, f'G{r}')) if r else 0 for H, r in ((A, ra), (B, rb)))
                f.peso = max(f.peso, abs(ga - gb))
                if not ra or not rb:
                    fa, fb = (v(c, H, f'H{r}') if r else None for H, r in ((A, ra), (B, rb)))
                    self._campo(f, c, 'Tarifa año 1', fa, fb, *('—' if x is None else K.n_txt(x) for x in (fa, fb)))
                    continue
                self._textos(f, c, hoja[c], {'Servicio': 'C', 'ID': 'D', 'Perfil o concepto': 'E', 'Unidad': 'F'})
                if abs(ga - gb) > 0.005:
                    self._campo(f, c, 'Dotación (FTE)', ga, gb)
                    self._dotacion(f, c, rb)
            self._identidad(f, 'servicio', ('Servicio', 'ID', 'Perfil o concepto', 'Unidad'))

    def _dotacion(self, f, c, rb):
        """La dotación sale de Dimensionamiento: si ese perfil está por revisar, esto también."""
        B = self.an.p[c]['B']
        h = K.BLOQUE[c][0]
        x = K.con(B, h, f'G{rb}')
        filas = set()
        if K.es_f(x):
            for m in K.REF.finditer(x):
                e = K._expandir(m, h)
                if e and e[0] == 'DIMENSIONAMIENTO':
                    filas |= set(range(e[1], e[2] + 1))
        malos = [r for r in sorted(filas) if (self.an.fte_de.get((c, r)) or (0,))[0]]
        if malos:
            f.nota(c, True, f'Viene de un perfil por revisar en Dimensionamiento: fila {malos[0]} «{corto(K.val(B, DM, f"E{malos[0]}"), 50)}»')
        elif K.es_f(x):
            f.nota(c, False, 'Sigue a los FTE de Dimensionamiento' if filas else 'Es fórmula: sigue a otra hoja del MdC')
        else:
            f.nota(c, True, 'La dotación está escrita a mano')

    # -------------------------------------------------- líneas de servicio (PRICING)
    def _lineas(self):
        v = lambda H, a: K.val(H, PR, a)                                                     # noqa: E731

        def leer(c, H, r):
            n = llano(v(H, f'B{r}'))
            return (n, 'linea', n) if n else None
        fichas = self._filas('servicio', PR, None, leer, lambda c, H: range(16, 26), lambda c, H, r: corto(v(H, f'B{r}'), 80),
                             lambda c, H, r: 'Línea de servicio')
        for f in fichas:
            for c, m in f.mdc.items():
                if None in m['filas']:
                    (ra, rb), p = m['filas'], self.an.p[c]
                    self._campo(f, c, 'Precio a 5 años', *(K.num(v(p[q], f'H{r}')) if r else 0 for q, r in (('A', ra), ('B', rb))))
                else:
                    self._textos(f, c, PR, {'Línea': 'B'})
            self._identidad(f, 'línea', ('Línea',))

    # -------------------------------------------------- cierre
    def _identidad(self, f, que, campos):
        """Agregado, quitado o con otro nombre: ¿lo tienen todos los MdC?"""
        genero = 'a' if que == 'línea' else 'o'
        for x, txt in ((0, 'agregó'), (1, 'quitó')):
            con = [c for c, m in f.mdc.items() if m['filas'][x] is None]
            if not con:
                continue
            sin = [c for c in f.mdc if c not in con]
            faltan = [c for c in self.codes if c not in f.mdc and (f.tipo != 'servicio' or f.hoja == PR)] if x == 0 else sin
            if len(self.codes) == 1:
                f.nota(con[0], False, f'Se {txt}; solo se compara este MdC')
            elif not faltan and not (x == 0 and sin):
                for c in con:
                    f.nota(c, False, f'Se {txt} en todos los MdC que l{genero} llevan')
            else:
                for c in con:
                    f.nota(c, True, f'Se {txt} en {K.nombres(con)}' + (f'; falta en {K.nombres(faltan)}' if faltan and x == 0 else f'; sigue en {K.nombres(sin)}' if x else ''))
        for campo in campos:
            con = [c for c in f.mdc if campo in f.mdc[c]['campos']]
            if not con:
                continue
            if all(llano(a) == llano(b) for a, b in (f.mdc[c]['campos'][campo][:2] for c in con)):
                for c in con:
                    f.nota(c, False, 'Solo se corrigió la escritura del texto')
                continue
            for c in f.mdc:                               # el dato de los que no cambiaron
                if c not in con and f.mdc[c]['filas'][1]:
                    h = K.BLOQUE[c][0] if f.hoja == TAR else f.hoja
                    f.mdc[c].setdefault('fijo', {})[campo] = str(K.val(self.an.p[c]['B'], h, f'{self._col(f, campo)}{f.mdc[c]["filas"][1]}') or '')
            self._coherente(f, campo, {'Perfil': 'el nombre', 'Ítem': 'el nombre', 'Perfil o concepto': 'el nombre', 'Nivel': 'el nivel',
                                       'Tipo de cobro': 'el tipo de cobro', 'ID': 'el ID', 'Unidad': 'la unidad', 'Torre': 'la torre',
                                       'Servicio': 'el servicio', 'Línea': 'la línea'}[campo],
                            'a' if campo in ('Unidad', 'Torre', 'Línea') else 'o')

    @staticmethod
    def _col(f, campo):
        return {'perfil': {'Perfil': 'E', 'Nivel': 'G', 'Servicio': 'D', 'Línea': 'C'},
                'item': {'Ítem': 'D', 'Tipo de cobro': 'H', 'Torre': 'C', 'Línea': 'B'},
                'servicio': {'Servicio': 'C', 'ID': 'D', 'Perfil o concepto': 'E', 'Unidad': 'F', 'Línea': 'B'}}[f.tipo][campo]

    def _dato(self, f):
        """Ficha lista para la pantalla y el Excel; None si no se editó."""
        con = [c for c in f.mdc if f.mdc[c]['campos']]
        if not con:
            return None
        sin_a, sin_b = ([c for c in con if f.mdc[c]['filas'][i] is None] for i in (0, 1))
        nombre = {'Perfil', 'Nivel', 'Servicio', 'Ítem', 'Perfil o concepto', 'Línea', 'Tipo de cobro', 'ID', 'Unidad', 'Torre'}
        cambios = collections.OrderedDict()
        for c in con:
            for campo, (a, b, ta, tb) in f.mdc[c]['campos'].items():
                g = cambios.setdefault((campo, ta, tb), {'campo': campo, 'a': ta, 'b': tb, 'mdc': [], 'd': 0})
                g['mdc'].append(c)
                if K.es_num(a) and K.es_num(b):
                    g['d'] = max(g['d'], abs(b - a))
        orden = list(dict.fromkeys(k[0] for k in cambios))
        cs = sorted(cambios.values(), key=lambda g: (orden.index(g['campo']), -len(g['mdc']), -g['d']))
        for g in cs:
            del g['d']
        for c in con:                                     # nada dicho de este MdC: se ve el cambio y no hay alarma
            f.estado.setdefault(c, 'ok')
        accion = 'quitado' if sin_b else 'agregado' if sin_a else 'cambiado' if any(
            campo in nombre and llano(a) != llano(b) for c in con for campo, (a, b, _x, _y) in f.mdc[c]['campos'].items()) else 'editado'
        ver = getattr(f, 'ver', None)
        filas = collections.OrderedDict()
        for c in f.mdc:
            if f.mdc[c]['filas'][1] or f.mdc[c]['filas'][0]:
                filas.setdefault(f.mdc[c]['filas'][1] or f.mdc[c]['filas'][0], []).append(c)
        fila = max(filas, key=lambda r: len(filas[r]))
        return {'id': f'ed|{f.tipo}|{f.hoja}|{fila}|{llano(f.nombre)[:40]}', 'tipo': f.tipo, 'accion': accion, 'nombre': f.nombre, 'donde': f.donde,
                'hoja': f.hoja, 'fila': fila if len(filas) == 1 or f.hoja != TAR else None, 'mdc': con, 'cambios': cs,
                'estado': 'alerta' if f.alertas else 'ok', 'por_mdc': {c: f.estado.get(c, '') for c in self.codes},
                'alertas': f.alertas, 'razones': f.razones, 'peso': round(f.peso, 4),
                'anios': {c: f.mdc[c]['anios'] for c in con if 'anios' in f.mdc[c]}, 'ver': f'{ver.hoja}|{ver.clave}' if ver else None,
                '_zona': f.zona}

    def _avisar(self, out):
        """Un nombre, nivel o servicio cambiado que no cuadra también pone el ▲ en su zona de la tabla."""
        zonas = {(z.hoja, z.clave): z for z in self.an.cambios}
        for t in TIPOS:
            for d in out[t]:
                z = zonas.get((d['hoja'], d.pop('_zona')))
                if not z or d['accion'] == 'editado':
                    continue
                for x in d['alertas']:
                    z.no(f'«{d["nombre"]}» ({d["donde"]}): {x["texto"]}', x['mdc'], (), 'alta')

    def _frase(self, tipo, xs):
        """«Los 77 perfiles son los mismos; cambió la cantidad o los meses de 12»."""
        uno, varios, g = {'servicio': ('servicio', 'servicios', 'o'), 'perfil': ('perfil', 'perfiles', 'o'), 'item': ('ítem', 'ítems', 'o')}[tipo]
        n = collections.Counter(d['accion'] for d in xs)
        partes = [f'{n[a]} {p if n[a] > 1 else s}' for a, s, p in (('agregado', 'agregado', 'agregados'), ('quitado', 'quitado', 'quitados'),
                                                                 ('cambiado', 'cambiado', 'cambiados')) if n[a]]
        base = ', '.join(partes) if partes else f'No se agregó, quitó ni renombró ningún {uno}'
        de_rampa = 'Transición (meses −3, −2 y −1)'
        campos = collections.Counter(c for d in xs if d['accion'] == 'editado' for c in {x['campo'] for x in d['cambios']})
        de = {de_rampa: 'transición', 'Cantidad': 'cantidad', 'Meses': 'meses', 'Dotación (FTE)': 'dotación', 'Tarifa actual': 'tarifa actual', 'Tarifa nueva': 'tarifa nueva',
              'Salario': 'salario', 'Prestación alimentaria': 'prestación alimentaria', 'Precio USD': 'precio', 'Precio S/': 'precio', 'Precio EUR': 'precio'}
        ed = collections.Counter()
        for k, v in campos.items():
            ed[de.get(k, k.lower())] += v
        return base + (f'; {K.plural(n["editado"], uno, varios)} con otro dato ({K.lista([f"{k}: {v}" for k, v in ed.most_common()], 5)})' if n['editado'] else '')
