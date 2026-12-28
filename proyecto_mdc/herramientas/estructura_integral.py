"""Estructura del Dimensionamiento del Integral (T123) medida contra el del Independiente, fila por fila y por tramo.

Hasta el 28-12-2026 la app usaba una lista fija de filas «corridas 4 columnas» (revisar_libro.T123_CORRIDAS). Con los
archivos de la Ronda 3 corregidos esa lista ya no describía nada: el Integral estaba alineado y la palanca FTE
escribía en columnas equivocadas. Aquí la correspondencia se mide con los datos:

- Cada celda se reduce a su «forma»: fórmula en referencias relativas (R1C1, así «=U5» en V5 y «=V5» en W5 son la
  misma; las referencias a otra hoja quedan tal cual), número, texto o matricial. Los valores no importan: cada MdC
  tiene los suyos. Misma forma = 1 punto; mismo tipo (dos fórmulas distintas, dos números…) = medio punto.
- Por fila y por tramo de columnas (M:V, W:CC, CD en adelante) se busca el corrimiento k (−6..+6) con el que el
  Integral calza mejor con el Indep: la celda del Indep en la columna c corresponde a la del Integral en c + k.
  Las columnas hasta la L (perfil, FTE, sueldos) se consideran alineadas, como siempre.
- k = 0 cuando el Indep y el Integral calzan sin correr; otro k solo si calza claramente mejor que sin correr.
  Si nada calza o hay dos corrimientos igual de buenos, la correspondencia queda **sin demostrar** (None): quien
  escribe en esas celdas debe bloquear, no adivinar.

Sin dependencias: recibe {celda: contenido} de cada hoja. Lo usan la app (palancas, propagación, Traer fórmulas) y
las herramientas revisar_libro / propagar_cambios.
"""
import re

COL_M = 13
TRAMOS = (('M:V', 13, 22), ('W:CC', 23, 81), ('CD+', 82, None))       # None = hasta la última columna con datos
K_MAX = 6
CALCE_MIN = 0.5            # sin correr, al menos la mitad de las celdas del tramo con la misma forma
DESCALCE_MAX = 0.5         # otro corrimiento debe dejar como mucho la mitad de los descalces que sin correr…
CELDAS_MIN = 3             # …y calzar al menos 3 celdas más (las fórmulas «= mes anterior» calzan con cualquier k:
                           #  deciden las celdas ancla, como el valor del año en las columnas verdes)

_DIR = re.compile(r'([A-Z]+)(\d+)$')
# Solo las referencias a la misma hoja pasan a relativas: «LS1!G246» apunta a otra hoja y no se mueve si se corre la
# fila; «LS1!» es el nombre de la hoja, no una celda.
_REF = re.compile(r"(?<![A-Za-z_\d.!$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_!])")
_LIBRO = re.compile(r'\[[^\]]*\]')


def ncol(letras):
    n = 0
    for ch in letras:
        n = n * 26 + ord(ch) - 64
    return n


def _rc(f, r, c):
    """Fórmula en referencias relativas a su celda: «=Q5*2» en S5 queda «=R[0]C[-2]*2». Sin vínculos ni comillas."""
    f = _LIBRO.sub('[x]', f.replace("'", '')).upper()

    def rep(m):
        cc, rr = ncol(m.group(2)), int(m.group(4))
        if cc > 16384:
            return m.group(0)
        return (f'R{rr}' if m.group(3) else f'R[{rr - r}]') + (f'C{cc}' if m.group(1) else f'C[{cc - c}]')
    return _REF.sub(rep, f)


def forma(v, r, c):
    if v is None or v == '':
        return None
    if isinstance(v, dict):
        return ('A',)
    if isinstance(v, str) and v.startswith('='):
        return ('F', _rc(v, r, c))
    if isinstance(v, bool):
        return ('T',)
    if isinstance(v, (int, float)):
        return ('N',)
    return ('T',)


def _por_celda(hoja):
    out = {}
    for a, v in (hoja or {}).items():
        m = _DIR.match(a)
        if not m:
            continue
        r, c = int(m.group(2)), ncol(m.group(1))
        f = forma(v, r, c)
        if f is not None:
            out[(r, c)] = f
    return out


class Estructura:
    """Resultado de medir(): por fila, el corrimiento de cada tramo. k(fila, col) en columnas del Indep;
    k_integral(fila, col) en columnas del Integral. None = correspondencia sin demostrar."""

    def __init__(self, por_fila, tramos):
        self.por_fila = por_fila           # {fila: {tramo: (k | None, calce, nota)}}
        self.tramos = tramos               # [(nombre, c0, c1)]

    def _tramo(self, col):
        return next((t for t in self.tramos if t[1] <= col <= t[2]), None)

    def k(self, fila, col):
        """Corrimiento de la celda del Indep (fila, col) en el Integral: está en col + k. None = sin demostrar."""
        if col < COL_M:
            return 0
        t = self._tramo(col)
        if t is None:
            return None
        return self.por_fila.get(fila, {}).get(t[0], (0,))[0]

    def k_integral(self, fila, col):
        """Para una celda del Integral (fila, col): su corrimiento respecto del Indep, o None si no se sabe."""
        if col < COL_M:
            return 0
        fila_m = self.por_fila.get(fila)
        if not fila_m:
            return 0 if self._tramo(col) else None       # fila sin datos en ninguno de los dos: nada que correr
        propio = self._tramo(col)
        if propio and fila_m.get(propio[0], (0,))[0] is None:
            return None
        ks = {k for (nombre, c0, c1) in self.tramos for k in [fila_m.get(nombre, (0,))[0]]
              if k is not None and c0 <= col - k <= c1}
        return ks.pop() if len(ks) == 1 else None

    def alineada(self):
        return all(k == 0 for f in self.por_fila.values() for k, *_ in f.values())

    def resumen(self):
        corridas, sin = {}, []
        for fila, ts in sorted(self.por_fila.items()):
            for nombre, (k, _calce, nota) in ts.items():
                if k is None:
                    sin.append([fila, nombre, nota])
                elif k:
                    corridas.setdefault(nombre, {}).setdefault(k, []).append(fila)
        return {'filas': len(self.por_fila), 'alineada': self.alineada(), 'corridas': corridas, 'sin_demostrar': sin}

    def texto(self):
        r = self.resumen()
        if r['alineada']:
            return f'Integral alineado con el Indep en las {r["filas"]} filas del Dimensionamiento.'
        bien = sum(1 for f in self.por_fila.values() if all(k == 0 for k, *_ in f.values()))
        partes = [f'{bien} de {r["filas"]} filas alineadas con el Indep']
        for nombre, ks in r['corridas'].items():
            for k, filas in sorted(ks.items()):
                partes.append(f'{nombre} corrido {k:+d} col. en {len(filas)} fila(s) ({_rangos(filas)})')
        if r['sin_demostrar']:
            filas = sorted({f for f, *_ in r['sin_demostrar']})
            partes.append(f'sin correspondencia demostrada en {len(filas)} fila(s) ({_rangos(filas)})')
        return 'Integral: ' + '; '.join(partes) + '.'


def _rangos(filas):
    out, ini, ant = [], None, None
    for f in sorted(filas):
        if ini is None:
            ini = ant = f
        elif f == ant + 1:
            ant = f
        else:
            out.append(f'{ini}' if ini == ant else f'{ini}-{ant}')
            ini = ant = f
    if ini is not None:
        out.append(f'{ini}' if ini == ant else f'{ini}-{ant}')
    return ', '.join(out[:8]) + (' …' if len(out) > 8 else '')


def _medir_tramo(A, B, fila, c0, c1):
    calce = {}
    for k in range(-K_MAX, K_MAX + 1):
        s = n = 0
        for c in range(c0, c1 + 1):
            a, b = A.get((fila, c)), B.get((fila, c + k))
            if a is None and b is None:
                continue
            n += 1
            s += 1 if a == b else 0.5 if a and b and a[0] == b[0] else 0    # misma forma, o al menos el mismo tipo
        calce[k] = (s / n if n else None, s, n)
    if not calce[0][2] and not any(x[2] for x in calce.values()):
        return 0, None, 'vacío'
    r0 = calce[0][0] or 0
    mejor = max((x[0] or 0) for x in calce.values())
    cand = [k for k, x in calce.items() if (x[0] or 0) >= mejor - 1e-9]
    if 0 in cand:
        return (0, r0, 'alineado') if r0 >= CALCE_MIN else (None, r0, 'no calza con el Indep')
    k = cand[0]
    falla0, fallak = calce[0][2] - calce[0][1], calce[k][2] - calce[k][1]
    if len(cand) == 1 and fallak <= DESCALCE_MAX * falla0 and calce[k][1] - calce[0][1] >= CELDAS_MIN:
        return k, mejor, f'calza corrido {k:+d}'
    return None, mejor, 'dos corrimientos posibles' if len(cand) > 1 else 'corrimiento dudoso'


def medir(dim_indep, dim_integral):
    """dim_*: {celda: contenido} del Dimensionamiento de cada MdC. -> Estructura."""
    A, B = _por_celda(dim_indep), _por_celda(dim_integral)
    ultima = max([c for _, c in A] + [c for _, c in B] + [TRAMOS[-1][1]])
    tramos = [(n, c0, c1 if c1 else ultima) for n, c0, c1 in TRAMOS]
    filas = sorted({r for r, c in A if c >= COL_M} | {r for r, c in B if c >= COL_M})
    por_fila = {}
    for fila in filas:
        por_fila[fila] = {}
        for nombre, c0, c1 in tramos:
            k, calce, nota = _medir_tramo(A, B, fila, c0, c1)
            por_fila[fila][nombre] = (k, calce, nota)
    return Estructura(por_fila, tramos)
