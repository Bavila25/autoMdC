"""Una sola regla para llevar un cambio del origen (el Indep) a los otros MdC.

La usan los dos caminos de propagación:
- «Cambios automáticos» (mdc_studio/app/paquete.py): lo editado en el Registro del Indep;
- vista Libro y propagar_cambios.py: el Indep contra su línea base.

Para cada celda que cambió en el origen y cada destino:
1. La hoja tiene que existir en el destino (si no: «sin hoja»).
2. Identidad estructural (Calce): la fila y la columna del destino tienen que ser las mismas que las del origen. No
   basta con la dirección: si en el destino una tabla bajó 6 filas, la celda A223 del destino es otra cosa que la del
   origen aunque por casualidad tenga el mismo valor. Si no se demuestra: SIN_CALCE (no se escribe; se informa el motivo).
   El Dimensionamiento del Integral se mide aparte, por tramos (estructura_integral): su caso es otro.
3. Si el destino ya tiene el valor nuevo: YA_IGUAL.
4. Si el destino tenía lo que el origen tenía antes del cambio (estaba en sincronía con él): SE_PROPAGA.
5. Si no: CONFLICTO (valor propio del escenario: no se toca; el usuario puede forzarlo a mano).

Identidad de una fila (lo mismo para una columna, con filas y columnas cambiadas):
- Cada celda se reduce a su firma: un texto (sin mayúsculas ni espacios de más) o una fórmula en referencias relativas
  (R1C1). Los números no cuentan: cada MdC tiene los suyos y no dicen nada de la estructura.
- Los textos (rótulos de fila, encabezados de columna) definen la identidad: si la fila del origen tiene textos, se
  mide solo con ellos. Las fórmulas deciden solo cuando no hay textos: un MdC puede tener en el mismo perfil fórmulas
  propias (Bloques en su Dimensionamiento) o valores donde el Indep tiene «= mes anterior» (las columnas verdes del
  año), y eso es contenido del escenario, no otra fila.
- Se cuenta cuántas de esas firmas de la fila del origen están en la fila r + k del destino, para k entre −6 y +6.
- Calza si sin correr (k = 0) coincide al menos la mitad, o si coincide algo y nada la contradice (en las demás
  posiciones el destino tiene valores en vez de fórmulas), y ningún otro k es claramente mejor. Corrida si otro k único
  deja como mucho la mitad de los descalces y coincide en al menos 3 firmas más, o en todas (una fila con solo su
  rótulo y una fórmula: el rótulo 2 filas más abajo es evidencia suficiente). Si no, sin calce.
- Un tramo de la fila (firmas a ≤ 2 columnas entre sí) que en el destino quedó vacío y aparece entero en otra fila es
  un bloque que se movió, aunque el rótulo de la fila siga en su lugar: también es sin calce para las celdas del tramo.
- Una fila sin firmas en el origen (solo números o vacía), o cuyo destino no tiene nada en esas posiciones (valores
  donde el origen tiene fórmulas: falta de evidencia, no evidencia en contra), se decide por sus vecinas: calza solo si
  las filas medibles más cercanas arriba y abajo (hasta 6) calzan las dos. Si no: ambigua, no se escribe.
- Medido en los archivos de la Ronda 3 (28-12-2026): el 99,7 % de las filas y columnas de cada MdC calzan con el Indep;
  no calzan, p. ej., PARAMETERS 223-227 en tres combinaciones (una tabla 6 filas más abajo) y parte del
  Dimensionamiento de Bloques.

Sin dependencias de la app: recibe {celda: contenido} de cada hoja (el ORIGINAL o la línea base: la estructura no
cambia con las ediciones de valores).
"""
import re

from estructura_integral import _rc, ncol

SE_PROPAGA = 'se propaga'
YA_IGUAL = 'ya estaba igual'
CONFLICTO = 'conflicto: valor propio del escenario'
SIN_CALCE = 'sin calce: no es la misma fila o columna que en el origen (manual)'
SIN_HOJA = 'sin hoja en el destino'

K_MAX = 6
CALCE_MIN = 0.5
DESCALCE_MAX = 0.5
CELDAS_MIN = 3
VECINAS = 6

_DIR = re.compile(r'([A-Z]+)(\d+)$')


def firma(v, r, c):
    """Lo que dice de la estructura una celda: un texto o la forma de una fórmula. None = no dice nada (número, vacío)."""
    if v is None or v == '':
        return None
    if isinstance(v, dict):
        return ('A',)
    if isinstance(v, str) and v.startswith('='):
        return ('F', _rc(v, r, c))
    if isinstance(v, str):
        t = ' '.join(v.split()).lower()
        return ('S', t) if t else None
    return None


_FIRMAS = {}                                               # una sola copia de cada firma (las fórmulas copiadas hacia
                                                           # abajo dan la misma firma miles de veces)


def lineas(hoja):
    """{celda: contenido} -> {fila: {columna: firma}}. Las columnas las arma Calce cuando las necesita."""
    if len(_FIRMAS) > 500_000:
        _FIRMAS.clear()
    filas = {}
    for a, v in (hoja or {}).items():
        m = _DIR.match(a)
        if not m:
            continue
        r, c = int(m.group(2)), ncol(m.group(1))
        f = firma(v, r, c)
        if f is not None:
            filas.setdefault(r, {})[c] = _FIRMAS.setdefault(f, f)
    return filas


def _medir(sig, destino):
    """Una línea del origen (sig {posición: firma}) contra el destino (destino(k): la línea corrida k en el destino).
    -> ('calza'|'corrida'|'sin_calce', k) o None si no hay evidencia (ni en el origen ni en contra en el destino)."""
    if not sig:
        return None
    sig = {p: f for p, f in sig.items() if f[0] == 'S'} or sig      # los rótulos definen la identidad
    n = len(sig)
    sc = {}
    for k in range(-K_MAX, K_MAX + 1):
        dl = destino(k)
        sc[k] = sum(1 for p, f in sig.items() if dl.get(p) == f) if dl else 0
    s0, mejor = sc[0], max(sc.values())
    ks = [k for k, s in sc.items() if s == mejor]
    if len(ks) == 1 and ks[0] != 0 and (n - mejor) <= DESCALCE_MAX * (n - s0) and (mejor - s0 >= CELDAS_MIN or mejor == n):
        return ('corrida', ks[0])
    d0 = destino(0) or {}
    contra = sum(1 for p, f in sig.items() if p in d0 and d0[p] != f)   # firmas distintas en la misma posición
    if s0 >= CALCE_MIN * n or (s0 and not contra):
        return ('calza', 0)                                # lo que falta en el destino (valores) no es evidencia en contra
    if not contra:
        return None                                        # el destino no tiene nada ahí: sin evidencia, deciden las vecinas
    return ('sin_calce', None)


class Calce:
    """Identidad estructural entre una hoja del origen y la misma hoja del destino. origen y destino: lo que devuelve
    lineas() de cada una. motivo(r, c) -> None si la celda (r, c) es la misma en los dos; si no, el porqué.
    Las columnas se arman solo las que se miden y viven lo que vive el Calce (una propagación): guardarlas siempre
    duplicaba la memoria de las firmas."""

    def __init__(self, origen, destino):
        self.o, self.d = origen, destino
        self._memo = {}
        self._col = ({}, {})

    def _sig(self, filas, eje, L):
        if eje == 0:
            return filas.get(L) or {}
        cache = self._col[0 if filas is self.o else 1]
        if L not in cache:
            cache[L] = {r: fr[L] for r, fr in filas.items() if L in fr}
        return cache[L]

    def _linea(self, eje, L):
        clave = (eje, L)
        if clave not in self._memo:
            self._memo[clave] = _medir(self._sig(self.o, eje, L), lambda k: self._sig(self.d, eje, L + k))
        return self._memo[clave]

    def linea(self, eje, L):
        """eje 0 = fila, 1 = columna. -> (estado, k) con estado calza | corrida |
        sin_calce | ambigua."""
        x = self._linea(eje, L)
        if x is not None:
            return x
        arriba = next((x for i in range(L - 1, max(0, L - VECINAS - 1), -1) for x in [self._linea(eje, i)] if x), None)
        abajo = next((x for i in range(L + 1, L + VECINAS + 1) for x in [self._linea(eje, i)] if x), None)
        if arriba and abajo and arriba[0] == abajo[0] == 'calza':
            return 'calza', 0
        if (arriba and arriba[0] == 'calza' and abajo is None) or (abajo and abajo[0] == 'calza' and arriba is None):
            return 'calza', 0                              # al borde de la tabla: la única vecina con evidencia calza
        return 'ambigua', None

    def bloque_movido(self, eje, L, pos):
        """¿El tramo de la línea L donde está pos (firmas a ≤ 2 posiciones entre sí) se movió entero en el destino? Solo
        cuando en el destino esas posiciones quedaron vacías y el tramo aparece en otra línea: un bloque de fórmulas
        que bajó 6 filas (PARAMETERS 223-227 en las combinaciones). Si en el destino hay otra cosa en esas posiciones,
        es contenido propio del escenario y manda el rótulo de la línea. -> k o None"""
        sig = self._sig(self.o, eje, L)
        if not sig:
            return None
        tramos, actual = [], []
        for p in sorted(sig):
            if actual and p - actual[-1] > 3:
                tramos.append(actual)
                actual = []
            actual.append(p)
        tramos.append(actual)
        tramo = next((t for t in tramos if t[0] - 2 <= pos <= t[-1] + 2), None)
        if not tramo:
            return None
        clave = ('b', eje, L, tramo[0])
        if clave not in self._memo:
            d0 = self._sig(self.d, eje, L)
            k_mov = None
            if not any(p in d0 for p in tramo):            # nada en esas posiciones del destino
                sc = {}
                for k in range(-K_MAX, K_MAX + 1):
                    if k:
                        dk = self._sig(self.d, eje, L + k)
                        sc[k] = sum(1 for p in tramo if dk.get(p) == sig[p])
                mejor = max(sc.values())
                ks = [k for k, v in sc.items() if v == mejor]
                if len(ks) == 1 and (mejor == len(tramo) or mejor >= max(CELDAS_MIN, CALCE_MIN * len(tramo))):
                    k_mov = ks[0]
            self._memo[clave] = k_mov
        return self._memo[clave]

    def motivo(self, r, c):
        for eje, L, nombre, pos in ((0, r, 'fila', c), (1, c, 'columna', r)):
            estado, k = self.linea(eje, L)
            if estado == 'calza':
                k = self.bloque_movido(eje, L, pos)
                if k:
                    return f'el bloque de la {nombre} donde está la celda está corrido {k:+d} en el destino'
                continue
            if estado == 'corrida':
                return f'la {nombre} está corrida {k:+d} en el destino'
            if estado == 'ambigua':
                if self._sig(self.o, eje, L) and not self._sig(self.d, eje, L):
                    return f'la {nombre} tiene textos o fórmulas en el origen y en el destino está vacía'
                return f'la {nombre} no tiene textos ni fórmulas que la identifiquen y sus vecinas no calzan'
            return f'la {nombre} del destino no es la del origen'
        return None

    def motivo_celda(self, a):
        m = _DIR.match(a)
        return self.motivo(int(m.group(2)), ncol(m.group(1))) if m else 'celda inválida'


def mismo_numero(a, b):
    """Dos números que solo difieren en el último bit (2e-16 en PRICING!L203 entre el Indep y los Bloques) son el
    mismo valor: el que no lo vea así marca conflicto donde no lo hay. Igualdad numérica de los dos caminos."""
    return (isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool)
            and not isinstance(b, bool) and abs(a - b) <= 1e-12 * max(1, abs(a)))


def decidir(antes, ahora, actual, igual, motivo_calce=None):
    """La regla. antes: los valores del origen con los que el destino estaba en sincronía (la línea base, o el original
    y los valores intermedios del Registro); ahora: el valor nuevo; actual: el del destino hoy."""
    if motivo_calce:
        return SIN_CALCE
    if igual(actual, ahora):
        return YA_IGUAL
    if any(igual(actual, a) for a in antes):
        return SE_PROPAGA
    return CONFLICTO
