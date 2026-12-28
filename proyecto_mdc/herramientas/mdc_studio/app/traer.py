"""Traer fórmulas de un MdC a otro, sin el portapapeles de Excel.

- previa():    qué quedaría en cada celda del destino (antes / después, con el valor estimado) y qué no se puede traer.
- aplicar():   lo mismo, al registro de cambios (una sola entrada: Ctrl+Z la deshace entera).
- reconocer(): de qué MdC salieron unos valores pegados («S/ 126.841,66»), para ofrecer sus fórmulas.

La fórmula se ADAPTA al destino, no se copia tal cual:
- referencias relativas, como al pegar en Excel;
- cada vínculo externo [n], por el archivo al que apunta: al propio destino → referencia normal; a otro MdC (aunque sea
  una versión vieja) → su archivo actual del proyecto; a un libro de apoyo → el mismo libro. Si el destino no tiene ese
  vínculo, se crea al guardar (vinculos.py);
- si en el destino esa columna lee del Indep por vínculo, la fórmula traída del Indep también queda con el vínculo.
Lo que no se puede adaptar no se trae y se dice por qué.
"""
import os
import re
import zipfile
from collections import Counter
from xml.sax.saxutils import unescape

from fastapi import APIRouter, HTTPException, Request
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
from starlette.concurrency import run_in_threadpool

from . import archivos as AR
from . import comparar as CMP
from . import vinculos as V
from . import estructura as ESTR
from .model import canon, igual, is_formula, parse_input
from .xlsx_io import ERRORS

MAX_CELDAS = 5000
MAX_RANGO = 20000                                         # celdas que se leen de un rango al estimar o guardar caché
HOJA = re.compile(r"'((?:[^']|'')+)'!|([^'!:,;\s()+\-*/^&=<>\"{}]+)!")
CELDA = re.compile(r'\$?([A-Z]{1,3})\$?(\d{1,7})')
RANGO = re.compile(r'\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?')
ENTERAS = re.compile(r'\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+')


class NoSePuede(ValueError):
    """La fórmula no se puede adaptar al destino (el mensaje dice por qué)."""


def leer_rango(t):
    m = RANGO.fullmatch(str(t or '').replace(' ', '').replace('$', '').upper())
    if not m:
        raise ValueError(f'Rango no válido: {t}')
    c0, r0 = ci(m.group(1)), int(m.group(2))
    c1, r1 = (ci(m.group(3)), int(m.group(4))) if m.group(3) else (c0, r0)
    if not r0 or not r1:
        raise ValueError(f'Rango no válido: {t}')
    return min(r0, r1), max(r0, r1), min(c0, c1), max(c0, c1)


def txt_rango(r0, r1, c0, c1):
    return f'{gl(c0)}{r0}' + ('' if (r0, c0) == (r1, c1) else f':{gl(c1)}{r1}')


def _prefijo(hoja, n=None, comillas=False):
    t = (f'[{n}]' if n else '') + hoja
    simple = re.fullmatch(r'[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*', hoja) and not re.fullmatch(r'[A-Za-z]{1,3}\d+|[RrCc]\d*', hoja)
    return f'{t}!' if simple and not comillas else "'" + t.replace("'", "''") + "'!"


def _partir(m):
    """Prefijo de hoja encontrado por HOJA -> (n del vínculo o None, hoja)."""
    p = (m.group(1) or m.group(2)).replace("''", "'")
    v = re.match(r'\[(\d+)\](.*)', p)
    return (int(v.group(1)), v.group(2)) if v else (None, p)


_nombres = {}


def nombres_definidos(path):
    m = os.path.getmtime(path)
    c = _nombres.get(path)
    if not c or c[0] != m:
        with zipfile.ZipFile(path) as z:
            wb = z.read('xl/workbook.xml').decode('utf-8')
        c = _nombres[path] = (m, {unescape(x).upper() for x in re.findall(r'<definedName\s[^>]*?\bname="([^"]+)"', wb)})
    return c[1]


class Valores:
    """Valores de hoy de los MdC del proyecto, con una sola consulta por hoja (ws.valor_actual valida el recálculo
    en cada celda: para miles de celdas es muy lento)."""

    def __init__(self, ws):
        self.ws, self.base = ws, {}

    def hoja(self, code, hoja):
        k = (code, hoja)
        if k not in self.base:
            vals, _ = self.ws._values_override(code, hoja)
            if vals is None:
                vals = {a: e[1] for a, e in (self.ws._sheet(self.ws.by_code(code), hoja) or {}).items()}
            self.base[k] = vals
        return self.base[k]

    def __call__(self, code, hoja, a):
        ed = self.ws.overlay.get((code, hoja, a))
        if ed is not None and not is_formula(ed[0]):
            return ed[0]
        return self.hoja(code, hoja).get(a)


# ====================================================================== de dónde se trae
class Fuente:
    """Un MdC del proyecto (con sus ediciones) o un libro de «Comparar» / Retirados (tal como está guardado)."""

    def __init__(self, ws, visor, fid):
        self.ws, self.fid = ws, fid
        self.path = CMP.ruta(ws, fid)
        self.file = os.path.basename(self.path)
        m = next((m for m in ws.mdcs if os.path.abspath(m['path']) == self.path), None) if fid.startswith('mdc:') else None
        self.code = m['code'] if m else None              # solo si es un MdC del proyecto
        self.escenario = self.code or AR._escenario_de(ws, self.file)
        self.datos = None if m else visor._datos(self.path)

    def hojas(self):
        if self.datos is not None:
            return list(self.datos)
        return [s for s, i in self.ws.meta.items() if self.code in i.get('present', [])]

    def contenido(self, hoja, a):
        if self.datos is None:
            return self.ws.contenido_actual(self.code, hoja, a)
        return ((self.datos.get(hoja) or {'cells': {}})['cells'].get(a) or [None])[0]


def id_de(ws, code):
    return 'mdc:' + ws.by_code(code)['file']


def fuentes(ws):
    """Libros de los que se puede traer, el Indep primero."""
    fs = [f for f in CMP.fuentes(ws) if f['tipo'] == 'mdc']
    return sorted(fs, key=lambda f: (f['grupo'] != 'En el proyecto', f['grupo'] != 'Para comparar', f['code'] != 'IND'))


# ====================================================================== adaptar una fórmula
class Adaptador:
    def __init__(self, ws, fuente, code, valores=None):
        self.ws, self.f, self.code = ws, fuente, code
        self.val = valores or Valores(ws)
        self.path = ws.by_code(code)['path']
        self.hojas = {s.upper(): s for s, i in ws.meta.items() if code in i.get('present', [])}
        self.t_ori, self.t_des = V.tabla(fuente.path), V.tabla(self.path)
        self.g_ori = V.guardados(ws, fuente.code) if fuente.code else {}
        self.g_des = V.guardados(ws, code)
        self.usados = {}                                  # n -> lo que hay que registrar (archivo, celdas que lee)
        self.n_de = {}                                    # archivo -> n en el destino
        self._pat = {}

    # ------------------------------------------------------------ vínculos
    def _de_archivo(self, nombre):
        """MdC al que corresponde un archivo: por su nombre exacto o, si es otra versión, por su escenario."""
        x = next((m['code'] for m in self.ws.mdcs if m['file'].lower() == nombre.lower()), None)
        return x or (AR._escenario_de(self.ws, nombre) if nombre.lower().startswith('mdc') else None)

    def _indice(self, archivo, destino, de):
        k = archivo.lower()
        if k not in self.n_de:
            n, nuevo = V.indice_de(self.ws, self.code, self.path, archivo)
            while nuevo and n in self.n_de.values():
                n += 1
            self.n_de[k] = n
            self.usados[n] = {'archivo': archivo, 'destino': destino, 'de': de, 'celdas': {}, 'nuevo': nuevo}
        return self.n_de[k]

    def _destino_de(self, n, hoja, notas):
        """A qué apunta en el destino el vínculo [n] del origen. -> número del vínculo, o None = el propio libro."""
        ws, info = self.ws, self.t_ori.get(n) or self.g_ori.get(n)
        nom = (info or {}).get('archivo') or ''
        if not info or V.roto(nom):
            raise NoSePuede(f'el vínculo [{n}] está roto en el origen ({nom or "sin archivo"})')
        if not hoja:
            raise NoSePuede(f'usa un nombre definido de otro libro ({nom})')
        x = self._de_archivo(nom)
        # versión vieja del mismo MdC del que se trae: en realidad leía su propio libro → aquí, el propio libro
        propio = x is not None and x == self.f.escenario and x != 'IND'
        if x == self.code or propio:
            notas.add('el vínculo pasa a leer este mismo libro')
            return None
        if x in ws.codes:
            actual = ws.by_code(x)['file']
            if x not in ws.meta.get(hoja, {}).get('present', []):
                raise NoSePuede(f'{actual} no tiene la hoja {hoja}')
            if actual.lower() != nom.lower():
                notas.add(f'vínculo actualizado: {nom} → {actual}')
            return self._indice(actual, actual, x)
        if nom.lower().startswith('mdc'):
            notas.add(f'lee un MdC que no está en el proyecto: {nom}')
        return self._indice(nom, info.get('destino') or nom, None)

    def _patron(self, hoja, a):
        """En esa columna, ¿el destino lee de otro MdC, por vínculo, lo que el origen lee en sus propias hojas? (p. ej. las
        tasas del Dimensionamiento siguen al Indep). Manda la mayoría de las celdas con la misma fórmula, hoja por hoja
        y, si de esa hoja no hay ninguna, la de toda la columna. -> función hoja -> MdC, o None = el propio libro."""
        col, r = re.fullmatch(r'([A-Z]+)(\d+)', a).groups()
        if (hoja, col) not in self._pat:
            votos = {}                                    # hoja leída -> Counter(MdC o None); '' = toda la columna
            for k in range(max(1, int(r) - 60), int(r) + 61):
                o, d = self.f.contenido(hoja, f'{col}{k}'), self.ws.contenido_actual(self.code, hoja, f'{col}{k}')
                if not (is_formula(o) and is_formula(d) and '[' not in o and canon(o) == canon(d)):
                    continue
                for m in HOJA.finditer(d):
                    n, h = _partir(m)
                    info = (self.t_des.get(n) or self.g_des.get(n)) if n else None
                    x = self._de_archivo(info.get('archivo') or '') if info else None
                    x = x if x in self.ws.codes and x != self.code else None
                    for clave in (h.upper(), ''):
                        votos.setdefault(clave, Counter())[x] += 1
            self._pat[(hoja, col)] = votos

        def de(h):
            v = self._pat[(hoja, col)].get(h.upper()) or self._pat[(hoja, col)].get('')
            return max(v, key=lambda x: (v[x], x is None)) if v else None
        return de

    # ------------------------------------------------------------ la fórmula
    def adaptar(self, hoja_o, a_o, hoja_d, a_d, f):
        """-> (fórmula para el destino, [notas]). Lanza NoSePuede."""
        if a_o != a_d:
            f = Translator(f, origin=a_o).translate_formula(a_d)
        notas, faltan = set(), set()
        patron = self._patron(hoja_d, a_o) if hoja_o == hoja_d and '!' in f and '[' not in f else lambda h: None

        def cambia(m):
            n, hoja = _partir(m)
            if n is not None:
                n = self._destino_de(n, hoja, notas)
                if n:
                    return _prefijo(hoja, n, bool(m.group(1)))
            elif re.search(r'[\\/\[]', hoja):
                raise NoSePuede(f'referencia a otro libro que no se reconoce ({hoja})')
            elif patron(hoja):
                x = patron(hoja)
                arch = self.ws.by_code(x)['file']
                notas.add(f'queda leyendo {arch}, como el resto de la columna')
                return _prefijo(hoja, self._indice(arch, arch, x), bool(m.group(1)))
            if ':' not in hoja and hoja.upper() not in self.hojas:
                raise NoSePuede(f'este MdC no tiene la hoja {hoja}')
            return _prefijo(hoja, None, bool(m.group(1)))

        tok = Tokenizer(f)
        for t in tok.items:
            if t.type != Token.OPERAND:
                continue
            if '#REF!' in t.value and t.subtype != Token.TEXT:
                raise NoSePuede('la fórmula ya está rota en el origen (#REF!)')
            if t.subtype != Token.RANGE:
                continue
            if '!' in t.value:
                t.value = HOJA.sub(cambia, t.value)
            elif not RANGO.fullmatch(t.value) and not ENTERAS.fullmatch(t.value) and '[' not in t.value \
                    and t.value.upper() not in nombres_definidos(self.path):
                faltan.add(t.value)
        if faltan:
            raise NoSePuede(f'este MdC no tiene el nombre definido {", ".join(sorted(faltan))}')
        return tok.render(), sorted(notas)

    def guardar_celdas(self, f):
        """Valores de las celdas que la fórmula lee por vínculo, para la caché del vínculo."""
        for n, hoja, a in refs(f):
            if n in self.usados:
                h = self.usados[n]['celdas'].setdefault(hoja, {})
                if a not in h:
                    h[a] = self.valor_vinculo(n, hoja, a)

    def valor_vinculo(self, n, hoja, a):
        if n in self.t_des:                               # lo que el libro ya tiene guardado: lo que usará Excel
            h = V.cache(self.path, n).get(hoja, {})
            if a in h:
                return h[a]
        u = self.usados.get(n) or self.g_des.get(n) or {}
        if u.get('de') in self.ws.codes:
            return self.val(u['de'], hoja, a)
        v = (u.get('celdas') or {}).get(hoja, {}).get(a)
        if v is not None:
            return v
        for k, info in self.t_ori.items():
            if u.get('archivo') and info['archivo'].lower() == u['archivo'].lower():
                return V.cache(self.f.path, k).get(hoja, {}).get(a)
        return None


def refs(f):
    """(n del vínculo o None, hoja o None, celda) de todo lo que lee una fórmula; los rangos, celda por celda."""
    for t in Tokenizer(f).items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        m = HOJA.match(t.value)
        (n, hoja), resto = (_partir(m), t.value[m.end():]) if m else ((None, None), t.value)
        if not RANGO.fullmatch(resto):
            continue
        r0, r1, c0, c1 = leer_rango(resto)
        if (r1 - r0 + 1) * (c1 - c0 + 1) > MAX_RANGO:
            continue
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                yield n, hoja, f'{gl(c)}{r}'


# ====================================================================== valor estimado (antes de recalcular con Excel)
class _Nose(Exception):
    """No se puede estimar aquí: lo calcula Excel."""


def _numero(v):
    if v is None:
        return 0.0
    if isinstance(v, (bool, int, float)):
        return float(v)
    raise _Nose


def _promedio(x):
    if not x:
        raise _Nose
    return sum(x) / len(x)


_AGREGADAS = {'SUM': sum, 'MAX': lambda x: max(x, default=0), 'MIN': lambda x: min(x, default=0), 'AVERAGE': _promedio}


def estimar(f, leer):
    """Valor de una fórmula de + − × ÷ ^ con SUM, MAX, MIN o AVERAGE. leer(n, hoja, celda) -> valor.
    Con cualquier otra cosa, None: la calcula Excel."""
    toks = [t for t in Tokenizer(f).items if t.type != Token.WSPACE]
    pos = 0

    def ver(k=0):
        return toks[pos + k] if pos + k < len(toks) else None

    def tomar():
        nonlocal pos
        t = ver()
        if t is None:
            raise _Nose
        pos += 1
        return t

    def celdas(t):
        cs = list(refs('=' + t.value))
        if not cs:
            raise _Nose                                   # nombre definido, columna entera…
        return [leer(*c) for c in cs]

    def expr(nivel=0):
        if nivel == 3:
            return unario()
        a = expr(nivel + 1)
        while ver() is not None and ver().type == Token.OP_IN and ver().value in (('+', '-'), ('*', '/'), ('^',))[nivel]:
            op, b = tomar().value, expr(nivel + 1)
            if op == '/' and b == 0:
                raise _Nose
            a = a + b if op == '+' else a - b if op == '-' else a * b if op == '*' else a / b if op == '/' else a ** b
        return a

    def unario():
        t = tomar()
        if t.type == Token.OP_PRE:
            x = unario()
            return -x if t.value == '-' else x
        if t.type == Token.PAREN and t.subtype == Token.OPEN:
            x = expr()
            if tomar().type != Token.PAREN:
                raise _Nose
        elif t.type == Token.OPERAND and t.subtype == Token.NUMBER:
            x = float(t.value)
        elif t.type == Token.OPERAND and t.subtype == Token.RANGE:
            cs = celdas(t)
            if len(cs) != 1:
                raise _Nose
            x = _numero(cs[0])
        elif t.type == Token.FUNC and t.subtype == Token.OPEN and t.value.upper().rstrip('(') in _AGREGADAS:
            vals = []
            while not (ver() is not None and ver().type == Token.FUNC and ver().subtype == Token.CLOSE):
                n, sig = ver(), ver(1)
                if n is None:
                    raise _Nose
                if n.type == Token.SEP:
                    tomar()
                elif n.type == Token.OPERAND and n.subtype == Token.RANGE and sig is not None \
                        and (sig.type == Token.SEP or sig.type == Token.FUNC and sig.subtype == Token.CLOSE):
                    tomar()
                    for v in celdas(n):                   # en un rango, SUM ignora textos y vacías
                        if isinstance(v, str) and v in ERRORS:
                            raise _Nose
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            vals.append(float(v))
                else:
                    vals.append(expr())
            tomar()
            x = _AGREGADAS[t.value.upper().rstrip('(')](vals)
        else:
            raise _Nose
        while ver() is not None and ver().type == Token.OP_POST:
            tomar()
            x /= 100
        return x

    try:
        x = expr()
        return x if pos >= len(toks) and not isinstance(x, complex) else None
    except (_Nose, ZeroDivisionError, OverflowError, ValueError, RecursionError):
        return None


# ====================================================================== vista previa y aplicar
def _estructura_fuente(ws, f):
    """Estructura medida del Dimensionamiento de la fuente, si es un Integral (del proyecto o un archivo de afuera)."""
    if f.escenario != 'T123':
        return None
    if f.code == 'T123':
        return ESTR.del_proyecto(ws)
    celdas = {a: (v or [None])[0] for a, v in ((f.datos or {}).get(ESTR.HOJA) or {'cells': {}})['cells'].items()}
    return ESTR.de_celdas(ws, celdas)


def _valorar(ws, ad, hoja_d, filas):
    """Valor de ahora y el que daría cada celda (estimado; el definitivo lo da el recálculo con Excel)."""
    code, val = ad.code, ad.val
    nuevas = {x['celda']: x['despues'] for x in filas if x['estado'] == 'cambia'}
    memo, en_curso = {}, set()
    nom = lambda h: ad.hojas.get((h or hoja_d).upper(), h)

    def leer(n, h, a):
        if n is not None:
            return ad.valor_vinculo(n, h, a)
        h = nom(h)
        if h != hoja_d or a not in nuevas:
            return val(code, h, a)
        if a in en_curso:
            raise _Nose                                   # referencia circular
        if a not in memo:
            en_curso.add(a)
            memo[a] = estimar(nuevas[a], leer)
            en_curso.discard(a)
        if memo[a] is None:
            raise _Nose
        return memo[a]

    for x in filas:
        x['valor_antes'] = val(code, hoja_d, x['celda'])
        if x['estado'] != 'cambia':
            continue
        ad.guardar_celdas(x['despues'])
        try:
            x['valor_despues'] = leer(None, hoja_d, x['celda'])
        except _Nose:
            x['valor_despues'] = None
        lee = list(refs(x['despues']))
        propias = [(nom(h), a) for n, h, a in lee if n is None]
        if propias and all((h != hoja_d or a not in nuevas) and ws.contenido_actual(code, h, a) in (None, '') for h, a in propias):
            x['notas'] = [*x['notas'], 'aquí las celdas que lee están vacías']
        if any(ad.usados[n]['nuevo'] for n, _, _ in lee if n in ad.usados):
            x['notas'] = [*x['notas'], 'se agrega el vínculo a este MdC']


def _calcular(ws, visor, b):
    f = Fuente(ws, visor, b.get('origen') or '')
    hoja_o = b.get('hoja_origen') or b.get('hoja')
    hoja_d = b.get('hoja') or hoja_o
    if hoja_o not in f.hojas():
        raise ValueError(f'{f.file} no tiene la hoja «{hoja_o}».')
    r0, r1, c0, c1 = leer_rango(b.get('rango'))
    total = (r1 - r0 + 1) * (c1 - c0 + 1)
    if total > MAX_CELDAS:
        raise ValueError(f'Son {total} celdas; el máximo por vez es {MAX_CELDAS}. Elija un rango más chico.')
    d0, _, e0, _ = leer_rango(b.get('celda') or txt_rango(r0, r0, c0, c0))
    mismo_sitio = (hoja_o, r0, c0) == (hoja_d, d0, e0)
    destinos = [c for c in ws.codes if c in (b.get('destinos') or []) and not (c == f.code and mismo_sitio)]
    if not destinos:
        raise ValueError('Elija al menos un MdC de destino distinto del origen.')
    celdas, constantes = [], 0
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            v = f.contenido(hoja_o, f'{gl(c)}{r}')
            if is_formula(v) or isinstance(v, dict):
                celdas.append((r, c, v))
            elif v not in (None, ''):
                constantes += 1
    salida, val = [], Valores(ws)
    est_d = ESTR.del_proyecto(ws) if 'T123' in destinos and hoja_d == ESTR.HOJA else None
    est_o = _estructura_fuente(ws, f) if hoja_o == ESTR.HOJA else None
    for code in destinos:
        ad = Adaptador(ws, f, code, val)
        if hoja_d.upper() not in ad.hojas:
            salida.append({'code': code, 'error': f'No tiene la hoja «{hoja_d}».', 'filas': [], 'cambios': 0, 'iguales': 0, 'omitidas': 0})
            continue
        filas = []
        for r, c, v in celdas:
            fd, cd = r - r0 + d0, c - c0 + e0
            a_o, a_d = f'{gl(c)}{r}', f'{gl(cd)}{fd}'
            antes = ws.contenido_actual(code, hoja_d, a_d)
            x = {'origen': a_o, 'celda': a_d, 'antes': antes['array'] if isinstance(antes, dict) else antes, 'despues': None, 'notas': []}
            filas.append(x)
            try:
                if isinstance(v, dict) or isinstance(antes, dict):
                    raise NoSePuede('fórmula matricial: solo en Excel')
                k_d = ESTR.k_celda(est_d, code, hoja_d, fd, cd)       # corrimiento respecto del Indep, medido
                k_o = ESTR.k_celda(est_o, f.escenario, hoja_o, r, c)
                if k_d is None or k_o is None:
                    raise NoSePuede('en el Integral no se pudo comprobar a qué columna del Indep corresponde esta celda '
                                    'del Dimensionamiento')
                if k_d != k_o:
                    raise NoSePuede('en el Integral estas columnas del Dimensionamiento están corridas')
                x['despues'], x['notas'] = ad.adaptar(hoja_o, a_o, hoja_d, a_d, v)
                # misma fórmula: no se toca, la lea de su libro o por vínculo (así no se corta el que sigue al Indep)
                misma = igual(antes, x['despues']) or '[' not in v and canon(antes) == canon(x['despues'])
                x['estado'] = 'igual' if is_formula(antes) and misma else 'cambia'
            except NoSePuede as e:
                x.update(estado='omitida', notas=[str(e)])
        _valorar(ws, ad, hoja_d, filas)
        cuenta = lambda e: sum(1 for x in filas if x['estado'] == e)
        salida.append({'code': code, 'filas': filas, 'cambios': cuenta('cambia'), 'iguales': cuenta('igual'),
                       'omitidas': cuenta('omitida'), '_vinculos': ad.usados})
    return f, hoja_o, hoja_d, txt_rango(r0, r1, c0, c1), txt_rango(d0, d0 + r1 - r0, e0, e0 + c1 - c0), constantes, salida


def previa(ws, visor, b, maximo=400):
    f, hoja_o, hoja_d, rango, rango_d, constantes, salida = _calcular(ws, visor, b)
    orden = {'omitida': 0, 'cambia': 1, 'igual': 2}
    for s in salida:
        s.pop('_vinculos', None)
        n = len(s['filas'])
        s['filas'] = sorted(s['filas'], key=lambda x: orden[x['estado']])[:maximo]     # primero lo que hay que mirar
        if n > maximo:
            s['recortada'] = n
    return {'origen': {'id': f.fid, 'file': f.file, 'code': f.code or f.escenario}, 'hoja_origen': hoja_o, 'hoja': hoja_d,
            'rango': rango, 'rango_destino': rango_d, 'constantes': constantes, 'destinos': salida,
            'cambios': sum(s['cambios'] for s in salida)}


def aplicar(ws, visor, b):
    """-> entrada del registro (o None si no hay nada que cambiar)."""
    with ws.lock:
        f, hoja_o, hoja_d, rango, rango_d, _, salida = _calcular(ws, visor, b)
        cambios = []
        for s in salida:
            mios = [{'code': s['code'], 'addr': x['celda'], 'content': x['despues'], 'sheet': hoja_d}
                    for x in s['filas'] if x['estado'] == 'cambia']
            if mios:
                V.registrar(ws, s['code'], {n: u for n, u in s['_vinculos'].items() if u['celdas']})
            cambios += mios
        de = rango if hoja_o == hoja_d else f'{hoja_o}!{rango}'
        return ws.edit(hoja_d, cambios, label=f'Traer fórmulas de {f.code or f.file} ({de}) → {hoja_d}!{rango_d}') if cambios else None


def para_ambito(ws, visor, origen, hoja, addr, content, codes):
    """Una fórmula con vínculos escrita o pegada en varios MdC a la vez («Editar en»): el [n] del MdC de origen,
    traducido al de cada uno. -> ({code: fórmula}, [[code, celda, motivo]])"""
    fuente, out, fuera = Fuente(ws, visor, id_de(ws, origen)), {}, []
    for code in codes:
        if code == origen:
            out[code] = content
            continue
        if canon(ws.contenido_actual(code, hoja, addr)) == canon(content):
            continue                                      # ya lee lo mismo por su propio vínculo
        ad = Adaptador(ws, fuente, code)
        try:
            out[code], _ = ad.adaptar(hoja, addr, hoja, addr, content)
            ad.guardar_celdas(out[code])
            V.registrar(ws, code, {n: u for n, u in ad.usados.items() if u['celdas']})
        except NoSePuede as e:
            fuera.append([code, addr, str(e)])
    return out, fuera


# ====================================================================== reconocer valores pegados
def _texto_num(t):
    """«S/ 126.841,66», «5%», «(1.234)» -> (valor, tolerancia según los decimales que se ven). None si no es número."""
    t = str(t if t is not None else '').replace('\xa0', ' ').strip()
    neg = t.startswith('(') and t.endswith(')')
    t = re.sub(r'^(-?)\s*(?:S/|US\$|\$|€|PEN|USD|EUR)\s*', r'\1', t.strip('() '))
    v = parse_input(t)
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    cuerpo = t.rstrip('% ')
    m = re.search(r'[.,](\d+)$', cuerpo)
    miles = re.fullmatch(r'-?\d{1,3}(\.\d{3})+|-?\d{1,3}(,\d{3}){2,}', cuerpo)
    dec = len(m.group(1)) if m and not miles else 0
    tol = 0.5 * 10 ** -dec / (100 if t.endswith('%') else 1)
    return (-v if neg else v), tol * 1.0001


def reconocer(ws, visor, filas, hoja, celda=None, destinos=(), todas=False):
    """¿De qué MdC son estos valores? filas: [[texto]]. Busca en la hoja abierta (todas=True: en las demás hojas).
    Solo responde si TODOS los números calzan (con los decimales que se ven) y la mayoría salen de fórmulas."""
    nums = [(i, j, *x) for i, fila in enumerate(filas) for j, t in enumerate(fila) for x in [_texto_num(t)] if x]
    utiles = {x[2] for x in nums if abs(x[2]) >= 10 * x[3] and (x[3] < 0.06 or abs(x[2]) >= 1000)}
    if len(nums) < 4 or len(utiles) < 2 or len(nums) > MAX_CELDAS:
        return []                                         # muy poco para estar seguros
    ancla = max(nums, key=lambda x: abs(x[2]) / x[3])
    fs = [Fuente(ws, visor, f['id']) for f in fuentes(ws) if f['grupo'] == 'En el proyecto'
          or (f['grupo'] == 'Para comparar' and CMP.ruta(ws, f['id']) in visor.cache)]
    h, w = len(filas), max(len(x) for x in filas)
    d = leer_rango(celda) if celda else None
    val, out = Valores(ws), []
    for f in fs:
        for s in f.hojas():
            if (s == hoja) == bool(todas):
                continue
            vals = val.hoja(f.code, s) if f.code else {a: e[1] for a, e in f.datos[s]['cells'].items()}
            for a, v in vals.items():
                if not isinstance(v, (int, float)) or abs(v - ancla[2]) > ancla[3]:
                    continue
                m = CELDA.fullmatch(a)
                r0, c0 = int(m.group(2)) - ancla[0], ci(m.group(1)) - ancla[1]
                if r0 < 1 or c0 < 1:
                    continue
                for i, j, x, tol in nums:
                    y = vals.get(f'{gl(c0 + j)}{r0 + i}')
                    if not isinstance(y, (int, float)) or abs(y - x) > tol:
                        break
                else:
                    n_f = sum(is_formula(f.contenido(s, f'{gl(c0 + j)}{r0 + i}')) for i, j, _, _ in nums)
                    mismo = bool(d and s == hoja and (r0, c0) == (d[0], d[2]))
                    if n_f * 2 < len(nums) or (mismo and f.code and list(destinos) == [f.code]):
                        continue                          # son datos, o los valores de la propia celda
                    out.append({'id': f.fid, 'file': f.file, 'code': f.code or f.escenario, 'proyecto': bool(f.code), 'hoja': s,
                                'rango': txt_rango(r0, r0 + h - 1, c0, c0 + w - 1), 'formulas': n_f, 'numeros': len(nums),
                                'misma_posicion': mismo})
    out.sort(key=lambda x: (not x['misma_posicion'], not x['proyecto'], x['code'] != 'IND'))
    return out[:8]


# ====================================================================== API (se monta en server.py)
router = APIRouter(prefix='/api/traer')


def _srv():
    from . import server                                  # import tardío: server importa este módulo
    return server


async def _en_hilo(fn, *a):
    """Fuera del hilo de la web: un libro «para comparar» se lee entero la primera vez (≈ 20 s)."""
    try:
        return await run_in_threadpool(fn, *a)
    except ValueError as e:
        raise HTTPException(400, str(e))


@router.get('/fuentes')
def traer_fuentes():
    return {'fuentes': fuentes(_srv().need_ready())}


@router.post('/hojas')
async def traer_hojas(req: Request):
    S = _srv()
    w, v, b = S.need_ready(), S.vis(), await req.json()
    return {'hojas': await _en_hilo(lambda: Fuente(w, v, b.get('origen') or '').hojas())}


@router.post('/previa')
async def traer_previa(req: Request):
    S = _srv()
    return await _en_hilo(previa, S.need_ready(), S.vis(), await req.json())


@router.post('/aplicar')
async def traer_aplicar(req: Request):
    S = _srv()
    entrada = await _en_hilo(aplicar, S.need_ready(), S.vis(), await req.json())
    if entrada:
        S.AUTO.programar()                                # el valor definitivo: recálculo con Excel
    return {'ok': True, 'entrada': entrada}


@router.post('/reconocer')
async def traer_reconocer(req: Request):
    S = _srv()
    w, v, b = S.need_ready(), S.vis(), await req.json()
    return {'candidatos': await _en_hilo(reconocer, w, v, b.get('filas') or [], b.get('hoja'), b.get('celda'),
                                         b.get('destinos') or (), bool(b.get('todas')))}
