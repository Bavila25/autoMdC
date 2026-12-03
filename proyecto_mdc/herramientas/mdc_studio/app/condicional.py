"""Formato condicional de Excel: se lee del XML y se evalúa con los valores vigentes de la hoja.

Excel pinta muchas celdas por reglas (verde si cuadra, rojo si no, gris si es cero…). Este módulo:
- lee las reglas de cada hoja (<conditionalFormatting>) y sus estilos (dxf: relleno, letra, negrita);
- las evalúa con los valores que muestra la app (los del MdC activo, con ediciones y recálculos);
- devuelve {celda: [relleno, letra, negrita]} que se superpone al formato fijo, como en Excel.

Tipos: cellIs (todos los operadores), expression (fórmulas con referencias, comparaciones, & + - * / ^, AND, OR,
NOT, IF, ISBLANK, ISNUMBER, ISTEXT, ISERROR, ISNA, ABS, ROUND, LEN, TRIM, LEFT, RIGHT, UPPER, LOWER, ROW, COLUMN,
MOD, SUM, MIN, MAX, COUNT, COUNTA, COUNTIF simple), duplicateValues/uniqueValues, colorScale (2 o 3 colores),
containsText/notContainsText/beginsWith/endsWith, containsBlanks/notContainsBlanks, containsErrors/notContainsErrors.
Una regla que use algo no soportado se omite (la celda queda con su color fijo). dataBar no se dibuja.
"""
import re
import zipfile

from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL

from . import xlsx_io

ERRORES = {'#N/A', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'}
MAXF = 1048576


class NoSoportado(Exception):
    pass


class ErrorExcel(Exception):
    pass


def _xml_unescape(s):
    return s.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&')


# ---------------------------------------------------------------------------------------------- lectura del XML
def dxfs_libro(path):
    """Estilos diferenciales (dxf) del libro: [[relleno, letra, negrita]]."""
    with zipfile.ZipFile(path) as z:
        tema = xlsx_io._tema(z)
        st = z.read('xl/styles.xml').decode('utf-8', 'ignore')
    sec = re.search(r'<dxfs[^>]*>(.*?)</dxfs>', st, re.S)
    out = []
    for d in re.findall(r'<dxf>(.*?)</dxf>|<dxf/>', sec.group(1) if sec else '', re.S):
        bg = fg = None
        f = re.search(r'<fill>(.*?)</fill>', d, re.S)
        if f and 'patternType="none"' not in f.group(1):
            m = re.search(r'<bgColor([^>]*)/?>', f.group(1)) or re.search(r'<fgColor([^>]*)/?>', f.group(1))
            bg = xlsx_io._color(m.group(1), tema) if m else None
        fo = re.search(r'<font>(.*?)</font>', d, re.S)
        b = None
        if fo:
            m = re.search(r'<color([^>]*)/?>', fo.group(1))
            fg = xlsx_io._color(m.group(1), tema) if m else None
            if re.search(r'<b/>|<b val="(1|true)"/>', fo.group(1)):
                b = True
            elif re.search(r'<b val="(0|false)"/>', fo.group(1)):
                b = False
        out.append([bg, fg, b])
    return out, tema


def _rango(t):
    t = t.replace('$', '')
    if ':' in t:
        a, b = t.split(':')
    else:
        a = b = t
    def parte(x):
        m = re.fullmatch(r'([A-Z]{0,3})(\d*)', x)
        return (CI(m.group(1)) if m.group(1) else None), (int(m.group(2)) if m.group(2) else None)
    c0, r0 = parte(a)
    c1, r1 = parte(b)
    return (c0 or 1, r0 or 1, c1 or 16384, r1 or MAXF)


def reglas_hoja(path, xml_path, dxfs, tema):
    """[{rangos, tipo, op, formulas, estilo, prioridad, stop, escala, texto, ancla}] de la hoja."""
    with zipfile.ZipFile(path) as z:
        x = z.read(xml_path).decode('utf-8', 'ignore')
    out = []
    for sq, body in re.findall(r'<conditionalFormatting[^>]*?sqref="([^"]+)"[^>]*>(.*?)</conditionalFormatting>', x, re.S):
        rangos = [_rango(t) for t in sq.split()]
        ancla = (min(r[0] for r in rangos[:1]), min(r[1] for r in rangos[:1]))
        for a, cuerpo, a2 in re.findall(r'<cfRule([^>]*)>(.*?)</cfRule>|<cfRule([^>]*)/>', body, re.S):
            a = a or a2
            g = lambda k: (re.search(rf'\b{k}="([^"]*)"', a) or [None, None])[1]
            d = g('dxfId')
            r = {'rangos': rangos, 'ancla': ancla, 'tipo': g('type'), 'op': g('operator'),
                 'formulas': [_xml_unescape(f) for f in re.findall(r'<formula>(.*?)</formula>', cuerpo, re.S)],
                 'estilo': dxfs[int(d)] if d is not None and int(d) < len(dxfs) else None,
                 'prioridad': int(g('priority') or 9999), 'stop': g('stopIfTrue') == '1', 'texto': _xml_unescape(g('text') or '')}
            if r['tipo'] == 'colorScale':
                cfvo = [(re.search(r'type="(\w+)"', c).group(1), (re.search(r'val="([^"]*)"', c) or [None, None])[1])
                        for c in re.findall(r'<cfvo([^>]*)/?>', cuerpo)]
                cols = [xlsx_io._color(c, tema) for c in re.findall(r'<color([^>]*)/?>', cuerpo)]
                r['escala'] = list(zip(cfvo, cols))
            out.append(r)
    out.sort(key=lambda r: r['prioridad'])
    return out


# ---------------------------------------------------------------------------------------------- fórmulas
TOK = re.compile(r"""\s*(?:
    (?P<str>"(?:[^"]|"")*")|
    (?P<ref>(?:(?:'(?:[^']|'')+'|[A-Za-z_][\w\.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(])|
    (?P<num>\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?%?|\.\d+(?:[Ee][+-]?\d+)?%?)|
    (?P<bool>TRUE|FALSE)(?![\w(])|
    (?P<err>\#(?:N/A|DIV/0!|VALUE!|REF!|NAME\?|NUM!|NULL!))|
    (?P<fn>[A-Za-z_][\w\.]*)\(|
    (?P<name>[A-Za-z_\\][\w\.]*)(?![\w(!])|
    (?P<op><>|<=|>=|[-+*/^&=<>(),;%])
)""", re.X)


def _tokens(f):
    f = f.strip()
    if f.startswith('='):
        f = f[1:]
    out, i = [], 0
    while i < len(f):
        if f[i].isspace():
            i += 1
            continue
        m = TOK.match(f, i)
        if not m or m.end() == i:
            raise NoSoportado(f'no se entiende: {f[i:i + 15]}')
        k = m.lastgroup
        out.append((k, m.group(k)))
        i = m.end()
    return out


def _ref(t):
    """'Hoja'!$A$1:B2 -> (hoja|None, [(col, fila, col_abs, fila_abs)] 1 o 2 extremos)."""
    hoja = None
    if '!' in t:
        hoja, t = t.rsplit('!', 1)
        hoja = hoja.strip("'").replace("''", "'")
    ext = []
    for p in t.split(':'):
        m = re.fullmatch(r'(\$?)([A-Z]{1,3})(\$?)(\d+)', p)
        ext.append((CI(m.group(2)), int(m.group(4)), bool(m.group(1)), bool(m.group(3))))
    return hoja, ext


class Rango(list):
    pass


def _es_err(v):
    return isinstance(v, str) and v in ERRORES


def _num(v):
    if v is None or v == '':
        return 0
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (int, float)):
        return v
    if _es_err(v):
        raise ErrorExcel(v)
    try:
        return float(str(v).replace(',', '.'))
    except ValueError:
        raise ErrorExcel('#VALUE!')


def _txt(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def comparar(a, op, b):
    if _es_err(a) or _es_err(b):
        raise ErrorExcel('err')
    # Excel: vacío vale 0 frente a número y "" frente a texto; número < texto < lógico
    if a is None:
        a = '' if isinstance(b, str) else (False if isinstance(b, bool) else 0)
    if b is None:
        b = '' if isinstance(a, str) else (False if isinstance(a, bool) else 0)
    rk = lambda v: 2 if isinstance(v, bool) else (1 if isinstance(v, str) else 0)
    if rk(a) != rk(b):
        x, y = rk(a), rk(b)
    elif isinstance(a, str):
        x, y = a.lower(), b.lower()
    else:
        x, y = a, b
    return {'=': x == y, '<>': x != y, '<': x < y, '>': x > y, '<=': x <= y, '>=': x >= y}[op]


class Formula:
    """Fórmula compilada a una función (celda) -> valor, con referencias relativas a la celda ancla."""

    def __init__(self, f):
        self.t = _tokens(f)
        self.i = 0
        self.nodo = self._comp()
        if self.i != len(self.t):
            raise NoSoportado('sobra texto')

    def _ver(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def _tomar(self, v=None):
        k, x = self._ver()
        if v is not None and x != v:
            raise NoSoportado(f'se esperaba {v}')
        self.i += 1
        return k, x

    def _comp(self):
        a = self._concat()
        while self._ver()[1] in ('=', '<>', '<', '>', '<=', '>='):
            op = self._tomar()[1]
            b = self._concat()
            a = (lambda a, b, op: lambda c: comparar(_escalar(a(c)), op, _escalar(b(c))))(a, b, op)
        return a

    def _concat(self):
        a = self._suma()
        while self._ver()[1] == '&':
            self._tomar()
            b = self._suma()
            a = (lambda a, b: lambda c: _txt(_escalar(a(c))) + _txt(_escalar(b(c))))(a, b)
        return a

    def _suma(self):
        a = self._mult()
        while self._ver()[1] in ('+', '-'):
            op = self._tomar()[1]
            b = self._mult()
            a = (lambda a, b, op: lambda c: _num(_escalar(a(c))) + (1 if op == '+' else -1) * _num(_escalar(b(c))))(a, b, op)
        return a

    def _mult(self):
        a = self._pot()
        while self._ver()[1] in ('*', '/'):
            op = self._tomar()[1]
            b = self._pot()
            def f(c, a=a, b=b, op=op):
                x, y = _num(_escalar(a(c))), _num(_escalar(b(c)))
                if op == '*':
                    return x * y
                if y == 0:
                    raise ErrorExcel('#DIV/0!')
                return x / y
            a = f
        return a

    def _pot(self):
        a = self._unario()
        while self._ver()[1] == '^':
            self._tomar()
            b = self._unario()
            a = (lambda a, b: lambda c: _num(_escalar(a(c))) ** _num(_escalar(b(c))))(a, b)
        return a

    def _unario(self):
        if self._ver()[1] in ('-', '+'):
            op = self._tomar()[1]
            a = self._unario()
            return (lambda a: lambda c: -_num(_escalar(a(c))))(a) if op == '-' else a
        a = self._atomo()
        while self._ver()[1] == '%':
            self._tomar()
            a = (lambda a: lambda c: _num(_escalar(a(c))) / 100)(a)
        return a

    def _atomo(self):
        k, x = self._tomar()
        if k == 'num':
            v = float(x.rstrip('%')) / (100 if x.endswith('%') else 1)
            v = int(v) if v.is_integer() and '.' not in x and 'e' not in x.lower() and not x.endswith('%') else v
            return lambda c: v
        if k == 'str':
            s = x[1:-1].replace('""', '"')
            return lambda c: s
        if k == 'bool':
            b = x == 'TRUE'
            return lambda c: b
        if k == 'ref':
            hoja, ext = _ref(x)
            return lambda c: c.ref(hoja, ext)
        if k == 'err':
            return lambda c: x
        if k == 'name':
            return lambda c: c.nombre(x)
        if x == '(':
            a = self._comp()
            self._tomar(')')
            return a
        if k == 'fn':
            nombre = x.upper().replace('_XLFN.', '')
            args = []
            if self._ver()[1] != ')':
                args.append(self._comp())
                while self._ver()[1] in (',', ';'):
                    self._tomar()
                    args.append(self._comp())
            self._tomar(')')
            return _funcion(nombre, args)
        raise NoSoportado(f'token {x}')


def _escalar(v):
    if isinstance(v, Rango):
        return v[0] if v else None
    return v


def _plano(vals):
    for v in vals:
        if isinstance(v, Rango):
            yield from v
        else:
            yield v


def _pos(v, k):
    if not hasattr(v, k):
        raise NoSoportado('ROW/COLUMN de una celda')
    return getattr(v, k)


def _funcion(n, args):
    def es(c, a):
        try:
            return a(c)
        except ErrorExcel as e:
            return str(e) if str(e) in ERRORES else '#VALUE!'
    simples = {
        'AND': lambda c: all(bool(_num(v)) if not isinstance(v, bool) else v for v in _plano(a(c) for a in args) if v is not None),
        'OR': lambda c: any(bool(_num(v)) if not isinstance(v, bool) else v for v in _plano(a(c) for a in args) if v is not None),
        'NOT': lambda c: not bool(_num(_escalar(args[0](c)))),
        'ISBLANK': lambda c: _escalar(args[0](c)) in (None,),
        'ISNUMBER': lambda c: isinstance(_escalar(es(c, args[0])), (int, float)) and not isinstance(_escalar(es(c, args[0])), bool),
        'ISTEXT': lambda c: isinstance(_escalar(es(c, args[0])), str) and not _es_err(_escalar(es(c, args[0]))),
        'ISERROR': lambda c: _es_err(_escalar(es(c, args[0]))),
        'ISERR': lambda c: _es_err(_escalar(es(c, args[0]))) and _escalar(es(c, args[0])) != '#N/A',
        'ISNA': lambda c: _escalar(es(c, args[0])) == '#N/A',
        'ABS': lambda c: abs(_num(_escalar(args[0](c)))),
        'ROUND': lambda c: round(_num(_escalar(args[0](c))), int(_num(_escalar(args[1](c)))) if len(args) > 1 else 0),
        'LEN': lambda c: len(_txt(_escalar(args[0](c)))),
        'TRIM': lambda c: ' '.join(_txt(_escalar(args[0](c))).split()),
        'UPPER': lambda c: _txt(_escalar(args[0](c))).upper(),
        'LOWER': lambda c: _txt(_escalar(args[0](c))).lower(),
        'LEFT': lambda c: _txt(_escalar(args[0](c)))[:int(_num(_escalar(args[1](c)))) if len(args) > 1 else 1],
        'RIGHT': lambda c: (lambda s, k: s[-k:] if k else '')(_txt(_escalar(args[0](c))), int(_num(_escalar(args[1](c)))) if len(args) > 1 else 1),
        'ROW': lambda c: c.fila if not args else _pos(args[0](c), 'fila0'),
        'COLUMN': lambda c: c.col if not args else _pos(args[0](c), 'col0'),
        'MOD': lambda c: _num(_escalar(args[0](c))) % _num(_escalar(args[1](c))),
        'SUM': lambda c: sum(_num(v) for v in _plano(a(c) for a in args) if isinstance(v, (int, float)) and not isinstance(v, bool)),
        'MIN': lambda c: min([_num(v) for v in _plano(a(c) for a in args) if isinstance(v, (int, float)) and not isinstance(v, bool)] or [0]),
        'MAX': lambda c: max([_num(v) for v in _plano(a(c) for a in args) if isinstance(v, (int, float)) and not isinstance(v, bool)] or [0]),
        'COUNT': lambda c: sum(1 for v in _plano(a(c) for a in args) if isinstance(v, (int, float)) and not isinstance(v, bool)),
        'COUNTA': lambda c: sum(1 for v in _plano(a(c) for a in args) if v not in (None,)),
        'IFERROR': lambda c: (lambda v: _escalar(args[1](c)) if _es_err(_escalar(v)) else v)(es(c, args[0])),
    }
    if n == 'IF':
        def f(c):
            cond = _escalar(args[0](c))
            ok = cond if isinstance(cond, bool) else bool(_num(cond))
            if ok:
                return args[1](c) if len(args) > 1 else True
            return args[2](c) if len(args) > 2 else False
        return f
    if n == 'COUNTIF':
        def f(c):
            crit = _escalar(args[1](c))
            op, val = '=', crit
            if isinstance(crit, str):
                m = re.match(r'(<>|<=|>=|=|<|>)(.*)', crit)
                if m:
                    op, val = m.group(1), m.group(2)
                    try:
                        val = float(val)
                    except ValueError:
                        pass
            n_ = 0
            for v in _plano([args[0](c)]):
                try:
                    if v is not None and comparar(v, op, val):
                        n_ += 1
                except ErrorExcel:
                    pass
            return n_
        return f
    if n not in simples:
        raise NoSoportado(f'función {n}')
    return simples[n]


class Contexto:
    """Celda que se evalúa: resuelve referencias (relativas a la celda ancla de la regla)."""

    def __init__(self, getv, hoja, ancla, nombres=None):
        self.getv, self.hoja, self.ancla, self.nombres = getv, hoja, ancla, nombres or {}
        self.col = self.fila = 0

    def mover(self, col, fila):
        self.col, self.fila = col, fila
        return self

    def nombre(self, n):
        """Nombre definido del libro (p. ej. fecha_fin_servicio) -> su celda o rango (absoluto)."""
        t = self.nombres.get(n.lower())
        if not t:
            raise NoSoportado(f'nombre {n}')
        if t.startswith('#'):
            return '#REF!'
        hoja, ext = _ref(t)
        return self.ref(hoja, [(c, r, True, True) for (c, r, _a, _b) in ext])

    def ref(self, hoja, ext):
        dc, dr = self.col - self.ancla[0], self.fila - self.ancla[1]
        pts = [(c if ca else c + dc, r if ra else r + dr) for (c, r, ca, ra) in ext]
        h = hoja or self.hoja
        if len(pts) == 1:
            c, r = pts[0]
            if c < 1 or r < 1:
                raise ErrorExcel('#REF!')
            v = self.getv(h, f'{GL(c)}{r}')
            if _es_err(v):
                return v
            return v
        (c0, r0), (c1, r1) = pts
        if (abs(c1 - c0) + 1) * (abs(r1 - r0) + 1) > 20000:
            raise NoSoportado('rango grande')
        out = Rango(self.getv(h, f'{GL(c)}{r}') for r in range(min(r0, r1), max(r0, r1) + 1) for c in range(min(c0, c1), max(c0, c1) + 1))
        out.fila0, out.col0 = min(r0, r1), min(c0, c1)
        return out


# ---------------------------------------------------------------------------------------------- evaluación
def _mezcla(c1, c2, t):
    a = [int(c1[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(c2[i:i + 2], 16) for i in (0, 2, 4)]
    return '%02X%02X%02X' % tuple(round(x + (y - x) * t) for x, y in zip(a, b))


def _celdas_del_rango(rg, existentes):
    c0, r0, c1, r1 = rg
    if (c1 - c0 + 1) * (r1 - r0 + 1) <= 4000:
        return [(c, r) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)]
    return [(c, r) for (c, r) in existentes if c0 <= c <= c1 and r0 <= r <= r1]


def superponer(excel, cf):
    """Formato fijo + condicional (el condicional manda en lo que define, como en Excel)."""
    out = dict(excel)
    for a, (bg, fg, b) in cf.items():
        base = out.get(a) or [None, None, False]
        out[a] = [bg or base[0], fg or base[1], base[2] if b is None else b]
    return out


def evaluar_archivo(path, xml_path, hoja, datos):
    """Formato condicional de una hoja de un archivo (Anexo, Dimensionado…) con sus valores guardados."""
    from openpyxl.utils import column_index_from_string as ci
    dx, tema = dxfs_libro(path)
    reglas = reglas_hoja(path, xml_path, dx, tema)
    if not reglas:
        return {}
    getv = lambda h, a: ((datos.get(h) or {}).get('cells', {}).get(a) or [None, None])[1]
    ex = []
    for a in datos[hoja]['cells']:
        m = re.match(r'([A-Z]+)(\d+)', a)
        ex.append((ci(m.group(1)), int(m.group(2))))
    return evaluar(reglas, hoja, getv, ex, nombres_libro(path))[0]


def nombres_libro(path):
    """{nombre en minúsculas: 'Hoja'!$A$1} de los nombres definidos globales con una sola celda o rango."""
    with zipfile.ZipFile(path) as z:
        wb = z.read('xl/workbook.xml').decode('utf-8', 'ignore')
    out = {}
    for attrs, t in re.findall(r'<definedName(\s[^>]*)>(.*?)</definedName>', wb, re.S):
        if 'localSheetId' in attrs:
            continue
        n = re.search(r'name="([^"]+)"', attrs).group(1)
        t = _xml_unescape(t).strip()
        if re.fullmatch(r"(?:'(?:[^']|'')+'|[^'!]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", t) or t.startswith('#REF!'):
            out[n.lower()] = t
    return out


def evaluar(reglas, hoja, getv, existentes, nombres=None):
    """{celda: [relleno, letra, negrita]} que aplican las reglas. existentes: [(col, fila)] con contenido."""
    out = {}
    hechos = {}                                         # celda -> {'bg', 'fg', 'b'} ya fijados por una regla de mayor prioridad
    detenidas = set()
    stats = {'reglas': len(reglas), 'omitidas': 0}
    for r in reglas:
        t = r['tipo']
        est = r['estilo']
        celdas = [x for rg in r['rangos'] for x in _celdas_del_rango(rg, existentes)]
        if not celdas:
            continue
        try:
            cumple = _cumple(r, t, hoja, getv, celdas, nombres)
        except NoSoportado:
            stats['omitidas'] += 1
            continue
        if cumple is None:
            continue
        for (c, f), v in cumple.items():
            if not v:
                continue
            a = f'{GL(c)}{f}'
            if a in detenidas:
                continue
            ya = hechos.setdefault(a, {})
            if t == 'colorScale':
                if 'bg' not in ya:
                    ya['bg'] = v
            elif est:
                for k, x in zip(('bg', 'fg', 'b'), est):
                    if x is not None and k not in ya:
                        ya[k] = x
            if r['stop']:
                detenidas.add(a)
    for a, ya in hechos.items():
        if ya:
            out[a] = [ya.get('bg'), ya.get('fg'), ya.get('b')]
    return out, stats


def _cumple(r, t, hoja, getv, celdas, nombres=None):
    """{(col, fila): True/False | color} por celda del rango."""
    val = lambda c, f: getv(hoja, f'{GL(c)}{f}')
    if t == 'cellIs':
        fs = [Formula(x) for x in r['formulas']]
        ctx = Contexto(getv, hoja, r['ancla'], nombres)
        op = r['op']
        sim = {'equal': '=', 'notEqual': '<>', 'greaterThan': '>', 'lessThan': '<', 'greaterThanOrEqual': '>=', 'lessThanOrEqual': '<='}
        out = {}
        for (c, f) in celdas:
            v = val(c, f)
            try:
                ctx.mover(c, f)
                if op in sim:
                    out[(c, f)] = comparar(v, sim[op], _escalar(fs[0].nodo(ctx)))
                elif op in ('between', 'notBetween'):
                    a, b = sorted([_num(_escalar(fs[0].nodo(ctx))), _num(_escalar(fs[1].nodo(ctx)))])
                    dentro = isinstance(v, (int, float)) and not isinstance(v, bool) and a <= v <= b if v is not None else a <= 0 <= b
                    out[(c, f)] = dentro if op == 'between' else not dentro
                else:
                    raise NoSoportado(op)
            except ErrorExcel:
                out[(c, f)] = False
        return out
    if t == 'expression':
        fx = Formula(r['formulas'][0])
        ctx = Contexto(getv, hoja, r['ancla'], nombres)
        out = {}
        for (c, f) in celdas:
            try:
                v = _escalar(fx.nodo(ctx.mover(c, f)))
                out[(c, f)] = v if isinstance(v, bool) else (bool(_num(v)) if not isinstance(v, str) else False)
            except ErrorExcel:
                out[(c, f)] = False
        return out
    if t in ('duplicateValues', 'uniqueValues'):
        vs = {}
        for (c, f) in celdas:
            v = val(c, f)
            if v not in (None, ''):
                k = v.lower() if isinstance(v, str) else v
                vs.setdefault(k, []).append((c, f))
        dup = t == 'duplicateValues'
        return {x: (len(l) > 1) == dup for l in vs.values() for x in l}
    if t in ('containsText', 'notContainsText', 'beginsWith', 'endsWith'):
        s = r['texto'].lower()
        out = {}
        for (c, f) in celdas:
            v = _txt(val(c, f)).lower()
            ok = {'containsText': s in v, 'notContainsText': s not in v, 'beginsWith': v.startswith(s), 'endsWith': v.endswith(s)}[t]
            out[(c, f)] = ok
        return out
    if t in ('containsBlanks', 'notContainsBlanks'):
        return {(c, f): (_txt(val(c, f)).strip() == '') == (t == 'containsBlanks') for (c, f) in celdas}
    if t in ('containsErrors', 'notContainsErrors'):
        return {(c, f): _es_err(val(c, f)) == (t == 'containsErrors') for (c, f) in celdas}
    if t == 'colorScale':
        esc = r.get('escala') or []
        if len(esc) not in (2, 3) or not all(col for _, col in esc):
            raise NoSoportado('escala')
        nums = {(c, f): v for (c, f) in celdas for v in [val(c, f)] if isinstance(v, (int, float)) and not isinstance(v, bool)}
        if not nums:
            return {}
        ordenados = sorted(nums.values())
        def umbral(tipo, x):
            if tipo == 'min':
                return ordenados[0]
            if tipo == 'max':
                return ordenados[-1]
            if tipo == 'num':
                return float(x)
            if tipo == 'percent':
                return ordenados[0] + (ordenados[-1] - ordenados[0]) * float(x) / 100
            if tipo == 'percentile':
                k = (len(ordenados) - 1) * float(x) / 100
                i = int(k)
                return ordenados[i] + (ordenados[min(i + 1, len(ordenados) - 1)] - ordenados[i]) * (k - i)
            raise NoSoportado(tipo)
        pts = [(umbral(tp, x), col) for (tp, x), col in esc]
        out = {}
        for k, v in nums.items():
            if v <= pts[0][0]:
                out[k] = pts[0][1]
            elif v >= pts[-1][0]:
                out[k] = pts[-1][1]
            else:
                for (a, ca), (b, cb) in zip(pts, pts[1:]):
                    if a <= v <= b:
                        out[k] = _mezcla(ca, cb, (v - a) / (b - a) if b > a else 0)
                        break
        return out
    raise NoSoportado(t)
