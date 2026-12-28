"""Importar el consolidado editado: qué celdas cambiaron, de qué MdC son y cómo quedan en la app.

- El libro se reconoce por su hoja oculta _MDC_MAP; la ronda y los seis originales (SHA-256) tienen que ser los del
  proyecto abierto. Si no, se rechaza y se dice por qué.
- Se compara con el estado de cuando se exportó: los originales más las ediciones de la app que iban incluidas. Excel
  reescribe el archivo entero al guardar, por eso se comparan fórmulas (sin importar cómo estén escritas) y valores
  fijos, nunca los resultados calculados.
- Lo que no se puede devolver con seguridad queda como conflicto, con su motivo, y no se aplica.
- Nada entra al registro hasta que el usuario confirma la vista previa. Todo queda en UNA entrada (Ctrl+Z la deshace).
"""
import hashlib
import json
import os
import re
import uuid
import zipfile
from collections import Counter

from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as ci

from . import vinculos as V
from .consolidado import (ANCLA, CELL_PUESTO, ESCENARIOS, FORMATO, INDICE, MAPA, NOMBRE, SEP, SEPARADOR, Cancelado, attr, comilla, des,
                          ronda_de, sha256)
from .model import igual, is_formula
from .xlsx_io import ruta_larga, split_addr

MAX_MOSTRAR = 400                                         # celdas por escenario en la vista previa
CELDAS = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)/?>(?:<f([^>]*?)(?:/>|>([^<]*)</f>))?(?:<v(?: [^>]*)?>([^<]*)</v>)?(?:<is>(.*?)</is>)?', re.S)
SI = re.compile(r'\bsi="(\d+)"')
ESCAPE = re.compile(r'_x([0-9A-Fa-f]{4})_')


class Rechazado(ValueError):
    """El archivo no es un consolidado válido de esta ronda."""


def texto_de(xml):
    """Texto plano de un <si>/<is> (sin la fonética)."""
    xml = re.sub(r'<rPh\s.*?</rPh>', '', xml, flags=re.S) if '<rPh' in xml else xml
    t = des(''.join(re.findall(r'<t(?:\s[^>]*)?>(.*?)</t>', xml, re.S)))
    return ESCAPE.sub(lambda m: chr(int(m.group(1), 16)), t).replace('\r\n', '\n') if '_x' in t or '\r' in t else t


class Paquete:
    """Lectura rápida de un .xlsx: hojas, nombres y celdas, sin openpyxl."""

    def __init__(self, path):
        self.path = path
        try:
            self.z = zipfile.ZipFile(ruta_larga(path))
            self.wb = self.z.read('xl/workbook.xml').decode('utf-8-sig')
            rels = self.z.read('xl/_rels/workbook.xml.rels').decode('utf-8-sig')
        except (zipfile.BadZipFile, KeyError, OSError):
            raise Rechazado('El archivo no es un libro de Excel (.xlsx) que se pueda leer.') from None
        r = {attr(t, 'Id'): attr(t, 'Target') for t in re.findall(r'<Relationship\s[^>]*>', rels)}
        ruta = lambda t: t.lstrip('/') if t.startswith('/') else 'xl/' + t
        self.hojas = [(attr(t, 'name'), int(attr(t, 'sheetId')), ruta(r[attr(t, 'r:id')])) for t in re.findall(r'<sheet\s[^>]*/>', self.wb)]
        self.parte = {h: p for h, _, p in self.hojas}
        self._textos = None

    def cerrar(self):
        self.z.close()

    @property
    def textos(self):
        if self._textos is None:
            p = 'xl/sharedStrings.xml'
            x = self.z.read(p).decode('utf-8-sig') if p in self.z.namelist() else ''
            self._textos = [texto_de(s) for s in re.findall(r'<si>.*?</si>|<si/>', x, re.S)]
        return self._textos

    def celdas(self, hoja):
        """-> ({celda: ('v', valor) | ('f', texto) | ('s', si) | ('m', ref)}, {si: (celda, texto)}, {celda: (ref, texto)})
        'v' valor fijo · 'f' fórmula · 's' fórmula compartida · 'm' matricial."""
        x = self.z.read(self.parte[hoja]).decode('utf-8-sig')
        out, comp, mat, ss = {}, {}, {}, self.textos
        for a, at, fa, f, v, ins in CELDAS.findall(x):
            if fa or f:
                if 't="shared"' in fa:
                    si = SI.search(fa).group(1)
                    if f:
                        comp[si] = (a, des(f))
                    out[a] = ('s', si)
                elif 't="array"' in fa or 't="dataTable"' in fa:
                    out[a] = ('m', attr(fa, 'ref'))
                    mat[a] = (attr(fa, 'ref'), des(f))
                elif f:
                    out[a] = ('f', des(f))
            elif v or ins:
                if ' t="s"' in at:
                    val = ss[int(v)]
                elif ' t="' not in at or ' t="n"' in at:
                    val = float(v)
                    val = int(val) if val.is_integer() and abs(val) < 1e15 and '.' not in v and 'E' not in v.upper() else val
                elif ' t="b"' in at:
                    val = v == '1'
                elif ' t="inlineStr"' in at:
                    val = texto_de(ins)
                else:                                     # str, e
                    val = texto_de(f'<t>{v}</t>')
                if val != '':
                    out[a] = ('v', val)
        return out, comp, mat


# ====================================================================== comparar fórmulas
PARTES = re.compile(r'''(?P<txt>"(?:[^"]|"")*")'''
                    r'''|(?P<err>\#[A-Z/0_]+[!?]?)'''
                    r'''|'(?P<c>(?:[^']|'')+)'!'''
                    r'''|(?P<s>\[\d+\])!'''
                    r'''|(?<![\w.$\\])(?P<h>(?:\[\d+\])?(?:[^\W\d]|_)[\w.]*)!'''
                    r'''|(?<![\w.$\\])(?P<k>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![\w(.!])'''
                    r'''|(?<![\w.$\\])(?P<r>\$?[A-Za-z]{1,3}\$?\d{1,7})(?![\w(.!])'''
                    r'''|(?<![\w.$\\])(?P<f>\$?\d{1,7}:\$?\d{1,7})(?![\w(.])'''
                    r'''|(?<![\w.$\\])(?P<n>(?:[^\W\d]|[_\\])[\w.\\?]*)'''
                    r'''|(?P<b>\s+)''')
_UNA = re.compile(r'(\$?)([A-Z]+)(\$?)(\d+)')
_cols = {}


def _col(c):
    n = _cols.get(c)
    if n is None:
        n = _cols[c] = ci(c)
    return n


def normal(f, a, hoja, nombre):
    """La fórmula sin importar cómo esté escrita: referencias relativas a la celda a, hojas y nombres por hoja() y
    nombre(). Dos celdas de un mismo grupo compartido dan el mismo texto."""
    c0, r0 = split_addr(a)
    c0 = _col(c0)

    def uno(m):
        k, t = m.lastgroup, m.group()
        if k == 'r':
            x, c, y, r = _UNA.fullmatch(t.upper()).groups()
            return ('R' + r if y else f'R[{int(r) - r0}]') + ('C' + c if x else f'C[{_col(c) - c0}]')
        if k == 'n':
            return nombre(t)
        if k in ('c', 'h', 's'):
            return hoja(m.group(k).replace("''", "'")) + '!'
        if k == 'b':
            return ''
        if k == 'k':
            return ':'.join('C' + p[1:] if p[0] == '$' else f'C[{_col(p) - c0}]' for p in t.upper().split(':'))
        if k == 'f':
            return ':'.join('R' + p[1:] if p[0] == '$' else f'R[{int(p) - r0}]' for p in t.split(':'))
        return t
    return PARTES.sub(uno, f)


def mismo_texto(f, g, prefijo, nombres):
    """¿La fórmula f del MdC es g del consolidado, salvo los prefijos de pestañas y nombres? Casi todas salen por
    aquí sin analizarlas; si no coinciden, decide normal()."""
    if f == g:
        return True
    if f.replace("'", '') != g.replace(prefijo, '').replace(nombres, '').replace("'", ''):
        return False
    return '"' not in f or f.split('"')[1::2] == g.split('"')[1::2]


class Conflicto(Exception):
    pass


class Vuelta:
    """Nombres del consolidado -> los de cada MdC."""

    def __init__(self, w, mapa, paq):
        self.w, self.mapa = w, mapa
        self.esc = {e['code']: e for e in mapa['escenarios']}
        self.tab = {}                                     # pestaña en minúsculas -> (code, hoja original)
        ids = {sid: h for h, sid, _ in paq.hojas}
        actuales = {h.lower() for h, _, _ in paq.hojas}
        self.renombradas, faltan = [], []
        self.pestana = {}                                 # (code, hoja original) -> pestaña en el archivo
        for e in mapa['escenarios']:
            for orig, tab, _, sid in e['hojas']:
                real = tab if tab.lower() in actuales else None
                if real is None and sid in ids and ids[sid].lower() not in {h[1].lower() for x in mapa['escenarios'] for h in x['hojas']}:
                    real = ids[sid]
                    self.renombradas.append((tab, real))
                if real is None:
                    faltan.append(tab)
                    continue
                self.tab[real.lower()] = (e['code'], orig)
                self.pestana[(e['code'], orig)] = real
        if faltan:
            raise Rechazado(f'Faltan pestañas del consolidado ({len(faltan)}): {", ".join(faltan[:6])}'
                            f'{"…" if len(faltan) > 6 else ""}. Vuelva a exportarlo, o recupere esas pestañas.')
        # vínculos externos: Excel puede renumerarlos o juntar los que van al mismo archivo
        self.ext = V.tabla(paq.path)
        self.orig_ext, self.base_ext = {}, {}
        for code in self.esc:
            t = {n: dict(i) for n, i in V.tabla(w.by_code(code)['path']).items()}
            for n, i in V.guardados(w, code).items():
                t.setdefault(n, {'archivo': i.get('archivo') or '', 'destino': i.get('destino') or ''})
            self.orig_ext[code] = t
        exp = {n: (e['code'], i) for e in mapa['escenarios'] for i in range(len(e['vinculos'])) for n in [e['vinculos'][i][0]]}
        self.exportado = {n: self.esc[c]['vinculos'][i] for n, (c, i) in exp.items()}
        self.mismos = (len(self.ext) == len(self.exportado)
                       and all(self.ext[n]['archivo'].lower() == self.exportado[n][2].lower() for n in self.ext))
        self.pref = {e['code']: e['prefijo_nombres'].lower() for e in mapa['escenarios']}

    # ---- para comparar
    def de_base(self, code):
        t = self.orig_ext[code]

        def hoja(p):
            m = re.match(r'\[(\d+)\](.*)', p, re.S)
            if m and m.group(1) != '0':
                return f'<{t.get(int(m.group(1)), {}).get("archivo", "?").lower()}#{m.group(2).lower()}>'
            return f'<{(m.group(2) if m else p).lower()}>'
        return hoja, str.upper

    def de_libro(self, code):
        pre, n = self.pref[code].upper(), len(self.pref[code])

        def hoja(p):
            m = re.match(r'\[(\d+)\](.*)', p, re.S)
            if m and m.group(1) != '0':
                return f'<{self.ext.get(int(m.group(1)), {}).get("archivo", "?").lower()}#{m.group(2).lower()}>'
            p = (m.group(2) if m else p).lower()
            if p in self.tab:
                c, h = self.tab[p]
                return f'<{h.lower()}>' if c == code else f'<{c}|{h.lower()}>'
            if ':' in p:
                q = [self.tab.get(x) for x in p.split(':')]
                if all(x and x[0] == code for x in q):
                    return f'<{":".join(x[1].lower() for x in q)}>'
            return f'<?{p}>'

        def nombre(x):
            x = x.upper()
            return x[n:] if x.startswith(pre) else x
        return hoja, nombre

    # ---- para escribir en el MdC
    def traducir(self, f, code, movidas, con_ref=False):
        """Fórmula del consolidado -> la misma en el MdC code. Conflicto si lee algo que ese MdC no tiene."""
        f = CELL_PUESTO.sub(r'\1', f)
        pre = self.pref[code]

        def n_ext(n):
            if self.mismos:
                i = self.exportado[n]
                return i[1] if i[1] in self.orig_ext[code] and any(v[0] == n for v in self.esc[code]['vinculos']) else None
            a = self.ext.get(n, {}).get('archivo', '').lower()
            c = [k for k, i in self.orig_ext[code].items() if i['archivo'].lower() == a]
            if len(c) > 1:
                d = self.ext[n]['destino'].lower()
                c = [k for k in c if self.orig_ext[code][k]['destino'].lower() == d] or c
            return c[0] if len(c) == 1 else None

        def uno(m):
            k, t = m.lastgroup, m.group()
            if k == 'err' and t == '#REF!' and not con_ref:   # con_ref: ya venía así
                raise Conflicto('la fórmula quedó con #REF!')
            if k == 'n':
                if t.lower().startswith(pre):
                    return t[len(pre):]
                otro = next((c for c, p in self.pref.items() if t.lower().startswith(p)), None)
                if otro:
                    raise Conflicto(f'usa un nombre de {NOMBRE[otro]}')
                return t
            if k not in ('c', 'h', 's'):
                return t
            p = m.group(k).replace("''", "'")
            v = re.match(r'\[(\d+)\](.*)', p, re.S)
            if v and v.group(1) != '0':
                n = n_ext(int(v.group(1)))
                if n is None:
                    raise Conflicto(f'lee un archivo externo que {NOMBRE[code]} no tiene vinculado '
                                    f'({self.ext.get(int(v.group(1)), {}).get("archivo") or "desconocido"})')
                return self._pref(v.group(2), n)
            partes = []
            for q in p.split(':'):
                d = self.tab.get(q.lower())
                if not d:
                    raise Conflicto(f'lee la pestaña «{q}», que no es de ningún MdC')
                if d[0] != code:
                    raise Conflicto(f'lee una celda de {NOMBRE[d[0]]}; entre MdC va por vínculo: haga ese cambio en la app')
                if d in movidas:
                    raise Conflicto(f'lee «{d[1]}», donde se insertaron o eliminaron filas o columnas')
                partes.append(d[1])
            return self._pref(':'.join(partes))
        return PARTES.sub(uno, f)

    @staticmethod
    def _pref(hoja, n=None):
        v = f'[{n}]' if n else ''
        if not hoja:
            return v + '!'
        simple = re.fullmatch(r'(?:[^\W\d]|_)[\w.]*', hoja) and not re.fullmatch(r'[A-Za-z]{1,3}\d+|[RrCc]\d*', hoja)
        return f'{v}{hoja}!' if simple else comilla(hoja, v)


# ====================================================================== validar y leer
def leer_mapa(paq):
    """El manifiesto oculto, comprobado. Rechazado si el libro no es un consolidado o alguien lo tocó."""
    if MAPA not in paq.parte:
        raise Rechazado(f'Este archivo no es un consolidado de MdC Studio (no tiene la hoja oculta {MAPA}). '
                        'Importe el libro que exportó con «Un solo libro», guardado como .xlsx.')
    c = {a: v[1] for a, v in paq.celdas(MAPA)[0].items() if v[0] == 'v'}
    try:
        if c.get('A1') != 'mdc_studio_consolidado':
            raise ValueError
        if str(c.get('B1')) != str(FORMATO):
            raise Rechazado(f'El consolidado es de otra versión de la app (formato {c.get("B1")}). Vuelva a exportarlo.')
        t = ''.join(c[f'A{i}'][1:-1] for i in range(5, 5 + int(c['B3'])))
        if hashlib.sha256(t.encode('utf-8')).hexdigest() != c.get('B2'):
            raise ValueError
        return json.loads(t)
    except (KeyError, ValueError, TypeError) as e:
        if isinstance(e, Rechazado):
            raise
        raise Rechazado(f'La hoja oculta {MAPA} está dañada o incompleta: no se puede saber de qué MdC es cada celda. Vuelva a exportar.') from None


def validar(w, mapa):
    ronda = ronda_de(w)
    if mapa['ronda']['id'] != ronda['id']:
        raise Rechazado(f'El consolidado es de otra ronda: «{mapa["ronda"]["nombre"]}». El proyecto abierto es «{ronda["nombre"]}». '
                        'Abra ese proyecto y vuelva a importar.')
    faltan = [e[1] for e in ESCENARIOS if e[0] not in {x['code'] for x in mapa['escenarios']} or e[0] not in w.codes]
    if faltan:
        raise Rechazado(f'Faltan escenarios: {", ".join(faltan)}. El consolidado y el proyecto deben tener los seis.')
    otros = [e['nombre'] for e in mapa['escenarios'] if sha256(w.by_code(e['code'])['path']) != e['sha256']]
    if otros:
        raise Rechazado(f'Conflicto: después de exportar cambió el archivo original de {", ".join(otros)}. '
                        'No se aplicó nada. Exporte un consolidado nuevo y repita ahí los cambios.')


def movidas(paq, vuelta, ancla):
    """{(code, hoja)} donde se insertaron o eliminaron filas o columnas: la marca oculta ya no está en su celda."""
    vistas = {}
    for a, t in re.findall(r'<definedName\s([^>]*)>(.*?)</definedName>', paq.wb, re.S):
        if attr(' ' + a, 'name') == ANCLA and attr(' ' + a, 'localSheetId') is not None:
            vistas[int(attr(' ' + a, 'localSheetId'))] = des(t).rsplit('!', 1)[-1]
    out = set()
    for i, (h, _, _) in enumerate(paq.hojas):
        d = vuelta.tab.get(h.lower())
        if d and i in vistas and vistas[i] != ancla:
            out.add(d)
    return out


def _dentro(a, refs):
    c, r = split_addr(a)
    c = _col(c)
    for ref in refs:
        p = [split_addr(x) for x in ref.replace('$', '').split(':')]
        if _col(p[0][0]) <= c <= _col(p[-1][0]) and p[0][1] <= r <= p[-1][1]:
            return True
    return False


def _mismo_valor(a, b):
    if isinstance(a, bool) or isinstance(b, bool) or isinstance(a, str) or isinstance(b, str):
        return type(a) is type(b) and a == b
    return a == b or abs(a - b) <= 1e-15 * max(abs(a), abs(b))


def previa(w, path, nombre, avance=None, cancelado=None):
    """Lee el consolidado y arma la vista previa. No escribe nada."""
    avance, cancelado = avance or (lambda p, m: None), cancelado or (lambda: False)
    paq, bases = Paquete(path), {}
    try:
        avance(1, 'Comprobando el consolidado')
        mapa = leer_mapa(paq)
        avance(2, 'Comprobando los MdC originales')
        validar(w, mapa)
        V_ = Vuelta(w, mapa, paq)
        mov = movidas(paq, V_, mapa['ancla'])
        cambios, conflictos, revisadas = [], [], 0
        total = sum(len(e['hojas']) for e in mapa['escenarios'])
        hechas = 0
        for e in mapa['escenarios']:
            code = e['code']
            base = bases[code] = Paquete(w.by_code(code)['path'])
            hb, nb = V_.de_base(code)
            hl, nl = V_.de_libro(code)
            pn = e['prefijo_nombres']
            pre = "'" + e['hojas'][0][1].split(SEP)[0] + SEP
            for orig, *_ in e['hojas']:
                if cancelado():
                    raise Cancelado()
                avance(3 + 95 * hechas / total, f'Comparando {e["nombre"]} · {orig}')
                hechas += 1
                d = {'code': code, 'hoja': orig}
                if (code, orig) in mov:
                    conflictos.append({**d, 'addr': '', 'motivo': 'Se insertaron o eliminaron filas o columnas en esta pestaña; sus cambios no se pueden devolver celda a celda.'})
                    continue
                A, ca, ma = base.celdas(orig)
                B, cb, mb = paq.celdas(V_.pestana[(code, orig)])
                ed = e['ediciones'].get(orig) or {}
                revisadas += len(B)
                memo_a, memo_b, iguales = {}, {}, {}

                def na(a, x):
                    if x[0] == 's':
                        if x[1] not in memo_a:
                            memo_a[x[1]] = normal(ca[x[1]][1], ca[x[1]][0], hb, nb)
                        return memo_a[x[1]]
                    return normal(x[1], a, hb, nb)

                def nl_(a, x):
                    k = x[1] if x[0] == 's' else None
                    if k is not None and k in memo_b:
                        return memo_b[k]
                    a0, t = cb[k] if k is not None else (a, x[1])
                    r = normal(CELL_PUESTO.sub(r'\1', t) if 'SUBSTITUTE(CELL(' in t else t, a0, hl, nl)
                    if k is not None:
                        memo_b[k] = r
                    return r
                refs = None
                for a in A.keys() | B.keys() | ed.keys():
                    x, y = A.get(a), B.get(a)
                    if a in ed:                           # la app ya la había cambiado al exportar
                        v = ed[a]
                        x = None if v in (None, '') else ('f', v[1:]) if is_formula(v) else ('v', v)
                    if x is None and y is None:
                        continue
                    if x and y:
                        if x[0] == 'v' and y[0] == 'v':
                            if _mismo_valor(x[1], y[1]):
                                continue
                        elif x[0] in 'fs' and y[0] in 'fs':
                            if x[0] == 's' and y[0] == 's':   # mismo grupo compartido en los dos: se decide una vez
                                k = (x[1], y[1])
                                if k not in iguales:
                                    (m, t), (n, u) = ca[x[1]], cb[y[1]]
                                    iguales[k] = (m == n and mismo_texto(t, u, pre, pn)) or na(a, x) == nl_(a, y)
                                if iguales[k]:
                                    continue
                            elif x[0] == y[0] and mismo_texto(x[1], y[1], pre, pn) or na(a, x) == nl_(a, y):
                                continue
                        elif x[0] == 'm' and y[0] == 'm':
                            if ma[a][0] == mb[a][0] and normal(ma[a][1], a, hb, nb) == normal(mb[a][1], a, hl, nl):
                                continue
                    if refs is None:
                        refs = [r for r, _ in ma.values()], [r for r, _ in mb.values()]
                    matriz = (x and x[0] == 'm') or (y and y[0] == 'm')
                    if not matriz and (_dentro(a, refs[0]) or _dentro(a, refs[1])) and not (y and y[0] in 'fs'):
                        continue                          # resultado derramado de una matricial, no un dato
                    c = {**d, 'addr': a}
                    if matriz:
                        conflictos.append({**c, 'antes': _ver(x, ca, ma, a), 'despues': _ver(y, cb, mb, a),
                                           'motivo': 'Es una fórmula matricial: edítela en el MdC con Excel.'})
                        continue
                    if y is None:
                        nuevo = None
                    elif y[0] == 'v':
                        nuevo = y[1]
                    else:
                        t = y[1]
                        if y[0] == 's':
                            a0, t = cb[y[1]]
                            t = Translator('=' + t, origin=a0).translate_formula(a)[1:]
                        try:
                            nuevo = '=' + V_.traducir(t, code, mov, '#REF!' in str(_ver(x, ca, ma, a)))
                        except Conflicto as m:
                            conflictos.append({**c, 'antes': _ver(x, ca, ma, a), 'despues': '=' + t, 'motivo': f'La fórmula {m}.'})
                            continue
                    _clasificar(w, c, ed, nuevo, cambios, conflictos)
        for i, c in enumerate(cambios):
            c['i'] = i
        for i, c in enumerate(conflictos):
            c['i'] = i
        avisos = [f'La pestaña «{t}» se llama ahora «{r}»; se reconoció igual.' for t, r in V_.renombradas]
        nuevas = [h for h, _, _ in paq.hojas if h.lower() not in V_.tab and h not in (INDICE, MAPA) and not h.startswith(SEPARADOR)]
        if nuevas:
            avisos.append(f'Pestañas agregadas en Excel que no pasan a la app: {", ".join(nuevas[:8])}.')
        n = len(cambios)
        if n > 3000:
            avisos.append(f'Son {n:,} celdas distintas, muchas para una edición a mano: revise que no se haya pegado o movido un bloque por error.'.replace(',', '.'))
        return {'id': uuid.uuid4().hex[:10], 'archivo': nombre, 'ruta': path, 'ronda': mapa['ronda']['nombre'], 'exportado': mapa['exportado'],
                'revisadas': revisadas, 'cambios': cambios, 'conflictos': conflictos, 'avisos': avisos}
    finally:
        paq.cerrar()
        for b in bases.values():
            b.cerrar()


def _ver(x, comp, mat, a):
    if x is None:
        return None
    if x[0] == 'v':
        return x[1]
    if x[0] == 'f':
        return '=' + x[1]
    if x[0] == 'm':
        return '{=' + mat[a][1] + '}'
    a0, t = comp[x[1]]
    try:
        return Translator('=' + t, origin=a0).translate_formula(a)
    except Exception:  # noqa: BLE001 (solo para mostrar)
        return '=' + t


def _clasificar(w, c, ed, nuevo, cambios, conflictos):
    """Cambio aplicable, ya aplicado en la app, o conflicto porque la app también la cambió después de exportar."""
    code, hoja, a = c['code'], c['hoja'], c['addr']
    orig = w.original_content(code, hoja, a)
    base = ed[a] if a in ed else orig
    hoy = w.contenido_actual(code, hoja, a)
    if isinstance(hoy, dict) or isinstance(orig, dict):
        conflictos.append({**c, 'antes': str((orig or {}).get('array', '')) if isinstance(orig, dict) else None, 'despues': nuevo,
                           'motivo': 'Es una fórmula matricial: edítela en el MdC con Excel.'})
        return
    if igual(hoy, nuevo) and is_formula(hoy) == is_formula(nuevo):
        return                                            # la app ya tiene ese contenido
    f = {**c, 'antes': hoy, 'despues': nuevo,
         'tipo': 'blanco' if nuevo is None else 'formula' if is_formula(nuevo) else 'valor', 'pisa': is_formula(hoy) and not is_formula(nuevo)}
    if not igual(hoy, base):
        conflictos.append({**f, 'base': base, 'forzable': True,
                           'motivo': 'La app también cambió esta celda después de exportar. Marque «usar el de Excel» si vale el del consolidado.'})
    else:
        cambios.append(f)


def resumen(p):
    """Lo que ve el usuario: totales por escenario y las primeras celdas de cada uno."""
    esc, cambios, conf = [], [], []
    for code, nombre, *_ in ESCENARIOS:
        cs = [c for c in p['cambios'] if c['code'] == code]
        xs = [c for c in p['conflictos'] if c['code'] == code]
        t = Counter(c['tipo'] for c in cs)
        esc.append({'code': code, 'nombre': nombre, 'cambios': len(cs), 'valores': t['valor'], 'formulas': t['formula'], 'blancos': t['blanco'],
                    'pisan': sum(c['pisa'] for c in cs), 'conflictos': len(xs),
                    'hojas': [{'hoja': h, 'n': n} for h, n in Counter(c['hoja'] for c in cs).most_common()]})
        orden = lambda c: (c['hoja'], split_addr(c['addr'])[1], _col(split_addr(c['addr'])[0])) if c['addr'] else (c['hoja'], 0, 0)
        cambios += sorted(cs, key=orden)[:MAX_MOSTRAR]
        conf += sorted(xs, key=orden)[:MAX_MOSTRAR]
    return {**{k: p[k] for k in ('id', 'archivo', 'ronda', 'exportado', 'revisadas', 'avisos')}, 'escenarios': esc,
            'total': len(p['cambios']), 'n_conflictos': len(p['conflictos']), 'cambios': cambios, 'conflictos': conf}


def aplicar(w, p, forzar=()):
    """Al registro de la app, en una sola entrada. Si algo cambió en la app desde la vista previa, no aplica nada."""
    forzar = set(forzar or ())
    elegidos = p['cambios'] + [c for c in p['conflictos'] if c.get('forzable') and c['i'] in forzar]
    if not elegidos:
        raise ValueError('No hay cambios para aplicar.')
    with w.lock:
        otros = [c for c in elegidos if not igual(w.contenido_actual(c['code'], c['hoja'], c['addr']), c['antes'])]
        if otros:
            c = otros[0]
            raise ValueError(f'{len(otros)} celdas cambiaron en la app desde la vista previa (p. ej. {NOMBRE[c["code"]]} · {c["hoja"]}!{c["addr"]}). '
                             'Vuelva a importar el archivo para ver la comparación al día.')
        return w.edit(elegidos[0]['hoja'], [{'code': c['code'], 'sheet': c['hoja'], 'addr': c['addr'], 'content': c['despues']} for c in elegidos],
                      label=f'Importado del consolidado «{os.path.basename(p["archivo"])}»')
