"""¿Qué depende de esta celda? Grafo de dependencias de un MdC a partir de sus fórmulas.

- Se leen las referencias de cada fórmula (celdas, rangos, columnas enteras, con o sin hoja). No se siguen
  vínculos a otros libros ([n]), nombres definidos ni INDIRECT/OFFSET (se avisa).
- Índice inverso por hoja y columna: (fila inicial, fila final, celda que depende). Se arma una vez por archivo
  (≈ 20-40 s) y queda en caché en disco.
- La búsqueda recorre en anchura las celdas dependientes y resume por hoja, con las que llegan al precio:
  PRICING, DASHBOARD y las líneas del Anexo dentro del MdC (02_Servicios … 05_Integral).
"""
import collections
import os
import re

from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL

REF = re.compile(
    r"(?:(?P<hoja>'(?:[^']|'')+'|[A-Za-z_][\w\.]*)!)?"
    r"(?P<a>\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}(?=:))(?::(?P<b>\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}))?"
    r"(?![\w(])")
CADENA = re.compile(r'"(?:[^"]|"")*"')
MAXFILA = 1048576
HOJAS_ANEXO = {'02_Servicios': (8, 42), '03_Bloques': (8, 42), '04_Combinaciones': (8, 77), '05_Integral': (8, 42)}


def _parte(t):
    t = t.replace('$', '')
    m = re.fullmatch(r'([A-Z]{1,3})(\d*)', t)
    return CI(m.group(1)), (int(m.group(2)) if m.group(2) else None)


def referencias(formula, hoja_propia):
    """[(hoja, c0, r0, c1, r1)] de una fórmula (sin vínculos externos)."""
    f = CADENA.sub('""', formula)
    out = []
    for m in REF.finditer(f):
        ini = m.start()
        if ini and f[ini - 1] in ']':
            continue                                     # [n]Hoja!A1: otro libro
        if ini and (f[ini - 1].isalnum() or f[ini - 1] in '_.'):
            continue
        hoja = m.group('hoja')
        if hoja and ('[' in hoja):
            continue
        hoja = hoja.strip("'").replace("''", "'") if hoja else hoja_propia
        c0, r0 = _parte(m.group('a'))
        if m.group('b'):
            c1, r1 = _parte(m.group('b'))
        else:
            c1, r1 = c0, r0
        if r0 is None or r1 is None:
            if not m.group('b'):
                continue                                 # «A» suelto: no es referencia
            r0, r1 = 1, MAXFILA                          # columnas enteras A:C
        out.append((hoja, min(c0, c1), min(r0, r1), max(c0, c1), max(r0, r1)))
    return out


DINAMICA = re.compile(r'INDIRECT|OFFSET', re.I)


def construir(hojas):
    """Grafo {'nodos', 'inv', 'dinamicas'} a partir de [(hoja, {addr: [contenido, valor]})] en el orden del libro."""
    nodos, idn = [], {}
    inv = collections.defaultdict(list)                    # (hoja, col) -> [(r0, r1, id)]
    dinamicas = 0
    for hoja, d in hojas:
        for addr, (content, _v) in (d or {}).items():
            f = content['array'] if isinstance(content, dict) else content
            if not (isinstance(f, str) and f.startswith('=')):
                continue
            if DINAMICA.search(f):
                dinamicas += 1
            k = (hoja, addr)
            i = idn.get(k)
            if i is None:
                i = idn[k] = len(nodos)
                nodos.append(k)
            for (h, c0, r0, c1, r1) in referencias(f, hoja):
                if c1 - c0 > 300:
                    continue
                for c in range(c0, c1 + 1):
                    inv[(h, c)].append((r0, r1, i))
    return {'nodos': nodos, 'inv': dict(inv), 'dinamicas': dinamicas}


def guardar(g, cp):
    from .cachepk import guardar as _g
    _g(g, cp)                                          # comprimido y atómico (puede haber otro proceso armándolo)


class Grafo:
    def __init__(self, ws):
        self.ws = ws
        self.mem = {}

    def _construir(self, code):
        ws = self.ws
        m = ws.by_code(code)
        cp = ws._cache_path(m['hash'], 'dependencias') if m.get('hash') else None
        if cp:                                             # lo está armando el indexado en otro proceso: esperar
            import time
            t0 = time.time()
            while getattr(ws, '_grafos_armando', False) and not os.path.exists(cp) and time.time() - t0 < 300:
                time.sleep(.5)
        if cp and os.path.exists(cp):
            from .cachepk import leer
            return leer(cp)
        g = construir((hoja, ws._sheet(m, hoja)) for hoja in ws._book_index(m))
        if cp:
            guardar(g, cp)
        return g

    def grafo(self, code):
        if code not in self.mem:
            self.mem[code] = self._construir(code)
        return self.mem[code]

    def dependientes(self, code, hoja, celdas, limite=15000):
        """Celdas que dependen (directa o indirectamente) de las celdas dadas, resumidas."""
        g = self.grafo(code)
        nodos, inv = g['nodos'], g['inv']
        vistos, cola, nivel = set(), collections.deque(), {}
        for a in celdas:
            col, fila = re.fullmatch(r'([A-Z]+)(\d+)', a.upper()).groups()
            cola.append((hoja, CI(col), int(fila), 0))
        cortado = False
        while cola:
            h, c, r, n = cola.popleft()
            for (r0, r1, i) in inv.get((h, c), ()):
                if r0 <= r <= r1 and i not in vistos:
                    vistos.add(i)
                    nivel[i] = n + 1
                    if len(vistos) >= limite:
                        cortado = True
                        cola.clear()
                        break
                    hh, aa = nodos[i]
                    cc, rr = re.fullmatch(r'([A-Z]+)(\d+)', aa).groups()
                    cola.append((hh, CI(cc), int(rr), n + 1))
        por_hoja = collections.defaultdict(list)
        for i in vistos:
            por_hoja[nodos[i][0]].append(nodos[i][1])
        orden = lambda a: (int(re.sub(r'\D', '', a)), len(a), a)
        resumen = sorted(([h, len(v), sorted(v, key=orden)[:12]] for h, v in por_hoja.items()), key=lambda x: -x[1])
        # lo que llega al precio
        anexo = []
        for sh, (r0, r1) in HOJAS_ANEXO.items():
            filas = sorted({int(re.sub(r'\D', '', a)) for a in por_hoja.get(sh, []) if re.match(r'[H-P]\d', a)})
            for r in filas:
                if r0 <= r <= r1:
                    anexo.append([sh, r, self.ws._valor_base(code, sh, f'D{r}'), self.ws._valor_base(code, sh, f'E{r}')])
        claves = [x for x in ('PRICING!H27', 'DASHBOARD!D20', 'DASHBOARD!C20')
                  if x.split('!')[1] in por_hoja.get(x.split('!')[0], [])]
        return {'code': code, 'hoja': hoja, 'celdas': celdas, 'total': len(vistos), 'cortado': cortado,
                'por_hoja': resumen, 'anexo': anexo, 'claves': claves, 'dinamicas': g['dinamicas'],
                'en_hoja': {h: v for h, v in por_hoja.items()}}
