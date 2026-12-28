"""Libro consolidado: los seis MdC de la ronda en un solo Excel, para editarlos juntos y devolver los cambios a la app.

Aquí está la EXPORTACIÓN. La importación (leer el libro editado, vista previa y registro) está en consolidado_importar.py.

Se unen los paquetes .xlsx por dentro, parte por parte, sin abrir Excel ni LibreOffice y sin recalcular: cada hoja
conserva sus fórmulas y sus valores guardados. Lo que chocaría al juntar seis libros se renumera o se renombra:
- pestañas: prefijo corto del escenario («Indep PRICING»); las fórmulas, gráficos, validaciones, etc. siguen a la pestaña;
- nombres definidos (p. ej. meses_servicio existe en los seis): pasa a llamarse «Indep_meses_servicio», también en las
  fórmulas. Solo las hojas donde un INDIRECT lee el nombre escrito en una celda («tasas_l1») reciben además una copia
  local con el nombre de siempre. Los que nadie usa no viajan: Excel tarda en abrir con el cuadrado de los nombres;
- estilos, textos compartidos, vínculos externos [n], comentarios, dibujos, gráficos, tabla dinámica: índices nuevos.
Una característica del libro que no se sepa unir con seguridad detiene la exportación y se dice cuál es.

El libro es una copia de intercambio: la hoja oculta _MDC_MAP guarda de qué archivo, hoja y celda sale cada cosa.
Los MdC originales solo se leen.
"""
import datetime
import hashlib
import json
import os
import posixpath
import re
import threading
import time
import uuid
import zipfile
from collections import Counter, OrderedDict
from xml.sax.saxutils import escape, unescape

from lxml import etree

from . import metricas
from . import vinculos as V
from .xlsx_io import ERRORS, ruta_larga

FORMATO = 1                                               # versión del formato de intercambio (_MDC_MAP)
MAPA, INDICE, ANCLA = '_MDC_MAP', 'Índice', '_mdc_ancla'
ANCLA_CELDA = '$WZZ$900000'                               # si se insertan o borran filas o columnas, se mueve
# código interno, nombre visible, prefijo de la pestaña, prefijo de los nombres definidos, color del índice
ESCENARIOS = [('IND', 'Independiente', 'Indep', 'Indep', '1F4E79'),
              ('BLQ', 'Bloques M01 · M02 · M03', 'Bloques', 'Bloques', '7F6000'),
              ('B12', 'End User + Canales', 'EU+Can', 'EUCan', '375623'),
              ('B13', 'End User + Infra', 'EU+Inf', 'EUInf', '833C0B'),
              ('B23', 'Canales + Infra', 'Can+Inf', 'CanInf', '5B2C83'),
              ('T123', 'Integral', 'Integral', 'Integral', '9C0006')]
NOMBRE = {e[0]: e[1] for e in ESCENARIOS}
SEP = ' '                                                 # Excel siempre pone comillas: 'Indep PRICING'!A1 (con «·» no)
# Ver un MdC a la vez sin macros: una pestaña separadora de color por MdC («▶ Indep») y una vista personalizada por MdC
# (Vista › Vistas personalizadas): con «3 EU+Can» quedan el Índice, los seis separadores y solo las hojas de EU+Can.
SEPARADOR = '▶ '
VISTA_TODOS = '0 Todos los MdC'
# Después de <customSheetViews> en una hoja va, en este orden, cualquiera de estas (esquema de Excel)
TRAS_VISTAS = re.compile(r'<(?:mergeCells|phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|'
                         r'pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|'
                         r'drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\s>/]'
                         r'|</worksheet>')
# atributo de <sheetView> -> el mismo en <customSheetView> (si falta, al mostrar la vista Excel usaría el de fábrica)
VISTA_ATTR = (('showGridLines', 'showGridLines'), ('showRowColHeaders', 'showRowCol'), ('showZeros', 'zeroValues'),
              ('showFormulas', 'showFormulas'), ('showOutlineSymbols', 'outlineSymbols'), ('zoomScale', 'scale'),
              ('view', 'view'), ('topLeftCell', 'topLeftCell'), ('showRuler', 'showRuler'))


def vistas_hoja(vistas, code, cab, siempre=None):
    """<customSheetViews> de una hoja: una entrada por vista, con su mismo zoom, paneles y cuadrícula (para que mostrar
    la vista no los cambie) y su estado: siempre=hidden/veryHidden la deja así en todas; code=None (Índice) la muestra en
    todas; el separador de un MdC se ve en todas; las hojas de un MdC, solo en «Todos» y en la de ese MdC."""
    sv = re.search(r'<sheetView\b[^>]*?(?:/>|>.*?</sheetView>)', cab or '', re.S)
    attrs, hijos = '', ''
    if sv:
        t = re.match(r'<sheetView\b[^>]*', sv.group()).group()
        attrs = ''.join(f' {d}="{esc(attr(t, s))}"' for s, d in VISTA_ATTR if attr(t, s) is not None)
        pane = re.search(r'<pane\b[^>]*/>', sv.group())
        sels = re.findall(r'<selection\b[^>]*/>', sv.group())
        activo = attr(pane.group(), 'activePane') if pane else None
        sel = next((s for s in sels if attr(s, 'pane') == activo), sels[0] if sels else '')
        hijos = (pane.group() if pane else '') + sel
    o = []
    for _nombre, c, guid in vistas:
        estado = siempre or ('hidden' if code not in (None, 'SEP') and c not in (None, code) else None)
        o.append(f'<customSheetView guid="{guid}"{attrs}{f" state={chr(34)}{estado}{chr(34)}" if estado else ""}'
                 + (f'>{hijos}</customSheetView>' if hijos else '/>'))
    return f'<customSheetViews>{"".join(o)}</customSheetViews>'


def poner_vistas(x, vistas_xml):
    """Inserta <customSheetViews> en el XML de una hoja, en su sitio (tras sheetData y antes de mergeCells, etc.)."""
    a = x.rfind('</sheetData>')
    if a >= 0:
        a += len('</sheetData>')
    else:                                                 # <sheetData/> vacío
        i = x.find('<sheetData')
        if i < 0:
            raise NoSePuedeUnir('Una hoja no tiene datos (sheetData): no se pueden armar las vistas por MdC')
        a = x.find('/>', i) + 2
    m = TRAS_VISTAS.search(x, a)
    return x[:m.start()] + vistas_xml + x[m.start():]

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PRNS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
CAB = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
ENT = {'&quot;': '"', '&apos;': "'"}
GUID = re.compile(r'\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}')

# Relaciones que se saben copiar desde una hoja (y desde lo que cuelga de ella). Cualquier otra detiene la exportación.
COPIABLES = {'comments', 'documenttask', 'drawing', 'pivotTable', 'printerSettings', 'threadedComment', 'vmlDrawing',
             'hyperlink', 'image', 'chart', 'chartStyle', 'chartColorStyle', 'themeOverride', 'chartUserShapes',
             'pivotCacheDefinition', 'pivotCacheRecords', 'externalLinkPath', 'externalLinkLongPath'}
# Relaciones del libro: las que se unen aparte, y las que no viajan al consolidado (se avisa).
DE_LIBRO = {'worksheet', 'externalLink', 'styles', 'sharedStrings', 'theme', 'sheetMetadata', 'person', 'calcChain',
            'pivotCacheDefinition', 'rdRichValue', 'rdRichValueStructure', 'rdRichValueTypes'}
ITERACION = ('iterate', 'iterateCount', 'iterateDelta')    # «Habilitar cálculo iterativo» de Excel (calcPr)
NO_VIAJAN = {'customXml': 'propiedades de SharePoint (customXml)',
             'webextensiontaskpanes': 'panel de un complemento de Office (webextension)',
             'custom-properties': 'propiedades personalizadas del documento'}


class NoSePuedeUnir(ValueError):
    """El libro trae algo que no se sabe pasar al consolidado con seguridad."""


class Cancelado(Exception):
    pass


def esc(t):
    return escape(t, {'"': '&quot;', '\n': '&#10;', '\r': '&#13;', '\t': '&#9;'})   # un salto en un atributo se perdería


def des(t):
    if '&' not in t:
        return t
    if '&#' in t:                                         # &#183;: así escriben algunos programas lo que no es ASCII
        t = re.sub(r'&#(?:x([0-9a-fA-F]+)|(\d+));', lambda m: escape(chr(int(m[1], 16) if m[1] else int(m[2]))), t)
    return unescape(t, ENT)


def attr(tag, nombre):
    m = re.search(rf'(?:^|[\s]){re.escape(nombre)}="([^"]*)"', tag)
    return des(m.group(1)) if m else None


def sha256(path):
    h = hashlib.sha256()
    with open(ruta_larga(path), 'rb') as fh:
        for b in iter(lambda: fh.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


# ====================================================================== fórmulas
# Un solo recorrido: textos, errores, prefijos de hoja y nombres. Lo demás (celdas, números, operadores) no se toca.
TOK = re.compile(r'''"(?:[^"]|"")*"'''
                 r'''|\#(?:REF!|N/A|DIV/0!|VALUE!|NAME\?|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|BUSY!|PYTHON!|EXTERNAL!)'''
                 r'''|'(?P<c>(?:[^']|'')+)'!'''
                 r'''|(?P<v>\[\d+\])?(?P<h>(?:[^\W\d]|_)[\w.]*)!'''
                 r'''|(?P<s>\[\d+\])!'''
                 r'''|(?<![\w.$\\])(?P<n>(?:[^\W\d]|[_\\])[\w.\\?]*)(?![\w($]|\s*\()''')
CELDA = re.compile(r'\$?[A-Za-z]{1,3}\$?\d{1,7}$')
CELL_NOMBRE = re.compile(r'CELL\("filename",\s*[^()"]*\)', re.I)
CELL_PUESTO = re.compile(r'SUBSTITUTE\((CELL\("filename",\s*[^()"]*\)),"\][^"]*","\][^"]*"\)', re.I)


def comilla(hoja, vinc=''):
    return "'" + vinc + hoja.replace("'", "''") + "'!"


class Traductor:
    """Pasa las fórmulas de un MdC al consolidado: pestañas, vínculos [n] y nombres definidos."""

    def __init__(self, hojas, desplazar, n_ext, globales, locales, prefijo):
        self.hojas = {h.lower(): n for h, n in hojas.items()}
        self.orig = {h.lower(): h for h in hojas}
        self.desp, self.n_ext = desplazar, n_ext
        self.globales, self.locales, self.prefijo = globales, locales, prefijo   # {minúsculas: nombre}, {(hoja, minúsculas)}
        self.usos = {}                                    # hoja original (minúsculas) -> {nombres que lee con INDIRECT}
        self.usados = set()                               # nombres globales (minúsculas) que alguien usa
        self.cache = {}

    def _hoja(self, texto, donde):
        """'Hoja', '[3]Hoja' o 'Ini:Fin' -> prefijo nuevo, hoja propia (o None si es de otro libro)."""
        m = re.match(r'(.*)\[(\d+)\](.*)$', texto, re.S)
        if m:
            n = int(m.group(2))
            if n == 0:
                texto = m.group(3)
                if not texto:
                    return None, None
            elif n > self.n_ext:
                raise NoSePuedeUnir(f'{donde}: la fórmula usa el vínculo [{n}], que no existe en el libro')
            else:
                return comilla(m.group(3), f'{m.group(1)}[{n + self.desp}]') if m.group(3) else f'[{n + self.desp}]!', None
        partes = texto.split(':')
        nuevas = []
        for p in partes:
            h = self.hojas.get(p.lower())
            if h is None:
                raise KeyError(texto)
            nuevas.append(h)
        return comilla(':'.join(nuevas)), partes[0].lower()

    def __call__(self, f, hoja, donde='', suave=False):
        """f: fórmula sin «=». hoja: hoja original donde vive, o None si está fuera de una hoja (nombres, gráficos).
        suave: una hoja que no existe se deja tal cual (hipervínculos que ya venían rotos)."""
        if not f:
            return f
        k = hoja.lower() if hoja else None
        if not ("'" in f or '!' in f or '[' in f):
            c = self.cache.get((k, f))
            if c is not None:
                return c
        previa = None                                     # hoja del prefijo que acaba de pasar: Hoja!nombre

        def cambia(m):
            nonlocal previa
            t = m.group()
            c = m.group('c') or (m.group('h') and (m.group('v') or '') + m.group('h')) or m.group('s')
            if c:
                try:
                    nuevo, propia = self._hoja(c.replace("''", "'"), donde)
                except KeyError as e:
                    if suave:
                        return t
                    raise NoSePuedeUnir(f'{donde}: la fórmula lee la hoja «{e.args[0]}», que no existe en el libro') from None
                previa = (m.end(), propia or ('' if nuevo else None))
                return nuevo or ''
            n = m.group('n')
            if not n:
                return t
            en = k
            if previa and previa[0] == m.start():         # viene de Hoja!nombre o [n]!nombre
                en = previa[1]
                if en == '':                              # nombre de otro libro
                    return t
            b = n.lower()
            if b not in self.globales or CELDA.match(n):
                return t
            if (m.end() < len(f) and f[m.end()] == ':') or (m.start() and f[m.start() - 1] == ':'):
                return t                                  # columna entera A:C, no el nombre «A»
            if en and (en, b) in self.locales:
                return t
            if previa and previa[0] == m.start() and en:
                raise NoSePuedeUnir(f'{donde}: la fórmula lee el nombre «{n}» a través de una hoja')
            self.usados.add(b)
            return self.prefijo + self.globales[b]
        r = TOK.sub(cambia, f)
        if not ("'" in f or '!' in f or '[' in f):
            self.cache[(k, f)] = r
        return r


def poner_cell(f, orig, nueva):
    """CELL("filename") da el nombre de la pestaña: se le quita el prefijo para que los títulos digan lo de siempre."""
    q = lambda t: t.replace('"', '""')
    return CELL_NOMBRE.sub(lambda m: f'SUBSTITUTE({m.group()},"]{q(nueva)}","]{q(orig)}")', f)


def nombres_pestanas(hojas, prefijo, usados):
    """{hoja original: pestaña} con el prefijo del escenario, en 31 caracteres y sin repetir."""
    out = OrderedDict()
    for h in hojas:
        base = f'{prefijo}{SEP}{h}'
        n, k = base[:31].rstrip(" '"), 2
        while n.lower() in usados:
            suf = f'~{k}'
            n, k = base[:31 - len(suf)] + suf, k + 1
        usados.add(n.lower())
        out[h] = n
    return out


# ====================================================================== un MdC de origen
class Libro:
    def __init__(self, code, path):
        self.code, self.path = code, path
        self.z = zipfile.ZipFile(ruta_larga(path))
        self.partes = set(self.z.namelist())
        self.wb = self.texto('xl/workbook.xml')
        self.rels = self.relaciones('xl/workbook.xml')
        ct = self.texto('[Content_Types].xml')
        self.ct_ext = {attr(t, 'Extension').lower(): attr(t, 'ContentType') for t in re.findall(r'<Default\s[^>]*>', ct)}
        self.ct_parte = {attr(t, 'PartName').lstrip('/'): attr(t, 'ContentType') for t in re.findall(r'<Override\s[^>]*>', ct)}
        self.hojas = []                                   # [(nombre, sheetId, estado, parte)]
        for t in re.findall(r'<sheet\s[^>]*/>', self.wb):
            rel = self.rels.get(attr(t, 'r:id'))
            if not rel or rel['tipo'] != 'worksheet':
                raise NoSePuedeUnir(f'la hoja «{attr(t, "name")}» no es una hoja de cálculo normal (gráfico suelto o macro)')
            self.hojas.append((attr(t, 'name'), int(attr(t, 'sheetId')), attr(t, 'state'), rel['parte']))
        self.ext = [self.rels[r]['parte'] for r in re.findall(r'<externalReference\s[^>]*?r:id="([^"]+)"', self.wb)]
        self.nombres = []                                 # [(atributos sin localSheetId, nombre, n.º de hoja o None, texto)]
        for a, t in re.findall(r'<definedName\s([^>]*)>(.*?)</definedName>', self.wb, re.S):
            loc = attr(a, 'localSheetId')
            resto = re.sub(r'\s*\b(?:name|localSheetId)="[^"]*"', '', ' ' + a).strip()
            self.nombres.append((resto, attr(a, 'name'), int(loc) if loc is not None else None, des(t)))

    def texto(self, parte):
        return self.z.read(parte).decode('utf-8-sig')

    def relaciones(self, parte):
        """{rId: {'tipo', 'target', 'externo', 'parte'}} de una parte del paquete."""
        d, b = posixpath.split(parte)
        p = posixpath.join(d, '_rels', b + '.rels')
        out = OrderedDict()
        if p not in self.partes:
            return out
        for t in re.findall(r'<(?:\w+:)?Relationship\s[^>]*>', self.texto(p)):
            tg, externo = attr(t, 'Target'), attr(t, 'TargetMode') == 'External'
            destino = None
            if not externo and not tg.startswith('#'):
                destino = tg.lstrip('/') if tg.startswith('/') else posixpath.normpath(posixpath.join(d, tg))
            out[attr(t, 'Id')] = {'tipo': attr(t, 'Type').rsplit('/', 1)[-1], 'uri': attr(t, 'Type'), 'target': tg,
                                  'externo': externo, 'parte': destino}
        return out

    def tipo(self, parte):
        return self.ct_parte.get(parte) or self.ct_ext.get(parte.rsplit('.', 1)[-1].lower()) or 'application/octet-stream'

    def del_libro(self, tipo):
        return next((r['parte'] for r in self.rels.values() if r['tipo'] == tipo), None)


# ====================================================================== estilos y textos
class Estilos:
    """Un solo styles.xml con los de todos los libros, sin repetir los iguales."""
    LISTAS = ('fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'dxfs')
    LIMITE = {'cellXfs': 65000, 'fonts': 32000, 'cellStyleXfs': 65000}

    def __init__(self):
        self.lista = {k: [] for k in self.LISTAS}
        self.indice = {k: {} for k in self.LISTAS}
        self.fmt, self.fmt_txt = {}, []                   # código de formato -> id
        self.cs, self.cs_txt = {}, []                     # nombre de estilo -> xfId
        self.resto, self.avisos = None, []
        self.ns, self.ignorables = {}, set()              # prefijos XML de todos los libros, declarados una vez arriba

    @staticmethod
    def _q(t):
        return f'{{{NS}}}{t}'

    def _txt(self, el):
        """XML del elemento sin los xmlns que ya se declaran en <styleSheet> (así los iguales se reconocen)."""
        s = etree.tostring(el, encoding='unicode', with_tail=False)
        return re.sub(r'\sxmlns(?::(\w+))?="([^"]*)"', lambda m: '' if (self.ns.get(m.group(1)) or NS) == m.group(2) else m.group(), s)

    def _poner(self, k, el):
        s = self._txt(el)
        i = self.indice[k].get(s)
        if i is None:
            i = self.indice[k][s] = len(self.lista[k])
            self.lista[k].append(s)
            if i >= self.LIMITE.get(k, 1 << 30):
                raise NoSePuedeUnir(f'los seis libros juntos superan el límite de Excel de estilos ({k})')
        return i

    def agregar(self, xml):
        """-> (mapa de cellXfs, mapa de dxfs) de ese libro."""
        raiz = etree.fromstring(xml)
        for pre, uri in raiz.nsmap.items():
            if pre and self.ns.setdefault(pre, uri) != uri:
                raise NoSePuedeUnir(f'los estilos usan el prefijo XML «{pre}» con dos significados')
        self.ignorables.update((raiz.get('{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable') or '').split())
        sec = {etree.QName(e).localname: e for e in raiz if isinstance(e.tag, str)}
        col = sec.get('colors')
        idx = etree.tostring(col.find(self._q('indexedColors'))) if col is not None and col.find(self._q('indexedColors')) is not None else b''
        ext = sec.get('extLst')
        if self.resto is None:
            self.resto = {'indexados': idx, 'colors': col, 'extLst': ext}
        elif self.resto['indexados'] != idx:
            raise NoSePuedeUnir('los libros tienen paletas de colores distintas (indexedColors)')
        ts = sec.get('tableStyles')
        if ts is not None and len(ts):
            raise NoSePuedeUnir('hay estilos de tabla propios (tableStyles)')
        fmt = {}
        for e in sec.get('numFmts', ()):
            c = e.get('formatCode')
            if c not in self.fmt:
                self.fmt[c] = 164 + len(self.fmt)
            fmt[e.get('numFmtId')] = str(self.fmt[c])
        mapa = {k: [self._poner(k, e) for e in sec.get(k, ())] for k in ('fonts', 'fills', 'borders')}

        def xf(e, con_estilo=None):
            e = etree.fromstring(etree.tostring(e))
            for a, k in (('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders')):
                if e.get(a) is not None and int(e.get(a)) < len(mapa[k]):
                    e.set(a, str(mapa[k][int(e.get(a))]))
            if e.get('numFmtId') in fmt:
                e.set('numFmtId', fmt[e.get('numFmtId')])
            if con_estilo is not None and e.get('xfId') is not None:
                e.set('xfId', str(con_estilo[int(e.get('xfId'))]))
            return e
        # cellStyleXfs: uno por estilo con nombre (dos estilos iguales con distinto nombre no comparten número)
        base_xf = list(sec.get('cellStyleXfs', ()))
        csx, sin_nombre = [None] * len(base_xf), {}
        for e in sec.get('cellStyles', ()):
            e = etree.fromstring(etree.tostring(e))
            i, n = int(e.get('xfId')), e.get('name')
            aspecto = self._txt(xf(base_xf[i]))
            base, k = n, 2
            while n.lower() in self.cs and self.lista['cellStyleXfs'][self.cs[n.lower()]] != aspecto:
                n, k = f'{base} ({k})', k + 1
            if n.lower() not in self.cs:
                self.cs[n.lower()] = len(self.lista['cellStyleXfs'])
                self.lista['cellStyleXfs'].append(aspecto)
                e.set('xfId', str(self.cs[n.lower()]))
                if n != base:                             # mismo nombre con otro aspecto: «Normal 2 (2)»
                    e.set('name', n)
                    for a in [a for a in e.attrib if a in ('builtinId', 'iLevel', 'customBuiltin') or a.endswith('}uid')]:
                        del e.attrib[a]
                self.cs_txt.append(self._txt(e))
            if csx[i] is None:
                csx[i] = self.cs[n.lower()]
        for i, e in enumerate(base_xf):
            if csx[i] is None:
                csx[i] = self._poner('cellStyleXfs', xf(e))
        dx = []
        for e in sec.get('dxfs', ()):
            e = etree.fromstring(etree.tostring(e))
            for nf in e.iter(self._q('numFmt')):
                if nf.get('numFmtId') in fmt:
                    nf.set('numFmtId', fmt[nf.get('numFmtId')])
            dx.append(self._poner('dxfs', e))
        return [self._poner('cellXfs', xf(e, csx)) for e in sec.get('cellXfs', ())], dx

    def propio(self, fuente='', relleno='', borde='', xf=''):
        """Estilo para el Índice. -> n.º de cellXfs"""
        def p(k, cuerpo):
            return self._poner(k, etree.fromstring(f'<{k[:-1]} xmlns="{NS}">{cuerpo}</{k[:-1]}>'))
        f = p('fonts', fuente or '<sz val="11"/><name val="Calibri"/><family val="2"/>')
        r = p('fills', relleno or '<patternFill patternType="none"/>')
        b = p('borders', borde or '<left/><right/><top/><bottom/><diagonal/>')
        return self._poner('cellXfs', etree.fromstring(
            f'<xf xmlns="{NS}" numFmtId="0" fontId="{f}" fillId="{r}" borderId="{b}" xfId="0" applyFont="1" applyFill="1" '
            f'applyBorder="1" applyAlignment="1">{xf or "<alignment vertical=" + chr(34) + "center" + chr(34) + "/>"}</xf>'))

    def xml(self):
        o = [CAB, f'<styleSheet xmlns="{NS}"' + ''.join(f' xmlns:{k}="{u}"' for k, u in self.ns.items())
             + (f' mc:Ignorable="{" ".join(sorted(self.ignorables))}"' if self.ignorables else '') + '>']
        if self.fmt:
            o.append(f'<numFmts count="{len(self.fmt)}">' + ''.join(f'<numFmt numFmtId="{i}" formatCode="{esc(c)}"/>' for c, i in self.fmt.items()) + '</numFmts>')
        def lista(k, xs):
            if xs:
                o.append(f'<{k} count="{len(xs)}">' + ''.join(xs) + f'</{k}>')
        for k in ('fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs'):
            lista(k, self.lista[k])
        lista('cellStyles', self.cs_txt)
        lista('dxfs', self.lista['dxfs'])
        o.append('<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
        for k in ('colors', 'extLst'):
            e = (self.resto or {}).get(k)
            if e is not None:
                o.append(self._txt(e))
        o.append('</styleSheet>')
        return ''.join(o).encode('utf-8')


class Textos:
    """Un solo sharedStrings.xml."""

    def __init__(self):
        self.lista, self.indice, self.cab = [], {}, set()

    def agregar(self, xml):
        cab = re.search(r'<sst\s[^>]*>', xml).group()
        self.cab.update(re.findall(r'\sxmlns:\w+="[^"]*"', cab))
        m = []
        for si in re.findall(r'<si>.*?</si>|<si/>', xml, re.S):
            i = self.indice.get(si)
            if i is None:
                i = self.indice[si] = len(self.lista)
                self.lista.append(si)
            m.append(i)
        return m

    def poner(self, t):
        return self.agregar(f'<sst ><si><t xml:space="preserve">{escape(t)}</t></si></sst>')[0]

    def xml(self):
        return (CAB + f'<sst xmlns="{NS}"{"".join(sorted(self.cab))} uniqueCount="{len(self.lista)}">' + ''.join(self.lista) + '</sst>').encode('utf-8')


class Metadatos:
    """metadata.xml (fórmulas de matriz dinámica: cm; errores enriquecidos: vm) y xl/richData."""

    def __init__(self):
        self.cab, self.tipos, self.futuros, self.celda, self.valor = '', OrderedDict(), OrderedDict(), [], []
        self.rv, self.est, self.rvtipos, self.ct = [], [], None, {}

    def agregar(self, L):
        """-> (mapa cm, mapa vm) de índices 1…n de ese libro."""
        p = L.del_libro('sheetMetadata')
        rv = L.del_libro('rdRichValue')
        rvb = 0
        if rv:
            est = L.del_libro('rdRichValueStructure')
            x, e = L.texto(rv), L.texto(est)
            ests = re.findall(r'<s\s[^>]*?(?:/>|>.*?</s>)', e, re.S)
            vals = re.findall(r'<rv\s[^>]*?(?:/>|>.*?</rv>)', x, re.S)
            if any('t="r"' in s or 't="spb"' in s or 't="a"' in s for s in ests) or re.search(r'<(?:fb|spb)\b', x):
                raise NoSePuedeUnir('hay tipos de datos enlazados (imágenes en celdas, acciones o geografía)')
            rvb, eb = len(self.rv), len(self.est)
            self.rv += [re.sub(r'(<rv\s[^>]*?\bs=")(\d+)', lambda m: m.group(1) + str(int(m.group(2)) + eb), v, count=1) for v in vals]
            self.est += ests
            self.rvtipos = self.rvtipos or L.z.read(L.del_libro('rdRichValueTypes'))
            for t in ('rdRichValue', 'rdRichValueStructure', 'rdRichValueTypes'):
                r = next(r for r in L.rels.values() if r['tipo'] == t)
                self.ct[t] = (L.tipo(r['parte']), r['uri'])
        if not p:
            return {}, {}
        x = L.texto(p)
        raros = set(re.findall(r'<(\w+)[\s>]', re.sub(r'<extLst>.*?</extLst>', '', x, flags=re.S))) - {
            'metadata', 'metadataTypes', 'metadataType', 'futureMetadata', 'bk', 'cellMetadata', 'valueMetadata', 'rc', 'xml'}
        if raros:
            raise NoSePuedeUnir(f'metadatos de celda de un tipo no previsto ({", ".join(sorted(raros))})')
        if not self.cab:
            self.cab = re.search(r'<metadata\s[^>]*>', x).group()
        for d in re.findall(r'\sxmlns:\w+="[^"]*"', re.search(r'<metadata\s[^>]*>', x).group()):
            if d.split('=')[0] not in self.cab:
                self.cab = self.cab[:-1] + d + '>'
        tipo, fut = {}, {}
        for i, t in enumerate(re.findall(r'<metadataType\s[^>]*/>', x), 1):
            n = attr(t, 'name')
            if n not in self.tipos:
                self.tipos[n] = t
            tipo[i] = (n, list(self.tipos).index(n) + 1)
        for n, cuerpo in re.findall(r'<futureMetadata\s[^>]*?name="([^"]+)"[^>]*>(.*?)</futureMetadata>', x, re.S):
            lst, pos = self.futuros.setdefault(n, []), fut.setdefault(n, [])
            for b in re.findall(r'<bk>.*?</bk>', cuerpo, re.S):
                b = re.sub(r'(<xlrd:rvb\s+i=")(\d+)', lambda m: m.group(1) + str(int(m.group(2)) + rvb), b)
                if b not in lst:                          # Excel rechaza el libro si un registro está repetido
                    lst.append(b)
                pos.append(lst.index(b))

        def bloque(tag, dest):
            m, b = {}, re.search(rf'<{tag}\s[^>]*>(.*?)</{tag}>', x, re.S)
            for i, bk in enumerate(re.findall(r'<bk>.*?</bk>', b.group(1), re.S) if b else (), 1):
                def rc(r):
                    n, t = tipo[int(r.group(1))]
                    v = int(r.group(2))
                    return f'<rc t="{t}" v="{fut[n][v] if n in fut else v}"/>'
                bk = re.sub(r'<rc t="(\d+)" v="(\d+)"/>', rc, bk)
                if bk not in dest:
                    dest.append(bk)
                m[str(i)] = str(dest.index(bk) + 1)
            return m
        return bloque('cellMetadata', self.celda), bloque('valueMetadata', self.valor)

    def xml(self):
        o = [CAB, self.cab, f'<metadataTypes count="{len(self.tipos)}">', *self.tipos.values(), '</metadataTypes>']
        o += [f'<futureMetadata name="{n}" count="{len(b)}">{"".join(b)}</futureMetadata>' for n, b in self.futuros.items()]
        for tag, b in (('cellMetadata', self.celda), ('valueMetadata', self.valor)):
            if b:
                o.append(f'<{tag} count="{len(b)}">{"".join(b)}</{tag}>')
        return ''.join(o + ['</metadata>']).encode('utf-8')


# ====================================================================== la unión
ETIQ = re.compile(r'<(?:c ([^>]*?)(/?)>(?:(<f)([^>]*?)(?:/>|>([^<]*)</f>))?(?:(<v(?: [^>]*)?>)([^<]*)</v>)?|row ([^>]*)>)')


class Union:
    def __init__(self, fuentes, dst, ronda, avance=None, cancelado=None):
        """fuentes: [{'code', 'path' (lo que se copia), 'original', 'sha256', 'archivo', 'ediciones', 'sin_recalcular'}]"""
        self.fuentes, self.dst, self.ronda = fuentes, dst, ronda
        self.avance = avance or (lambda pct, msg: None)
        self.cancelado = cancelado or (lambda: False)
        self.estilos, self.textos, self.meta = Estilos(), Textos(), Metadatos()
        self.ct_ext, self.ct_parte = {}, {}
        self.n_parte, self.avisos = Counter(), []
        self.rel_libro = []                               # [(rId, tipo, destino)]
        self.hojas_xml, self.ext_xml, self.nombres_xml, self.pivot_xml = [], [], [], []
        self.personas, self.conteo = OrderedDict(), {}
        self.pestanas = {INDICE.lower(), MAPA.lower()}
        self.n_hoja = 1                                   # sheetId y archivo de hoja; la 1 es el Índice
        self.nombres_vistos = set()

    # ---------------------------------------------------------------- paquete
    def _escribir(self, parte, datos, tipo=None):
        if self.cancelado():
            raise Cancelado()
        if isinstance(datos, str):
            datos = datos.encode('utf-8')
        zi = zipfile.ZipInfo(parte, date_time=self.fecha.timetuple()[:6])
        zi.compress_type = zipfile.ZIP_STORED if parte.endswith('.png') else zipfile.ZIP_DEFLATED
        self.zout.writestr(zi, datos, compresslevel=4)
        if tipo:
            self.ct_parte[parte] = tipo

    def _nueva(self, parte):
        """Nombre libre para una parte: xl/drawings/drawing12.xml."""
        d, b = posixpath.split(parte)
        base, e = posixpath.splitext(b)
        base = re.sub(r'\d+$', '', base) or 'parte'
        self.n_parte[(d, base, e)] += 1
        return f'{d}/{base}{self.n_parte[(d, base, e)]}{e}'

    def _rels(self, parte, rels):
        if not rels:
            return
        d, b = posixpath.split(parte)
        self._escribir(f'{d}/_rels/{b}.rels', CAB + f'<Relationships xmlns="{PRNS}">' + ''.join(
            f'<Relationship Id="{esc(i)}" Type="{esc(u)}" Target="{esc(t)}"{" TargetMode=" + chr(34) + "External" + chr(34) if x else ""}/>'
            for i, u, t, x in rels) + '</Relationships>')

    def _copiar(self, parte):
        """Copia una parte (y lo que cuelga de ella) con nombre nuevo. -> nombre nuevo"""
        if parte in self.copiadas:
            return self.copiadas[parte]
        L, nueva = self.L, self._nueva(parte)
        self.copiadas[parte] = nueva
        rels = []
        for i, r in L.relaciones(parte).items():
            if r['tipo'] not in COPIABLES:
                raise NoSePuedeUnir(f'{parte}: relación «{r["tipo"]}» no prevista')
            rels.append(self._rel(i, r))
        ct = L.tipo(parte)
        self.conteo[self.code][re.sub(r'\d+$', '', posixpath.splitext(posixpath.basename(parte))[0])] += 1
        if parte.endswith(('.xml', '.vml')):
            x = L.texto(parte)
            if L.tipo(parte).endswith('+xml') or parte.endswith('.vml'):
                x = self._traducir_parte(parte, x)
            self._escribir(nueva, x)
        else:
            self._escribir(nueva, L.z.read(parte))
        ext = nueva.rsplit('.', 1)[-1].lower()
        if parte not in L.ct_parte and self.ct_ext.setdefault(ext, ct) == ct:
            pass
        else:
            self.ct_parte[nueva] = ct
        self._rels(nueva, rels)
        return nueva

    def _rel(self, i, r):
        """Relación de una parte copiada -> (id, tipo, destino nuevo, ¿externa?)"""
        if r['parte'] is None:
            t = r['target']
            if t.startswith('#'):
                u = V.unquote(t[1:])
                n = self.tr(u, None, 'hipervínculo', suave=True)
                t = '#' + n if n != u else t
            return i, r['uri'], t, r['externo']
        if r['parte'] not in self.L.partes:
            raise NoSePuedeUnir(f'falta la parte {r["parte"]} del libro')
        return i, r['uri'], '/' + self._copiar(r['parte']), False

    def _traducir_parte(self, parte, x):
        """Referencias a hojas dentro de gráficos, dibujos, comentarios y tablas dinámicas."""
        tr = lambda t, d: esc(self.tr(des(t), None, f'{parte} ({d})'))
        if '/charts/' in parte:
            x = re.sub(r'(<(?:\w+:)?f>)([^<]+)(</)', lambda m: m.group(1) + tr(m.group(2), 'gráfico') + m.group(3), x)
        elif parte.endswith('.vml'):
            x = re.sub(r'(<x:Fmla\w+>)([^<]+)(</)', lambda m: m.group(1) + tr(m.group(2), 'control') + m.group(3), x)
        elif '/drawings/' in parte:
            x = re.sub(r'(\stextlink=")([^"]+)(")', lambda m: m.group(1) + tr(m.group(2), 'forma') + m.group(3), x)
        elif re.search(r'/pivotCache/pivotCacheDefinition', parte):
            def ws(m):
                t = m.group()
                h = attr(t, 'sheet')
                if h and h.lower() in self.tr.hojas:
                    t = re.sub(r'\bsheet="[^"]*"', lambda _: f'sheet="{esc(self.tr.hojas[h.lower()])}"', t)
                n = attr(t, 'name')
                if n and n.lower() in self.tr.globales:
                    t = re.sub(r'(\s)name="[^"]*"', lambda q: f'{q.group(1)}name="{esc(self.tr.prefijo + self.tr.globales[n.lower()])}"', t)
                return t
            x = re.sub(r'<worksheetSource\s[^>]*>', ws, x)
        elif '/pivotTables/' in parte:
            def cid(m):
                if m.group(2) not in self.pivotes:
                    raise NoSePuedeUnir('una tabla dinámica no tiene su caché en el libro')
                return m.group(1) + self.pivotes[m.group(2)]
            x = re.sub(r'(<pivotTableDefinition\s[^>]*?\bcacheId=")(\d+)', cid, x)
        if any(k in parte for k in ('comments', 'threadedComment', 'documenttask')):
            # los seis libros nacieron de la misma plantilla: los comentarios traen los mismos identificadores
            def g(m):
                return self._guid(m.group()) if m.group().upper() in self.guids else m.group()
            x = GUID.sub(g, x)
        return x

    def _guid(self, g):
        return '{' + str(uuid.uuid5(uuid.NAMESPACE_OID, self.code + g.upper())).upper() + '}'

    # ---------------------------------------------------------------- cada libro
    def _preparar(self, i, f):
        """Todo lo que hay que saber de un libro antes de copiar sus hojas."""
        L, e = Libro(f['code'], f['path']), next(e for e in ESCENARIOS if e[0] == f['code'])
        for r in list(L.rels.values()) + list(L.relaciones('').values()):
            t = r['tipo']
            if t in NO_VIAJAN:
                self.no_viajan.setdefault(NO_VIAJAN[t], []).append(e[1])
            elif t not in DE_LIBRO | {'officeDocument', 'core-properties', 'extended-properties', 'classificationlabels', 'thumbnail'}:
                raise NoSePuedeUnir(f'{e[1]}: el libro trae «{t}», que no está previsto en el consolidado')
        if re.search(r'<customWorkbookView\s', L.wb):
            self.no_viajan.setdefault('vistas personalizadas', []).append(e[1])
        base = {'date1904': attr(re.search(r'<workbookPr[^>]*>', L.wb).group(), 'date1904') in ('1', 'true'),
                'calc': {k: v for k, v in re.findall(r'(\w+)="([^"]*)"', (re.search(r'<calcPr[^>]*>', L.wb) or [''])[0])
                         if k not in ('calcId', 'calcCompleted', 'fullCalcOnLoad', 'calcOnSave', 'forceFullCalc')}}
        # cálculo iterativo (p. ej. penalidades con referencia circular): no impide unir. Si un MdC lo usa, el consolidado
        # itera en todas sus pestañas (a un libro sin referencias circulares no le cambia nada). Al volver, cada MdC
        # conserva su propia configuración: las ediciones se aplican sobre su archivo.
        it = {k: base['calc'].pop(k) for k in ITERACION if k in base['calc']}
        if it.get('iterate') in ('1', 'true'):
            self.iteracion.append((e[1], it))
        if self.base is None:
            self.base = base
        elif base != self.base:
            raise NoSePuedeUnir(f'{e[1]}: usa otra configuración de fechas o de cálculo que el Independiente')
        tema = L.z.read(L.del_libro('theme'))
        if self.tema is None:
            self.tema = tema
        elif tema != self.tema:
            raise NoSePuedeUnir(f'{e[1]}: usa otro tema de colores; las celdas cambiarían de color')
        hojas = nombres_pestanas([h[0] for h in L.hojas], e[2], self.pestanas)
        orden = [h[0].lower() for h in L.hojas]
        glob = {n.lower(): n for _, n, loc, _ in L.nombres if loc is None}
        loc = {(orden[l], n.lower()) for _, n, l, _ in L.nombres if l is not None}
        tr = Traductor(hojas, len(self.ext_xml), len(L.ext), glob, loc, e[3] + '_')
        xfs, dx = self.estilos.agregar(L.z.read(L.del_libro('styles')))
        ss = L.del_libro('sharedStrings')
        tx = self.textos.agregar(L.texto(ss)) if ss else []
        cm, vm = self.meta.agregar(L)
        ext = []
        tabla = V.tabla(f['path'])
        for n, p in enumerate(L.ext, 1):                  # los vínculos conservan su destino y sus valores guardados
            self.L, self.copiadas, self.tr, self.code = L, {}, tr, f['code']
            nueva = self._copiar(p)
            rid = f'rIdE{len(self.ext_xml) + 1}'
            self.ext_xml.append(f'<externalReference r:id="{rid}"/>')
            self.rel_libro.append((rid, RNS + '/externalLink', '/' + nueva))
            ext.append([len(self.ext_xml), n, tabla[n]['archivo'], tabla[n]['destino']])
        guids = set()
        for p in L.partes:
            if 'threadedComment' in p or 'documenttask' in p:
                x = L.texto(p)
                for m in re.findall(r'<(?:threadedComment|Task|Event|Comment)\s[^>]*?\bid="(\{[^"]+\})"', x):
                    guids.add(m.upper())
        pers = L.del_libro('person')
        if pers:
            for t in re.findall(r'<person\s[^>]*?(?:/>|>.*?</person>)', L.texto(pers), re.S):
                self.personas.setdefault(attr(t, 'id'), t)
            self.personas_cab = re.search(r'<personList[^>]*>', L.texto(pers)).group()
        return {'L': L, 'e': e, 'f': f, 'hojas': hojas, 'tr': tr, 'xfs': xfs, 'dxfs': dx, 'tx': tx, 'cm': cm, 'vm': vm,
                'ext': ext, 'guids': guids, 'orden': orden, 'copiadas': {}, 'pivotes': None, 'mapa_hojas': [], 'loc': {}}

    def _hoja(self, p, n, nombre, sid, estado, parte):
        L, tr, nueva = p['L'], p['tr'], p['hojas'][nombre]
        x = L.texto(parte)
        if not re.search(r'<worksheet[\s>]', x[:3000]):
            raise NoSePuedeUnir(f'«{nombre}»: el XML de la hoja no tiene la forma que guarda Excel')
        a, b = x.find('<sheetData'), x.rfind('</sheetData>')
        if b < 0:
            b = x.find('/>', a)
        cab, datos, pie = x[:a], x[a:b], x[b:]
        donde = f'{p["e"][1]} · {nombre}'
        xfs, tx, cm, vm, cuenta = p['xfs'], p['tx'], p['cm'], p['vm'], p['cuenta']
        cache_attr, es_indirecta = {}, 'INDIRECT(' in datos
        textos_ind, glob = set(), tr.globales

        def atributos(r):
            """' s="12" t="s" cm="1"' -> (con los índices nuevos, ¿texto compartido?)"""
            y = re.sub(r'(\ss=")(\d+)', lambda m: m.group(1) + str(xfs[int(m.group(2))]), r)
            if ' cm="' in y:
                y = re.sub(r'(\scm=")(\d+)', lambda m: m.group(1) + cm.get(m.group(2), m.group(2)), y)
            if ' vm="' in y:
                y = re.sub(r'(\svm=")(\d+)', lambda m: m.group(1) + vm.get(m.group(2), m.group(2)), y)
            return y, ' t="s"' in y

        def celda(m):
            g = m.groups()
            if g[0] is None:                              # <row …>: estilo de la fila
                r = g[7]
                if ' s="' in r:
                    r = re.sub(r'(\ss=")(\d+)', lambda q: q.group(1) + str(xfs[int(q.group(2))]), r)
                return f'<row {r}>'
            at = g[0]
            k = at.find('" ') + 1 if at.startswith('r="') else 0
            resto = at[k:] if k else ('' if at.startswith('r="') else ' ' + at)
            c = cache_attr.get(resto)
            if c is None:
                c = cache_attr[resto] = atributos(resto)
            o = ['<c ', at[:k] if k else (at if resto == '' else ''), c[0], g[1], '>']
            if g[2]:
                f = g[4]
                cuenta['formulas'] += 1
                if f:
                    t = des(f)
                    if 'CELL("filename"' in t:
                        t = poner_cell(tr(t, nombre, donde), nombre, nueva)
                    else:
                        t = tr(t, nombre, donde)
                    if len(t) > 8192:
                        raise NoSePuedeUnir(f'{donde}: una fórmula supera el largo máximo de Excel al nombrar las pestañas nuevas')
                    o += ['<f', g[3], '>', escape(t), '</f>']
                elif f is None:
                    o += ['<f', g[3], '/>']
                else:
                    o += ['<f', g[3], '></f>']
            if g[5]:
                v = g[6]
                cuenta['valores'] += 1
                if es_indirecta and v and not v[0].isdigit():
                    textos_ind.add(v.lower())
                if c[1]:
                    i = int(v)
                    if es_indirecta:
                        textos_ind.add(i)
                    v = str(tx[i])
                o += [g[5], v, '</v>']
            cuenta['celdas'] += 1
            return ''.join(o)
        datos = ETIQ.sub(celda, datos)
        if es_indirecta:                                  # INDIRECT(celda): la celda dice el nombre («tasas_l1»)
            txt = {t if isinstance(t, str) else des(re.sub(r'<[^>]+>', '', self.textos.lista[tx[t]])).strip().lower() for t in textos_ind}
            tr.usos[nombre.lower()] = {t for t in txt if t in glob}
            if any('!' in t and t.split('!')[0].strip("'") in tr.hojas for t in txt):
                self.avisos.append(f'{donde}: hay textos con nombre de hoja que una fórmula INDIRECT podría leer; '
                                   'dentro del consolidado esa fórmula puede dar error (al importar no afecta).')

        dxfs = p['dxfs']

        def resto(t):
            t = re.sub(r'(\sdxfId=")(\d+)', lambda m: m.group(1) + str(dxfs[int(m.group(2))]), t)
            t = re.sub(r'(<(?:\w+:)?(?:formula[12]?|f)>)([^<]+)(</)', lambda m: m.group(1) + escape(tr(des(m.group(2)), nombre, donde + ' (regla)')) + m.group(3), t)
            t = re.sub(r'(<hyperlink\s[^>]*?\slocation=")([^"]+)', lambda m: m.group(1) + esc(tr(des(m.group(2)), None, donde, suave=True)), t)
            t = re.sub(r'(<dataRef\s[^>]*?\ssheet=")([^"]+)', lambda m: m.group(1) + esc(tr.hojas.get(des(m.group(2)).lower(), des(m.group(2)))), t)
            return t
        cab = re.sub(r'(<col\s[^>]*?\sstyle=")(\d+)', lambda m: m.group(1) + str(xfs[int(m.group(2))]), cab)
        cab = re.sub(r'\stabSelected="(?:1|true)"', '', cab)   # si no, las pestañas quedan agrupadas y se editan juntas
        cab = re.sub(r'(<sheetPr\s[^>]*?)\scodeName="[^"]*"', r'\1', cab)
        for raro, que in (('<tableParts', 'tablas de Excel (ListObject)'), ('<oleObjects', 'objetos incrustados'),
                          ('<controls', 'controles de formulario'), ('<customSheetViews', 'vistas personalizadas de hoja')):
            if raro in pie:
                raise NoSePuedeUnir(f'{donde}: la hoja tiene {que}, que el consolidado no sabe conservar')
        for k, pat in (('validaciones', r'<(?:x14:)?dataValidation\s'), ('formatos condicionales', r'<cfRule\s'), ('hipervínculos', r'<hyperlink\s')):
            cuenta[k] += len(re.findall(pat, pie))
        self.L, self.copiadas, self.tr, self.code, self.guids, self.pivotes = L, p['copiadas'], tr, p['f']['code'], p['guids'], p['pivotes']
        rels = []
        for i, r in L.relaciones(parte).items():
            if r['tipo'] not in COPIABLES:
                raise NoSePuedeUnir(f'{donde}: la hoja tiene «{r["tipo"]}», que el consolidado no sabe conservar')
            rels.append(self._rel(i, r))
        dst = f'xl/worksheets/sheet{n}.xml'
        siempre = estado if estado in ('hidden', 'veryHidden') else None          # oculta en su MdC: en todas las vistas
        x = poner_vistas(resto(cab) + datos + resto(pie), vistas_hoja(self.vistas, p['f']['code'], cab, siempre))
        self._escribir(dst, x, CT + 'worksheet+xml')
        self._rels(dst, rels)
        self._registrar_hoja(n, nueva, estado)
        p['mapa_hojas'].append([nombre, nueva, sid, n])

    def _registrar_hoja(self, n, nombre, estado=None):
        self.hojas_xml.append(f'<sheet name="{esc(nombre)}" sheetId="{n}"{f" state={chr(34)}{estado}{chr(34)}" if estado else ""} r:id="rIdH{n}"/>')
        self.rel_libro.append((f'rIdH{n}', RNS + '/worksheet', f'/xl/worksheets/sheet{n}.xml'))

    def _nombre(self, nombre, texto, hoja=None, resto=''):
        k = (hoja, nombre.lower())
        if k in self.nombres_vistos:
            return
        self.nombres_vistos.add(k)
        self.nombres_xml.append(f'<definedName name="{esc(nombre)}"{f" localSheetId={chr(34)}{hoja}{chr(34)}" if hoja is not None else ""}'
                                f'{" " + resto if resto else ""}>{escape(texto)}</definedName>')

    def _nombres(self, p):
        """Nombres definidos del libro: los locales tal cual, los globales que alguien usa (con prefijo) y las copias
        locales para INDIRECT."""
        L, tr, e = p['L'], p['tr'], p['e']
        pos = {h.lower(): n - 1 for h, _, _, n in p['mapa_hojas']}     # n.º de hoja (desde 0) en el consolidado
        glob = {n.lower(): (n, texto, resto) for resto, n, loc, texto in L.nombres if loc is None}
        for resto, n, loc, texto in L.nombres:
            if loc is not None:
                self._nombre(n, tr(texto, None, f'{e[1]} · nombre «{n}»'), pos[p['orden'][loc]], resto)
        for h, usados in sorted(tr.usos.items()):
            for b in sorted(usados):
                n, texto, resto = glob[b]
                self._nombre(n, tr(texto, None, f'{e[1]} · nombre «{n}»'), pos[h], resto)
        hechos = set()
        while tr.usados - hechos:                         # un nombre puede usar otro
            for b in sorted(tr.usados - hechos):
                hechos.add(b)
                n, texto, resto = glob[b]
                self._nombre(tr.prefijo + n, tr(texto, None, f'{e[1]} · nombre «{n}»'), None, resto)
        p['cuenta']['nombres'], p['cuenta']['nombres sin uso'] = len(hechos), len(glob) - len(hechos)
        for h, nueva, _, n in p['mapa_hojas']:
            self._nombre(ANCLA, comilla(nueva) + ANCLA_CELDA, n - 1, 'hidden="1"')

    # ---------------------------------------------------------------- hojas propias
    def _indice(self, libros):
        E = self.estilos
        fu = lambda sz, color, neg=True, sub=False: (f'{"<b/>" if neg else ""}{"<u/>" if sub else ""}<sz val="{sz}"/><color rgb="FF{color}"/>'
                                                     '<name val="Calibri"/><family val="2"/>')
        solido = lambda c: f'<patternFill patternType="solid"><fgColor rgb="FF{c}"/><bgColor indexed="64"/></patternFill>'
        linea = '<left/><right/><top/><bottom style="thin"><color rgb="FFD9D9D9"/></bottom><diagonal/>'
        centro = '<alignment horizontal="center" vertical="center" wrapText="1"/>'
        largo = '<alignment vertical="center" wrapText="1"/>'
        s_tit, s_sub = E.propio(fu(18, '1F2937')), E.propio(fu(11, '6B7280', False))
        s_cab = E.propio(fu(11, 'FFFFFF'), solido('1F2937'), '', centro)
        s_txt, s_cen = E.propio(fu(11, '1F2937', False), '', linea, largo), E.propio(fu(11, '1F2937', False), '', linea, centro)
        s_lnk = E.propio(fu(11, '0563C1', False, True), '', linea, largo)
        filas, enlaces, uniones = [], [], []

        def fila(r, celdas, alto=None):
            o = []
            for c, v, s in celdas:
                if v is None:
                    o.append(f'<c r="{c}{r}" s="{s}"/>')
                elif isinstance(v, (int, float)):
                    o.append(f'<c r="{c}{r}" s="{s}"><v>{v}</v></c>')
                else:
                    o.append(f'<c r="{c}{r}" s="{s}" t="s"><v>{self.textos.poner(v)}</v></c>')
            filas.append(f'<row r="{r}"{f" ht={chr(34)}{alto}{chr(34)} customHeight={chr(34)}1{chr(34)}" if alto else ""}>{"".join(o)}</row>')
        fila(1, [('A', f'Consolidado de los MdC · {self.ronda["nombre"]}', s_tit)], 30)
        fila(2, [('A', f'Generado el {self.fecha:%d-%m-%Y a las %H:%M} por MdC Studio. Copia de intercambio: edite aquí y vuelva a la app con «Traer los cambios».', s_sub)])
        fila(4, [(c, t, s_cab) for c, t in zip('ABCDEFG', ('Escenario', 'Pestañas', 'Hojas', 'Ocultas', 'Fórmulas', 'Ediciones de la app incluidas', 'Archivo del proyecto'))], 32)
        r = 5
        for p in libros:
            e, c = p['e'], p['cuenta']
            prim = next((h[1] for h, o in zip(p['mapa_hojas'], p['L'].hojas) if not o[2]), p['mapa_hojas'][0][1])
            s_esc = E.propio(fu(12, 'FFFFFF', True, True), solido(e[4]), linea, largo)
            ed = sum(len(v) for v in p['f']['ediciones'].values())
            fila(r, [('A', e[1], s_esc), ('B', f'{e[2]}{SEP}…', s_cen), ('C', len(p['mapa_hojas']), s_cen),
                     ('D', sum(1 for h in p['L'].hojas if h[2]), s_cen), ('E', c['formulas'], s_cen), ('F', ed, s_cen),
                     ('G', p['f']['archivo'], s_txt)], 30)
            enlaces.append((f'A{r}', p['separador'][1] if p.get('separador') else prim, f'Ir a {e[1]}'))
            r += 1
        r += 1
        notas = ['Cómo se usa',
                 f'Ver un solo MdC: Vista › Vistas personalizadas › elija «1 Indep» … «6 Integral» › Mostrar (quedan el Índice, '
                 f'las pestañas ▶ de cada MdC y solo las hojas del elegido). «{VISTA_TODOS}» vuelve a mostrar todo.',
                 '1. Edite valores o fórmulas en las pestañas de cada escenario y guarde el libro como .xlsx.',
                 '2. En MdC Studio, «📚 Un solo libro» → «Traer los cambios» (o «Importar consolidado editado»). Verá una vista previa antes de aplicar.',
                 'No cambie el nombre de las pestañas, ni inserte o elimine filas, columnas u hojas: esos cambios no se pueden devolver a los MdC.',
                 'Los nombres definidos llevan el prefijo del escenario (meses_servicio → Indep_meses_servicio); al importar vuelven a su nombre.',
                 'Un cambio en el Independiente no pasa solo a los demás escenarios: edite la misma celda en cada uno, o propáguelo en la app.',
                 'Solo vuelven a la app los valores y las fórmulas. El formato, los comentarios y los gráficos editados aquí no.']
        for i, t in enumerate(notas):
            fila(r, [('A', t, E.propio(fu(12, '1F2937')) if not i else s_sub)])
            r += 1
        r += 1
        fila(r, [(c, e[1], E.propio(fu(11, 'FFFFFF'), solido(e[4]), '', centro)) for c, e in zip('ABCDEFG', (p['e'] for p in libros))], 22)
        r += 1
        for k in range(max(len(p['mapa_hojas']) for p in libros)):
            cs = []
            for c, p in zip('ABCDEFG', libros):
                if k < len(p['mapa_hojas']):
                    h, nueva, _, _ = p['mapa_hojas'][k]
                    oc = bool(p['L'].hojas[k][2])
                    cs.append((c, h + (' (oculta)' if oc else ''), s_txt if oc else s_lnk))
                    if not oc:
                        enlaces.append((f'{c}{r}', nueva, h))
            fila(r, cs)
            r += 1
        x = (CAB + f'<worksheet xmlns="{NS}" xmlns:r="{RNS}"><sheetPr><tabColor rgb="FF1F2937"/></sheetPr><dimension ref="A1:G{r}"/>'
             '<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/>'
             '<selection pane="bottomLeft" activeCell="A5" sqref="A5"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
             '<cols><col min="1" max="6" width="31" customWidth="1"/><col min="7" max="7" width="78" customWidth="1"/></cols>'
             f'<sheetData>{"".join(filas)}</sheetData><hyperlinks>'
             + ''.join(f'<hyperlink ref="{a}" location="{esc(comilla(h) + "A1")}" tooltip="{esc(t)}" display="{esc(t)}"/>' for a, h, t in enlaces)
             + '</hyperlinks><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/></worksheet>')
        x = poner_vistas(x, vistas_hoja(self.vistas, None, x))
        self._escribir('xl/worksheets/sheet1.xml', x, CT + 'worksheet+xml')
        return len(enlaces)

    def _separador(self, p, n):
        """Pestaña de color «▶ Indep» al comienzo de las hojas de cada MdC: qué es, cómo ver solo ese MdC y enlaces a
        sus hojas. No es de ningún MdC: no viaja de vuelta a la app."""
        E, e = self.estilos, p['e']
        fu = lambda sz, color, neg=True, sub=False: (f'{"<b/>" if neg else ""}{"<u/>" if sub else ""}<sz val="{sz}"/><color rgb="FF{color}"/>'
                                                     '<name val="Calibri"/><family val="2"/>')
        linea = '<left/><right/><top/><bottom style="thin"><color rgb="FFD9D9D9"/></bottom><diagonal/>'
        s_tit = E.propio(fu(20, 'FFFFFF'), f'<patternFill patternType="solid"><fgColor rgb="FF{e[4]}"/><bgColor indexed="64"/></patternFill>')
        s_sub, s_neg = E.propio(fu(11, '6B7280', False)), E.propio(fu(12, '1F2937'))
        s_lnk, s_txt = E.propio(fu(11, '0563C1', False, True), '', linea), E.propio(fu(11, '9CA3AF', False), '', linea)
        vista = next(v[0] for v in self.vistas if v[1] == p['f']['code'])
        filas, enlaces = [], []

        def fila(r, v, s, alto=None):
            filas.append(f'<row r="{r}"{f" ht={chr(34)}{alto}{chr(34)} customHeight={chr(34)}1{chr(34)}" if alto else ""}>'
                         f'<c r="A{r}" s="{s}" t="s"><v>{self.textos.poner(v)}</v></c></row>')
        fila(1, f'  {e[1]}', s_tit, 40)
        fila(2, f'Archivo: {p["f"]["archivo"]}', s_sub)
        fila(4, 'Ver solo este MdC', s_neg)
        fila(5, f'Vista › Vistas personalizadas › «{vista}» › Mostrar. Quedan el Índice, estas pestañas ▶ y solo las hojas de {e[2]}.', s_sub)
        fila(6, f'Para volver a ver todo: «{VISTA_TODOS}». Para un clic: clic derecho en «Vistas personalizadas» › Agregar a la barra de acceso rápido.', s_sub)
        fila(8, f'Hojas de {e[2]}', s_neg)
        r = 9
        for nombre, _sid, estado, _parte in p['L'].hojas:
            nueva, oculta = p['hojas'][nombre], estado in ('hidden', 'veryHidden')
            fila(r, nombre + (' (oculta)' if oculta else ''), s_txt if oculta else s_lnk)
            if not oculta:
                enlaces.append((f'A{r}', nueva, nombre))
            r += 1
        vista_hoja = '<sheetView showGridLines="0" workbookViewId="0"/>'
        x = (CAB + f'<worksheet xmlns="{NS}" xmlns:r="{RNS}"><sheetPr><tabColor rgb="FF{e[4]}"/></sheetPr><dimension ref="A1:A{r}"/>'
             f'<sheetViews>{vista_hoja}</sheetViews><sheetFormatPr defaultRowHeight="15"/>'
             '<cols><col min="1" max="1" width="120" customWidth="1"/></cols>'
             f'<sheetData>{"".join(filas)}</sheetData>{vistas_hoja(self.vistas, "SEP", vista_hoja)}<hyperlinks>'
             + ''.join(f'<hyperlink ref="{a}" location="{esc(comilla(h) + "A1")}" display="{esc(t)}"/>' for a, h, t in enlaces)
             + '</hyperlinks><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/></worksheet>')
        self._escribir(f'xl/worksheets/sheet{n}.xml', x, CT + 'worksheet+xml')
        nombre = SEPARADOR + e[2]
        self._registrar_hoja(n, nombre)
        p['separador'] = (n, nombre)

    def _vistas_libro(self, libros):
        """<customWorkbookViews>: «0 Todos los MdC» abre en el Índice; la de cada MdC, en su pestaña ▶. Sin filas u
        ocultas ni impresión: mostrar una vista solo cambia qué pestañas se ven."""
        sep = {p['f']['code']: p['separador'][0] for p in libros if p.get('separador')}
        return '<customWorkbookViews>' + ''.join(
            f'<customWorkbookView name="{esc(nombre)}" guid="{guid}" includePrintSettings="0" includeHiddenRowCol="0" '
            f'maximized="1" windowWidth="1280" windowHeight="720" tabRatio="850" activeSheetId="{sep.get(c, 1)}"/>'
            for nombre, c, guid in self.vistas) + '</customWorkbookViews>'

    def _mapa(self, n, datos):
        """Hoja muy oculta: A1:B3 identifican el libro; desde la fila 5, el mapa en JSON por tramos."""
        t = json.dumps(datos, ensure_ascii=False, separators=(',', ':'))
        t = t.replace('_x', '\\u005fx')                   # Excel lee «_x0041_» en un texto como un carácter
        tramos = [t[i:i + 30000] for i in range(0, len(t), 30000)]
        # sin escapes raros: cada tramo es un texto normal de celda
        filas = [('mdc_studio_consolidado', str(FORMATO)), ('sha256', hashlib.sha256(t.encode('utf-8')).hexdigest()), ('tramos', str(len(tramos)))]
        o = [f'<row r="{i}"><c r="A{i}" t="s"><v>{self.textos.poner(a)}</v></c><c r="B{i}" t="s"><v>{self.textos.poner(b)}</v></c></row>'
             for i, (a, b) in enumerate(filas, 1)]
        o += [f'<row r="{i}"><c r="A{i}" t="s"><v>{self.textos.poner("|" + b + "|")}</v></c></row>' for i, b in enumerate(tramos, 5)]
        self._escribir(f'xl/worksheets/sheet{n}.xml', CAB + f'<worksheet xmlns="{NS}"><sheetData>{"".join(o)}</sheetData>'
                       f'{vistas_hoja(self.vistas, None, "", "veryHidden")}</worksheet>', CT + 'worksheet+xml')
        self._registrar_hoja(n, MAPA, 'veryHidden')

    # ---------------------------------------------------------------- todo
    def correr(self):
        t0 = time.time()
        self.fecha = datetime.datetime.now()
        self.base = self.tema = None
        self.iteracion = []                         # [(escenario, {iterate, iterateCount, iterateDelta})]
        g = lambda: '{' + str(uuid.uuid4()).upper() + '}'
        # vistas personalizadas: (nombre, código del MdC o None = todos, guid). El número las ordena en el menú de Excel.
        self.vistas = [(VISTA_TODOS, None, g())] + [(f'{i} {e[2]}', e[0], g()) for i, e in enumerate(ESCENARIOS, 1)
                                                   if e[0] in {f['code'] for f in self.fuentes}]
        self.no_viajan = OrderedDict()
        self.guids, self.pivotes = set(), {}
        libros = []
        with zipfile.ZipFile(ruta_larga(self.dst), 'w', zipfile.ZIP_DEFLATED, allowZip64=True) as self.zout:
            try:
                for i, f in enumerate(self.fuentes):
                    self.avance(1 + i, f'Leyendo {NOMBRE[f["code"]]}')
                    self.conteo[f['code']] = Counter()
                    p = self._preparar(i, f)
                    p['cuenta'] = Counter()
                    p['pivotes'] = {}
                    for t in re.findall(r'<pivotCache\s[^>]*>', p['L'].wb):
                        p['pivotes'][attr(t, 'cacheId')] = str(sum(len(q['pivotes']) for q in libros) + len(p['pivotes']) + 1)
                    libros.append(p)
                self.hojas_xml.append(None)               # sitio del Índice, que se escribe al final
                total = sum(p['L'].z.getinfo(h[3]).file_size for p in libros for h in p['L'].hojas)
                hecho = 0
                for p in libros:
                    self.n_hoja += 1
                    self._separador(p, self.n_hoja)           # «▶ Indep», antes de sus hojas
                    for h in p['L'].hojas:
                        self.n_hoja += 1
                        self.avance(8 + 84 * hecho / total, f'{p["e"][1]} · {h[0]}')
                        self._hoja(p, self.n_hoja, *h)
                        hecho += p['L'].z.getinfo(h[3]).file_size
                    for t in re.findall(r'<pivotCache\s[^>]*>', p['L'].wb):
                        cid, parte = p['pivotes'][attr(t, 'cacheId')], p['L'].rels[attr(t, 'r:id')]['parte']
                        self.L, self.copiadas, self.tr, self.code = p['L'], p['copiadas'], p['tr'], p['f']['code']
                        nueva = self._copiar(parte)
                        self.pivot_xml.append(f'<pivotCache cacheId="{cid}" r:id="rIdP{cid}"/>')
                        self.rel_libro.append((f'rIdP{cid}', RNS + '/pivotCacheDefinition', '/' + nueva))
                    sueltas = [x for x in p['L'].partes if re.match(r'xl/(?:drawings|charts|comments|threadedComments|media|pivotTables|tables|ctrlProps|embeddings|activeX|slicers)', x)
                               and '/_rels/' not in x and x not in p['copiadas']]
                    if sueltas:
                        self.avisos.append(f'{p["e"][1]}: {len(sueltas)} partes sueltas del libro, sin hoja que las use, no se copiaron.')
                    self._nombres(p)
                self.avance(93, 'Índice, estilos y nombres')
                self._cerrar(libros)
                info = self._resumen(libros)
            finally:
                for p in libros:
                    p['L'].z.close()
        info['segundos'] = round(time.time() - t0, 1)
        info['bytes'] = os.path.getsize(ruta_larga(self.dst))
        return info

    def _cerrar(self, libros):
        self._indice(libros)
        self.hojas_xml[0] = f'<sheet name="{INDICE}" sheetId="1" r:id="rIdH1"/>'
        self.rel_libro.insert(0, ('rIdH1', RNS + '/worksheet', '/xl/worksheets/sheet1.xml'))
        datos = {'formato': FORMATO, 'ronda': self.ronda, 'exportado': self.fecha.isoformat(timespec='seconds'), 'ancla': ANCLA_CELDA,
                 'escenarios': [{'code': p['f']['code'], 'nombre': p['e'][1], 'archivo': p['f']['archivo'], 'sha256': p['f']['sha256'],
                                 'prefijo_nombres': p['tr'].prefijo, 'hojas': p['mapa_hojas'], 'vinculos': p['ext'],
                                 'ediciones': p['f']['ediciones']} for p in libros]}
        self._mapa(self.n_hoja + 1, datos)
        sueltas = [('styles', 'xl/styles.xml', self.estilos.xml(), CT + 'styles+xml', RNS + '/styles'),
                   ('textos', 'xl/sharedStrings.xml', self.textos.xml(), CT + 'sharedStrings+xml', RNS + '/sharedStrings'),
                   ('tema', 'xl/theme/theme1.xml', self.tema, 'application/vnd.openxmlformats-officedocument.theme+xml', RNS + '/theme')]
        if self.meta.tipos:
            sueltas.append(('meta', 'xl/metadata.xml', self.meta.xml(), CT + 'sheetMetadata+xml', RNS + '/sheetMetadata'))
        if self.meta.rv:
            ns = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
            for t, parte, d in (('rdRichValue', 'rdrichvalue.xml', CAB + f'<rvData xmlns="{ns}" count="{len(self.meta.rv)}">{"".join(self.meta.rv)}</rvData>'),
                                ('rdRichValueStructure', 'rdrichvaluestructure.xml', CAB + f'<rvStructures xmlns="{ns}" count="{len(self.meta.est)}">{"".join(self.meta.est)}</rvStructures>'),
                                ('rdRichValueTypes', 'rdRichValueTypes.xml', self.meta.rvtipos)):
                sueltas.append((t, 'xl/richData/' + parte, d, *self.meta.ct[t]))
        if self.personas:
            sueltas.append(('pers', 'xl/persons/person.xml', CAB + self.personas_cab + ''.join(self.personas.values()) + '</personList>',
                            'application/vnd.ms-excel.person+xml', 'http://schemas.microsoft.com/office/2017/10/relationships/person'))
        for k, parte, d, ct, uri in sueltas:
            self._escribir(parte, d, ct)
            self.rel_libro.append((f'rIdL_{k}', uri, '/' + parte))
        calc = ''.join(f' {k}="{v}"' for k, v in self.base['calc'].items())
        if self.iteracion:                          # el más exigente de los MdC que iteran (Excel: 100 vueltas, 0,001)
            n = max(int(float(it.get('iterateCount', 100))) for _q, it in self.iteracion)
            d = min(float(it.get('iterateDelta', 0.001)) for _q, it in self.iteracion)
            calc += f' iterate="1" iterateCount="{n}" iterateDelta="{d!r}"'
            self.avisos.append(f'{", ".join(q for q, _it in self.iteracion)} usa cálculo iterativo (referencias circulares): '
                               'el consolidado itera en todas sus pestañas. Al descargar, cada MdC conserva su propia configuración.')
        # calcId 191029 = motor de Excel 365: con el 191028 de los originales Excel recalcula TODO al abrir. Los valores
        # guardados vienen de los MdC; solo se pide recálculo si hay ediciones de la app aún sin recalcular.
        calc += ' calcId="191029"' + (' fullCalcOnLoad="1"' if any(p['f']['sin_recalcular'] for p in libros) else '')
        mc = 'xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"'
        cf = re.search(r'<ext\s[^>]*calcfeatures[^>]*>.*?</ext>', libros[0]['L'].wb, re.S)
        self._escribir('xl/workbook.xml', CAB + f'<workbook xmlns="{NS}" xmlns:r="{RNS}"><fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="30807"/>'
                       f'<workbookPr{" date1904=" + chr(34) + "1" + chr(34) if self.base["date1904"] else ""} updateLinks="never"/>'
                       '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" tabRatio="850" firstSheet="0" activeTab="0"/></bookViews>'
                       f'<sheets>{"".join(self.hojas_xml)}</sheets>'
                       + (f'<externalReferences>{"".join(self.ext_xml)}</externalReferences>' if self.ext_xml else '')
                       + f'<definedNames>{"".join(self.nombres_xml)}</definedNames><calcPr{calc}/>'
                       + self._vistas_libro(libros)
                       + (f'<pivotCaches>{"".join(self.pivot_xml)}</pivotCaches>' if self.pivot_xml else '')
                       + (f'<extLst>{cf.group()}</extLst>' if cf else '') + '</workbook>', CT + 'sheet.main+xml')
        self._rels('xl/workbook.xml', [(i, u, t, False) for i, u, t in self.rel_libro])
        raiz = [('rId1', RNS + '/officeDocument', 'xl/workbook.xml', False),
                ('rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml', False)]
        et = [p['L'].z.read('docMetadata/LabelInfo.xml') if 'docMetadata/LabelInfo.xml' in p['L'].partes else None for p in libros]
        if et[0]:
            if len(set(et)) > 1:
                self.avisos.append('Los MdC no tienen la misma etiqueta de confidencialidad: el consolidado lleva la del Independiente.')
            r = next(r for r in libros[0]['L'].relaciones('').values() if r['tipo'] == 'classificationlabels')
            self._escribir('docMetadata/LabelInfo.xml', et[0], libros[0]['L'].ct_parte.get('docMetadata/LabelInfo.xml'))
            raiz.append(('rId3', r['uri'], 'docMetadata/LabelInfo.xml', False))
        z = self.fecha.astimezone(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
        self._escribir('docProps/core.xml', CAB + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                       'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                       f'<dc:title>{escape("Consolidado de los MdC · " + self.ronda["nombre"])}</dc:title><dc:creator>MdC Studio</dc:creator>'
                       f'<dcterms:created xsi:type="dcterms:W3CDTF">{z}</dcterms:created></cp:coreProperties>',
                       'application/vnd.openxmlformats-package.core-properties+xml')
        self._escribir('_rels/.rels', CAB + f'<Relationships xmlns="{PRNS}">' + ''.join(
            f'<Relationship Id="{i}" Type="{u}" Target="{t}"/>' for i, u, t, _ in raiz) + '</Relationships>')
        ext = {'rels': 'application/vnd.openxmlformats-package.relationships+xml', 'xml': 'application/xml', **self.ct_ext}
        ext['xml'] = 'application/xml'
        self._escribir('[Content_Types].xml', CAB + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                       + ''.join(f'<Default Extension="{e}" ContentType="{esc(c)}"/>' for e, c in ext.items())
                       + ''.join(f'<Override PartName="/{esc(q)}" ContentType="{esc(c)}"/>' for q, c in self.ct_parte.items()) + '</Types>')

    def _resumen(self, libros):
        for que, quien in self.no_viajan.items():
            self.avisos.append(f'No va en el consolidado: {que} ({", ".join(dict.fromkeys(quien)) if len(set(quien)) < len(libros) else "los seis"}). '
                               'Los MdC la conservan.')
        sin = sum(p['cuenta']['nombres sin uso'] for p in libros)
        if sin:
            self.avisos.append(f'No van {sin} nombres definidos que ninguna fórmula, regla ni gráfico usa (muchos son #REF!). Los MdC los conservan.')
        pend = [p['e'][1] for p in libros if p['f']['sin_recalcular']]
        if pend:
            self.avisos.append(f'Ediciones de la app aún sin recalcular en {", ".join(pend)}: Excel las calcula al abrir el libro.')
        return {'avisos': self.avisos, 'hojas': self.n_hoja - 1, 'estilos': len(self.estilos.lista['cellXfs']),
                'textos': len(self.textos.lista), 'nombres': len(self.nombres_xml), 'vinculos': len(self.ext_xml),
                'escenarios': [{'nombre': p['e'][1], 'hojas': len(p['mapa_hojas']), **p['cuenta'], 'partes': dict(self.conteo[p['f']['code']])} for p in libros]}


# ====================================================================== desde la app
def ronda_de(w):
    """Identidad de la ronda: el proyecto abierto."""
    meta = w._load_json('proyecto.json', {}) or {}
    b = os.path.basename(w.root)
    return {'id': b if os.path.basename(os.path.dirname(w.root)) == 'proyectos' else 'principal',
            'nombre': meta.get('nombre') or 'BBVA Perú 2027-2031'}


def faltantes(w):
    """Escenarios que el proyecto no tiene (hacen falta los seis)."""
    return [e[1] for e in ESCENARIOS if e[0] not in w.codes]


def fuentes(w, tmp):
    """De cada MdC: el original si no tiene ediciones; si tiene, el archivo ya recalculado o una copia con ellas."""
    out = []
    for code, *_ in ESCENARIOS:
        m, ed = w.by_code(code), w.ediciones(code)
        path, sin = m['path'], False
        if ed:
            v = w.recalc_vigente(code)
            if v and code not in w.codigos_pendientes() and w.recalculador() == 'Excel':   # LibreOffice cambia el formato
                path = v
            else:
                path, sin = os.path.join(tmp, code + '.xlsx'), True
                w.escribir_editado(m, path)
        out.append({'code': code, 'path': path, 'sha256': sha256(m['path']), 'archivo': m['file'], 'ediciones': ed, 'sin_recalcular': sin})
    return out


def nombre_archivo(ronda, fecha=None):
    r = re.search(r'ronda\s*(\d+)', ronda['nombre'], re.I)
    base = f'Ronda{r.group(1)}' if r else re.sub(r'[^\w]+', '_', ronda['nombre']).strip('_')[:40]
    return f'Consolidado_{base}_{(fecha or datetime.datetime.now()):%Y%m%d_%H%M%S}.xlsx'


def exportar(w, carpeta, nombre=None, avance=None, cancelado=None):
    """-> {'archivo', 'ruta', …resumen}. Siempre escribe un archivo nuevo en carpeta."""
    import shutil
    import tempfile
    falta = faltantes(w)
    if falta:
        raise ValueError(f'Para el consolidado hacen falta los seis MdC. Falta: {", ".join(falta)}.')
    ronda = ronda_de(w)
    os.makedirs(ruta_larga(carpeta), exist_ok=True)
    libre = shutil.disk_usage(carpeta).free
    if libre < 600 << 20:
        raise ValueError(f'Quedan {libre >> 20} MB libres en el disco; el consolidado necesita al menos 600 MB para armarse.')
    nombre = nombre or nombre_archivo(ronda)
    dst = os.path.join(carpeta, nombre)
    if os.path.exists(ruta_larga(dst)):
        raise ValueError(f'Ya existe {nombre} en la carpeta de salida.')
    parcial = dst + '.parcial'
    with tempfile.TemporaryDirectory(prefix='mdc_cons_', dir=w.out_dir) as tmp:
        try:
            r = Union(fuentes(w, tmp), parcial, ronda, avance, cancelado).correr()
            os.replace(ruta_larga(parcial), ruta_larga(dst))
        finally:
            if os.path.exists(ruta_larga(parcial)):
                os.remove(ruta_larga(parcial))
    return {**r, 'archivo': nombre, 'ruta': dst, 'ronda': ronda['nombre']}


class Tarea:
    """Una exportación o una lectura a la vez, en segundo plano, con progreso y cancelación."""

    def __init__(self):
        self.lock = threading.Lock()
        self.e = {'running': False, 'que': '', 'pct': 0, 'msg': '', 'error': None, 'resultado': None, 'cancelado': False, 'id': None}
        self._cancelar = False

    def estado(self):
        return {k: v for k, v in self.e.items()}

    def cancelar(self):
        if self.e['running']:
            self._cancelar = True
        return self.e['running']

    def iniciar(self, que, fn):
        """fn(avance, cancelado) -> resultado"""
        with self.lock:
            if self.e['running']:
                raise RuntimeError('Ya hay un consolidado en curso; espere a que termine.')
            self._cancelar = False
            self.e = {'running': True, 'que': que, 'pct': 0, 'msg': 'Preparando…', 'error': None, 'resultado': None,
                      'cancelado': False, 'id': uuid.uuid4().hex[:8]}
        threading.Thread(target=metricas.tarea(f'Libro único: {que}', self._correr), args=(fn,), daemon=True).start()
        return self.estado()

    def _correr(self, fn):
        e = self.e
        try:
            e['resultado'] = fn(lambda p, m: e.update(pct=round(p, 1), msg=m), lambda: self._cancelar)
            e.update(pct=100, msg='Listo')
        except Cancelado:
            e.update(cancelado=True, msg='Cancelado')
        except NoSePuedeUnir as x:
            e.update(error=f'No se puede armar el consolidado sin perder información: {x}.')
        except Exception as x:  # noqa: BLE001 (se muestra en el diálogo)
            e.update(error=str(x) or type(x).__name__)
        finally:
            e['running'] = False


__all__ = ['ERRORS', 'exportar', 'Tarea', 'Union']
