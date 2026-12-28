"""Vínculos externos al llevar fórmulas de un MdC a otro.

En el archivo, una fórmula no dice a qué libro apunta: dice [22], y el 22 es otro libro en cada MdC. Al copiar el texto
tal cual, la fórmula queda leyendo un archivo equivocado. Este módulo:
- lee la tabla de vínculos de un libro (n.º → archivo, hojas, valores guardados);
- recuerda (vinculos_app.json) a qué archivo apunta cada [n] de las fórmulas que trajo la app, con los valores leídos;
- al escribir el libro, deja ese [n] apuntando a su archivo: usa el vínculo que ya exista, o crea uno, y guarda en su
  caché las celdas que leen las fórmulas. Sin esa caché, Excel (que recalcula sin abrir el otro libro) no las encuentra.
"""
import os
import re
import zipfile
from urllib.parse import unquote
from xml.sax.saxutils import escape, quoteattr, unescape

from lxml import etree
from openpyxl.utils import column_index_from_string as ci

VINC_JSON = 'vinculos_app.json'
NUM = re.compile(r'\[(\d+)\]')
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
TIPO_LINK = RNS + '/externalLink'
TIPO_RUTA = RNS + '/externalLinkPath'
CT_LINK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml'
_tablas = {}                                              # ruta -> ((mtime, tamaño), tabla)
_caches = {}                                              # (ruta, n) -> (marca, {hoja: {celda: valor}})


def q(t):
    return '{%s}%s' % (NS, t)


def nombre_de(destino):
    """Nombre del archivo de un destino de vínculo (ruta de Windows, file:///, SharePoint o relativo)."""
    return re.split(r'[\\/]', unquote(unescape(destino or '')).split('?')[0])[-1]


def roto(nombre):
    return not re.search(r'\.xl[sxmb]', nombre, re.I) or '`' in nombre or len(nombre) < 6


def mismo_vinculo(a, b):
    """¿Los dos textos apuntan a los mismos [n]? Solo tiene sentido entre contenidos del mismo libro."""
    if not (isinstance(a, str) and isinstance(b, str)):
        return True
    return NUM.findall(a) == NUM.findall(b)


def _marca(path):
    st = os.stat(path)
    return st.st_mtime, st.st_size


def _partes(z):
    """[(n, parte)] de los vínculos externos, en el orden de workbook.xml (ese orden es el [n])."""
    wb = z.read('xl/workbook.xml').decode('utf-8')
    rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    rid = {}
    for tag in re.findall(r'<Relationship\s[^>]*>', rels):
        i, t = re.search(r'\bId="([^"]+)"', tag), re.search(r'\bTarget="([^"]+)"', tag)
        if i and t:
            p = t.group(1)
            rid[i.group(1)] = p.lstrip('/') if p.startswith('/') else 'xl/' + p
    refs = re.findall(r'<externalReference\s[^>]*?r:id="([^"]+)"', wb)
    return [(n, rid.get(r)) for n, r in enumerate(refs, 1)]


def tabla(path):
    """{n: {'archivo', 'destino', 'hojas': [...], 'parte'}} de los vínculos externos de un libro."""
    path = os.path.abspath(path)
    m = _marca(path)
    c = _tablas.get(path)
    if c and c[0] == m:
        return c[1]
    out = {}
    with zipfile.ZipFile(path) as z:
        nombres = set(z.namelist())
        for n, parte in _partes(z):
            info = {'archivo': '', 'destino': '', 'hojas': [], 'parte': parte}
            out[n] = info
            if parte not in nombres:
                continue
            x = z.read(parte).decode('utf-8', 'replace')
            info['hojas'] = [unescape(s, {'&quot;': '"', '&apos;': "'"}) for s in re.findall(r'<(?:\w+:)?sheetName\s+val="([^"]*)"', x)]
            rp = parte.replace('externalLinks/', 'externalLinks/_rels/') + '.rels'
            if rp in nombres:
                t = re.findall(r'\bTarget="([^"]+)"', z.read(rp).decode('utf-8'))
                if t:
                    info['destino'] = unescape(t[0], {'&quot;': '"'})
                    info['archivo'] = nombre_de(t[0])
    _tablas[path] = (m, out)
    return out


def _valor_xml(c):
    v = c.find(q('v'))
    if v is None or v.text is None:
        return None
    t = c.get('t')
    if t in ('str', 'e'):
        return v.text
    if t == 'b':
        return v.text == '1'
    try:
        x = float(v.text)
    except ValueError:
        return v.text
    return int(x) if x.is_integer() and 'E' not in v.text.upper() and '.' not in v.text else x


def cache(path, n):
    """{hoja: {celda: valor}} guardado en el vínculo n del libro (lo que Excel usa sin abrir el otro archivo)."""
    path = os.path.abspath(path)
    m = _marca(path)
    c = _caches.get((path, n))
    if c and c[0] == m:
        return c[1]
    info, out = tabla(path).get(n), {}
    if info and info['parte']:
        with zipfile.ZipFile(path) as z:
            raiz = etree.fromstring(z.read(info['parte']), etree.XMLParser(huge_tree=True))
        for sd in raiz.iter(q('sheetData')):
            i = int(sd.get('sheetId', '0'))
            if i < len(info['hojas']):
                h = out.setdefault(info['hojas'][i], {})
                for cel in sd.iter(q('cell')):
                    h[cel.get('r')] = _valor_xml(cel)
    _caches[(path, n)] = (m, out)
    return out


# ---------------------------------------------------------------------- lo que trajo la app, por MdC
def guardados(ws, code):
    """{n: {'archivo', 'destino', 'de', 'celdas'}} de los vínculos de las fórmulas que trajo la app a ese MdC."""
    return {int(k): v for k, v in ((ws._load_json(VINC_JSON, {}) or {}).get(code) or {}).items()}


def registrar(ws, code, usados):
    """usados: {n: {'archivo', 'destino', 'de', 'celdas': {hoja: {celda: valor}}}} (se suman las celdas)."""
    if not usados:
        return
    with ws.lock:
        todo = ws._load_json(VINC_JSON, {}) or {}
        mio = todo.setdefault(code, {})
        for n, info in usados.items():
            e = mio.setdefault(str(n), {'celdas': {}})
            e.update({k: info.get(k) for k in ('archivo', 'destino', 'de')})
            for h, cs in (info.get('celdas') or {}).items():
                e['celdas'].setdefault(h, {}).update(cs)
        ws._save_json(VINC_JSON, todo)


def indice_de(ws, code, path, archivo):
    """[n] de `archivo` en ese MdC: el que ya tiene el libro, el que ya reservó la app o el siguiente libre.
    -> (n, ¿es nuevo?)"""
    t, g = tabla(path), guardados(ws, code)
    for n, info in t.items():
        if info['archivo'].lower() == archivo.lower():
            return n, False
    for n, info in g.items():
        if n not in t and (info.get('archivo') or '').lower() == archivo.lower():
            return n, True
    return max([0, *t, *g]) + 1, True


def preparar(ws, code, path, edits):
    """Antes de escribir: cada [n] traído por la app, al vínculo que le toca en el archivo ACTUAL (pudo reemplazarse
    el original, o deshacerse otra fórmula que ocupaba un número). -> (edits, plan para xlsx_io.write_package)"""
    g = guardados(ws, code)
    usados = sorted({int(n) for cs in edits.values() for v in cs.values() if isinstance(v, str) and v.startswith('=')
                     for n in NUM.findall(v)} & set(g))
    if not usados:
        return edits, []
    t = tabla(path)
    sig, cambio, plan = max([0, *t]) + 1, {}, {}
    por_nombre = {}
    for n, info in sorted(t.items()):
        por_nombre.setdefault(info['archivo'].lower(), n)
    for n in usados:
        info = g[n]
        archivo, destino = info['archivo'], info.get('destino') or info['archivo']
        de = info.get('de')
        if de in ws.codes:                                # un MdC del proyecto: su archivo de ahora
            archivo = destino = ws.by_code(de)['file']
        if t.get(n, {}).get('archivo', '').lower() == archivo.lower():
            k = n
        else:
            k = por_nombre.get(archivo.lower())
        if k is None:
            k, sig = sig, sig + 1
            por_nombre[archivo.lower()] = k
        celdas = {h: dict(cs) for h, cs in (info.get('celdas') or {}).items()}
        if de in ws.codes:                                # y sus valores de ahora
            for h, cs in celdas.items():
                for a in cs:
                    v = ws.valor_actual(de, h, a)
                    if v is not None:
                        cs[a] = v
        p = plan.setdefault(k, {'n': k, 'nuevo': k not in t, 'parte': t.get(k, {}).get('parte'), 'destino': destino, 'celdas': {}})
        for h, cs in celdas.items():
            p['celdas'].setdefault(h, {}).update(cs)
        cambio[n] = k
    if any(n != k for n, k in cambio.items()):
        f = lambda v: (NUM.sub(lambda m: f'[{cambio.get(int(m.group(1)), int(m.group(1)))}]', v)
                       if isinstance(v, str) and v.startswith('=') else v)
        edits = {s: {a: f(v) for a, v in cs.items()} for s, cs in edits.items()}
    return edits, [plan[k] for k in sorted(plan)]


# ---------------------------------------------------------------------- XML
def _poner_valor(c, v):
    for h in list(c):
        c.remove(h)
    c.attrib.pop('t', None)
    if v is None:
        return
    if isinstance(v, bool):
        c.set('t', 'b')
        txt = '1' if v else '0'
    elif isinstance(v, (int, float)):
        txt = repr(v)
    else:
        c.set('t', 'e' if str(v).startswith('#') else 'str')
        txt = str(v)
    etree.SubElement(c, q('v')).text = txt


def xml_con_celdas(xml, celdas):
    """Agrega a un externalLink las celdas que falten en su caché. Las que ya estaban no se tocan: las leen otras
    fórmulas del libro y todas deben ver el mismo dato."""
    raiz = etree.fromstring(xml, etree.XMLParser(huge_tree=True))
    libro = raiz.find(q('externalBook'))
    if libro is None:
        return xml
    noms = libro.find(q('sheetNames'))
    if noms is None:
        noms = etree.Element(q('sheetNames'))
        libro.insert(0, noms)
    datos = libro.find(q('sheetDataSet'))
    if datos is None:
        datos = etree.Element(q('sheetDataSet'))
        previo = libro.find(q('definedNames'))
        (previo if previo is not None else noms).addnext(datos)
    idx = {s.get('val'): i for i, s in enumerate(noms)}
    por_id = {int(d.get('sheetId', '0')): d for d in datos}
    for hoja, cs in celdas.items():
        if hoja not in idx:
            idx[hoja] = len(noms)
            etree.SubElement(noms, q('sheetName')).set('val', hoja)
        i = idx[hoja]
        sd = por_id.get(i)
        if sd is None:
            sd = etree.Element(q('sheetData'))
            sd.set('sheetId', str(i))
            sigs = [k for k in por_id if k > i]
            if sigs:
                por_id[min(sigs)].addprevious(sd)
            else:
                datos.append(sd)
            por_id[i] = sd
        sd.attrib.pop('refreshError', None)
        filas = {int(r.get('r')): r for r in sd}
        for a in sorted(cs, key=lambda a: (int(re.sub(r'\D', '', a)), ci(re.sub(r'\d', '', a)))):
            col, r = ci(re.sub(r'\d', '', a)), int(re.sub(r'\D', '', a))
            fila = filas.get(r)
            if fila is None:
                fila = etree.Element(q('row'))
                fila.set('r', str(r))
                sigs = [k for k in filas if k > r]
                if sigs:
                    filas[min(sigs)].addprevious(fila)
                else:
                    sd.append(fila)
                filas[r] = fila
            sig = None
            for c in fila:
                k = ci(re.sub(r'\d', '', c.get('r')))
                if k >= col:
                    sig = c
                    break
            if sig is not None and sig.get('r') == a:
                continue
            c = etree.Element(q('cell'))
            c.set('r', a)
            _poner_valor(c, cs[a])
            if sig is not None:
                sig.addprevious(c)
            else:
                fila.append(c)
    return etree.tostring(raiz, xml_declaration=True, encoding='UTF-8', standalone=True)


def aplicar_plan(leer, nombres, plan):
    """leer(nombre) -> bytes del paquete. -> {nombre: bytes} con las partes nuevas o cambiadas."""
    out = {}
    nuevos = [p for p in plan if p['nuevo']]
    for p in plan:
        if not p['nuevo'] and p['parte'] in nombres:
            out[p['parte']] = xml_con_celdas(leer(p['parte']), p['celdas'])
    if not nuevos:
        return out
    wb = leer('xl/workbook.xml').decode('utf-8')
    rels = leer('xl/_rels/workbook.xml.rels').decode('utf-8')
    tipos = leer('[Content_Types].xml').decode('utf-8')
    num = max([0, *(int(m.group(1)) for m in (re.fullmatch(r'xl/externalLinks/externalLink(\d+)\.xml', x) for x in nombres) if m)])
    ids = set(re.findall(r'\bId="([^"]+)"', rels))
    refs = ''
    for p in nuevos:                                      # en orden: el [n] es la posición en <externalReferences>
        num += 1
        i = num
        while f'rIdMdc{i}' in ids:
            i += 1
        rid = f'rIdMdc{i}'
        ids.add(rid)
        base = (f'<externalLink xmlns="{NS}"><externalBook xmlns:r="{RNS}" r:id="rId1"><sheetNames/><sheetDataSet/>'
                '</externalBook></externalLink>').encode('utf-8')
        out[f'xl/externalLinks/externalLink{num}.xml'] = xml_con_celdas(base, p['celdas'])
        d = p['destino']
        if not re.match(r'(?i)[a-z][a-z0-9+.\-]*:', d) and '%' not in d:
            d = d.replace('#', '%23').replace(' ', '%20')
        out[f'xl/externalLinks/_rels/externalLink{num}.xml.rels'] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{TIPO_RUTA}" Target={quoteattr(d)} TargetMode="External"/></Relationships>').encode('utf-8')
        rels = rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="{TIPO_LINK}" '
                            f'Target="externalLinks/externalLink{num}.xml"/></Relationships>')
        tipos = tipos.replace('</Types>', f'<Override PartName="/xl/externalLinks/externalLink{num}.xml" '
                              f'ContentType="{escape(CT_LINK)}"/></Types>')
        refs += f'<externalReference xmlns:r="{RNS}" r:id="{rid}"/>'
    if '</externalReferences>' in wb:
        wb = wb.replace('</externalReferences>', refs + '</externalReferences>', 1)
    else:
        ancla = '</functionGroups>' if '</functionGroups>' in wb else '</sheets>'
        wb = wb.replace(ancla, f'{ancla}<externalReferences>{refs}</externalReferences>', 1)
    out['xl/workbook.xml'], out['xl/_rels/workbook.xml.rels'] = wb.encode('utf-8'), rels.encode('utf-8')
    out['[Content_Types].xml'] = tipos.encode('utf-8')
    return out
