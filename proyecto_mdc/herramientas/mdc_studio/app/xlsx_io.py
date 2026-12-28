"""Lectura y escritura de paquetes .xlsx.

Lectura: openpyxl en modo read-only (contenidos y valores en caché).
Escritura: edición quirúrgica del XML de cada hoja dentro del zip, para no perder
gráficos, comentarios, vínculos externos, tablas dinámicas ni estilos del MdC.
"""
import datetime
import io
import re
import zipfile

import openpyxl
from lxml import etree
from openpyxl.utils import column_index_from_string as ci

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PNS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CTNS = 'http://schemas.openxmlformats.org/package/2006/content-types'
ERRORS = {'#N/A', '#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'}


def q(tag):
    return '{%s}%s' % (NS, tag)


def split_addr(addr):
    m = re.match(r'([A-Z]+)(\d+)$', addr)
    return m.group(1), int(m.group(2))


# ----------------------------------------------------------------------------- lectura

def _content(v):
    """Normaliza el contenido de una celda leída con openpyxl a algo serializable."""
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    text = getattr(v, 'text', None)
    if text is not None:  # ArrayFormula / DataTableFormula
        return {'array': text if text.startswith('=') else '=' + text, 'ref': getattr(v, 'ref', None)}
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
        return v.isoformat()
    return str(v)


def _value(v):
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
        return v.isoformat()
    return str(v)


def sheet_xml_paths(path):
    """nombre de hoja -> ruta del XML dentro del zip."""
    with zipfile.ZipFile(path) as z:
        wb = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    rmap = {}
    for rel in re.findall(r'<Relationship [^>]*>', rels):
        rid = re.search(r'Id="([^"]+)"', rel).group(1)
        tgt = re.search(r'Target="([^"]+)"', rel).group(1)
        rmap[rid] = tgt.lstrip('/') if tgt.startswith('/xl/') else 'xl/' + tgt
    out = {}
    for s in re.findall(r'<sheet [^>]*/>', wb):
        name = re.search(r'name="([^"]+)"', s).group(1)
        name = (name.replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>')
                .replace('&quot;', '"').replace('&apos;', "'"))
        rid = re.search(r'r:id="([^"]+)"', s).group(1)
        out[name] = rmap[rid]
    return out


def column_widths(path, xml_path):
    """Anchos de columna (en caracteres) leídos de <cols>."""
    widths = {}
    with zipfile.ZipFile(path) as z:
        with z.open(xml_path) as fh:
            head = fh.read(400000).decode('utf-8', 'ignore')
    m = re.search(r'<cols>(.*?)</cols>', head, re.S)
    if not m:
        return widths
    for col in re.findall(r'<col [^>]*/>', m.group(1)):
        mn = int(re.search(r'min="(\d+)"', col).group(1))
        mx = int(re.search(r'max="(\d+)"', col).group(1))
        w = re.search(r'width="([\d.]+)"', col)
        hidden = 'hidden="1"' in col
        if mx - mn > 200:
            continue
        for i in range(mn, mx + 1):
            widths[i] = 0 if hidden else (float(w.group(1)) if w else 9.0)
    return widths


def read_workbook(path, on_sheet=None):
    """Lee todas las hojas: devuelve {hoja: {'cells': {addr: [contenido, valor]}, 'max_row', 'max_col', 'state'}}."""
    wbf = openpyxl.load_workbook(path, read_only=True)
    wbv = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for ws in wbf.worksheets:
        cells = {}
        max_r = max_c = 0
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                cells[c.coordinate] = [_content(c.value), None]
                if c.row > max_r: max_r = c.row
                if c.column > max_c: max_c = c.column
        for row in wbv[ws.title].iter_rows():
            for c in row:
                if c.value is None:
                    continue
                e = cells.get(c.coordinate)
                if e is None:
                    cells[c.coordinate] = [None, _value(c.value)]
                else:
                    e[1] = _value(c.value)
        out[ws.title] = {'cells': cells, 'max_row': max_r, 'max_col': max_c, 'state': ws.sheet_state}
        if on_sheet:
            on_sheet(ws.title)
    wbf.close(); wbv.close()
    return out


def ruta_larga(p):
    """En Windows, rutas de más de ~200 caracteres con el prefijo \\\\?\\ (sin el límite de 260)."""
    import os
    if os.name != 'nt' or not p:
        return p
    p = os.path.abspath(p)
    if p.startswith('\\\\?\\') or len(p) < 200:
        return p
    return '\\\\?\\UNC\\' + p[2:] if p.startswith('\\\\') else '\\\\?\\' + p


def read_values(path, sheets=None):
    """Solo valores (para archivos recalculados)."""
    wbv = openpyxl.load_workbook(ruta_larga(path), read_only=True, data_only=True)
    out = {}
    for ws in wbv.worksheets:
        if sheets is not None and ws.title not in sheets:
            continue
        vals = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    vals[c.coordinate] = _value(c.value)
        out[ws.title] = vals
    wbv.close()
    return out


# ----------------------------------------------------------------------------- escritura

def is_formula(v):
    return isinstance(v, str) and v.startswith('=')


def _set_cell(c, content):
    for ch in list(c):
        c.remove(ch)
    for a in ('t', 'cm', 'vm'):
        if a in c.attrib:
            del c.attrib[a]
    if content is None:
        return
    if is_formula(content):
        etree.SubElement(c, q('f')).text = content[1:]
    elif isinstance(content, bool):
        c.set('t', 'b'); etree.SubElement(c, q('v')).text = '1' if content else '0'
    elif isinstance(content, (int, float)):
        etree.SubElement(c, q('v')).text = repr(float(content)) if isinstance(content, float) else str(content)
    else:
        c.set('t', 'inlineStr')
        t = etree.SubElement(etree.SubElement(c, q('is')), q('t'))
        t.text = str(content)
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def _patch_sheet(xml_bytes, edits, translated):
    """edits: {addr: contenido}. translated: {addr: fórmula explícita} para expandir fórmulas compartidas."""
    root = etree.fromstring(xml_bytes, etree.XMLParser(huge_tree=True))
    sd = root.find(q('sheetData'))
    rows = {int(r.get('r')): r for r in sd.findall(q('row'))}
    cells = {}
    for r in rows.values():
        for c in r.findall(q('c')):
            cells[c.get('r')] = c
    # expandir fórmulas compartidas: editar un "maestro" rompería a sus dependientes
    for addr, c in cells.items():
        f = c.find(q('f'))
        if f is not None and f.get('t') == 'shared':
            ftxt = translated.get(addr)
            if not is_formula(ftxt):
                continue
            for a in ('t', 'ref', 'si'):
                if a in f.attrib:
                    del f.attrib[a]
            f.text = ftxt[1:]
    for addr, content in edits.items():
        col, rn = split_addr(addr)
        c = cells.get(addr)
        if c is None:
            if content is None:
                continue
            row = rows.get(rn)
            if row is None:
                row = etree.Element(q('row')); row.set('r', str(rn))
                later = sorted((k for k in rows if k > rn))
                if later:
                    rows[later[0]].addprevious(row)
                else:
                    sd.append(row)
                rows[rn] = row
            c = etree.Element(q('c')); c.set('r', addr)
            if row.get('s') and row.get('customFormat') == '1':
                c.set('s', row.get('s'))
            after = [x for x in row.findall(q('c')) if ci(split_addr(x.get('r'))[0]) > ci(col)]
            if after:
                after[0].addprevious(c)
            else:
                row.append(c)
            if 'spans' in row.attrib:
                del row.attrib['spans']
            cells[addr] = c
        _set_cell(c, content)
    # ampliar <dimension> si se agregaron celdas fuera del rango declarado
    dim = root.find(q('dimension'))
    if dim is not None and edits:
        ref = dim.get('ref', 'A1')
        parts = ref.split(':')
        c1, r1 = split_addr(parts[0]) if re.match(r'[A-Z]+\d+$', parts[0]) else ('A', 1)
        c2, r2 = split_addr(parts[-1]) if re.match(r'[A-Z]+\d+$', parts[-1]) else (c1, r1)
        mc, mr = ci(c2), r2
        for addr, content in edits.items():
            if content is None:
                continue
            ec, er = split_addr(addr)
            mc, mr = max(mc, ci(ec)), max(mr, er)
        from openpyxl.utils import get_column_letter
        dim.set('ref', f'{c1}{r1}:{get_column_letter(mc)}{mr}')
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


REF_HOJA = re.compile(r"(?:'(?:[^']|'')+'|&apos;(?:(?!&apos;).)+&apos;|[A-Za-z_][\w\.]*)!#REF!")


def compat_libreoffice(src, dst):
    """Copia del libro para recalcular con LibreOffice: 'Hoja'!#REF! -> #REF! dentro de las fórmulas.

    Excel trata una referencia rota con nombre de hoja como un error que SI.ERROR atrapa; LibreOffice da #VALUE! a toda
    la fórmula (p. ej. HNP COSTS!BV491:BY494 y INCOMES DETAIL!BV537:CF537 en los MdC Ver2.0). Para Excel ambas formas
    son el mismo #REF!, así que el resultado del recálculo coincide con Excel. Solo toca la copia; nunca el original.
    -> número de fórmulas adaptadas (0 = no se escribió dst)."""
    n = 0
    with zipfile.ZipFile(src) as zin:
        nuevos = {}
        for it in zin.infolist():
            if it.filename.startswith('xl/worksheets/') and it.filename.endswith('.xml'):
                x = zin.read(it.filename).decode('utf-8')
                if '#REF!' not in x:
                    continue
                def f(m):
                    nonlocal n
                    t, k = REF_HOJA.subn('#REF!', m.group(2))
                    n += 1 if k else 0
                    return m.group(1) + t + m.group(3)
                y = re.sub(r'(<f(?:\s[^>]*)?>)(.*?)(</f>)', f, x, flags=re.S)
                if y != x:
                    nuevos[it.filename] = y.encode('utf-8')
        if not n:
            return 0
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                zout.writestr(it, nuevos.get(it.filename) or zin.read(it.filename))
    return n


ABS_PATH = re.compile(rb'<mc:AlternateContent[^>]*>\s*<mc:Choice Requires="x15ac">\s*<x15ac:absPath[^>]*/>\s*'
                      rb'</mc:Choice>\s*</mc:AlternateContent>|<x15ac:absPath[^>]*/>')


def sin_ruta_absoluta(src, dst):
    """Copia para recalcular con Excel sin x15ac:absPath (la carpeta donde se guardó el libro por última vez).

    Con esa marca Excel redirige los vínculos externos relativos a la carpeta de quien guardó el libro (p. ej. las
    Descargas de otro usuario), descarta su caché al abrir y CalculateFull los deja en #REF!: en el Integral
    PARAMETERS!L229 = [24]PARAMETERS!$L$229 llevaba ~3.000 errores hasta PRICING y los bloques del Anexo. Sin la
    marca, Excel resuelve el vínculo junto al libro, no lo encuentra y conserva los valores en caché, como al abrirlo
    a mano. Solo toca la copia. -> True si escribió dst (si el libro no trae la marca, no escribe nada)."""
    with zipfile.ZipFile(src) as zin:
        wbx = zin.read('xl/workbook.xml')
        nuevo = ABS_PATH.sub(b'', wbx)
        if nuevo == wbx:
            return False
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=1) as zout:   # Excel lo reescribe al guardar
            for it in zin.infolist():
                zout.writestr(it, nuevo if it.filename == 'xl/workbook.xml' else zin.read(it.filename),
                              compress_type=zipfile.ZIP_DEFLATED, compresslevel=1)
    return True


def write_package(src, dst, edits_by_sheet, translated_by_sheet, vinculos=None):
    """Copia src -> dst aplicando cambios. edits_by_sheet: {hoja: {addr: contenido}}.
    vinculos: plan de vinculos.preparar (vínculos externos que crear o completar para las fórmulas traídas)."""
    paths = sheet_xml_paths(src)
    targets = {paths[s]: s for s in edits_by_sheet if s in paths}
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        partes = {}
        if vinculos:
            from .vinculos import aplicar_plan
            partes = aplicar_plan(zin.read, set(zin.namelist()), vinculos)
        infos = zin.infolist()
        for info in infos + [zipfile.ZipInfo(n) for n in partes if n not in set(zin.namelist())]:
            name = info.filename
            data = partes[name] if name in partes else zin.read(name)
            if name == 'xl/calcChain.xml':
                continue  # Excel la reconstruye
            if name in targets:
                s = targets[name]
                data = _patch_sheet(data, edits_by_sheet[s], translated_by_sheet.get(s, {}))
            elif name == 'xl/workbook.xml':
                txt = data.decode('utf-8')
                if 'fullCalcOnLoad' not in txt:
                    txt = re.sub(r'<calcPr ', '<calcPr fullCalcOnLoad="1" ', txt, count=1)
                data = txt.encode('utf-8')
            elif name == 'xl/_rels/workbook.xml.rels':
                txt = data.decode('utf-8')
                txt = re.sub(r'<Relationship [^>]*calcChain\.xml"[^>]*/>', '', txt)
                data = txt.encode('utf-8')
            elif name == '[Content_Types].xml':
                txt = data.decode('utf-8')
                txt = re.sub(r'<Override [^>]*PartName="/xl/calcChain\.xml"[^>]*/>', '', txt)
                data = txt.encode('utf-8')
            zi = zipfile.ZipInfo(name, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, data)


# ---------------------------------------------------------------------- colores y comentarios de Excel
# Paleta indexada estándar de Excel (índices 0-63); 64/65 = colores del sistema (sin color).
_INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF',
            'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000',
            '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080',
            '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
            '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC',
            '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300',
            '993300', '993366', '333399', '333333']


def _tema(z):
    """Colores del tema en el orden que usa Excel en theme="n": lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink."""
    try:
        t = z.read('xl/theme/theme1.xml').decode('utf-8', 'ignore')
    except KeyError:
        return []
    m = re.search(r'<a:clrScheme[^>]*>(.*?)</a:clrScheme>', t, re.S)
    if not m:
        return []
    vals = []
    for tag in ('dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'):
        b = re.search(rf'<a:{tag}>(.*?)</a:{tag}>', m.group(1), re.S)
        v = None
        if b:
            s = re.search(r'srgbClr val="([0-9A-Fa-f]{6})"', b.group(1)) or re.search(r'lastClr="([0-9A-Fa-f]{6})"', b.group(1))
            v = s.group(1).upper() if s else None
        vals.append(v)
    if len(vals) >= 4:
        vals[0], vals[1], vals[2], vals[3] = vals[1], vals[0], vals[3], vals[2]
    return vals


def _con_tinte(hexc, tint):
    import colorsys
    r, g, b = (int(hexc[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, max(0, min(1, l)), s)
    return '%02X%02X%02X' % (round(r * 255), round(g * 255), round(b * 255))


def _color(attrs, tema):
    m = re.search(r'rgb="([0-9A-Fa-f]{6,8})"', attrs)
    if m:
        return m.group(1)[-6:].upper()
    m = re.search(r'theme="(\d+)"', attrs)
    if m:
        i = int(m.group(1))
        base = tema[i] if i < len(tema) else None
        if not base:
            return None
        t = re.search(r'tint="([-0-9.Ee]+)"', attrs)
        return _con_tinte(base, float(t.group(1))) if t else base
    m = re.search(r'indexed="(\d+)"', attrs)
    if m and int(m.group(1)) < len(_INDEXED):
        return _INDEXED[int(m.group(1))]
    return None


def estilos_libro(path):
    """Por cada estilo de celda (cellXfs): [relleno, color de letra, negrita] en hex RRGGBB o None."""
    with zipfile.ZipFile(path) as z:
        tema = _tema(z)
        st = z.read('xl/styles.xml').decode('utf-8', 'ignore')
    fills = []
    sec = re.search(r'<fills[^>]*>(.*?)</fills>', st, re.S)
    for f in re.findall(r'<fill>(.*?)</fill>|<fill/>', sec.group(1) if sec else '', re.S):
        bg = None
        if 'patternType="solid"' in f:
            m = re.search(r'<fgColor([^>]*)/?>', f)
            bg = _color(m.group(1), tema) if m else None
        fills.append(bg)
    fonts = []
    sec = re.search(r'<fonts[^>]*>(.*?)</fonts>', st, re.S)
    for f in re.findall(r'<font>(.*?)</font>|<font/>', sec.group(1) if sec else '', re.S):
        m = re.search(r'<color([^>]*)/?>', f)
        fg = _color(m.group(1), tema) if m else None
        fonts.append((None if fg in (None, '000000') else fg, bool(re.search(r'<b/>|<b val="1"/>|<b val="true"/>', f))))
    xfs = []
    sec = re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', st, re.S)
    for x in re.findall(r'<xf ([^>]*?)/?>', sec.group(1) if sec else ''):
        fi = re.search(r'fillId="(\d+)"', x)
        fo = re.search(r'fontId="(\d+)"', x)
        bg = fills[int(fi.group(1))] if fi and int(fi.group(1)) < len(fills) else None
        fg, b = fonts[int(fo.group(1))] if fo and int(fo.group(1)) < len(fonts) else (None, False)
        xfs.append([bg, fg, b] if (bg or fg or b) else None)
    return xfs


def estilos_hoja(path, xml_path, xfs):
    """{celda: [relleno, color de letra, negrita]} de las celdas con formato distinto al normal."""
    out = {}
    with zipfile.ZipFile(path) as z:
        with z.open(xml_path) as fh:
            x = fh.read().decode('utf-8', 'ignore')
    for addr, attrs in re.findall(r'<c r="([A-Z]+\d+)"([^>]*)>', x) + re.findall(r'<c r="([A-Z]+\d+)"([^>]*)/>', x):
        m = re.search(r'\bs="(\d+)"', attrs)
        if m:
            i = int(m.group(1))
            if i < len(xfs) and xfs[i]:
                out[addr] = xfs[i]
    return out


def comentarios_hoja(path, xml_path):
    """{celda: {'autor', 'texto'}} de los comentarios de Excel de la hoja (incluye los encadenados)."""
    import posixpath
    rels = posixpath.join(posixpath.dirname(xml_path), '_rels', posixpath.basename(xml_path) + '.rels')
    with zipfile.ZipFile(path) as z:
        try:
            r = z.read(rels).decode('utf-8', 'ignore')
        except KeyError:
            return {}
        m = re.search(r'Target="([^"]*comments\d*\.xml)"', r)
        if not m:
            return {}
        tgt = posixpath.normpath(posixpath.join(posixpath.dirname(xml_path), m.group(1))) if not m.group(1).startswith('/') else m.group(1).lstrip('/')
        try:
            c = z.read(tgt).decode('utf-8', 'ignore')
        except KeyError:
            return {}
    autores = [re.sub(r'<[^>]+>', '', a) for a in re.findall(r'<author>(.*?)</author>', c, re.S)]
    out = {}
    for ref, aid, body in re.findall(r'<comment ref="([A-Z]+\d+)" authorId="(\d+)"[^>]*>(.*?)</comment>', c, re.S):
        texto = ''.join(re.findall(r'<t(?:\s[^>]*)?>(.*?)</t>', body, re.S))
        texto = (texto.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&'))
        texto = texto.replace('\r\n', '\n').replace('\xa0', ' ').strip()
        if texto.startswith('[Threaded comment]'):           # quitar el aviso en inglés de Excel
            m2 = re.search(r'\nComment:\n(.*)', texto, re.S)
            texto = m2.group(1) if m2 else texto
            texto = re.sub(r'\nReply:\n\s*', '\n↳ ', texto)
            texto = '\n'.join(l.strip() for l in texto.split('\n')).strip()
        autor = autores[int(aid)] if int(aid) < len(autores) else ''
        if autor.startswith('tc={'):
            autor = 'comentario encadenado'
        out[ref] = {'autor': autor, 'texto': texto}
    return out
