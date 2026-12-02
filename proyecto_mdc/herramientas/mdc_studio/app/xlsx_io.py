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


def read_values(path, sheets=None):
    """Solo valores (para archivos recalculados)."""
    wbv = openpyxl.load_workbook(path, read_only=True, data_only=True)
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


def write_package(src, dst, edits_by_sheet, translated_by_sheet):
    """Copia src -> dst aplicando cambios. edits_by_sheet: {hoja: {addr: contenido}}."""
    paths = sheet_xml_paths(src)
    targets = {paths[s]: s for s in edits_by_sheet if s in paths}
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for info in zin.infolist():
            name = info.filename
            data = zin.read(name)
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
