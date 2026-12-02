"""MdC ÚNICO (Mg25): un motor común + insumos por escenario (Dimensionamiento y Costos Relacionados)
+ Anexo 7 integrado con fotos que se ajustan solas al margen (factor exacto).

Uso: python3 -I build_unico.py <base_unzip_dir> <out_dir>   [env RAW_T123=1: Integral sin realinear]
"""
import sys, os, re, shutil, pickle, copy, uuid
from lxml import etree
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
sys.path.insert(0, os.path.dirname(__file__))
from remap import remap_integral, norm_ext, map_col

BASE, OUT = sys.argv[1], sys.argv[2]
RAW_T123 = bool(os.environ.get('RAW_T123'))
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PNS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CTNS = 'http://schemas.openxmlformats.org/package/2006/content-types'
XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision'
q = lambda t: '{%s}%s' % (NS, t)

F = pickle.load(open('/home/claude/formulas.pkl', 'rb'))
V = pickle.load(open('/home/claude/values.pkl', 'rb'))

# (idx, code, key, nombre, hoja anexo dueña, LS en alcance)
SCEN = [
    (1, 'IND', 'IND25', 'Independiente', '02_Servicios', list(range(1, 11))),
    (2, 'BLQ', 'BLQ25', 'Bloques (M01 · M02 · M03)', '03_Bloques', list(range(1, 11))),
    (3, 'B12', 'B1225', 'Combinación 1 · B12 End User + Canales', '04_Combinaciones (B12)', [1, 2]),
    (4, 'B13', 'B1325', 'Combinación 2 · B13 End User + Infra', '04_Combinaciones (B13)', [1] + list(range(3, 11))),
    (5, 'B23', 'B2325', 'Combinación 3 · B23 Canales + Infra', '04_Combinaciones (B23)', list(range(2, 11))),
    (6, 'T123', 'T12325', 'Integración · T123', '05_Integral', list(range(1, 11))),
]
SRC = {'IND25': 'Independiente_Mg25_1', 'BLQ25': 'Bloques_Mg25', 'B1225': 'Combinaci_n_EndUserCanales_Mg25',
       'B1325': 'Combinaci_nEnduserInfra_Mg25', 'B2325': 'Combinaci_n_CanalesInfra_Mg25', 'T12325': 'Integraciom_Mg25'}
SEL = 'ESCENARIOS!$D$5'
LS_NOMBRES = ['Mesa de Ayuda y Mesa Movil', 'Adquirencia (OPS), Monitoreo ATMS y Soporte de Canales',
              'Frente Único Producción, Entornos Previos, MET', 'Continuidad', 'Serv Esp Security',
              'Licencias & Automatización', 'Automatizacion flujo de proceso', 'Act SO y SW Base',
              'Sop. Esp. Infra- Servicio Soporte Primer Nivel No productivo', 'Serv. Ad. Nivel 1']

shutil.rmtree(OUT, ignore_errors=True)
shutil.copytree(BASE, OUT)

# ------------------------------------------------------------------ helpers
def parse(path): return etree.parse(path, etree.XMLParser(huge_tree=True))
def split(a): m = re.match(r'([A-Z]+)(\d+)$', a); return m.group(1), int(m.group(2))
def is_f(v): return isinstance(v, str) and v.startswith('=')
def canon(v):
    if isinstance(v, ArrayFormula): return ('A', v.text)
    v = norm_ext(v)
    if is_f(v):
        v2 = v.replace('=+', '=')
        try: return float(v2[1:])
        except ValueError: return v2.replace("'", '')
    if isinstance(v, bool): return v
    if isinstance(v, (int, float)): return float(v)
    return v
ERR = {'#N/A', '#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!'}

def set_cell(c, content, cached=None, style=None):
    for ch in list(c): c.remove(ch)
    for a in ('t', 'cm', 'vm'):
        c.attrib.pop(a, None)
    if style is not None: c.set('s', str(style))
    if content is None: return
    if is_f(content):
        etree.SubElement(c, q('f')).text = content[1:]
        if cached is not None:
            v = etree.SubElement(c, q('v'))
            if isinstance(cached, bool): c.set('t', 'b'); v.text = '1' if cached else '0'
            elif isinstance(cached, (int, float)): v.text = repr(float(cached))
            elif isinstance(cached, str) and cached in ERR: c.set('t', 'e'); v.text = cached
            else: c.set('t', 'str'); v.text = str(cached)
    elif isinstance(content, bool):
        c.set('t', 'b'); etree.SubElement(c, q('v')).text = '1' if content else '0'
    elif isinstance(content, (int, float)):
        etree.SubElement(c, q('v')).text = repr(float(content)) if isinstance(content, float) else str(content)
    else:
        c.set('t', 'inlineStr')
        t = etree.SubElement(etree.SubElement(c, q('is')), q('t')); t.text = str(content)
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

def index_cells(root):
    sd = root.find(q('sheetData'))
    rows = {int(r.get('r')): r for r in sd.findall(q('row'))}
    cells = {c.get('r'): c for r in rows.values() for c in r.findall(q('c'))}
    return sd, rows, cells

def get_or_make(sd, rows, cells, addr):
    if addr in cells: return cells[addr]
    col, rn = split(addr)
    if rn not in rows:
        nr = etree.Element(q('row')); nr.set('r', str(rn))
        later = sorted(k for k in rows if k > rn)
        (rows[later[0]].addprevious(nr) if later else sd.append(nr)); rows[rn] = nr
    row = rows[rn]
    c = etree.Element(q('c')); c.set('r', addr)
    after = [x for x in row.findall(q('c')) if ci(split(x.get('r'))[0]) > ci(col)]
    (after[0].addprevious(c) if after else row.append(c))
    row.attrib.pop('spans', None)
    cells[addr] = c
    return c

def expand_shared(cells, formulas):
    for addr, c in cells.items():
        f = c.find(q('f'))
        if f is not None and f.get('t') == 'shared':
            ft = formulas.get(addr)
            if not is_f(ft): continue
            for a in ('t', 'ref', 'si'): f.attrib.pop(a, None)
            f.text = ft[1:]

def strip_for_clone(root):
    for tag in ('drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'tableParts', 'hyperlinks', 'controls',
                'oleObjects', 'extLst', 'conditionalFormatting', 'dataValidations'):
        for e in root.findall(q(tag)): root.remove(e)
    for ps in root.findall(q('pageSetup')):
        for a in list(ps.attrib):
            if a.startswith('{%s}' % RNS): del ps.attrib[a]
    for sv in root.iter(q('sheetView')): sv.attrib.pop('tabSelected', None)
    for el in root.iter():
        if el.get('{%s}uid' % XR): el.set('{%s}uid' % XR, '{%s}' % str(uuid.uuid4()).upper())

def write(tree, path): tree.write(path, xml_declaration=True, encoding='UTF-8', standalone=True)

# ------------------------------------------------------------------ workbook map
wbp = os.path.join(OUT, 'xl', 'workbook.xml'); wbt = parse(wbp); wbr = wbt.getroot()
relp = os.path.join(OUT, 'xl', '_rels', 'workbook.xml.rels'); relt = parse(relp); relr = relt.getroot()
rid2t = {r.get('Id'): r.get('Target') for r in relr}
sheets_el = wbr.find(q('sheets'))
sheet_target = {s.get('name'): rid2t[s.get('{%s}id' % RNS)] for s in sheets_el}
spath = lambda n: os.path.join(OUT, 'xl', sheet_target[n])

# ------------------------------------------------------------------ estilos
stp = os.path.join(OUT, 'xl', 'styles.xml'); stt = parse(stp); st = stt.getroot()
fonts, fills, cellXfs, borders = st.find(q('fonts')), st.find(q('fills')), st.find(q('cellXfs')), st.find(q('borders'))
def add_font(bold=False, italic=False, color='FF000000', sz=10):
    f = etree.SubElement(fonts, q('font'))
    if bold: etree.SubElement(f, q('b'))
    if italic: etree.SubElement(f, q('i'))
    etree.SubElement(f, q('sz')).set('val', str(sz)); etree.SubElement(f, q('color')).set('rgb', color)
    etree.SubElement(f, q('name')).set('val', 'Arial'); etree.SubElement(f, q('family')).set('val', '2')
    fonts.set('count', str(len(fonts))); return len(fonts) - 1
def add_fill(rgb):
    fl = etree.SubElement(fills, q('fill')); pf = etree.SubElement(fl, q('patternFill')); pf.set('patternType', 'solid')
    etree.SubElement(pf, q('fgColor')).set('rgb', rgb); etree.SubElement(pf, q('bgColor')).set('indexed', '64')
    fills.set('count', str(len(fills))); return len(fills) - 1
def add_border():
    b = etree.SubElement(borders, q('border'))
    for side in ('left', 'right', 'top', 'bottom'):
        s = etree.SubElement(b, q(side)); s.set('style', 'thin'); etree.SubElement(s, q('color')).set('rgb', 'FFBFBFBF')
    etree.SubElement(b, q('diagonal')); borders.set('count', str(len(borders))); return len(borders) - 1
def add_xf(font=0, fill=0, numfmt=0, border=0, wrap=False, halign=None):
    x = etree.SubElement(cellXfs, q('xf'))
    for k, v in (('numFmtId', numfmt), ('fontId', font), ('fillId', fill), ('borderId', border), ('xfId', 0)): x.set(k, str(v))
    for k in ('applyFont', 'applyFill', 'applyNumberFormat', 'applyBorder', 'applyAlignment'): x.set(k, '1')
    al = etree.SubElement(x, q('alignment')); al.set('vertical', 'center')
    if wrap: al.set('wrapText', '1')
    if halign: al.set('horizontal', halign)
    cellXfs.set('count', str(len(cellXfs))); return len(cellXfs) - 1
# formato numérico personalizado
numFmts = st.find(q('numFmts'))
def add_numfmt(code):
    ids = [int(n.get('numFmtId')) for n in numFmts] if numFmts is not None else [163]
    nid = max(ids + [163]) + 1
    n = etree.SubElement(numFmts, q('numFmt')); n.set('numFmtId', str(nid)); n.set('formatCode', code)
    numFmts.set('count', str(len(numFmts))); return nid
NF_PCT = add_numfmt('0.00%'); NF_NUM = add_numfmt('#,##0;(#,##0);"-"'); NF_NUM2 = add_numfmt('#,##0.00;(#,##0.00);"-"')
NF_FAC = add_numfmt('0.00000')
F_T = add_font(True, color='FF1F3864', sz=14); F_H = add_font(True, color='FFFFFFFF'); F_B = add_font(True)
F_N = add_font(); F_IN = add_font(True, color='FF0000FF', sz=11); F_NOTE = add_font(False, True, 'FF595959', 9)
F_LINK = add_font(color='FF008000')
FL_H = add_fill('FF1F3864'); FL_IN = add_fill('FFFFFF00'); FL_SUB = add_fill('FFD9E1F2'); FL_VIVO = add_fill('FFE2EFDA')
FL_FOTO = add_fill('FFF2F2F2'); FL_WARN = add_fill('FFFCE4D6'); FL_TOT = add_fill('FFF3F4F6'); FL_LILA = add_fill('FFE4DFEC')
BD = add_border()
S = dict(title=add_xf(F_T), h=add_xf(F_H, FL_H, border=BD, wrap=True, halign='center'), sub=add_xf(F_B, FL_SUB, border=BD, wrap=True, halign='center'),
         txt=add_xf(F_N, border=BD, wrap=True), txtb=add_xf(F_B, border=BD, wrap=True), plain=add_xf(F_N, wrap=True), note=add_xf(F_NOTE, wrap=True),
         bold=add_xf(F_B), sel=add_xf(F_IN, FL_IN, border=BD, halign='center'), selpct=add_xf(F_IN, FL_IN, NF_PCT, BD, halign='center'),
         selnum=add_xf(F_IN, FL_IN, NF_NUM2, BD, halign='center'), idx=add_xf(F_B, border=BD, halign='center'),
         vnum=add_xf(F_LINK, FL_VIVO, NF_NUM2, BD), vpct=add_xf(F_LINK, FL_VIVO, NF_PCT, BD), fnum=add_xf(F_N, FL_FOTO, NF_NUM2, BD),
         fpct=add_xf(F_N, FL_FOTO, NF_PCT, BD), pct=add_xf(F_N, 0, NF_PCT, BD), num=add_xf(F_N, 0, NF_NUM, BD), num2=add_xf(F_N, 0, NF_NUM2, BD),
         fac=add_xf(F_N, 0, NF_FAC, BD), warn=add_xf(F_B, FL_WARN, border=BD, wrap=True), tot=add_xf(F_B, FL_TOT, NF_NUM, BD),
         totpct=add_xf(F_B, FL_TOT, NF_PCT, BD), totl=add_xf(F_B, FL_TOT, border=BD), lila=add_xf(F_N, FL_LILA, border=BD, wrap=True))

# ------------------------------------------------------------------ datos estandarizados por escenario
def std_sheet(key, sheet):
    f = F[key][sheet]; v = V[key].get(sheet, {})
    if key == 'T12325' and sheet == 'Dimensionamiento' and not RAW_T123:
        sf = remap_integral(f); sv = {}
        for a, x in v.items():
            col, rn = split(a)
            if 3 <= rn <= 79 and ci(col) >= ci('M'):
                if ci(col) <= ci('BY'): sv[f'{map_col(col)}{rn}'] = x
                continue
            sv[a] = x
        for rn in range(3, 80):
            for c in ('M', 'N', 'O', 'P', 'CD'):
                a = f'{c}{rn}'
                if F['IND25']['Dimensionamiento'].get(a) is not None:
                    sf[a] = F['IND25']['Dimensionamiento'][a]; sv[a] = V['IND25']['Dimensionamiento'].get(a)
        return sf, sv
    return {a: norm_ext(x) for a, x in f.items()}, dict(v)

std = {s: {code: std_sheet(key, s) for _, code, key, *_ in SCEN} for s in ('Dimensionamiento', 'Costos Relacionados')}

def link_set(sheet, region=None):
    """celdas a enlazar: con constante numérica en algún escenario, o con contenido distinto entre escenarios."""
    out = set()
    allk = set().union(*[set(std[sheet][c][0]) for _, c, *_ in SCEN])
    for a in allk:
        col, rn = split(a)
        if region and not region(col, rn): continue
        vals = [std[sheet][c][0].get(a) for _, c, *_ in SCEN]
        if any(isinstance(x, ArrayFormula) for x in vals): continue
        nonblank = [x for x in vals if x is not None]
        if not nonblank: continue
        differs = len({repr(canon(x)) for x in vals}) > 1
        numeric_or_formula = any((isinstance(x, (int, float)) and not isinstance(x, bool)) or is_f(x) for x in vals)
        if differs or numeric_or_formula: out.add(a)
    return out

dim_link = link_set('Dimensionamiento', lambda c, r: 3 <= r <= 79 and ci('F') <= ci(c) <= ci('CC'))
cr_link = link_set('Costos Relacionados')
print('enlaces: Dimensionamiento', len(dim_link), '| Costos Relacionados', len(cr_link))

# ------------------------------------------------------------------ clones por escenario
new_sheets = []
def make_clone(sheet, prefix, banner_cell, banner_text_fn):
    src = spath(sheet)
    base_f = F['IND25'][sheet]
    for idx, code, key, name, *_ in SCEN:
        t = parse(src); root = t.getroot(); strip_for_clone(root)
        sd, rows, cells = index_cells(root)
        expand_shared(cells, base_f)
        sf, sv = std[sheet][code]
        for a in set(sf) | set(cells):
            content = sf.get(a)
            if isinstance(content, ArrayFormula): continue
            c = cells.get(a)
            if c is None:
                if content is None: continue
                c = get_or_make(sd, rows, cells, a)
            set_cell(c, content, sv.get(a))
        b = get_or_make(sd, rows, cells, banner_cell)
        set_cell(b, banner_text_fn(idx, code, name), style=S['warn'])
        sp = root.find(q('sheetPr'))
        if sp is None: sp = etree.Element(q('sheetPr')); root.insert(0, sp)
        for e in sp.findall(q('tabColor')): sp.remove(e)
        tc = etree.Element(q('tabColor')); tc.set('rgb', 'FF7030A0' if prefix == 'DIM' else 'FFC00000'); sp.insert(0, tc)
        target = f'worksheets/sheet_{prefix.lower()}_{code.lower()}.xml'
        write(t, os.path.join(OUT, 'xl', target))
        new_sheets.append((f'{prefix}_{code}', target, sheet))

make_clone('Dimensionamiento', 'DIM', 'B1', lambda i, c, n: f'DIM_{c} · Dimensionamiento del escenario {i} ({n}). Editar aquí (filas 3-79).')
make_clone('Costos Relacionados', 'CR', 'A1', lambda i, c, n: f'CR_{c} · Costos relacionados del escenario {i} ({n}). Editar aquí.')

# ------------------------------------------------------------------ hojas del motor -> CHOOSE
def link_main(sheet, link, banner_cell, banner_text, prefix):
    t = parse(spath(sheet)); root = t.getroot(); sd, rows, cells = index_cells(root)
    expand_shared(cells, F['IND25'][sheet])
    for a in link:
        refs = ','.join(f"{prefix}_{code}!{a}" for _, code, *_ in SCEN)
        c = get_or_make(sd, rows, cells, a)
        cached = V['IND25'][sheet].get(a)
        set_cell(c, f'=CHOOSE({SEL},{refs})', cached if cached is not None else 0)
    b = get_or_make(sd, rows, cells, banner_cell)
    set_cell(b, banner_text, style=S['warn'])
    write(t, spath(sheet))
link_main('Dimensionamiento', dim_link, 'B1', 'F3:CC79 viene de la hoja DIM_ del escenario activo (ESCENARIOS!C5). Editar en DIM_IND / DIM_BLQ / DIM_B12 / DIM_B13 / DIM_B23 / DIM_T123.', 'DIM')
link_main('Costos Relacionados', cr_link, 'A1', 'Inputs desde la hoja CR_ del escenario activo (ESCENARIOS!C5). Editar en CR_IND / CR_BLQ / CR_B12 / CR_B13 / CR_B23 / CR_T123.', 'CR')

# ------------------------------------------------------------------ parámetros comunes: margen y horas
def patch_cells(sheet, mapping):
    t = parse(spath(sheet)); root = t.getroot(); sd, rows, cells = index_cells(root)
    expand_shared(cells, F['IND25'][sheet])
    for a, (content, cached) in mapping.items():
        set_cell(get_or_make(sd, rows, cells, a), content, cached)
    write(t, spath(sheet))
dash = {'D6': ('=ESCENARIOS!$C$6', 0.25), 'C9': ('=D6', 0.25)}
for i in range(10, 19): dash[f'C{i}'] = ('=$C$9', 0.25)
patch_cells('DASHBOARD', dash)
horas = V['IND25']['CALCULA_TASA3'].get('AE15', 1975.24)
ct = {'AE15': ('=ESCENARIOS!$C$7', horas), 'AP6': ('=ESCENARIOS!$C$7', horas)}
relinked = 0
for a, v in F['IND25']['CALCULA_TASA3'].items():
    col, rn = split(a)
    if col == 'AE' and rn > 15 and isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v - horas) < 1e-9:
        ct[a] = ('=$AE$15', horas); relinked += 1
patch_cells('CALCULA_TASA3', ct)
print('horas re-enlazadas:', relinked)

# ------------------------------------------------------------------ FOTO_ESCENARIOS
srv_f = F['IND25']['02_Servicios']
lines = list(range(8, 43)); R0 = 6; N = len(lines); RL = R0 + N - 1          # filas 6..40
LS0 = 45; MG0 = 58; FC0 = 71                                                  # bloques LS / margen foto / factor
cols5 = [('H', 0), ('I', 1), ('K', 2), ('M', 3), ('O', 4)]
ids = [srv_f.get(f'D{r}') for r in lines]
# perfil -> LS (desde PRICING), Mesa -> LS1
pr = F['IND25']['PRICING']; mapa = {}
for r in range(120, 200):
    mm = re.search(r"LS(\d+)'?!", str(pr.get(f'B{r}'))); d = pr.get(f'D{r}')
    if mm and isinstance(d, str): mapa.setdefault(d.strip(), int(mm.group(1)))
MESA = {'HELP-UNIT', 'RFP-01', 'RFP-02', 'RFP-03', 'RFP-04', 'RFP-05'}
line_ls = [1 if srv_f.get(f'D{r}') in MESA else mapa[str(srv_f.get(f'E{r}')).strip()] for r in lines]
foto = {code: [[V[key]['02_Servicios'].get(f'{c}{r}') for c, _ in cols5] for r in lines] for _, code, key, *_ in SCEN}
foto_ls = {code: [V[key]['PRICING'].get(f'H{15 + i}') for i in range(1, 11)] for _, code, key, *_ in SCEN}
foto_m = {code: [V[key]['DASHBOARD'].get(f'C{8 + i}') for i in range(1, 11)] for _, code, key, *_ in SCEN}
blk = lambda k: ci('K') + 5 * (k - 1)                                         # 1ª columna del bloque del escenario k

def vivo_formula(r, col):
    f = srv_f[f'{col}{r}']; fr = R0 + (r - 8)
    f = f.replace(f'$E{r}', f'$C{fr}')
    for cc, kk in (('I', 1), ('K', 2), ('M', 3), ('O', 4)): f = f.replace(f'{cc}$4', str(kk))
    return f

def mk_sheet(widths, spec, merges=(), freeze=None, dv=None, tab=None, heights=None):
    ws = etree.Element(q('worksheet'), nsmap={None: NS, 'r': RNS})
    sp = etree.SubElement(ws, q('sheetPr'))
    if tab: etree.SubElement(sp, q('tabColor')).set('rgb', tab)
    sv = etree.SubElement(etree.SubElement(ws, q('sheetViews')), q('sheetView')); sv.set('workbookViewId', '0'); sv.set('showGridLines', '0')
    if freeze:
        col, rn = split(freeze); pane = etree.SubElement(sv, q('pane'))
        if ci(col) > 1: pane.set('xSplit', str(ci(col) - 1))
        if rn > 1: pane.set('ySplit', str(rn - 1))
        pane.set('topLeftCell', freeze); pane.set('activePane', 'bottomRight'); pane.set('state', 'frozen')
    etree.SubElement(ws, q('sheetFormatPr')).set('defaultRowHeight', '15')
    cols = etree.SubElement(ws, q('cols'))
    for i, w in widths:
        c = etree.SubElement(cols, q('col')); c.set('min', str(i)); c.set('max', str(i)); c.set('width', str(w)); c.set('customWidth', '1')
    sd = etree.SubElement(ws, q('sheetData')); byrow = {}
    for a in spec: byrow.setdefault(split(a)[1], []).append(a)
    for rn in sorted(byrow):
        r = etree.SubElement(sd, q('row')); r.set('r', str(rn))
        if heights and rn in heights: r.set('ht', str(heights[rn])); r.set('customHeight', '1')
        for a in sorted(byrow[rn], key=lambda z: ci(split(z)[0])):
            content, cached, style = spec[a]
            set_cell(etree.SubElement(r, q('c'), r=a), content, cached, style)
    if merges:
        m = etree.SubElement(ws, q('mergeCells')); m.set('count', str(len(merges)))
        for rg in merges: etree.SubElement(m, q('mergeCell')).set('ref', rg)
    if dv:
        dvs = etree.SubElement(ws, q('dataValidations')); dvs.set('count', str(len(dv)))
        for sqref, kind, f1, f2 in dv:
            d = etree.SubElement(dvs, q('dataValidation')); d.set('type', kind); d.set('allowBlank', '0'); d.set('showErrorMessage', '1'); d.set('sqref', sqref)
            if kind != 'list': d.set('operator', 'between')
            etree.SubElement(d, q('formula1')).text = f1
            if f2: etree.SubElement(d, q('formula2')).text = f2
    pm = etree.SubElement(ws, q('pageMargins'))
    for k, v in (('left', '0.7'), ('right', '0.7'), ('top', '0.75'), ('bottom', '0.75'), ('header', '0.3'), ('footer', '0.3')): pm.set(k, v)
    return etree.ElementTree(ws)

fv = {}; merges = ['A2:Q2', 'E4:I4']
fv['A1'] = ('FOTO_ESCENARIOS · precios de cada escenario (fuente del Anexo 7 integrado y del Resumen integrado)', None, S['title'])
fv['A2'] = ('VIVO = lo que calcula ahora el motor con el escenario activo. FOTO = último precio capturado de cada escenario. Las fotos se ajustan solas al margen actual '
            'con el factor exacto (1 − margen_foto − t)/(1 − margen_actual − t) por línea de servicio (filas 71-80). Recapture la foto (VIVO → FOTO, valores) solo '
            'cuando cambie el Dimensionamiento o los Costos de ese escenario; macro: CapturarActivo / CapturarTodos.', None, S['note'])
fv['A3'] = ('Escenario activo:', None, S['bold']); fv['C3'] = ('=ESCENARIOS!C5', SCEN[0][3], S['bold'])
for col, h in zip('ABCD', ['ID RFP / unidad', 'Servicio', 'Perfil o concepto cotizable', 'Unidad']): fv[f'{col}5'] = (h, None, S['h'])
fv['E4'] = ('VIVO · escenario activo', None, S['h']); fv['J5'] = ('Δ Fee A1 vivo vs foto ajustada (activo)', None, S['h'])
fv['AP5'] = ('LS', None, S['h']); fv['AQ5'] = ('Fee A1 foto ajustada (activo)', None, S['h'])
hdr5 = ['Fee A1', 'Def. A2', 'Def. A3', 'Def. A4', 'Def. A5']
for i, h in enumerate(hdr5): fv[f'{gl(5 + i)}5'] = (h, None, S['sub'])
for idx, code, key, name, target, _ in SCEN:
    c0 = blk(idx); fv[f'{gl(c0)}4'] = (f'FOTO {idx} · {code} → {target}', None, S['h']); merges.append(f'{gl(c0)}4:{gl(c0 + 4)}4')
    for i, h in enumerate(hdr5): fv[f'{gl(c0 + i)}5'] = (h, None, S['sub'])
for i, r in enumerate(lines):
    fr = R0 + i
    for col, src in zip('ABCD', 'DCEF'): fv[f'{col}{fr}'] = (srv_f.get(f'{src}{r}'), None, S['txt'])
    for j, (col, off) in enumerate(cols5):
        fv[f'{gl(5 + j)}{fr}'] = (vivo_formula(r, col), foto['IND'][i][j], S['vnum'] if off == 0 else S['vpct'])
    fv[f'AP{fr}'] = (line_ls[i], None, S['idx'])
    fv[f'AQ{fr}'] = (f'=INDEX($K{fr}:$AN{fr},5*{SEL}-4)*INDEX($K${FC0}:$AN${FC0 + 9},$AP{fr},5*{SEL}-4)', foto['IND'][i][0], S['num2'])
    fv[f'J{fr}'] = (f'=IFERROR(E{fr}/AQ{fr}-1,"")', 0.0, S['pct'])
    for idx, code, *_ in SCEN:
        for j in range(5):
            val = foto[code][i][j]
            fv[f'{gl(blk(idx) + j)}{fr}'] = (val if isinstance(val, (int, float)) else None, None, S['fnum'] if j == 0 else S['fpct'])
# precio total por LS (5 años)
fv[f'A{LS0 - 1}'] = ('Precio total por línea de servicio (PRICING!H16:H25, 5 años, PEN)', None, S['bold'])
for i in range(10):
    r = LS0 + i
    fv[f'A{r}'] = (f'LS{i + 1}', None, S['txtb']); fv[f'C{r}'] = (LS_NOMBRES[i], None, S['txt'])
    fv[f'E{r}'] = (f'=PRICING!H{16 + i}', foto_ls['IND'][i], S['vnum'])
    for idx, code, *_ in SCEN: fv[f'{gl(blk(idx))}{r}'] = (foto_ls[code][i], None, S['fnum'])
# margen con que se tomó cada foto
fv[f'A{MG0 - 1}'] = ('Margen por LS con que se capturó cada foto (VIVO = DASHBOARD!C9:C18 actual)', None, S['bold'])
for i in range(10):
    r = MG0 + i
    fv[f'A{r}'] = (f'LS{i + 1}', None, S['txtb'])
    fv[f'E{r}'] = (f'=DASHBOARD!C{9 + i}', foto_m['IND'][i], S['vpct'])
    for idx, code, *_ in SCEN: fv[f'{gl(blk(idx))}{r}'] = (foto_m[code][i], None, S['fpct'])
# factor de ajuste por margen
fv[f'A{FC0 - 1}'] = ('Factor de ajuste de cada foto al margen actual = (1 − m_foto − t)/(1 − m_actual − t), t = impuestos CONFIGURATION (exacto, verificado)', None, S['bold'])
for i in range(10):
    r = FC0 + i
    fv[f'A{r}'] = (f'LS{i + 1}', None, S['txtb'])
    t = f'(CONFIGURATION!$C$79+CONFIGURATION!$C${86 + i})'
    for idx, code, *_ in SCEN:
        c = gl(blk(idx))
        fv[f'{c}{r}'] = (f'=(1-{c}{MG0 + i}-{t})/(1-$E${MG0 + i}-{t})', 1.0, S['fac'])
widths = [(1, 13), (2, 18), (3, 44), (4, 14)] + [(i, 12) for i in range(5, 10)] + [(10, 13)] + [(i, 11) for i in range(11, ci('AN') + 1)] + [(ci('AP'), 5), (ci('AQ'), 14)]
foto_tree = mk_sheet(widths, fv, merges, freeze='E6', tab='FF00B050', heights={2: 42, 4: 30, 5: 30})
write(foto_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_foto.xml'))

# ------------------------------------------------------------------ Anexo integrado (02/03/04/05)
owner = {'02_Servicios': lambda a: 1, '03_Bloques': lambda a: 2,
         '04_Combinaciones': lambda a: {'B12': 3, 'B13': 4, 'B23': 5}.get(a), '05_Integral': lambda a: 6}
anexo_cells = 0
for sheet, fn in owner.items():
    t = parse(spath(sheet)); root = t.getroot(); sd, rows, cells = index_cells(root)
    expand_shared(cells, F['IND25'][sheet]); sf = F['IND25'][sheet]
    for rn in range(8, 80):
        alc, rid = sf.get(f'A{rn}'), sf.get(f'D{rn}')
        if not alc or not rid: continue
        k = fn(alc)
        if k is None: continue
        code = SCEN[k - 1][1]; i = ids.index(rid)
        m = f'MATCH($D{rn},FOTO_ESCENARIOS!$A${R0}:$A${RL},0)'
        for col, off in cols5:
            base = f'INDEX(FOTO_ESCENARIOS!$E${R0}:$AN${RL},{m},IF({SEL}={k},1,{5 * k + 2})+{off})'
            if off == 0:
                fac = f'IF({SEL}={k},1,INDEX(FOTO_ESCENARIOS!$E${FC0}:$AN${FC0 + 9},INDEX(FOTO_ESCENARIOS!$AP${R0}:$AP${RL},{m}),{5 * k + 2}))'
                fml = f'={base}*{fac}'
            else:
                fml = f'={base}'
            set_cell(get_or_make(sd, rows, cells, f'{col}{rn}'), fml, foto[code][i][off]); anexo_cells += 1
    write(t, spath(sheet))
print('celdas del anexo enlazadas:', anexo_cells)

# ------------------------------------------------------------------ RESUMEN_INTEGRADO (como la hoja Resumen del MdC)
order = [1, 6, 2, 3, 4, 5]   # Independiente, Integral, Bloques, B12, B13, B23
RS = {}
RS['A1'] = ('Resumen integrado · precio total del contrato por línea de servicio (5 años, PEN, sin IGV)', None, S['title'])
RS['A2'] = ('Margen actual (común a todos): ', None, S['bold']); RS['C2'] = ('=ESCENARIOS!C6', 0.25, S['totpct'])
RS['A3'] = ('Cada escenario cotiza solo sus líneas de servicio. El escenario activo se calcula en vivo; los demás salen de su foto ajustada al margen actual.', None, S['note'])
RS['B5'] = ('Línea de servicio', None, S['h'])
for j, k in enumerate(order):
    RS[f'{gl(3 + j)}5'] = (SCEN[k - 1][3], None, S['h'])
for i in range(10):
    r = 6 + i
    RS[f'A{r}'] = (f'LS{i + 1}', None, S['txtb']); RS[f'B{r}'] = (LS_NOMBRES[i], None, S['txt'])
    for j, k in enumerate(order):
        code = SCEN[k - 1][1]; alc = SCEN[k - 1][5]; c = gl(blk(k))
        if (i + 1) in alc:
            f = f'=IF({SEL}={k},FOTO_ESCENARIOS!$E${LS0 + i},FOTO_ESCENARIOS!{c}{LS0 + i}*FOTO_ESCENARIOS!{c}{FC0 + i})'
            RS[f'{gl(3 + j)}{r}'] = (f, foto_ls[code][i], S['num'])
        else:
            RS[f'{gl(3 + j)}{r}'] = ('—', None, S['txt'])
r = 16
RS[f'B{r}'] = ('SOL · total sin IGV', None, S['totl'])
for j, k in enumerate(order):
    c = gl(3 + j); alc = SCEN[k - 1][5]
    RS[f'{c}{r}'] = (f'=SUM({c}6:{c}15)', sum(foto_ls[SCEN[k - 1][1]][i - 1] for i in alc), S['tot'])
RS[f'B{r + 1}'] = ('EUR (÷ TC_EUR_PEN)', None, S['totl'])
for j in range(6):
    c = gl(3 + j); RS[f'{c}{r + 1}'] = (f'={c}{r}/TC_EUR_PEN', None, S['tot'])
RS[f'B{r + 2}'] = ('Δ vs Independiente', None, S['totl'])
for j in range(6):
    c = gl(3 + j); RS[f'{c}{r + 2}'] = (f'=IFERROR({c}{r}/$C${r}-1,"")', None, S['totpct'])
res_tree = mk_sheet([(1, 6), (2, 52)] + [(3 + j, 19) for j in range(6)], RS, merges=['A3:H3'], freeze='C6', tab='FF00B050', heights={3: 30, 5: 32})
write(res_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_resumen_int.xml'))

# ------------------------------------------------------------------ ESCENARIOS (panel de control)
E = {}
E['A1'] = ('MdC ÚNICO · BBVA Perú 2027-2031 · Mg25', None, S['title'])
E['A2'] = ('Un motor común (LS1-LS10, HNP COSTS, PRICING…) y, por escenario, solo lo que cambia: su Dimensionamiento (DIM_) y sus Costos relacionados (CR_). '
           'Margen y horas son comunes. El Anexo 7 (02-05) y el RESUMEN_INTEGRADO juntan los 6 escenarios.', None, S['note'])
E['B5'] = ('Escenario activo  ►', None, S['bold']); E['C5'] = (SCEN[0][3], None, S['sel'])
E['D5'] = ('=MATCH(C5,$C$12:$C$17,0)', 1, S['idx'])
E['B6'] = ('Margen (todos los escenarios)', None, S['bold']); E['C6'] = (0.25, None, S['selpct'])
E['D6'] = ('→ DASHBOARD!D6 → C9 → C10:C18 (cada LS puede sobrescribirse en DASHBOARD!C10:C18)', None, S['note'])
E['B7'] = ('Horas para la tasa', None, S['bold']); E['C7'] = (horas, None, S['selnum'])
E['D7'] = (f'→ CALCULA_TASA3!AE15 y AP6; las {relinked} celdas de horas ahora apuntan a $AE$15', None, S['note'])
E['B8'] = ('Horas/año del MdC', None, S['bold']); E['C8'] = ("='COUNTRY DATA'!C12", V['IND25']['COUNTRY DATA'].get('C12'), S['num2'])
E['D8'] = ("(se edita en COUNTRY DATA!C12)", None, S['note'])
for col, h in zip('ABCDEFGH', ['Nº', 'Código', 'Escenario', 'Hoja Anexo 7', 'Insumos', 'Fuente original', 'Precio total (vivo o foto ajustada)', 'Estado de la foto']):
    E[f'{col}11'] = (h, None, S['h'])
for idx, code, key, name, target, alc in SCEN:
    r = 11 + idx; c = gl(blk(idx))
    E[f'A{r}'] = (idx, None, S['idx']); E[f'B{r}'] = (code, None, S['txtb']); E[f'C{r}'] = (name, None, S['txt'])
    E[f'D{r}'] = (target, None, S['txt']); E[f'E{r}'] = (f'DIM_{code} · CR_{code}', None, S['txt'])
    E[f'F{r}'] = (f'MdC_..._{SRC[key]}.xlsx', None, S['txt'])
    j = order.index(idx); E[f'G{r}'] = (f'=RESUMEN_INTEGRADO!{gl(3 + j)}16', sum(foto_ls[code][i - 1] for i in alc), S['num'])
    E[f'H{r}'] = (f'=IF($D$5<>A{r},"—",IFERROR(IF(SUMPRODUCT(ABS(FOTO_ESCENARIOS!$E${R0}:$E${RL}-FOTO_ESCENARIOS!$AQ${R0}:$AQ${RL}))<0.01,'
                  f'"Foto al día","Pendiente: capturar foto"),"Revisar"))', 'Foto al día' if idx == 1 else '—', S['txt'])
r = 19
E[f'A{r}'] = ('Cómo trabajar', None, S['h']); merges_e = ['A2:H2', f'A{r}:H{r}']
steps = [
    '1. Margen: cámbielo en C6. Todo el Anexo integrado y el RESUMEN_INTEGRADO se ajustan al instante para los 6 escenarios (factor exacto por línea de servicio). No hace falta recapturar fotos.',
    '2. Dimensionamiento / costos de un escenario: elíjalo en C5, edite su DIM_ y su CR_. El motor recalcula ese escenario en vivo.',
    '3. Cuando el escenario esté listo, capture su foto: FOTO_ESCENARIOS!E6:I40 y E45:E54 → pegar como VALORES en su bloque, y E58:E67 (margen) en su fila de margen. Macro: CapturarActivo / CapturarTodos.',
    '4. El Anexo 7 (02_Servicios, 03_Bloques, 04_Combinaciones, 05_Integral) queda completo con los 6 escenarios: copie esas hojas como valores en la plantilla Anexo 7.',
    '5. La columna H indica si la foto del escenario activo coincide con lo que calcula el motor.',
]
for i, s_ in enumerate(steps):
    E[f'A{r + 1 + i}'] = (s_, None, S['plain']); merges_e.append(f'A{r + 1 + i}:H{r + 1 + i}')
r = r + len(steps) + 2
E[f'A{r}'] = ('Notas', None, S['h']); merges_e.append(f'A{r}:H{r}')
notas = [
    'Base: Independiente_Mg25_1. Los 6 MdC _Mg25 tienen las mismas fórmulas en todo el motor; por escenario solo varían Dimensionamiento y Costos Relacionados (verificado celda a celda).',
    'Normalizado (sin cambio de valores): margen único (Bloques_Mg25 tenía C9 = 0,25 fijo y B23 C10 = =+C9) y horas únicas (27 celdas fijas en Bloques y 221 en todos ahora apuntan a $AE$15).',
    ('Integral: DIM_T123 conserva el layout del archivo original (desplazado 4 columnas) para reproducir exactamente Integraciom_Mg25.' if RAW_T123 else
     'Integral: DIM_T123 está REALINEADO al layout estándar (el archivo original tiene el Dimensionamiento desplazado 4 columnas). Por eso el precio vivo de T123 difiere de su foto inicial (que es la del archivo original): capture la foto si acepta la corrección.'),
]
for i, s_ in enumerate(notas):
    E[f'A{r + 1 + i}'] = (s_, None, S['plain']); merges_e.append(f'A{r + 1 + i}:H{r + 1 + i}')
heights = {2: 30}
for rr in range(20, r + 1 + len(notas)): heights[rr] = 30
esc_tree = mk_sheet([(1, 6), (2, 30), (3, 40), (4, 26), (5, 22), (6, 46), (7, 22), (8, 26)], E, merges_e,
                    dv=[('C5', 'list', '$C$12:$C$17', None), ('C6', 'decimal', '0', '0.9'), ('C7', 'decimal', '1000', '3000')], tab='FFFFC000', heights=heights)
esc_tree.getroot().find(q('sheetViews'))[0].set('tabSelected', '1')
write(esc_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_escenarios.xml'))

# ------------------------------------------------------------------ registrar hojas
old_names = [s.get('name') for s in sheets_el]
max_sid = max(int(s.get('sheetId')) for s in sheets_el)
next_rid = max(int(r.get('Id')[3:]) for r in relr if r.get('Id')[3:].isdigit()) + 1
def new_el(name, target):
    global max_sid, next_rid
    rid = f'rId{next_rid}'; next_rid += 1; max_sid += 1
    rel = etree.SubElement(relr, '{%s}Relationship' % PNS); rel.set('Id', rid)
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'); rel.set('Target', target)
    el = etree.Element(q('sheet')); el.set('name', name); el.set('sheetId', str(max_sid)); el.set('{%s}id' % RNS, rid)
    return el
front = [new_el('ESCENARIOS', 'worksheets/sheet_escenarios.xml'), new_el('RESUMEN_INTEGRADO', 'worksheets/sheet_resumen_int.xml'),
         new_el('FOTO_ESCENARIOS', 'worksheets/sheet_foto.xml')]
dims = [new_el(n, t) for n, t, s in new_sheets if s == 'Dimensionamiento']
crs = [new_el(n, t) for n, t, s in new_sheets if s == 'Costos Relacionados']
els = list(sheets_el); order_names = []
for e in els:
    order_names.append(e)
    if e.get('name') == 'Costos Relacionados': order_names += crs
    if e.get('name') == 'Dimensionamiento': order_names += dims
order_all = front + order_names
for e in list(sheets_el): sheets_el.remove(e)
for e in order_all: sheets_el.append(e)
newidx = {e.get('name'): i for i, e in enumerate(order_all)}
o2n = {i: newidx[n] for i, n in enumerate(old_names)}
dn = wbr.find(q('definedNames'))
if dn is not None:
    for d in dn:
        if d.get('localSheetId') is not None: d.set('localSheetId', str(o2n[int(d.get('localSheetId'))]))
for bv in wbr.iter(q('workbookView')): bv.set('activeTab', '0'); bv.set('firstSheet', '0')
for n in old_names:
    p = spath(n); x = open(p, encoding='utf-8').read()
    if 'tabSelected="1"' in x: open(p, 'w', encoding='utf-8').write(x.replace(' tabSelected="1"', ''))
wbr.find(q('calcPr')).set('fullCalcOnLoad', '1')
write(wbt, wbp)
for r in list(relr):
    if r.get('Target', '').endswith('calcChain.xml'): relr.remove(r)
write(relt, relp)
if os.path.exists(os.path.join(OUT, 'xl', 'calcChain.xml')): os.remove(os.path.join(OUT, 'xl', 'calcChain.xml'))
ctp = os.path.join(OUT, '[Content_Types].xml'); ctt = parse(ctp); ctr = ctt.getroot()
for o in list(ctr):
    if o.get('PartName') == '/xl/calcChain.xml': ctr.remove(o)
for tg in ['worksheets/sheet_escenarios.xml', 'worksheets/sheet_resumen_int.xml', 'worksheets/sheet_foto.xml'] + [t for _, t, _ in new_sheets]:
    o = etree.SubElement(ctr, '{%s}Override' % CTNS); o.set('PartName', '/xl/' + tg)
    o.set('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
write(ctt, ctp); write(stt, stp)
print('hojas:', [e.get('name') for e in order_all][:30], '...', len(order_all))
