"""Build the consolidated MdC by surgical XML edits on the base (Independiente) package.

Usage: python3 -I build.py <base_unzipped_dir> <out_dir>
Reads formulas.pkl / values.pkl (cwd).
"""
import sys, os, re, shutil, pickle, copy
from lxml import etree
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
sys.path.insert(0, os.path.dirname(__file__))
from remap import remap_integral, norm_ext, map_col

BASE, OUT = sys.argv[1], sys.argv[2]
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PNS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CTNS = 'http://schemas.openxmlformats.org/package/2006/content-types'
def q(t): return '{%s}%s' % (NS, t)

F = pickle.load(open('formulas.pkl', 'rb'))
V = pickle.load(open('values.pkl', 'rb'))

# (idx, code, file-key, display name, anexo target)
SCEN = [
    (1, 'IND',  'Independiente',  'Independiente (servicios S01–S14)',      "02_Servicios"),
    (2, 'BLQ',  'Bloques',        'Bloques (M01 · M02 · M03)',              "03_Bloques"),
    (3, 'B12',  'EndUserCanales', 'B12 · End User + Canales',               "04_Combinaciones (filas B12)"),
    (4, 'B13',  'EnduserInfra',   'B13 · End User + Infraestructura',       "04_Combinaciones (filas B13)"),
    (5, 'B23',  'CanalesInfra',   'B23 · Canales + Infraestructura',        "04_Combinaciones (filas B23)"),
    (6, 'T123', 'Integraciom',    'T123 · Integral (todos los servicios)', "05_Integral"),
]
SRCFILE = {
    'Independiente': 'MdC_..._Independiente_1.xlsx', 'Bloques': 'MdC_..._Bloques.xlsx',
    'EndUserCanales': 'MdC_..._Combinación_EndUserCanales.xlsx', 'EnduserInfra': 'MdC_..._CombinaciónEnduserInfra.xlsx',
    'CanalesInfra': 'MdC_..._Combinación_CanalesInfra.xlsx', 'Integraciom': 'MdC_..._Integraciom.xlsx'}
SEL = "ESCENARIOS!$D$5"

shutil.rmtree(OUT, ignore_errors=True)
shutil.copytree(BASE, OUT)

# ---------------------------------------------------------------- helpers
def parse(path):
    return etree.parse(path, etree.XMLParser(huge_tree=True, remove_blank_text=False))

def split(addr):
    m = re.match(r'([A-Z]+)(\d+)$', addr); return m.group(1), int(m.group(2))

def is_formula(v): return isinstance(v, str) and v.startswith('=')

def num_formula(v):
    """'=1975.24' -> 1975.24 so trivially-equal cells compare equal"""
    if is_formula(v):
        try: return float(v[1:])
        except ValueError: return v
    return v

def canon(v):
    if isinstance(v, ArrayFormula): return ('ARR', v.text)
    v = num_formula(norm_ext(v))
    if isinstance(v, (int, float)) and not isinstance(v, bool): return float(v)
    return v

ERRORS = {'#N/A', '#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!'}

def set_cell(c, content, cached=None, style=None):
    """Overwrite <c> element content. content: formula str ('=..'), number, str, bool or None."""
    for ch in list(c): c.remove(ch)
    for a in ('t', 'cm', 'vm'):
        if a in c.attrib: del c.attrib[a]
    if style is not None: c.set('s', str(style))
    if content is None: return
    if is_formula(content):
        f = etree.SubElement(c, q('f')); f.text = content[1:]
        if cached is not None:
            v = etree.SubElement(c, q('v'))
            if isinstance(cached, bool): c.set('t', 'b'); v.text = '1' if cached else '0'
            elif isinstance(cached, (int, float)): v.text = repr(float(cached)) if isinstance(cached, float) else str(cached)
            elif isinstance(cached, str) and cached in ERRORS: c.set('t', 'e'); v.text = cached
            else: c.set('t', 'str'); v.text = str(cached)
    elif isinstance(content, bool):
        c.set('t', 'b'); etree.SubElement(c, q('v')).text = '1' if content else '0'
    elif isinstance(content, (int, float)):
        etree.SubElement(c, q('v')).text = repr(float(content)) if isinstance(content, float) else str(content)
    else:
        c.set('t', 'inlineStr'); is_ = etree.SubElement(c, q('is')); t = etree.SubElement(is_, q('t'))
        t.text = str(content); t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

def index_cells(root):
    sd = root.find(q('sheetData'))
    rows = {int(r.get('r')): r for r in sd.findall(q('row'))}
    cells = {}
    for r in rows.values():
        for c in r.findall(q('c')): cells[c.get('r')] = c
    return sd, rows, cells

def get_or_make(sd, rows, cells, addr, style=None):
    if addr in cells: return cells[addr]
    col, rn = split(addr)
    if rn not in rows:
        newr = etree.Element(q('row')); newr.set('r', str(rn))
        later = [r for k, r in rows.items() if k > rn]
        if later: min(later, key=lambda e: int(e.get('r'))).addprevious(newr)
        else: sd.append(newr)
        rows[rn] = newr
    row = rows[rn]
    c = etree.Element(q('c')); c.set('r', addr)
    if style is not None: c.set('s', str(style))
    after = [x for x in row.findall(q('c')) if ci(split(x.get('r'))[0]) > ci(col)]
    if after: after[0].addprevious(c)
    else: row.append(c)
    if 'spans' in row.attrib: del row.attrib['spans']
    cells[addr] = c
    return c

def expand_shared(cells, formulas):
    """Replace every shared formula by its explicit (openpyxl-translated) text."""
    n = 0
    for addr, c in cells.items():
        f = c.find(q('f'))
        if f is not None and f.get('t') == 'shared':
            ftxt = formulas.get(addr)
            assert is_formula(ftxt), (addr, ftxt)
            for a in ('t', 'ref', 'si'):
                if a in f.attrib: del f.attrib[a]
            f.text = ftxt[1:]; n += 1
    return n

def strip_rels(root):
    """For cloned sheets with no .rels: drop parts that need relationships."""
    for tag in ('drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'tableParts', 'hyperlinks',
                'controls', 'oleObjects', 'extLst', 'conditionalFormatting', 'dataValidations'):
        for e in root.findall(q(tag)): root.remove(e)
    for ps in root.findall(q('pageSetup')):
        for a in list(ps.attrib):
            if a.startswith('{%s}' % RNS): del ps.attrib[a]
    for sv in root.iter(q('sheetView')):
        if 'tabSelected' in sv.attrib: del sv.attrib['tabSelected']

def write(tree, path):
    tree.write(path, xml_declaration=True, encoding='UTF-8', standalone=True)

# ---------------------------------------------------------------- workbook map
wbp = os.path.join(OUT, 'xl', 'workbook.xml')
wbt = parse(wbp); wbr = wbt.getroot()
relp = os.path.join(OUT, 'xl', '_rels', 'workbook.xml.rels')
relt = parse(relp); relr = relt.getroot()
rid2target = {r.get('Id'): r.get('Target') for r in relr}
sheets_el = wbr.find(q('sheets'))
sheet_target = {s.get('name'): rid2target[s.get('{%s}id' % RNS)] for s in sheets_el}
def sheet_path(name): return os.path.join(OUT, 'xl', sheet_target[name])

# ---------------------------------------------------------------- styles
stp = os.path.join(OUT, 'xl', 'styles.xml')
stt = parse(stp); str_ = stt.getroot()
fonts, fills, cellXfs = str_.find(q('fonts')), str_.find(q('fills')), str_.find(q('cellXfs'))
borders = str_.find(q('borders'))

def add_font(bold=False, italic=False, color='FF000000', sz=10, name='Arial'):
    f = etree.SubElement(fonts, q('font'))
    if bold: etree.SubElement(f, q('b'))
    if italic: etree.SubElement(f, q('i'))
    etree.SubElement(f, q('sz')).set('val', str(sz))
    etree.SubElement(f, q('color')).set('rgb', color)
    etree.SubElement(f, q('name')).set('val', name)
    etree.SubElement(f, q('family')).set('val', '2')
    fonts.set('count', str(len(fonts))); return len(fonts) - 1

def add_fill(rgb):
    fl = etree.SubElement(fills, q('fill')); pf = etree.SubElement(fl, q('patternFill')); pf.set('patternType', 'solid')
    etree.SubElement(pf, q('fgColor')).set('rgb', rgb); etree.SubElement(pf, q('bgColor')).set('indexed', '64')
    fills.set('count', str(len(fills))); return len(fills) - 1

def add_border_thin():
    b = etree.SubElement(borders, q('border'))
    for side in ('left', 'right', 'top', 'bottom'):
        s = etree.SubElement(b, q(side)); s.set('style', 'thin'); etree.SubElement(s, q('color')).set('rgb', 'FFBFBFBF')
    etree.SubElement(b, q('diagonal'))
    borders.set('count', str(len(borders))); return len(borders) - 1

def add_xf(font=0, fill=0, numfmt=0, border=0, wrap=False, halign=None, valign='center'):
    x = etree.SubElement(cellXfs, q('xf'))
    x.set('numFmtId', str(numfmt)); x.set('fontId', str(font)); x.set('fillId', str(fill)); x.set('borderId', str(border)); x.set('xfId', '0')
    x.set('applyFont', '1'); x.set('applyFill', '1'); x.set('applyNumberFormat', '1'); x.set('applyBorder', '1'); x.set('applyAlignment', '1')
    al = etree.SubElement(x, q('alignment'))
    if wrap: al.set('wrapText', '1')
    if halign: al.set('horizontal', halign)
    if valign: al.set('vertical', valign)
    cellXfs.set('count', str(len(cellXfs))); return len(cellXfs) - 1

F_TITLE = add_font(bold=True, sz=14, color='FF1F3864')
F_H = add_font(bold=True, color='FFFFFFFF')
F_B = add_font(bold=True)
F_N = add_font()
F_IN = add_font(bold=True, color='FF0000FF', sz=11)
F_NOTE = add_font(italic=True, color='FF595959', sz=9)
F_LINK = add_font(color='FF008000')
FL_H = add_fill('FF1F3864'); FL_IN = add_fill('FFFFFF00'); FL_LILA = add_fill('FFE4DFEC')
FL_VIVO = add_fill('FFE2EFDA'); FL_FOTO = add_fill('FFF2F2F2'); FL_SUB = add_fill('FFD9E1F2'); FL_WARN = add_fill('FFFCE4D6')
BD = add_border_thin()
S = dict(
    title=add_xf(F_TITLE, valign=None), h=add_xf(F_H, FL_H, border=BD, wrap=True, halign='center'),
    sub=add_xf(F_B, FL_SUB, border=BD, wrap=True, halign='center'),
    txt=add_xf(F_N, border=BD, wrap=True), txtb=add_xf(F_B, border=BD, wrap=True), plain=add_xf(F_N, wrap=True),
    note=add_xf(F_NOTE, wrap=True), bold=add_xf(F_B),
    sel=add_xf(F_IN, FL_IN, border=BD, halign='center'), selidx=add_xf(F_B, border=BD, halign='center'),
    num_vivo=add_xf(F_LINK, FL_VIVO, numfmt=4, border=BD), pct_vivo=add_xf(F_LINK, FL_VIVO, numfmt=10, border=BD),
    num_foto=add_xf(F_N, FL_FOTO, numfmt=4, border=BD), pct_foto=add_xf(F_N, FL_FOTO, numfmt=10, border=BD),
    pct=add_xf(F_N, numfmt=10, border=BD), warn=add_xf(F_B, FL_WARN, border=BD, wrap=True),
    lila=add_xf(F_N, FL_LILA, border=BD, wrap=True),
)
_lila_cache = {}
def lila(style_id):
    """clone an existing xf with the lilac fill (marks scenario-dependent cells)"""
    sid = int(style_id or 0)
    if sid in _lila_cache: return _lila_cache[sid]
    x = copy.deepcopy(cellXfs[sid]); x.set('fillId', str(FL_LILA)); x.set('applyFill', '1')
    cellXfs.append(x); cellXfs.set('count', str(len(cellXfs)))
    _lila_cache[sid] = len(cellXfs) - 1; return _lila_cache[sid]

# ---------------------------------------------------------------- 1. standardized Dimensionamiento per scenario
DIM_ROWS = range(3, 80)
DIM_COLS = [gl(i) for i in range(ci('F'), ci('CC') + 1)]
std_f, std_v = {}, {}
for _, code, key, _, _ in SCEN:
    f = F[key]['Dimensionamiento']; v = V[key]['Dimensionamiento']
    if key == 'Integraciom' and os.environ.get('RAW_T123'):
        sf = {a: norm_ext(x) for a, x in f.items()}; sv = dict(v)
    elif key == 'Integraciom':
        sf = remap_integral(f)
        sv = {}
        for a, x in v.items():
            col, rn = split(a)
            if 3 <= rn <= 79 and ci(col) >= ci('M'):
                if ci(col) <= ci('BY'): sv[f'{map_col(col)}{rn}'] = x
                continue
            sv[a] = x
        # labels (Bandas TH, P.A., Validación, Comentario) are missing in Integral -> take reference labels
        for rn in DIM_ROWS:
            for col in 'MNOP':
                a = f'{col}{rn}'
                if F['Independiente']['Dimensionamiento'].get(a) is not None:
                    sf[a] = F['Independiente']['Dimensionamiento'][a]; sv[a] = V['Independiente']['Dimensionamiento'].get(a)
            a = f'CD{rn}'
            sf[a] = F['Independiente']['Dimensionamiento'].get(a)
    else:
        sf = {a: norm_ext(x) for a, x in f.items()}; sv = dict(v)
    std_f[code], std_v[code] = sf, sv

# which input cells get linked to DIM_ sheets
link = {}
blank_mix = []
for rn in DIM_ROWS:
    for col in DIM_COLS:
        a = f'{col}{rn}'
        vals = [std_f[code].get(a) for _, code, *_ in SCEN]
        nonblank = [x for x in vals if x is not None]
        if not nonblank: continue
        cv = set(canon(x) for x in vals)
        if len(cv) == 1 and isinstance(nonblank[0], str) and not is_formula(nonblank[0]):
            continue  # identical label in all scenarios
        link[a] = True
        if len(nonblank) < 6 and ci(col) >= ci('V'): blank_mix.append(a)
print('Dimensionamiento cells linked:', len(link), '| blank-in-some-scenario within V:CC ->', len(blank_mix), blank_mix[:10])

# ---------------------------------------------------------------- 2. DIM_<code> sheets (clones of base Dimensionamiento)
dim_xml_path = sheet_path('Dimensionamiento')
new_sheets = []  # (name, target)
for idx, code, key, label, _ in SCEN:
    t = parse(dim_xml_path); root = t.getroot()
    strip_rels(root)
    import uuid
    XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision'
    for el in root.iter():
        if el.get('{%s}uid' % XR): el.set('{%s}uid' % XR, '{%s}' % str(uuid.uuid4()).upper())
    sd, rows, cells = index_cells(root)
    base_f = F['Independiente']['Dimensionamiento']
    expand_shared(cells, base_f)
    sf, sv = std_f[code], std_v[code]
    # every cell of the scenario sheet: rewrite content from the scenario
    addrs = set(sf) | set(a for a in cells)
    for a in addrs:
        col, rn = split(a)
        content = sf.get(a)
        if isinstance(content, ArrayFormula): continue
        c = cells.get(a)
        if c is None:
            if content is None: continue
            c = get_or_make(sd, rows, cells, a)
        set_cell(c, content, sv.get(a))
    # banner in B1
    b1 = get_or_make(sd, rows, cells, 'B1')
    set_cell(b1, f'DIM_{code} · Dimensionamiento del escenario {idx} – {label}. Edite aquí los inputs (filas 3-79); la hoja Dimensionamiento los toma cuando este escenario está activo en ESCENARIOS.', style=S['warn'])
    # tab color
    sp = root.find(q('sheetPr'))
    if sp is None:
        sp = etree.Element(q('sheetPr')); root.insert(0, sp)
    for e in sp.findall(q('tabColor')): sp.remove(e)
    tc = etree.Element(q('tabColor')); tc.set('rgb', 'FF7030A0'); sp.insert(0, tc)
    target = f'worksheets/sheet_dim_{code.lower()}.xml'
    write(t, os.path.join(OUT, 'xl', target))
    new_sheets.append((f'DIM_{code}', target))

# ---------------------------------------------------------------- 3. main Dimensionamiento -> CHOOSE from DIM_ sheets
t = parse(dim_xml_path); root = t.getroot()
sd, rows, cells = index_cells(root)
print('Dimensionamiento shared expanded:', expand_shared(cells, F['Independiente']['Dimensionamiento']))
for a in link:
    refs = ','.join(f"DIM_{code}!{a}" for _, code, *_ in SCEN)
    c = get_or_make(sd, rows, cells, a)
    cached = V['Independiente']['Dimensionamiento'].get(a)
    set_cell(c, f'=CHOOSE({SEL},{refs})', cached if cached is not None else 0)
b1 = get_or_make(sd, rows, cells, 'B1')
set_cell(b1, 'F3:CC79 se alimenta de la hoja DIM_ del escenario activo (ESCENARIOS!C5). No editar aquí: editar en DIM_IND / DIM_BLQ / DIM_B12 / DIM_B13 / DIM_B23 / DIM_T123.', style=S['warn'])
write(t, dim_xml_path)

# ---------------------------------------------------------------- 4. point cells (Costos Relacionados, CALCULA_TASA3, PRICING) -> inline CHOOSE
def expr(x):
    if x is None: return '0'
    if isinstance(x, bool): return 'TRUE' if x else 'FALSE'
    if isinstance(x, (int, float)): return repr(x)
    if is_formula(x): return x[1:]
    return '"' + str(x).replace('"', '""') + '"'

point_log = []
for sheet in ('Costos Relacionados', 'CALCULA_TASA3', 'PRICING'):
    per = {code: {a: norm_ext(x) for a, x in F[key][sheet].items()} for _, code, key, *_ in SCEN}
    addrs = set().union(*[set(d) for d in per.values()])
    diff = []
    for a in addrs:
        vals = [per[code].get(a) for _, code, *_ in SCEN]
        if any(isinstance(x, ArrayFormula) for x in vals): continue
        if len(set(canon(x) for x in vals)) > 1: diff.append(a)
    if not diff: continue
    path = sheet_path(sheet)
    t = parse(path); root = t.getroot()
    sd, rows, cells = index_cells(root)
    expand_shared(cells, F['Independiente'][sheet])
    for a in sorted(diff, key=lambda z: (split(z)[1], ci(split(z)[0]))):
        vals = [per[code].get(a) for _, code, *_ in SCEN]
        c = get_or_make(sd, rows, cells, a)
        cached = V['Independiente'].get(sheet, {}).get(a)
        if cached is None:
            cached = vals[0] if isinstance(vals[0], (int, float)) else 0
        set_cell(c, '=CHOOSE(%s,%s)' % (SEL, ','.join(expr(x) for x in vals)), cached, style=lila(c.get('s')))
        point_log.append((sheet, a, vals))
    write(t, path)
print('point cells:', len(point_log))

# ---------------------------------------------------------------- 5. FOTO_ESCENARIOS
srv_f = F['Independiente']['02_Servicios']
lines = list(range(8, 43))  # 02_Servicios rows
FOTO_ROW0 = 6
N = len(lines)
FOTO_LAST = FOTO_ROW0 + N - 1
deflcols = [('H', 0), ('I', 1), ('K', 2), ('M', 3), ('O', 4)]

def vivo_formula(r, col):
    f = srv_f[f'{col}{r}']
    fr = FOTO_ROW0 + (r - 8)
    f = f.replace(f'$E{r}', f'$C{fr}')
    for cc, k in (('I', 1), ('K', 2), ('M', 3), ('O', 4)): f = f.replace(f'{cc}$4', str(k))
    return f

def mk_sheet(cols_widths, cells_spec, merges=(), freeze=None, dv=None, tab=None):
    """cells_spec: dict addr -> (content, cached, style)"""
    ws = etree.Element(q('worksheet'), nsmap={None: NS, 'r': RNS})
    sp = etree.SubElement(ws, q('sheetPr'))
    if tab: etree.SubElement(sp, q('tabColor')).set('rgb', tab)
    svs = etree.SubElement(ws, q('sheetViews')); sv = etree.SubElement(svs, q('sheetView')); sv.set('workbookViewId', '0'); sv.set('showGridLines', '0')
    if freeze:
        col, rn = split(freeze)
        pane = etree.SubElement(sv, q('pane'))
        if ci(col) > 1: pane.set('xSplit', str(ci(col) - 1))
        if rn > 1: pane.set('ySplit', str(rn - 1))
        pane.set('topLeftCell', freeze); pane.set('activePane', 'bottomRight'); pane.set('state', 'frozen')
    etree.SubElement(ws, q('sheetFormatPr')).set('defaultRowHeight', '15')
    cols = etree.SubElement(ws, q('cols'))
    for i, w in cols_widths:
        c = etree.SubElement(cols, q('col')); c.set('min', str(i)); c.set('max', str(i)); c.set('width', str(w)); c.set('customWidth', '1')
    sd = etree.SubElement(ws, q('sheetData'))
    byrow = {}
    for a in cells_spec: byrow.setdefault(split(a)[1], []).append(a)
    for rn in sorted(byrow):
        r = etree.SubElement(sd, q('row')); r.set('r', str(rn))
        for a in sorted(byrow[rn], key=lambda z: ci(split(z)[0])):
            content, cached, style = cells_spec[a]
            c = etree.SubElement(r, q('c')); c.set('r', a)
            set_cell(c, content, cached, style)
    if merges:
        m = etree.SubElement(ws, q('mergeCells')); m.set('count', str(len(merges)))
        for rg in merges: etree.SubElement(m, q('mergeCell')).set('ref', rg)
    if dv:
        dvs = etree.SubElement(ws, q('dataValidations')); dvs.set('count', '1')
        d = etree.SubElement(dvs, q('dataValidation'))
        d.set('type', 'list'); d.set('allowBlank', '0'); d.set('showInputMessage', '1'); d.set('showErrorMessage', '1'); d.set('sqref', dv[0])
        d.set('promptTitle', 'Escenario'); d.set('prompt', 'Elija el escenario a trabajar')
        etree.SubElement(d, q('formula1')).text = dv[1]
    pm = etree.SubElement(ws, q('pageMargins'))
    for k, v in (('left', '0.7'), ('right', '0.7'), ('top', '0.75'), ('bottom', '0.75'), ('header', '0.3'), ('footer', '0.3')): pm.set(k, v)
    return etree.ElementTree(ws)

fv = {}
foto_vals = {}  # code -> list of 5-tuples
for _, code, key, *_ in SCEN:
    sv = V[key]['02_Servicios']
    foto_vals[code] = [[sv.get(f'{col}{r}') for col, _ in deflcols] for r in lines]
indv = V['Independiente']['02_Servicios']
fv['A1'] = ('Fotos de precios por escenario  ·  fuente única para las hojas 02_Servicios, 03_Bloques, 04_Combinaciones y 05_Integral', None, S['title'])
fv['A2'] = ('VIVO = precio que calcula ahora el modelo con el escenario activo. FOTO = último precio guardado de cada escenario (inicialmente, el valor del MdC original). '
            'Para fijar el escenario activo: copie E6:I40 y péguelo como VALORES en el bloque FOTO de ese escenario (o use la macro CapturarActivo / CapturarTodos).', None, S['note'])
fv['A3'] = ('Escenario activo:', None, S['bold'])
fv['C3'] = ('=ESCENARIOS!C5', SCEN[0][3], S['bold'])
for col, h in zip('ABCD', ['ID RFP / unidad', 'Servicio', 'Perfil o concepto cotizable', 'Unidad de tarifa']):
    fv[f'{col}5'] = (h, None, S['h'])
fv['E4'] = ('VIVO · escenario activo', None, S['h'])
fv['J4'] = ('Control', None, S['h'])
fv['J5'] = ('Δ Fee A1 vivo vs foto del escenario activo', None, S['h'])
hdr5 = ['Fee A1', 'Def. A2', 'Def. A3', 'Def. A4', 'Def. A5']
for i, h in enumerate(hdr5): fv[f'{gl(5 + i)}5'] = (h, None, S['sub'])
merges = ['A2:Q2', 'E4:I4']
for k, (idx, code, key, label, target) in enumerate(SCEN):
    c0 = ci('K') + 5 * k
    fv[f'{gl(c0)}4'] = (f'FOTO {idx} · {code} → {target}', None, S['h'])
    merges.append(f'{gl(c0)}4:{gl(c0 + 4)}4')
    for i, h in enumerate(hdr5): fv[f'{gl(c0 + i)}5'] = (h, None, S['sub'])
dc0 = ci('AP')
fv[f'{gl(dc0)}4'] = ('Δ Fee A1 de cada escenario vs Independiente (foto)', None, S['h'])
merges.append(f'{gl(dc0)}4:{gl(dc0 + 4)}4')
for j, (idx, code, *_r) in enumerate(SCEN[1:]): fv[f'{gl(dc0 + j)}5'] = (code, None, S['sub'])
for i, r in enumerate(lines):
    fr = FOTO_ROW0 + i
    for col, src in zip('ABCD', 'DCEF'):
        fv[f'{col}{fr}'] = (srv_f.get(f'{src}{r}'), None, S['txt'])
    for j, (col, off) in enumerate(deflcols):
        st = S['num_vivo'] if off == 0 else S['pct_vivo']
        fv[f'{gl(5 + j)}{fr}'] = (vivo_formula(r, col), indv.get(f'{col}{r}'), st)
    fv[f'J{fr}'] = (f'=IFERROR(E{fr}/INDEX($K{fr}:$AN{fr},5*{SEL}-4)-1,"")', 0.0, S['pct'])
    for k, (idx, code, *_r) in enumerate(SCEN):
        c0 = ci('K') + 5 * k
        for j in range(5):
            val = foto_vals[code][i][j]
            st = S['num_foto'] if j == 0 else S['pct_foto']
            fv[f'{gl(c0 + j)}{fr}'] = (val if isinstance(val, (int, float)) else None, None, st)
    for j in range(5):
        cf = gl(ci('K') + 5 * (j + 1))
        a, b = foto_vals[SCEN[j + 1][1]][i][0], foto_vals['IND'][i][0]
        cached = (a / b - 1) if isinstance(a, (int, float)) and isinstance(b, (int, float)) and b else ''
        fv[f'{gl(dc0 + j)}{fr}'] = (f'=IFERROR({cf}{fr}/$K{fr}-1,"")', cached, S['pct'])
widths = [(1, 13), (2, 18), (3, 44), (4, 16)] + [(i, 12) for i in range(5, 10)] + [(10, 14)] + [(i, 11) for i in range(11, ci('AN') + 1)] + [(ci('AO'), 3)] + [(i, 10) for i in range(dc0, dc0 + 5)]
foto_tree = mk_sheet(widths, fv, merges=merges, freeze='E6', tab='FF00B050')
write(foto_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_foto.xml'))
foto_id_col = {foto_vals_i: None for foto_vals_i in []}
ids = [srv_f.get(f'D{r}') for r in lines]

# ---------------------------------------------------------------- 6. annex sheets -> INDEX into FOTO_ESCENARIOS
owner_by_sheet = {'02_Servicios': lambda a: 1, '03_Bloques': lambda a: 2,
                  '04_Combinaciones': lambda a: {'B12': 3, 'B13': 4, 'B23': 5}.get(a), '05_Integral': lambda a: 6}
annex_count = 0
for sheet, owner_fn in owner_by_sheet.items():
    path = sheet_path(sheet)
    t = parse(path); root = t.getroot()
    sd, rows, cells = index_cells(root)
    expand_shared(cells, F['Independiente'][sheet])
    sf = F['Independiente'][sheet]
    for rn in range(8, 80):
        alc = sf.get(f'A{rn}'); rid = sf.get(f'D{rn}')
        if not alc or not rid: continue
        k = owner_fn(alc)
        if k is None: continue
        code = SCEN[k - 1][1]
        i = ids.index(rid)
        for col, off in deflcols:
            a = f'{col}{rn}'
            c = get_or_make(sd, rows, cells, a)
            fml = (f'=INDEX(FOTO_ESCENARIOS!$E${FOTO_ROW0}:$AN${FOTO_LAST},'
                   f'MATCH($D{rn},FOTO_ESCENARIOS!$A${FOTO_ROW0}:$A${FOTO_LAST},0),'
                   f'IF({SEL}={k},1,{5 * k + 2})+{off})')
            set_cell(c, fml, foto_vals[code][i][off])
            annex_count += 1
    write(t, path)
print('annex cells relinked:', annex_count)

# ---------------------------------------------------------------- 7. ESCENARIOS control sheet
E = {}
E['A1'] = ('MdC BBVA Perú 2027-2031  ·  Modelo consolidado de escenarios', None, S['title'])
E['A2'] = ('Un solo MdC para los 6 escenarios de cotización. Base: MdC Independiente v4.0-2 (27/10/2026). El escenario activo define el Dimensionamiento y las celdas lilas del modelo; el resto del MdC es común.', None, S['note'])
E['B5'] = ('Escenario activo  ►', None, S['bold'])
E['C5'] = (SCEN[0][3], None, S['sel'])
E['D5'] = ('=MATCH(C5,$C$9:$C$14,0)', 1, S['selidx'])
E['E5'] = ('="Inputs en hoja DIM_"&INDEX($B$9:$B$14,D5)&"  ·  Anexo en vivo: "&INDEX($D$9:$D$14,D5)', f'Inputs en hoja DIM_IND  ·  Anexo en vivo: 02_Servicios', S['bold'])
for col, h in zip('ABCDEFG', ['Nº', 'Código', 'Escenario', 'Hoja Anexo 7 que alimenta', 'Hoja de inputs', 'MdC de origen', 'Estado de la foto']):
    E[f'{col}8'] = (h, None, S['h'])
for idx, code, key, label, target in SCEN:
    r = 8 + idx
    E[f'A{r}'] = (idx, None, S['txtb']); E[f'B{r}'] = (code, None, S['txtb']); E[f'C{r}'] = (label, None, S['txt'])
    E[f'D{r}'] = (target, None, S['txt']); E[f'E{r}'] = (f'DIM_{code}', None, S['txt']); E[f'F{r}'] = (SRCFILE[key], None, S['txt'])
    c0 = gl(ci('K') + 5 * (idx - 1))
    E[f'G{r}'] = (f'=IF($D$5<>A{r},"—",IFERROR(IF(SUMPRODUCT(ABS(FOTO_ESCENARIOS!$E${FOTO_ROW0}:$I${FOTO_LAST}-OFFSET(FOTO_ESCENARIOS!${c0}${FOTO_ROW0},0,0,{N},5)))<0.01,"Foto al día","Pendiente: capturar foto"),"Revisar"))',
                  'Foto al día' if idx == 1 else '—', S['txt'])
r = 16
E[f'A{r}'] = ('Cómo trabajar', None, S['h']); merges_e = ['A2:G2', f'A{r}:G{r}']
steps = [
    '1. Elija el escenario en C5 (lista desplegable). Todo el MdC se recalcula para ese escenario.',
    '2. Edite los inputs del escenario en su hoja DIM_ (FTE, salarios, curvas mensuales, filas 3-79). La hoja Dimensionamiento ya no se edita: lee F3:CC79 de la DIM_ activa.',
    '3. Las celdas lilas de Costos Relacionados, CALCULA_TASA3 y PRICING cambian por escenario (fórmula CHOOSE: un argumento por escenario, en el orden de esta tabla). Edite el argumento del escenario que corresponda.',
    '4. Revise PRICING, DASHBOARD, CASH FLOW, etc. como siempre: muestran el escenario activo.',
    '5. Cuando el escenario esté cerrado, fije su precio: en FOTO_ESCENARIOS copie E6:I40 (VIVO) y péguelo como valores en el bloque FOTO de ese escenario. La columna G de esta tabla indica si la foto está al día. Macro opcional: Capturar_Escenarios.bas (CapturarActivo / CapturarTodos).',
    '6. Las hojas 02_Servicios, 03_Bloques, 04_Combinaciones y 05_Integral toman cada fila de la foto de su escenario dueño (y en vivo si es el escenario activo). Copie esas hojas como valores al Anexo 7.',
]
for i, s_ in enumerate(steps):
    E[f'A{r + 1 + i}'] = (s_, None, S['plain']); merges_e.append(f'A{r + 1 + i}:G{r + 1 + i}')
r = r + 1 + len(steps) + 1
E[f'A{r}'] = ('Hallazgos al consolidar los 6 MdC (revisar)', None, S['h']); merges_e.append(f'A{r}:G{r}')
findings = [
    'Integral (Integraciom): en Dimensionamiento faltaban las columnas M:P (Bandas TH, P.A., Validación, Comentario) en las filas 3-79, así que todos los datos quedaron 4 columnas a la izquierda de sus encabezados. El resto del modelo leía columnas equivocadas: la tasa (Q/R) tomaba meses, el "Mes 1" (V) era en realidad el Mes 5 y las rampas de transición apuntaban a celdas vacías (O1:Q1). En DIM_T123 los datos están realineados al layout estándar; por eso el precio T123 en vivo NO coincidirá con la foto T123 (que conserva el valor del archivo original).',
    'Integral: 04_Combinaciones tiene VLOOKUP desfasados (p. ej. H8 busca $E15) y devuelve #N/A / valores de otras filas. No afecta: aquí las filas B12/B13/B23 salen de sus propios escenarios.',
    'Bloques: 04_Combinaciones y 05_Integral venían vacías en ese MdC (no aplica a ese escenario).',
    'RFP-05 Coordinador de Mesa Móvil: 4.229 PEN en Independiente/B23 vs ~1.080 PEN en Bloques/B12/B13 (en esos escenarios la cantidad inicial F10 pasa de 0,2 a 0). Validar que sea intencional.',
    '01_Cobertura cuenta las líneas completas leyendo un archivo externo (vínculo [22] a la plantilla Anexo 7), no las hojas de este libro. Se dejó tal cual.',
    'Las diferencias entre escenarios están solo en Dimensionamiento (curvas y cantidades de FTE), algunas celdas de Costos Relacionados (cantidades y factores de sinergia ×0,6 / ×0,7 / ×0,8), CALCULA_TASA3!AE70:AE96 (Bloques) y una zona de notas de PRICING (R20:Z29). Todo lo demás es idéntico en los 6 archivos.',
]
for i, s_ in enumerate(findings):
    E[f'A{r + 1 + i}'] = (s_, None, S['plain']); merges_e.append(f'A{r + 1 + i}:G{r + 1 + i}')
r = r + 1 + len(findings) + 1
E[f'A{r}'] = ('Celdas puntuales que cambian por escenario (además de las hojas DIM_)', None, S['h']); merges_e.append(f'A{r}:G{r}')
r += 1
for col, h in zip('ABCDEFG', ['Hoja', 'Celda'] + [f'{code}' for _, code, *_ in SCEN[:5]]):
    E[f'{col}{r}'] = (h, None, S['sub'])
E[f'H{r}'] = ('T123', None, S['sub'])
for sheet, a, vals in point_log:
    r += 1
    E[f'A{r}'] = (sheet, None, S['txt']); E[f'B{r}'] = (a, None, S['txt'])
    for j, x in enumerate(vals):
        if x is None: shown = '(vacía)'
        elif isinstance(x, (int, float)): shown = x
        elif is_formula(x): shown = 'ƒ ' + x[1:]
        else: shown = str(x)
        E[f'{gl(3 + j)}{r}'] = (shown, None, S['lila'])
widths_e = [(1, 22), (2, 10), (3, 40), (4, 30), (5, 26), (6, 30), (7, 26), (8, 22)]
esc_tree = mk_sheet(widths_e, E, merges=merges_e, dv=('C5', '$C$9:$C$14'), tab='FFFFC000')
# make ESCENARIOS the selected tab
esc_tree.getroot().find(q('sheetViews'))[0].set('tabSelected', '1')
write(esc_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_escenarios.xml'))
# row heights for long text rows
# (Excel autofits wrapped merged rows poorly; set explicit heights)
root = esc_tree.getroot()
for row in root.find(q('sheetData')):
    rn = int(row.get('r'))
    txt = ''.join(row.itertext())
    if len(txt) > 120 and rn > 2:
        row.set('ht', str(15 * (1 + len(txt) // 150))); row.set('customHeight', '1')
    if rn == 2: row.set('ht', '30'); row.set('customHeight', '1')
write(esc_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_escenarios.xml'))
fr2 = foto_tree.getroot()
for row in fr2.find(q('sheetData')):
    if row.get('r') == '2': row.set('ht', '30'); row.set('customHeight', '1')
    if row.get('r') in ('4', '5'): row.set('ht', '32'); row.set('customHeight', '1')
write(foto_tree, os.path.join(OUT, 'xl', 'worksheets', 'sheet_foto.xml'))

# ---------------------------------------------------------------- 8. register sheets in workbook / rels / content types
old_names = [s.get('name') for s in sheets_el]
max_sid = max(int(s.get('sheetId')) for s in sheets_el)
rids = [int(r.get('Id')[3:]) for r in relr if r.get('Id').startswith('rId') and r.get('Id')[3:].isdigit()]
next_rid = max(rids) + 1
def new_sheet_el(name, target):
    global max_sid, next_rid
    rid = f'rId{next_rid}'; next_rid += 1; max_sid += 1
    rel = etree.SubElement(relr, '{%s}Relationship' % PNS)
    rel.set('Id', rid); rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'); rel.set('Target', target)
    el = etree.Element(q('sheet')); el.set('name', name); el.set('sheetId', str(max_sid)); el.set('{%s}id' % RNS, rid)
    return el
esc_el = new_sheet_el('ESCENARIOS', 'worksheets/sheet_escenarios.xml')
foto_el = new_sheet_el('FOTO_ESCENARIOS', 'worksheets/sheet_foto.xml')
dim_els = [new_sheet_el(n, tg) for n, tg in new_sheets]
els = list(sheets_el)
dim_pos = old_names.index('Dimensionamiento')
order = [esc_el, foto_el] + els[:dim_pos + 1] + dim_els + els[dim_pos + 1:]
for e in list(sheets_el): sheets_el.remove(e)
for e in order: sheets_el.append(e)
new_index = {name: i for i, name in enumerate(e.get('name') for e in order)}
old2new = {i: new_index[n] for i, n in enumerate(old_names)}
dn = wbr.find(q('definedNames'))
if dn is not None:
    for d in dn:
        if d.get('localSheetId') is not None:
            d.set('localSheetId', str(old2new[int(d.get('localSheetId'))]))
for bv in wbr.iter(q('workbookView')):
    bv.set('activeTab', '0'); bv.set('firstSheet', '0')
# clear tabSelected on all existing sheets
for name in old_names:
    p = sheet_path(name)
    x = open(p, encoding='utf-8').read()
    if 'tabSelected="1"' in x:
        open(p, 'w', encoding='utf-8').write(x.replace(' tabSelected="1"', ''))
calc = wbr.find(q('calcPr'))
calc.set('fullCalcOnLoad', '1')
write(wbt, wbp)
# calcChain
for r in list(relr):
    if r.get('Target', '').endswith('calcChain.xml'): relr.remove(r)
write(relt, relp)
cc = os.path.join(OUT, 'xl', 'calcChain.xml')
if os.path.exists(cc): os.remove(cc)
ctp = os.path.join(OUT, '[Content_Types].xml')
ctt = parse(ctp); ctr = ctt.getroot()
for o in list(ctr):
    if o.get('PartName') == '/xl/calcChain.xml': ctr.remove(o)
for tg in ['worksheets/sheet_escenarios.xml', 'worksheets/sheet_foto.xml'] + [tg for _, tg in new_sheets]:
    o = etree.SubElement(ctr, '{%s}Override' % CTNS); o.set('PartName', '/xl/' + tg)
    o.set('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
write(ctt, ctp)
write(stt, stp)
print('sheet order head:', [e.get('name') for e in order][:24])
print('done')
