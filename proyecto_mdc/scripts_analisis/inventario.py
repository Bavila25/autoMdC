"""Inventario de todo lo que varía entre los 7 MdC -> Excel filtrable."""
import sys, pickle, re, statistics
sys.path.insert(0, '/home/claude/scripts')
from remap import norm_ext, remap_integral, map_col
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.formatting.rule import FormulaRule

F = pickle.load(open('/home/claude/formulas.pkl', 'rb'))
V = pickle.load(open('/home/claude/values.pkl', 'rb'))
MDC = [('IND_1', 'Independiente'), ('IND', 'Independiente0'), ('BLQ', 'Bloques'), ('B12', 'EndUserCanales'),
       ('B13', 'EnduserInfra'), ('B23', 'CanalesInfra'), ('T123', 'Integraciom')]
CODES = [c for c, _ in MDC]
NOMBRE = {'IND_1': 'Independiente_1', 'IND': 'Independiente (versión anterior)', 'BLQ': 'Bloques', 'B12': 'End User + Canales',
          'B13': 'End User + Infra', 'B23': 'Canales + Infra', 'T123': 'Integral'}

# ---------------------------------------------------------------- contenidos y valores (Integral realineado)
def sheet_data(key, sheet):
    f = F[key].get(sheet, {})
    v = V[key].get(sheet)
    if v is None:  # hoja sin valores cargados: leer
        v = {}
    if key == 'Integraciom' and sheet == 'Dimensionamiento':
        f = remap_integral(f)
        nv = {}
        for a, x in V[key]['Dimensionamiento'].items():
            col = re.match(r'[A-Z]+', a).group(); r = int(a[len(col):])
            if 3 <= r <= 79 and ci(col) >= ci('M'):
                if ci(col) <= ci('BY'): nv[f'{map_col(col)}{r}'] = x
                continue
            nv[a] = x
        v = nv
        for r in range(3, 80):  # etiquetas M:P y promedio CD como en el estándar
            for c in ('M', 'N', 'O', 'P', 'CD'):
                a = f'{c}{r}'
                if F['Independiente']['Dimensionamiento'].get(a) is not None:
                    f[a] = F['Independiente']['Dimensionamiento'][a]
    else:
        f = {a: norm_ext(x) for a, x in f.items()}
    return f, v

def canon(x):
    if isinstance(x, ArrayFormula): return ('A', x.text)
    if isinstance(x, str) and x.startswith('='):
        try: return float(x[1:])
        except ValueError: return x.replace("'", '')
    if isinstance(x, bool): return x
    if isinstance(x, (int, float)): return float(x)
    return x

# valores faltantes: cargar con openpyxl las hojas no incluidas en values.pkl
import openpyxl, glob
FILES = {'Independiente': '2847e330', 'Independiente0': '8fcc97bf', 'Bloques': '6d987e40', 'EndUserCanales': '0c1b14c3',
         'EnduserInfra': 'f2ff018a', 'CanalesInfra': '41d540e3', 'Integraciom': 'c50bd2ab'}
need = {'CALCULA_TASA3', 'COUNTRY DATA', 'PRICING', 'Costos Relacionados', 'Dimensionamiento', '04_Combinaciones', '05_Integral'}
for _, key in MDC:
    miss = [s for s in need if s not in V[key]]
    if miss:
        path = glob.glob(f'/home/claude/in*/{FILES[key]}-*.xlsx')[0]
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for s in miss:
            V[key][s] = {c.coordinate: c.value for row in wb[s].iter_rows() for c in row
                         if getattr(c, 'coordinate', None) and c.value is not None}

sheets = [s for s in F['Independiente'] if all(s in F[k] for _, k in MDC)]
data = {}
for s in sheets:
    data[s] = {code: sheet_data(key, s) for code, key in MDC}

# ---------------------------------------------------------------- etiquetas
def label_row(s, a):
    f, v = data[s]['IND_1']
    col = re.match(r'[A-Z]+', a).group(); r = int(a[len(col):])
    parts = []
    for k in range(1, min(ci(col), 8)):
        x = v.get(f'{gl(k)}{r}', f.get(f'{gl(k)}{r}'))
        if isinstance(x, str) and x.strip() and not x.startswith('=') and x not in ERRS:
            parts.append(x.strip()[:70])
    return ' · '.join(parts[-3:])

def label_col(s, a):
    f, v = data[s]['IND_1']
    col = re.match(r'[A-Z]+', a).group(); r = int(a[len(col):])
    for rr in range(min(r - 1, 14), 0, -1):
        x = v.get(f'{col}{rr}', f.get(f'{col}{rr}'))
        if isinstance(x, str) and x.strip() and not x.startswith('='):
            return x.strip()[:50]
    return ''

def tema(s, a):
    col = re.match(r'[A-Z]+', a).group(); r = int(a[len(col):]); i = ci(col)
    if s == 'Dimensionamiento':
        if col == 'F': return 'FTE · cantidad inicial', 'Sí'
        if col == 'H': return 'FTE · cantidad', 'Sí'
        if col in 'IJK': return 'Salario', 'Sí'
        if col in ('S', 'T', 'U'): return 'FTE · rampa de transición (meses -3 a -1)', 'Sí'
        if ci('V') <= i <= ci('CC'): return 'FTE · curva mensual (meses 1-60)', 'Sí'
        return 'Dimensionamiento · otros', 'Revisar'
    if s == 'Costos Relacionados':
        if ci('L') <= i <= ci('P'): return 'Costos · cantidades año 1-5', 'Sí'
        return 'Costos · factor de sinergia / fórmula', 'Sí'
    if s == 'CALCULA_TASA3': return 'Horas anuales para la tasa', 'Sí' if not (70 <= r <= 96) else 'No hoy (riesgo: valor fijo)'
    if s == 'COUNTRY DATA': return 'Horas/año Perú del MdC', 'Sí'
    if s == 'PRICING': return 'Notas de trabajo PRICING', 'No'
    if s in ('04_Combinaciones', '05_Integral'): return 'Anexo · fórmulas de la hoja', 'Solo presentación'
    return 'Otros', 'Revisar'

ERRS = ('#N/A', '#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!')
def shown(f, v):
    if isinstance(v, str) and v in ERRS: return 'error ' + v.strip('#!?/')
    if v is not None: return v
    if f is None: return None
    if isinstance(f, ArrayFormula): return '{' + f.text + '}'
    return f

def fmt_short(x):
    if x is None: return '(vacía)'
    if isinstance(x, float): return f'{x:,.4g}'.replace(',', ' ') if abs(x) < 1e6 else f'{x:,.0f}'
    return str(x)[:30]

rows = []
for s in sheets:
    allk = set()
    for code in CODES: allk |= set(data[s][code][0])
    for a in allk:
        cont = [data[s][code][0].get(a) for code in CODES]
        cs = [canon(x) for x in cont]
        if len(set(map(repr, cs))) <= 1: continue
        vals = [shown(data[s][code][0].get(a), data[s][code][1].get(a)) for code in CODES]
        groups = {}
        for code, c in zip(CODES, cs): groups.setdefault(repr(c), []).append(code)
        g = sorted(groups.values(), key=len, reverse=True)
        mayoria = g[0]
        patron = ' | '.join(f"{'·'.join(grp)} = {fmt_short(vals[CODES.index(grp[0])])}" for grp in g)
        distintos = [c for c in CODES if c not in mayoria]
        t, imp = tema(s, a)
        col = re.match(r'[A-Z]+', a).group(); r = int(a[len(col):])
        rows.append(dict(hoja=s, celda=a, fila=r, col=ci(col), etiqueta=label_row(s, a), encabezado=label_col(s, a), tema=t,
                         impacto=imp, n_var=len(g), mayoria='·'.join(mayoria), distintos='·'.join(distintos), patron=patron,
                         vals=vals, cont=[('{' + x.text + '}') if isinstance(x, ArrayFormula) else x for x in cont]))
rows.sort(key=lambda d: (sheets.index(d['hoja']), d['fila'], d['col']))
print('celdas que varían:', len(rows))
pickle.dump(rows, open('/tmp/inv_rows.pkl', 'wb'))

# ======================================================================== FTE por perfil
fte_rows = []
for r in range(3, 80):
    f0, v0 = data['Dimensionamiento']['IND_1']
    perfil = v0.get(f'E{r}') or f0.get(f'E{r}')
    if not perfil: continue
    ini, prom, m1, m60 = [], [], [], []
    for code in CODES:
        f, v = data['Dimensionamiento'][code]
        def val(a):
            x = v.get(a)
            if x is None and isinstance(f.get(a), (int, float)): x = f.get(a)
            return x if isinstance(x, (int, float)) else None
        ini.append(val(f'F{r}'))
        months = [val(f'{gl(i)}{r}') for i in range(ci('V'), ci('CC') + 1)]
        nums = [x for x in months if x is not None]
        prom.append(sum(nums) / len(nums) if nums else None)
        m1.append(months[0]); m60.append(months[-1])
    dif = len({round(x or 0, 6) for x in ini}) > 1 or len({round(x or 0, 6) for x in prom}) > 1
    fte_rows.append(dict(fila=r, vertical=v0.get(f'B{r}'), ls=v0.get(f'C{r}'), servicio=v0.get(f'D{r}'), perfil=perfil,
                         ini=ini, prom=prom, m1=m1, m60=m60, dif=dif))

# ======================================================================== Excel
wb = Workbook()
AR = 'Arial'
H = Font(name=AR, bold=True, color='FFFFFF', size=10); HF = PatternFill('solid', fgColor='1F3864')
SUB = Font(name=AR, bold=True, size=10); SUBF = PatternFill('solid', fgColor='D9E1F2')
N = Font(name=AR, size=10); B = Font(name=AR, bold=True, size=10); T = Font(name=AR, bold=True, size=14, color='1F3864')
NOTE = Font(name=AR, italic=True, size=9, color='595959')
DIFF = PatternFill('solid', fgColor='FCE4D6'); MAJ = PatternFill('solid', fgColor='FFFFFF')
thin = Side(style='thin', color='D0D5DB'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
COLORS = {'IND_1': '2563EB', 'IND': '0891B2', 'BLQ': '7C3AED', 'B12': 'DB2777', 'B13': 'EA580C', 'B23': '16A34A', 'T123': '475569'}

def hdr(ws, r, labels, c0=1):
    for j, lab in enumerate(labels):
        c = ws.cell(r, c0 + j, lab); c.font = H; c.fill = HF; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        if lab in COLORS: c.fill = PatternFill('solid', fgColor=COLORS[lab])

def cellw(ws, r, c, v, font=N, fmt=None, fill=None, wrap=False, align=None):
    x = ws.cell(r, c, v); x.font = font; x.border = BOX
    if fmt: x.number_format = fmt
    if fill: x.fill = fill
    if wrap or align: x.alignment = Alignment(wrap_text=wrap, vertical='top', horizontal=align)
    return x

def safe(v):
    if isinstance(v, str) and v.startswith('='): return "'" + v if False else v[1:] and ('ƒ ' + v[1:])
    return v

# ---------------- 1. Resumen
ws = wb.active; ws.title = 'Resumen'
ws['A1'] = 'Qué varía entre los 7 MdC · BBVA Perú 2027-2031'; ws['A1'].font = T
ws['A2'] = ('Comparación celda a celda de las 53 hojas comunes (426.369 celdas). Se excluye el ruido: nº de vínculo externo ([22]/[23]) y "=1975.24" vs 1975.24. '
            'El Dimensionamiento del Integral se compara realineado (+4 columnas), si no aparecerían ~900 diferencias falsas.')
ws['A2'].font = NOTE; ws['A2'].alignment = Alignment(wrap_text=True); ws.merge_cells('A2:J2'); ws.row_dimensions[2].height = 30
r = 4
ws.cell(r, 1, 'A. Celdas que varían, por tema').font = SUB; r += 1
hdr(ws, r, ['Tema', '¿Afecta precio?', 'Celdas'] + CODES + ['Hojas'])
ws.cell(r + 1, 1)
temas = {}
for d in rows: temas.setdefault((d['tema'], d['impacto']), []).append(d)
orden = sorted(temas.items(), key=lambda kv: (kv[0][1] != 'Sí', -len(kv[1])))
r0 = r + 1
for (t, imp), lst in orden:
    r += 1
    cellw(ws, r, 1, t); cellw(ws, r, 2, imp); cellw(ws, r, 3, len(lst), fmt='#,##0')
    for j, code in enumerate(CODES):
        n = sum(1 for d in lst if code in d['distintos'].split('·'))
        cellw(ws, r, 4 + j, n, fmt='#,##0;-#,##0;-', fill=DIFF if n else None)
    cellw(ws, r, 11, ', '.join(sorted({d['hoja'] for d in lst})))
r += 1
cellw(ws, r, 1, 'Total', B); cellw(ws, r, 2, '', B)
cellw(ws, r, 3, f'=SUM(C{r0}:C{r - 1})', B, '#,##0')
for j in range(7):
    L = gl(4 + j); cellw(ws, r, 4 + j, f'=SUM({L}{r0}:{L}{r - 1})', B, '#,##0')
r += 1
ws.cell(r, 1, 'Cada columna de MdC cuenta las celdas donde ese MdC se aparta del valor de la mayoría de los 7.').font = NOTE
r += 2
ws.cell(r, 1, 'B. Indicadores de precio (valores en caché de cada archivo, PEN)').font = SUB; r += 1
hdr(ws, r, ['Indicador', 'Celda', ''] + CODES)
ind = [('Precio total contrato (5 años)', 'PRICING', 'H27'), ('Precio por año', 'PRICING', 'G27'), ('Precio mensual', 'PRICING', 'F27'),
       ('Precio / mes / FTE', 'PRICING', 'H30'), ('Precio GU', 'PRICING', 'H35'), ('Precio DIC', 'PRICING', 'H34'), ('Precio CIBER', 'PRICING', 'H36'),
       ('Margen (DASHBOARD!C9)', 'DASHBOARD', 'C9'), ('FTE inicial', 'Dimensionamiento', 'F80'), ('Horas/año MdC', 'COUNTRY DATA', 'C12'),
       ('Horas para la tasa', 'CALCULA_TASA3', 'AE15')]
for lab, s, a in ind:
    r += 1
    cellw(ws, r, 1, lab); cellw(ws, r, 2, f'{s}!{a}')
    for j, (code, key) in enumerate(MDC):
        x = V[key].get(s, {}).get(a)
        cellw(ws, r, 4 + j, x, fmt='0.0%' if 'Margen' in lab else ('#,##0.00' if abs(x or 0) < 10000 else '#,##0'))
r += 1
cellw(ws, r, 1, 'Δ precio total vs IND_1', B); cellw(ws, r, 2, '')
for j in range(7):
    L = gl(4 + j); cellw(ws, r, 4 + j, f'={L}{r - len(ind)}/$D${r - len(ind)}-1', B, '+0.0%;-0.0%;0.0%')
r += 2
ws.cell(r, 1, 'C. Diferencias de estructura (no son valores)').font = SUB; r += 1
estructura = [
    ('T123', 'Dimensionamiento desplazado 4 columnas: faltan M:P en filas 3-79. El modelo lee la tasa en los meses, "Mes 1" = Mes 5 y la rampa de transición queda en 0. Sus precios están calculados con ese desfase.'),
    ('T123', '04_Combinaciones con BUSCARV desfasados (H8 busca $E15): devuelve errores N/A y precios de otras filas.'),
    ('BLQ', '04_Combinaciones y 05_Integral sin fórmulas de precio (vacías).'),
    ('BLQ', 'CALCULA_TASA3!AE70:AE96 con 1.975,24 fijo en vez de =$AE$15: si cambian las horas, Bloques no se actualiza.'),
    ('IND_1', 'Única con la hoja "Resumen" (antes/después del cambio de horas para todos los escenarios). Las demás tienen "Hoja1" vacía.'),
    ('IND_1', 'Única con notas de trabajo en PRICING R20:Z29 (sin impacto en precios).'),
    ('Todos', '01_Cobertura cuenta líneas desde un archivo externo ([22]/[23]/[24] según el MdC), no desde sus propias hojas.'),
]
hdr(ws, r, ['MdC', 'Diferencia']); 
for code, txt in estructura:
    r += 1; cellw(ws, r, 1, code, B); cellw(ws, r, 2, txt, wrap=True); ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=11)
    ws.row_dimensions[r].height = 28
ws.column_dimensions['A'].width = 44; ws.column_dimensions['B'].width = 22; ws.column_dimensions['C'].width = 9
for j in range(4, 11): ws.column_dimensions[gl(j)].width = 14
ws.column_dimensions['K'].width = 40
ws.freeze_panes = 'A4'

# ---------------- 2. Por MdC
ws2 = wb.create_sheet('Por MdC')
ws2['A1'] = 'Qué distingue a cada MdC (contra Independiente_1)'; ws2['A1'].font = T
txt = {
 'IND_1': ['Referencia: escenario Independiente vigente (cada servicio cotizado por separado, sin sinergias).',
           'Horas 1.975,24 (COUNTRY DATA y CALCULA_TASA3), igual que las combinaciones.',
           'Único MdC con horas extra y movilidad de Security en 0 en el año 5 (Costos Relacionados P170/P171); los otros 6 tienen 60/10.',
           'Incluye hoja "Resumen" con el antes/después del cambio de horas y notas de trabajo en PRICING.'],
 'IND':   ['Versión ANTERIOR del Independiente: mismo dimensionamiento (149,45 FTE) pero supuesto de horas antiguo.',
           'COUNTRY DATA!C12 = 186×12 = 2.232 h/año (vs 1.975,24) y CALCULA_TASA3 con 1.915 h para la tasa (221 celdas).',
           'Gestor de Proyectos de Security en 0,1 desde el mes 49 (Dimensionamiento!BR63) y horas extra/movilidad Security año 5 = 60/10.',
           'Efecto: tarifas +6% a +18%; precio total 87,3 M (+12,5%). Coincide con la tabla "antes" de la hoja Resumen de IND_1.'],
 'BLQ':   ['Bloques M01/M02/M03: sinergias dentro de cada bloque.',
           'Mesa: Coordinador de Mesa Móvil 0,2 → 0; Coordinador Mesa de Ayuda N1 3 → 2; Analista N1 fijo en 13 desde el mes 49; SSCC/Audio con bajas extra meses 55-60.',
           'MET: Operador 9 desde el mes 14; Gestores de Incidencias/Problemas 2 desde el mes 39; Jefe de Proyecto 1 → 0,5. Serv. Ad. N1: Gestor de Proyectos 1 → 0,5; Endpoint 1,7/1,4/1,0.',
           'Costos: factores de sinergia ×0,6/×0,7/×0,8 en FU Producción (renta m² y otros); laptops Mesa Móvil año 5 siguen al año 4; horas extra Mesa Móvil año 5 = 40.',
           'Estructura: 04/05 vacías; horas fijas en CALCULA_TASA3!AE70:AE96. Precio total −2,4%.'],
 'B12':   ['End User + Canales.',
           'Mesa: mismos ajustes que Bloques + Gestor de Proyectos de Mesa 0,9 → 0,4; Audio Jr 6 → 5 en el año 4.',
           'Canales: Integraciones, Agentes Express, Mesa de Soporte y Servicio Especializado de Adquirencia SIN la reducción del año 5.',
           'Infra igual que IND_1. Precio total −1,2%.'],
 'B13':   ['End User + Infra.',
           'Mesa: Coordinador Mesa Móvil 0; Coordinador Mesa de Ayuda 2; SSCC Jr 9 → 8 → 7.',
           'MET como Bloques; Security: Gestor de Proyectos 0,45 → 0 (Security −19%).',
           'Serv. Ad. N1: curva ×1,08/×1,05/×1,03 sobre el año 1; Endpoint 2 → 1; Gestor de Proyectos 0,5. Precio total −3,4%.'],
 'B23':   ['Canales + Infra.',
           'Service Managers compartidos a la mitad (0,2 → 0,1; 0,1 → 0,05; Global 0,5 → 0,25).',
           'Canales sin reducción del año 5; MET y Security como B13; Endpoint 1,7/1,4/1,2. Precio total −2,7%.'],
 'T123':  ['Integral: todas las sinergias; reúne la mayoría de los ajustes de las combinaciones.',
           'Salarios propios: BEX Flujo 10.000 → 5.000; Ansible 8.000 → 9.000; Jefe de Proyecto MET 10.000 → 8.500; Integraciones 2.800 → 2.300; Service/Transition Manager de Mesa enlazados a otras filas.',
           'FTE propios: Técnico N2 DEX 3 → 2; SSCC Jr fijo en 6 (5,4 al final); Operador MET 10/9/7; Virtualización y Windows 1 desde el mes 41; Endpoint 2/1/0,9/0,8.',
           'Costos año 5: puestos Adquirencia 5,2 → 4; horas extra Adquirencia/FU 0; correos FU 34 → 25; celulares Serv. Ad. N1 6 → 4; horas extra Serv. Ad. N1 80/60/0/0.',
           'Estructura: Dimensionamiento desplazado 4 columnas (corregirlo baja el Fee A1 ~1,2% promedio); 04_Combinaciones con BUSCARV desfasados. Precio total −3,4% (calculado con el desfase).'],
}
r = 3
for code in CODES:
    c = ws2.cell(r, 1, f'{code} · {NOMBRE[code]}'); c.font = Font(name=AR, bold=True, size=12, color=COLORS[code]); r += 1
    n = sum(1 for d in rows if code in d['distintos'].split('·'))
    ws2.cell(r, 1, f'Celdas donde se aparta de la mayoría: {n:,}'.replace(',', '.')).font = NOTE; r += 1
    for line in txt[code]:
        x = ws2.cell(r, 1, '•  ' + line); x.font = N; x.alignment = Alignment(wrap_text=True, vertical='top')
        ws2.row_dimensions[r].height = 15 * (1 + len(line) // 150); r += 1
    r += 1
ws2.column_dimensions['A'].width = 170

# ---------------- 3. FTE por perfil
ws3 = wb.create_sheet('FTE por perfil')
ws3['A1'] = 'Dimensionamiento: cantidad inicial y FTE promedio de los 60 meses, por perfil y MdC'; ws3['A1'].font = T
ws3['A2'] = 'Celdas resaltadas = distintas de IND_1. T123 calculado sobre su Dimensionamiento realineado. Filtrar "¿Difiere?" = Sí para ver solo los perfiles que cambian.'
ws3['A2'].font = NOTE
hdr(ws3, 4, ['Fila', 'Vertical', 'Servicio', 'Perfil', '¿Difiere?'] + CODES + CODES)
ws3.cell(3, 6, 'Cantidad inicial (col. F)').font = SUB; ws3.cell(3, 13, 'FTE promedio meses 1-60').font = SUB
ws3.merge_cells('F3:L3'); ws3.merge_cells('M3:S3')
r = 4
for d in fte_rows:
    r += 1
    cellw(ws3, r, 1, d['fila']); cellw(ws3, r, 2, d['vertical']); cellw(ws3, r, 3, d['servicio']); cellw(ws3, r, 4, d['perfil'])
    cellw(ws3, r, 5, 'Sí' if d['dif'] else 'No', B if d['dif'] else N)
    for j in range(7):
        a, b0 = d['ini'][j], d['ini'][0]
        cellw(ws3, r, 6 + j, a, fmt='#,##0.00', fill=DIFF if j and round(a or 0, 6) != round(b0 or 0, 6) else None)
        a, b0 = d['prom'][j], d['prom'][0]
        cellw(ws3, r, 13 + j, a, fmt='#,##0.00', fill=DIFF if j and round(a or 0, 4) != round(b0 or 0, 4) else None)
last = r
r += 1
cellw(ws3, r, 4, 'Total', B); cellw(ws3, r, 5, '', B)
for j in range(14):
    L = gl(6 + j); cellw(ws3, r, 6 + j, f'=SUM({L}5:{L}{last})', B, '#,##0.00')
ws3.auto_filter.ref = f'A4:S{last}'
ws3.freeze_panes = 'E5'
for col, w in zip('ABCDE', (6, 8, 18, 48, 9)): ws3.column_dimensions[col].width = w
for j in range(6, 20): ws3.column_dimensions[gl(j)].width = 9.5

# ---------------- 4. Detalle de celdas
ws4 = wb.create_sheet('Detalle celdas')
ws4['A1'] = f'Inventario de las {len(rows):,} celdas que varían entre los MdC'.replace(',', '.'); ws4['A1'].font = T
ws4['A2'] = ('Valores = resultado en caché de cada archivo (ƒ = fórmula sin valor). Resaltado = MdC que se aparta de la mayoría. '
             'Las columnas de contenido (fórmula o constante) están agrupadas a la derecha: use el botón "+" para expandirlas.')
ws4['A2'].font = NOTE
cols = ['Hoja', 'Celda', 'Fila / perfil', 'Columna (encabezado)', 'Tema', '¿Afecta precio?', 'Variantes', 'Se apartan de la mayoría', 'Patrón (quién tiene qué)']
hdr(ws4, 4, cols + CODES + [f'{c} contenido' for c in CODES])
for i, d in enumerate(rows):
    r = 5 + i
    for j, v in enumerate([d['hoja'], d['celda'], d['etiqueta'], d['encabezado'], d['tema'], d['impacto'], d['n_var'], d['distintos'], d['patron']]):
        cellw(ws4, r, 1 + j, v)
    out = set(d['distintos'].split('·'))
    for j, code in enumerate(CODES):
        v = d['vals'][j]
        if isinstance(v, str) and v.startswith('='): v = 'ƒ ' + v[1:]
        cellw(ws4, r, 10 + j, v, fmt='#,##0.####' if isinstance(v, float) else None, fill=DIFF if code in out else None)
        c = d['cont'][j]
        if isinstance(c, str) and c.startswith('='): c = 'ƒ ' + c[1:]
        cellw(ws4, r, 17 + j, c)
last = 4 + len(rows)
ws4.auto_filter.ref = f'A4:{gl(23)}{last}'
ws4.freeze_panes = 'C5'
for col, w in zip('ABCDEFGHI', (20, 8, 44, 22, 34, 14, 9, 22, 60)): ws4.column_dimensions[col].width = w
for j in range(10, 17): ws4.column_dimensions[gl(j)].width = 13
for j in range(17, 24):
    ws4.column_dimensions[gl(j)].width = 26
    ws4.column_dimensions[gl(j)].outlineLevel = 1
    ws4.column_dimensions[gl(j)].hidden = True

out = '/home/claude/Variaciones_entre_MdC_BBVA.xlsx'
wb.save(out); print('ok', out, len(rows), len(fte_rows))
