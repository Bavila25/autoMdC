#!/usr/bin/env python3
"""
revisar_libro.py · Revisión de consistencia del "libro" (los 6 MdC) antes de cotizar.

Uso:
    python revisar_libro.py --mdc-dir <carpeta con los 6 MdC> --salida revision_libro.xlsx

Qué detecta (todo lo que en el chat se encontró a mano):
  A. Parámetros comunes por MdC: margen (DASHBOARD!C9:C18), horas (CALCULA_TASA3!AE15),
     IPC (PARAMETERS!L229:Q229), interruptor de IA ('Costos Relacionados'!D2).
  B. Celdas ATÍPICAS: en una hoja del motor, uno (o dos) MdC tienen una fórmula/constante
     distinta a la del resto. Ej.: B13!Dimensionamiento!I85 leía PARAMETERS del Independiente;
     el interruptor de IA existía solo en el Independiente.
     - Dimensionamiento y Costos Relacionados son por escenario: ahí solo se informan las filas
       donde UN MdC se aparta de los otros 5 y el LS de la fila está dentro de su alcance
       (ej.: B13 fila 75, RFP-15).
     - Las hojas del Anexo dentro de cada MdC (01_..08_) no se comparan.
  C. Vínculos externos de cada MdC, resueltos por nombre de archivo (el índice [n] cambia entre
     archivos) y clasificados: maestro actual, otro MdC actual, versión anterior, roto/irreconocible
     (ej.: 'MdC_Desarro`.xlsx'), ajeno al proyecto. Con las celdas que los usan.
  D. Vínculo "a contramano": celda que lee de otro libro donde la mayoría usa su propia hoja.

No modifica nada. Lectura en modo read_only (~1 min por MdC).
"""
import argparse
import collections
import glob
import os
import re
import sys
import urllib.parse
import warnings
import zipfile

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import estructura_integral as EI  # noqa: E402  (misma carpeta)

warnings.filterwarnings('ignore')

MDC = {'IND': 'Independiente', 'BLQ': 'Bloques', 'B12': 'EndUserCanales',
       'B13': 'nEnduserInfra', 'B23': 'CanalesInfra', 'T123': 'Integraciom'}
ALCANCE = {'IND': set(range(1, 11)), 'BLQ': set(range(1, 11)), 'T123': set(range(1, 11)),
           'B12': {1, 2}, 'B13': {1, 3, 4, 5, 6, 7, 8, 9, 10}, 'B23': set(range(2, 11))}
# Dimensionamiento: primera fila de cada LS (según LSn!C246 = Dimensionamiento!Cfila)
LS_INICIO = [(3, 1), (25, 2), (47, 3), (60, 4), (61, 5), (64, 6), (66, 7), (67, 8), (69, 9), (73, 10)]
HOJAS_ESCENARIO = {'Dimensionamiento', 'Costos Relacionados'}
HOJAS_ANEXO = re.compile(r'^0\d_')
HOJAS_TRABAJO = {'Hoja1', 'Hoja2', 'Hoja3'}
# Las filas «corridas» del Integral ya no van en una lista fija (T123_CORRIDAS, hasta el 28-12-2026): se miden con
# los datos en estructura_integral.py.


def ls_de_fila(r):
    ls = None
    for ini, n in LS_INICIO:
        if r >= ini:
            ls = n
    return ls if r <= 79 else None


def norm_nombre(nombre):
    """Sin tildes, minúsculas, solo letras y números: «Combinación_EndUser+Canales» → «combinacionendusercanales»."""
    import unicodedata
    t = unicodedata.normalize('NFKD', str(nombre))
    t = ''.join(ch for ch in t if not unicodedata.combining(ch))
    return re.sub(r'[^a-z0-9]', '', t.lower())


def buscar(carpeta):
    try:
        return buscar_archivos(carpeta)
    except ValueError as e:
        sys.exit(f'[ERROR] {e}')


def buscar_archivos(carpeta):
    """{código: ruta} de los 6 MdC de la carpeta. ValueError si falta o sobra alguno."""
    fs = [f for f in glob.glob(os.path.join(carpeta, '*.xlsx')) if 'mdc' in norm_nombre(os.path.basename(f))]
    out = {}
    for c, pat in MDC.items():
        hit = [f for f in fs if norm_nombre(pat) in norm_nombre(os.path.basename(f))
               and (c != 'B12' or 'combinaci' in norm_nombre(os.path.basename(f)))]
        if len(hit) != 1:
            raise ValueError(f'{c}: {len(hit)} archivos con "{pat}"')
        out[c] = hit[0]
    return out


def vinculos(path):
    """{n: destino} de los vínculos externos, en el orden de workbook.xml."""
    z = zipfile.ZipFile(path)
    wb = z.read('xl/workbook.xml').decode('utf-8')
    rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    rid = {}
    for tag in re.findall(r'<Relationship [^>]*>', rels):
        i = re.search(r'Id="([^"]+)"', tag); t = re.search(r'Target="([^"]+)"', tag)
        if i and t:
            rid[i.group(1)] = t.group(1)
    out = {}
    for n, r in enumerate(re.findall(r'<externalReference r:id="([^"]+)"', wb), 1):
        p = 'xl/' + rid[r].lstrip('/').replace('xl/', '')
        rp = p.replace('externalLinks/', 'externalLinks/_rels/') + '.rels'
        try:
            t = re.findall(r'Target="([^"]+)"', z.read(rp).decode('utf-8'))
        except KeyError:
            t = []
        out[n] = urllib.parse.unquote(t[0]) if t else '?'
    return out


def nombre_archivo(destino):
    b = re.split(r'[\\/]', destino.split('?')[0])[-1]
    return b


def clasificar(destino, actuales):
    b = nombre_archivo(destino)
    if not re.search(r'\.xl[sx]', b, re.I) or '`' in b or len(b) < 8:
        return 'ROTO / irreconocible'
    if b in actuales:
        return 'maestro (Independiente actual)' if 'Independiente' in b else 'otro MdC actual'
    if 'MdC_DesarrolloServicios' in b and 'BBVA' in b:
        return 'MdC de OTRA versión'
    return 'ajeno al proyecto (heredado de la plantilla)'


def leer_formulas(path, vmap):
    """{hoja: {celda: contenido normalizado}}; [n] -> [nombre de archivo]."""
    wb = openpyxl.load_workbook(path, read_only=True)
    out, usos = {}, collections.defaultdict(list)
    for ws in wb:
        d = {}
        for i, fila in enumerate(ws.iter_rows(values_only=True), 1):
            for j, v in enumerate(fila, 1):
                if v is None:
                    continue
                v = getattr(v, 'text', v)
                if isinstance(v, str) and v.startswith('=') and '[' in v:
                    def rep(m):
                        n = int(m.group(1))
                        usos[n].append(f'{ws.title}!{get_column_letter(j)}{i}')
                        return '[' + nombre_archivo(vmap.get(n, '?')) + ']'
                    v = re.sub(r'\[(\d+)\]', rep, v)
                if isinstance(v, str):
                    v = v.replace("'", '')
                if isinstance(v, float) and v.is_integer():
                    v = int(v)
                d[f'{get_column_letter(j)}{i}'] = v
        out[ws.title] = d
    wb.close()
    return out, usos


def es_externa(v):
    return isinstance(v, str) and v.startswith('=') and re.search(r'\[[^\]]+\.xl', v) is not None


def leer_parametros(files, F):
    """A. Parámetros comunes por MdC (valores guardados por Excel)."""
    param_rows = []
    for c, f in files.items():
        w = openpyxl.load_workbook(f, read_only=True, data_only=True)
        g = lambda h, cel: next(w[h].iter_rows(min_row=int(re.sub(r'\D', '', cel)), max_row=int(re.sub(r'\D', '', cel)),
                                                 min_col=openpyxl.utils.column_index_from_string(re.sub(r'\d', '', cel)),
                                                 max_col=openpyxl.utils.column_index_from_string(re.sub(r'\d', '', cel)),
                                                 values_only=True))[0]
        marg = sorted({round(g('DASHBOARD', f'C{i}') or -1, 4) for i in range(9, 19)})
        ia = g('Costos Relacionados', 'D2') if 'Costos Relacionados' in w.sheetnames else None
        param_rows.append([c, ', '.join(f'{m:.2%}' for m in marg), g('CALCULA_TASA3', 'AE15'),
                           *[g('PARAMETERS', f'{x}229') for x in 'LMNOPQ'],
                           ia if ia in ('Con IA', 'Sin IA') else 'sin interruptor (incluye IA)',
                           ', '.join(x for x in 'LMNOPQ' if es_externa(F[c]['PARAMETERS'].get(f'{x}229'))) or '-'])
        w.close()
    return param_rows


def analizar(files, log=print):
    """Revisión completa del libro. files = {código: ruta} con los 6 códigos de MDC.
    Devuelve dict con param_rows, atipicos, escenario, vin (y V/USOS para el grafo de vínculos)."""
    actuales = {os.path.basename(f) for f in files.values()}
    ind_nombre = os.path.basename(files['IND'])

    F, V, USOS = {}, {}, {}
    for c, f in files.items():
        log(f'leyendo {c}: {os.path.basename(f)}')
        V[c] = vinculos(f)
        F[c], USOS[c] = leer_formulas(f, V[c])

    # ---------- A. parámetros ----------
    param_rows = leer_parametros(files, F)

    # ---------- B/D. atípicos ----------
    atipicos, escenario = [], []
    est = (EI.medir(F['IND'].get('Dimensionamiento', {}), F['T123'].get('Dimensionamiento', {}))
           if 'IND' in F and 'T123' in F else None)                # Integral medido contra el Indep
    comunes = set.intersection(*[set(F[c]) for c in MDC])
    for hoja in sorted(comunes):
        if HOJAS_ANEXO.match(hoja) or hoja in HOJAS_TRABAJO:
            continue
        celdas = set().union(*[F[c][hoja].keys() for c in MDC])
        for cel in celdas:
            vals = {c: F[c][hoja].get(cel) for c in MDC}
            if len({repr(v) for v in vals.values()}) == 1:
                continue
            cnt = collections.Counter(repr(v) for v in vals.values())
            mayor, nmay = cnt.most_common(1)[0]
            raros = [c for c in MDC if repr(vals[c]) != mayor]
            if nmay < 4:
                continue
            fila = int(re.sub(r'\D', '', cel))
            mval = next(vals[c] for c in MDC if repr(vals[c]) == mayor)
            # columna Q de Dimensionamiento: el maestro lee su propia LS y los demás la del maestro (diseño)
            if raros == ['IND'] and es_externa(mval) and ind_nombre in str(mval) and not es_externa(vals['IND']):
                continue
            if hoja in HOJAS_ESCENARIO:
                if len(raros) != 1:
                    continue
                r = raros[0]
                ls = ls_de_fila(fila) if hoja == 'Dimensionamiento' else None
                if ls and ls not in ALCANCE[r]:
                    continue
                if r == 'T123' and hoja == 'Dimensionamiento' and \
                        (est is None or est.k_integral(fila, EI.ncol(re.sub(r'\d', '', cel))) != 0):
                    continue                                       # esa celda del Integral no calza con la del Indep
                tipo = ('vínculo a contramano' if es_externa(vals[r]) and not es_externa(mval)
                        else 'un MdC distinto a los otros 5')
                escenario.append([hoja, fila, cel, r, tipo, str(vals[r])[:120], str(mval)[:120]])
            else:
                for r in raros:
                    tipo = ('vínculo a contramano' if es_externa(vals[r]) and not es_externa(mval)
                            else 'solo en este MdC' if mval is None
                            else 'falta en este MdC' if vals[r] is None else 'distinto')
                    atipicos.append([hoja, fila, cel, r, tipo, str(vals[r])[:120], str(mval)[:120]])

    # ---------- C. vínculos ----------
    vin = []
    for c in MDC:
        for n, dest in V[c].items():
            u = USOS[c].get(n, [])
            vin.append([c, n, nombre_archivo(dest), clasificar(dest, actuales), len(u),
                        ', '.join(u[:8]) + (' …' if len(u) > 8 else ''), dest])
    vin_alerta = [x for x in vin if x[3] in ('ROTO / irreconocible', 'MdC de OTRA versión') and x[4] > 0]
    return {'files': files, 'param_rows': param_rows, 'atipicos': atipicos, 'escenario': escenario,
            'estructura_t123': est.texto() if est is not None else None,
            'vin': vin, 'vin_alerta': vin_alerta, 'V': V, 'USOS': USOS,
            'agrup': collections.Counter((x[0], x[3], x[4]) for x in atipicos),
            'agrup_e': collections.Counter((x[0], x[3], x[4]) for x in escenario)}


def escribir_reporte(res, salida):
    files, atipicos, escenario, vin = res['files'], res['atipicos'], res['escenario'], res['vin']
    agrup, agrup_e, vin_alerta = res['agrup'], res['agrup_e'], res['vin_alerta']
    wb = openpyxl.Workbook()
    def hoja(nombre, cab, filas, anchos):
        ws = wb.create_sheet(nombre)
        ws.append(cab)
        for x in filas:
            ws.append(x)
        for c in ws[1]:
            c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
            c.alignment = Alignment(wrap_text=True, vertical='center')
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = Font(name='Arial', size=9)
        for i, w_ in enumerate(anchos, 1):
            ws.column_dimensions[get_column_letter(i)].width = w_
        ws.freeze_panes = 'A2'
        if filas:
            ws.auto_filter.ref = ws.dimensions
        return ws
    wb.remove(wb.active)
    rs = [['Archivos'] + [os.path.basename(files[c]) for c in MDC], [],
          ['Celdas atípicas en el motor', len(atipicos)],
          ['Filas de escenario con un MdC distinto a los otros 5', len(escenario)],
          ['Vínculos en uso a archivos rotos o de otra versión', len(vin_alerta)], [],
          ['Atípicos por hoja / MdC / tipo', '', '', 'celdas']]
    rs += [[h, m, t, n] for (h, m, t), n in agrup.most_common()]
    rs += [[], ['Escenario por hoja / MdC / tipo', '', '', 'celdas']]
    rs += [[h, m, t, n] for (h, m, t), n in agrup_e.most_common()]
    hoja('Resumen', ['Revisión del libro', ''], rs, [44, 22, 26, 10, 30, 30])
    hoja('Parámetros', ['MdC', 'Margen C9:C18', 'Horas AE15', 'IPC L', 'IPC M', 'IPC N', 'IPC O', 'IPC P', 'IPC Q',
                        'IA (Costos Relacionados!D2)', 'IPC vinculado a otro libro'], res['param_rows'],
         [7, 14, 11, 8, 8, 8, 8, 8, 8, 28, 16])
    cab = ['Hoja', 'Fila', 'Celda', 'MdC', 'Tipo', 'Contenido en este MdC', 'Contenido en la mayoría']
    hoja('Atípicos motor', cab, sorted(atipicos, key=lambda x: (x[0], x[1], x[2], x[3])), [20, 6, 8, 6, 22, 60, 60])
    hoja('Escenario (1 vs 5)', cab, sorted(escenario, key=lambda x: (x[0], x[1], x[2])), [20, 6, 8, 6, 22, 60, 60])
    hoja('Vínculos', ['MdC', '[n]', 'Archivo destino', 'Clasificación', 'Celdas que lo usan', 'Ejemplos', 'Ruta completa'],
         vin, [6, 5, 60, 30, 10, 60, 80])
    wb.save(salida)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--mdc-dir', required=True)
    ap.add_argument('--salida', default='revision_libro.xlsx')
    a = ap.parse_args()
    files = buscar(a.mdc_dir)
    res = analizar(files, log=lambda m: print(m, flush=True))
    escribir_reporte(res, a.salida)
    agrup, agrup_e, vin_alerta = res['agrup'], res['agrup_e'], res['vin_alerta']

    print('\nParámetros:')
    for p in res['param_rows']:
        print('  ', p)
    print(f'\nAtípicos motor: {len(res["atipicos"])}')
    for (h, m, t), n in agrup.most_common(25):
        print(f'   {h:28} {m:5} {t:24} {n}')
    print(f'Escenario (1 vs 5): {len(res["escenario"])}')
    for (h, m, t), n in agrup_e.most_common(25):
        print(f'   {h:28} {m:5} {t:24} {n}')
    print(f'Vínculos en uso rotos / otra versión: {len(vin_alerta)}')
    for x in vin_alerta:
        print(f'   {x[0]:5} [{x[1]}] {x[2][:70]:70} {x[3]:22} {x[4]} celdas: {x[5][:80]}')
    print(f'\nReporte: {a.salida}')


if __name__ == '__main__':
    main()
