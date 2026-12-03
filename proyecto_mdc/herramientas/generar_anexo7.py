#!/usr/bin/env python3
"""
generar_anexo7.py · Proceso P7: arma el Anexo 7 a partir de los 6 MdC ("el libro").

Uso:
    python generar_anexo7.py --mdc-dir <carpeta con los 6 MdC> --anexo <Anexo base.xlsx> \
                             --salida <Anexo nuevo.xlsx> [--solo-revisar]

Qué hace:
  1. Detecta los 6 MdC por nombre (Independiente, Bloques, EndUserCanales, EnduserInfra,
     CanalesInfra, Integraciom) y lee solo las hojas necesarias (read_only, data_only).
  2. Chequeos previos del libro: margen DASHBOARD!C9:C18, horas, IPC PARAMETERS!L229:Q229,
     interruptor de IA ('Costos Relacionados'!D2) y que las filas de cada bloque calcen (col A y D).
  3. Copia los VALORES H:P de cada bloque desde la hoja del MdC que le corresponde:
        IND  -> 02_Servicios  8-42   |  BLQ -> 03_Bloques 8-42
        B12  -> 04_Combinaciones 8-17 |  B13 -> 04_Combinaciones 18-48
        B23  -> 04_Combinaciones 49-77 | T123 -> 05_Integral 8-42
  4. 08_Dotacion!G (FTE propuesto) desde el Independiente: 02_Servicios!G del MdC (= PRICING!W).
     Nunca desde la hoja 08_Dotacion del MdC, que es fija y suele estar desactualizada.
     Solo filas sin F (F = valor fijado por BBVA).
  5. Restaura la fórmula de la columna G de las hojas de precios si alguien la sobrescribió
     con un número:  =IF('08_Dotacion'!H{fila}="","",'08_Dotacion'!H{fila})
  6. Reporta deflactores negativos (la plantilla exige 0..1; la columna R marca OK solo si
     I, K y M están en rango -> 01_Cobertura "Pendiente de tarifas").
  7. Escribe con edición quirúrgica del XML (xlsx_io.write_package): no pierde formato,
     validaciones ni objetos. Marca fullCalcOnLoad para que Excel recalcule al abrir.
  8. Deja un registro <salida>_cambios.xlsx con cada celda cambiada (valor anterior/nuevo).

No modifica los MdC. No toca deflactores negativos: solo los informa (decisión comercial).
"""
import argparse
import glob
import os
import sys
import warnings

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

warnings.filterwarnings('ignore')
AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(AQUI, 'mdc_studio', 'app'))
sys.path.insert(0, AQUI)
from xlsx_io import write_package  # noqa: E402

MDC = {  # código: (patrón en el nombre, hoja del Anexo, fila inicial, fila final)
    'IND':  ('Independiente',  '02_Servicios',     8, 42),
    'BLQ':  ('Bloques',        '03_Bloques',       8, 42),
    'B12':  ('EndUserCanales', '04_Combinaciones', 8, 17),
    'B13':  ('nEnduserInfra',  '04_Combinaciones', 18, 48),
    'B23':  ('CanalesInfra',   '04_Combinaciones', 49, 77),
    'T123': ('Integraciom',    '05_Integral',      8, 42),
}
HOJAS_PRECIO = ['02_Servicios', '03_Bloques', '04_Combinaciones', '05_Integral']
COLS = 'HIJKLMNOP'          # Fee A1, deflactor A2, fee A2, ..., deflactor A5, fee A5
DEFLACTORES_VALIDADOS = 'IKM'  # los que revisa la columna R de la plantilla
TOL = 1e-12


class ErrorAnexo(ValueError):
    """El libro o el Anexo no permiten generar (p. ej. filas que no calzan)."""


def es_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def igual_num(a, b):
    return es_num(a) and es_num(b) and abs(a - b) <= TOL * max(1, abs(a))


def recalcular_lo(path):
    """Copia recalculada con LibreOffice (recalcula todo al cargar). Devuelve la ruta de la copia."""
    import shutil, subprocess, tempfile
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    for p in (r'C:\Program Files\LibreOffice\program\soffice.exe',
              '/Applications/LibreOffice.app/Contents/MacOS/soffice'):
        if not soffice and os.path.exists(p):
            soffice = p
    if not soffice:
        return None
    tmp = tempfile.mkdtemp(prefix='anexo_lo_')
    prof = os.path.join(tmp, 'perfil'); os.makedirs(os.path.join(prof, 'user'))
    with open(os.path.join(prof, 'user', 'registrymodifications.xcu'), 'w', encoding='utf-8') as fh:
        fh.write('<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
                 'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                 '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" '
                 'oor:op="fuse"><value>0</value></prop></item></oor:items>')
    url = 'file:///' + prof.replace('\\', '/').lstrip('/')
    out = os.path.join(tmp, 'out')
    subprocess.run([soffice, f'-env:UserInstallation={url}', '--headless', '--norestore',
                    '--convert-to', 'xlsx', '--outdir', out, path], capture_output=True, timeout=600)
    res = os.path.join(out, os.path.basename(path))
    return res if os.path.exists(res) else None


def verificar_datos(path, log=print):
    """Recalcula la salida con LibreOffice y devuelve errores, columna G y 01_Cobertura (None sin LibreOffice)."""
    rec = recalcular_lo(path)
    if not rec:
        return None
    wb = openpyxl.load_workbook(rec, data_only=True)
    errores = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row
               if isinstance(c.value, str) and c.value.startswith('#') and c.value[1:2].isupper()]
    dot = wb['08_Dotacion']
    h_dot = {dot[f'A{r}'].value: dot[f'H{r}'].value for r in range(8, dot.max_row + 1) if dot[f'A{r}'].value}
    g_mal = []
    for h in HOJAS_PRECIO:
        ws = wb[h]
        for r in range(8, ws.max_row + 1):
            rid = ws[f'D{r}'].value
            if rid in h_dot and h_dot[rid] not in (None, '') and ws[f'G{r}'].value != h_dot[rid]:
                g_mal.append((h, r, rid, ws[f'G{r}'].value, h_dot[rid]))
    cob = wb['01_Cobertura']
    estados = [(cob[f'A{r}'].value, cob[f'G{r}'].value, cob[f'F{r}'].value, cob[f'H{r}'].value)
               for r in range(13, 34) if cob[f'A{r}'].value]
    return {'errores': errores, 'g_mal': g_mal, 'estados': estados,
            'pendientes': [e for e in estados if e[3] != 'Completo']}


def verificar(path):
    """Revisa la salida recalculada: errores, 01_Cobertura, columna G = 08_Dotacion!H."""
    v = verificar_datos(path)
    if v is None:
        print('  [verificar] LibreOffice no encontrado; se omite la verificación'); return
    errores, g_mal, estados, pend = v['errores'], v['g_mal'], v['estados'], v['pendientes']
    print('\nVerificación (recalculado con LibreOffice):')
    print(f'  errores (#…): {len(errores)}' + (f'  ej.: {errores[:5]}' if errores else ''))
    print(f'  columna G distinta de 08_Dotacion!H: {len(g_mal)}' + (f'  ej.: {g_mal[:5]}' if g_mal else ''))
    print(f'  01_Cobertura: {len(estados) - len(pend)} de {len(estados)} alcances "Completo"')
    for e in pend:
        print(f'     {e[0]:5} {e[1]}/{e[2]} líneas OK → {e[3]}')


def buscar_mdc(carpeta):
    from revisar_libro import norm_nombre
    archivos = [f for f in glob.glob(os.path.join(carpeta, '*.xlsx')) if 'mdc' in norm_nombre(os.path.basename(f))]
    res = {}
    for cod, (pat, *_r) in MDC.items():
        hit = [f for f in archivos if norm_nombre(pat) in norm_nombre(os.path.basename(f))]
        if cod == 'B12':
            hit = [f for f in hit if 'combinaci' in norm_nombre(os.path.basename(f))]
        if len(hit) != 1:
            raise ErrorAnexo(f'{cod}: se esperaba 1 archivo con "{pat}", hay {len(hit)}: {hit}')
        res[cod] = hit[0]
    return res


def leer(path, hojas, data_only):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=data_only)
    out = {}
    for h in hojas:
        if h not in wb.sheetnames:
            continue
        d = {}
        for i, fila in enumerate(wb[h].iter_rows(values_only=True), 1):
            for j, v in enumerate(fila, 1):
                if v is not None:
                    d[f'{get_column_letter(j)}{i}'] = getattr(v, 'text', v)
        out[h] = d
    wb.close()
    return out


def generar(files, anexo, salida=None, deflactor_negativo='informar', log=print):
    """Arma el Anexo 7. files = {código: ruta de cada MdC}. Si salida es None solo revisa.
    Devuelve {'chequeos', 'avisos', 'log', 'negativos', 'edits', 'salida', 'registro'}.
    ErrorAnexo si las filas de un bloque no calzan entre el Anexo y su MdC."""
    hojas_mdc = ['DASHBOARD', 'PARAMETERS', 'CALCULA_TASA3', 'COUNTRY DATA', 'Costos Relacionados'] + HOJAS_PRECIO
    V, F = {}, {}
    for c, f in files.items():
        log(f'  leyendo {c}…')
        V[c] = leer(f, hojas_mdc, True)
        F[c] = leer(f, ['Costos Relacionados', 'PARAMETERS'], False)

    # ---------- 1. Chequeos del libro ----------
    avisos, chequeos = [], []
    ref = None
    for c in MDC:
        dash, par = V[c]['DASHBOARD'], V[c]['PARAMETERS']
        marg = sorted({round(dash.get(f'C{i}') or -1, 4) for i in range(9, 19)})
        horas = V[c]['CALCULA_TASA3'].get('AE15')
        ipc = [par.get(f'{x}229') for x in 'LMN']
        ia = F[c].get('Costos Relacionados', {}).get('D2', '(sin interruptor → incluye IA)')
        ext = [x for x in 'LMN' if isinstance(F[c]['PARAMETERS'].get(f'{x}229'), str)
               and '[' in F[c]['PARAMETERS'].get(f'{x}229')]
        chequeos.append({'mdc': c, 'margen': marg, 'horas': horas, 'ipc': ipc, 'ia': ia, 'ipc_vinculado': ext})
        firma = (tuple(marg), horas, tuple(ipc), 'Sin IA' if ia == 'Sin IA' else 'Con IA')
        if ref is None:
            ref = firma
        elif firma != ref:
            campos = [n for n, x, y in zip(('margen', 'horas', 'IPC', 'IA'), firma, ref) if x != y]
            avisos.append(f'{c}: {", ".join(campos)} distinto al Independiente '
                          f'({", ".join(f"{n}={x} vs {y}" for n, x, y in zip(("margen", "horas", "IPC", "IA"), firma, ref) if x != y)})')

    # ---------- 2. Anexo base ----------
    af = openpyxl.load_workbook(anexo)
    edits, reg = {}, []

    def editar(hoja, celda, nuevo, motivo, cod=''):
        viejo = af[hoja][celda].value
        edits.setdefault(hoja, {})[celda] = nuevo
        reg.append((hoja, cod, celda, af[hoja][f'D{celda[1:]}'].value if hoja != '08_Dotacion'
                    else af[hoja][f'A{celda[1:]}'].value, viejo, nuevo, motivo))

    # ---------- 3. Precios H:P ----------
    for cod, (_p, hoja, r0, r1) in MDC.items():
        src = V[cod][hoja]
        for r in range(r0, r1 + 1):
            if (af[hoja][f'A{r}'].value, af[hoja][f'D{r}'].value) != (src.get(f'A{r}'), src.get(f'D{r}')):
                raise ErrorAnexo(f'{cod} {hoja} fila {r}: A/D del Anexo {af[hoja][f"A{r}"].value}/'
                                 f'{af[hoja][f"D{r}"].value} ≠ MdC {src.get(f"A{r}")}/{src.get(f"D{r}")}')
            for col in COLS:
                cel = f'{col}{r}'
                viejo, nuevo = af[hoja][cel].value, src.get(cel)
                if isinstance(viejo, str) and viejo.startswith('='):
                    avisos.append(f'{hoja}!{cel}: el Anexo tiene fórmula, no se pisa'); continue
                if nuevo is None and viejo is None:
                    continue
                if not es_num(nuevo):
                    avisos.append(f'{hoja}!{cel}: MdC {cod} trae {nuevo!r}; no se copia'); continue
                if es_num(viejo) and abs(viejo - nuevo) <= TOL * max(1, abs(viejo)):
                    continue
                editar(hoja, cel, nuevo, 'precio', cod)

    # ---------- 4. Dotación desde el Independiente ----------
    serv = V['IND']['02_Servicios']
    fte = {serv.get(f'D{r}'): serv.get(f'G{r}') for r in range(8, 43)}
    dot = af['08_Dotacion']
    fila_dot = {}
    for r in range(8, dot.max_row + 1):
        rid = dot[f'A{r}'].value
        if not rid:
            continue
        fila_dot[rid] = r
        f_bbva, g, m = dot[f'F{r}'].value, dot[f'G{r}'].value, fte.get(rid)
        if f_bbva is None and es_num(m) and (not es_num(g) or abs(round(m, 6) - g) > 1e-6):
            nuevo = round(m, 6)
            editar('08_Dotacion', f'G{r}', int(nuevo) if nuevo == int(nuevo) else nuevo, 'dotación IND', 'IND')

    # ---------- 5. Fórmulas de la columna G ----------
    for hoja in HOJAS_PRECIO:
        ws = af[hoja]
        for r in range(8, ws.max_row + 1):
            rid, g = ws[f'D{r}'].value, ws[f'G{r}'].value
            if rid in fila_dot and g is not None and not (isinstance(g, str) and g.startswith('=')):
                fr = fila_dot[rid]
                editar(hoja, f'G{r}', f'=IF(\'08_Dotacion\'!H{fr}="","",\'08_Dotacion\'!H{fr})',
                       'restaurar fórmula G')

    # ---------- 6. Deflactores negativos (con los valores que quedarán) ----------
    negativos, valores = [], []
    for cod, (_p, hoja, r0, r1) in MDC.items():
        for r in range(r0, r1 + 1):
            src = V[cod][hoja]
            malos = [c for c in 'IKMO' if es_num(src.get(f'{c}{r}')) and src[f'{c}{r}'] < 0]
            if not malos:
                continue
            bloquea = any(c in DEFLACTORES_VALIDADOS for c in malos)
            negativos.append((hoja, cod, r, af[hoja][f'D{r}'].value, ''.join(malos), bloquea))
            valores.append({'hoja': hoja, 'mdc': cod, 'fila': r, 'id': af[hoja][f'D{r}'].value, 'perfil': src.get(f'E{r}'),
                            'H': src.get(f'H{r}'), **{c: src.get(f'{c}{r}') for c in 'IKMO'}, 'bloquea': bloquea})
            if deflactor_negativo == 'cero':
                # cadena de dependientes: cada fee depende del anterior y de su deflactor
                fee = src[f'H{r}']
                for d_col, f_col in (('I', 'J'), ('K', 'L'), ('M', 'N'), ('O', 'P')):
                    d = src.get(f'{d_col}{r}')
                    if not es_num(d):
                        break
                    d_nuevo = 0 if d < 0 else d
                    fee = fee * (1 - d_nuevo)
                    for col, val in ((d_col, d_nuevo), (f_col, fee)):
                        if not igual_num(src.get(f'{col}{r}'), val):
                            editar(hoja, f'{col}{r}', val, 'deflactor negativo → 0% (cadena)', cod)

    out = {'chequeos': chequeos, 'avisos': avisos, 'log': reg, 'negativos': negativos, 'negativos_valores': valores, 'edits': edits,
           'salida': None, 'registro': None}
    if salida:
        write_package(anexo, salida, edits, {})
        out['salida'] = salida
        out['registro'] = escribir_registro(salida, reg, negativos, avisos)
    return out


def escribir_registro(salida, reg, negativos, avisos):
    path = os.path.splitext(salida)[0] + '_cambios.xlsx'
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Cambios'
    ws.append(['Hoja', 'MdC', 'Celda', 'ID', 'Antes', 'Después', 'Motivo'])
    for x in reg:
        ws.append(list(x))
    ws2 = wb.create_sheet('Deflactores negativos')
    ws2.append(['Hoja', 'MdC', 'Fila', 'ID', 'Columnas', 'Bloquea Completo'])
    for x in negativos:
        ws2.append(list(x))
    ws3 = wb.create_sheet('Avisos')
    for x in avisos:
        ws3.append([x])
    for s in wb:
        for c in s[1]:
            c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
        s.freeze_panes = 'A2'
    wb.save(path)
    return path


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--mdc-dir', required=True)
    ap.add_argument('--anexo', required=True, help='Anexo base (se copia, no se modifica)')
    ap.add_argument('--salida', help='Anexo nuevo (.xlsx)')
    ap.add_argument('--solo-revisar', action='store_true', help='solo chequeos y diferencias, sin escribir')
    ap.add_argument('--deflactor-negativo', choices=['informar', 'cero'], default='informar',
                    help='informar (default) o llevar a 0%% los deflactores negativos y recalcular la '
                         'cadena de fees J=H(1-I), L=J(1-K), N=L(1-M), P=N(1-O). Es decisión comercial: '
                         'baja el precio de los años siguientes respecto del MdC.')
    ap.add_argument('--verificar', action='store_true',
                    help='recalcula la salida con LibreOffice y revisa errores, 01_Cobertura y dotación')
    a = ap.parse_args()
    if not a.solo_revisar and not a.salida:
        ap.error('--salida es obligatorio salvo con --solo-revisar')

    try:
        files = buscar_mdc(a.mdc_dir)
    except ErrorAnexo as e:
        sys.exit(f'[ERROR] {e}')
    print('MdC detectados:')
    for c, f in files.items():
        print(f'  {c:5} {os.path.basename(f)}')
    try:
        res = generar(files, a.anexo, None if a.solo_revisar else a.salida, a.deflactor_negativo,
                      log=lambda m: print(m, flush=True))
    except ErrorAnexo as e:
        sys.exit(f'[ERROR] {e}')

    print('\nChequeos del libro:')
    print(f'  {"MdC":5} {"margen C9:C18":15} {"horas AE15":>10} {"IPC L229:N229":22} IA (Costos Relacionados!D2)')
    for q in res['chequeos']:
        print(f'  {q["mdc"]:5} {str(q["margen"]):15} {q["horas"]!s:>10} {str(q["ipc"]):22} {q["ia"]}'
              + (f'   (IPC vinculado a otro libro en {q["ipc_vinculado"]})' if q['ipc_vinculado'] else ''))

    # ---------- Resumen ----------
    from collections import Counter
    log, negativos, avisos = res['log'], res['negativos'], res['avisos']
    print('\nCambios propuestos:', len(log))
    for (h, m), n in sorted(Counter((x[0], x[6]) for x in log).items()):
        print(f'  {h:17} {m:20} {n}')
    print(f'\nDeflactores negativos: {len(negativos)} filas '
          f'({sum(1 for x in negativos if x[5])} bloquean "Completo" en 01_Cobertura)')
    for h, c, r, rid, cols, b in negativos:
        print(f'  {h:17} {c:4} fila {r:2} {rid:9} cols {cols:4} {"BLOQUEA" if b else "solo A5"}')
    if avisos:
        print('\nAvisos:')
        for x in avisos:
            print('  -', x)

    if a.solo_revisar:
        return
    print(f'\nEscrito: {a.salida}\nRegistro: {res["registro"]}')
    if a.verificar:
        verificar(a.salida)


if __name__ == '__main__':
    main()
